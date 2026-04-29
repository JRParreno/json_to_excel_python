import argparse
import json
import re
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, Iterable, List, Tuple

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


def _is_iso_datetime(value: str) -> bool:
    # Quick heuristic; we keep it intentionally permissive.
    return bool(re.match(r"^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}", value))


def _try_parse_datetime(value: str) -> datetime | None:
    if not isinstance(value, str) or not _is_iso_datetime(value):
        return None
    try:
        # Accept "Z" suffix and offsets.
        dt = datetime.fromisoformat(value.replace("Z", "+00:00"))
        # Excel does not support timezone-aware datetimes.
        return dt.replace(tzinfo=None)
    except ValueError:
        return None


def flatten(value: Any, prefix: str = "") -> Dict[str, Any]:
    """
    Flattens nested JSON objects into a single dict using dot notation.
    Arrays are preserved as JSON strings unless they are arrays of primitives.
    """
    out: Dict[str, Any] = {}

    if isinstance(value, dict):
        for k, v in value.items():
            key = f"{prefix}.{k}" if prefix else str(k)
            out.update(flatten(v, key))
        return out

    if isinstance(value, list):
        key = prefix or "value"
        # If it's a list of primitives, join for readability.
        if all(not isinstance(x, (dict, list)) for x in value):
            out[key] = ", ".join("" if x is None else str(x) for x in value)
        else:
            out[key] = json.dumps(value, ensure_ascii=False)
        return out

    # Primitive
    if prefix:
        dt = _try_parse_datetime(value) if isinstance(value, str) else None
        out[prefix] = dt if dt is not None else value
        return out

    # No prefix + primitive: place under "value"
    out["value"] = value
    return out


def _sheet_title(name: str) -> str:
    # Excel sheet title rules: <= 31 chars, cannot contain: : \ / ? * [ ]
    cleaned = re.sub(r"[:\\/?*\[\]]", "_", name).strip()
    cleaned = cleaned or "Sheet"
    return cleaned[:31]


def _auto_fit_columns(ws) -> None:
    for col_idx, col_cells in enumerate(ws.columns, start=1):
        values = []
        for cell in col_cells:
            v = cell.value
            if v is None:
                continue
            if isinstance(v, datetime):
                values.append(v.isoformat(sep=" ", timespec="seconds"))
            else:
                values.append(str(v))
        max_len = max((len(s) for s in values), default=0)
        # Cap widths to keep the sheet readable.
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(10, max_len + 2), 60)


def _write_table_sheet(wb: Workbook, title: str, rows: List[Dict[str, Any]]) -> None:
    ws = wb.create_sheet(_sheet_title(title))

    # Union of keys across all rows, stable-ish (first seen wins).
    columns: List[str] = []
    seen = set()
    for r in rows:
        for k in r.keys():
            if k not in seen:
                seen.add(k)
                columns.append(k)

    if not columns:
        columns = ["value"]

    ws.append(columns)
    header_font = Font(bold=True)
    for cell in ws[1]:
        cell.font = header_font
        cell.alignment = Alignment(wrap_text=True, vertical="top")

    for r in rows:
        ws.append([r.get(c) for c in columns])

    ws.freeze_panes = "A2"

    # Add an Excel Table for filter/sort UX.
    last_row = ws.max_row
    last_col = ws.max_column
    table_ref = f"A1:{get_column_letter(last_col)}{last_row}"
    table_name = re.sub(r"\W+", "", title.title())[:20] or "Table1"
    if table_name[0].isdigit():
        table_name = f"T{table_name}"
    tbl = Table(displayName=table_name, ref=table_ref)
    tbl.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium9",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    ws.add_table(tbl)

    _auto_fit_columns(ws)


def _write_kv_sheet(wb: Workbook, title: str, items: Iterable[Tuple[str, Any]]) -> None:
    ws = wb.create_sheet(_sheet_title(title))
    ws.append(["key", "value"])
    ws.freeze_panes = "A2"
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(wrap_text=True, vertical="top")

    for k, v in items:
        if isinstance(v, (dict, list)):
            v = json.dumps(v, ensure_ascii=False)
        ws.append([k, v])

    _auto_fit_columns(ws)


def convert_json_to_excel(input_path: Path, output_path: Path) -> None:
    payload = json.loads(input_path.read_text(encoding="utf-8"))
    wb = Workbook()

    # Remove default sheet (we'll create our own).
    wb.remove(wb.active)

    if isinstance(payload, list):
        # Top-level list of records.
        rows = [flatten(x) for x in payload]
        _write_table_sheet(wb, "data", rows)
        wb.save(output_path)
        return

    if not isinstance(payload, dict):
        _write_kv_sheet(wb, "data", [("value", payload)])
        wb.save(output_path)
        return

    # Dict: each list-of-dicts becomes its own sheet; scalars go to "meta".
    meta: Dict[str, Any] = {}
    wrote_any_sheet = False
    for k, v in payload.items():
        if isinstance(v, list) and all(isinstance(x, dict) for x in v):
            rows = [flatten(x) for x in v]
            _write_table_sheet(wb, k, rows)
            wrote_any_sheet = True
        elif isinstance(v, dict):
            # A dict could be a record or a nested block; treat as a 1-row table for consistency.
            _write_table_sheet(wb, k, [flatten(v)])
            wrote_any_sheet = True
        else:
            meta[k] = v

    if meta or not wrote_any_sheet:
        _write_kv_sheet(wb, "meta", meta.items())

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def main() -> int:
    parser = argparse.ArgumentParser(description="Convert JSON to an organized Excel file with filterable tables.")
    parser.add_argument("input", type=Path, help="Path to input JSON file")
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=None,
        help="Path to output XLSX file (default: output/<input_name>.xlsx)",
    )
    args = parser.parse_args()

    input_path: Path = args.input
    default_output_dir = Path(__file__).resolve().parent / "output"
    output_path: Path = args.output or (default_output_dir / f"{input_path.stem}.xlsx")
    convert_json_to_excel(input_path, output_path)
    print(f"Wrote: {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())


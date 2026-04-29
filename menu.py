from __future__ import annotations

from pathlib import Path

from json_to_excel import convert_json_to_excel


ROOT_DIR = Path(__file__).resolve().parent
JSON_DIR = ROOT_DIR / "json"
OUTPUT_DIR = ROOT_DIR / "output"


def _list_json_files() -> list[Path]:
    if not JSON_DIR.exists():
        return []
    return sorted([p for p in JSON_DIR.iterdir() if p.is_file() and p.suffix.lower() == ".json"])


def _resolve_user_choice(files: list[Path], raw: str) -> Path | None:
    raw = raw.strip()
    if not raw:
        return None

    if raw.isdigit():
        idx = int(raw)
        if 1 <= idx <= len(files):
            return files[idx - 1]
        return None

    # Filename only (must be in json/). We intentionally block paths like "..\\x.json".
    if any(sep in raw for sep in ("/", "\\", ":", "..")):
        return None

    name = raw if raw.lower().endswith(".json") else f"{raw}.json"
    candidate = (JSON_DIR / name).resolve()

    try:
        candidate.relative_to(JSON_DIR.resolve())
    except ValueError:
        return None

    return candidate if candidate.exists() and candidate.is_file() else None


def main() -> int:
    print("JSON -> Excel")
    print(f"JSON folder: {JSON_DIR}")
    print(f"Output folder: {OUTPUT_DIR}")
    print()

    files = _list_json_files()
    if not files:
        print("No .json files found inside the json/ folder.")
        return 1

    print("Available JSON files:")
    for i, f in enumerate(files, start=1):
        print(f"  {i}) {f.name}")
    print()
    print("Choose a number, or type a filename (must be inside json/).")
    choice = input("Selection: ")

    selected = _resolve_user_choice(files, choice)
    if selected is None:
        print("Invalid selection. Please pick a number from the list or type a JSON filename from json/.")
        return 2

    output_path = OUTPUT_DIR / f"{selected.stem}.xlsx"
    convert_json_to_excel(selected, output_path)
    print(f"Done. Wrote: {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())


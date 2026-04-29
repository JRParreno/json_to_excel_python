## JSON → Excel converter

Creates an organized `.xlsx` with **Excel Tables** (sortable/filterable) from a JSON file.

### Setup

```bash
python -m pip install -r requirements.txt
```

### Convert

```bash
python json_to_excel.py json/response_1777441934352.json
```

This will create `output/response_1777441934352.xlsx`.

### Menu (pick a file)

```bash
python menu.py
```

### Cross-platform launcher (Windows/macOS)

This auto-installs dependencies (if missing) and then opens the menu:

```bash
python run.py
```


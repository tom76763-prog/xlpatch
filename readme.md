# xlsx-surgical-patch

Zero-dependency Python tool to surgically patch `.xlsx` and `.xlsm` workbooks without corrupting complex Excel features.

## Why not `openpyxl`?
When `openpyxl` loads and saves a workbook, it parses the XML into Python objects and rebuilds the entire archive from scratch. Features it does not fully understand—external add-in links, data connections, PivotTables, Sparklines, Dynamic Arrays (`xl/metadata.xml`), Threaded Comments, custom XML parts, or VBA macros—can be silently stripped or corrupted, triggering Excel's repair prompt.

**`xlsx-surgical-patch`** treats the workbook as the ZIP archive it actually is:
* **Byte-for-byte pass-through:** Every untouched ZIP entry is copied verbatim with clean `ZipInfo` headers and verified via SHA-256 hash.
* **Row-scoped XML patching:** Modifies only the targeted `<c>` elements inside `<sheetData>` with zero full-file XML re-serialisation and zero namespace mangling.
* **Pure standard library:** Zero `pip` installs required—runs anywhere Python 3.10+ runs, including restricted corporate and AI agent sandboxes.

## Features & Guardrails
* **Inline strings (`t="inlineStr"`):** Writes text without touching `xl/sharedStrings.xml`.
* **Style & metadata preservation:** Keeps existing cell formatting (`s="..."`) and Excel 365 attributes (`xr:uid`, etc.).
* **Append-only styling:** Supports solid fills (`"fill": "00B050"` / `"none"`), copying formats (`"style_from": "Sheet!C4"`), and automatic date formatting when writing dates to unformatted cells.
* **Formula safety:** Writes formulas via `{"formula": "=SUM(A1:A5)"}`, prunes overwritten formula cells from `xl/calcChain.xml` (propagating inherited sheet IDs), and blocks overwriting shared-formula masters and multi-cell CSE array masters.
* **Structural protection:** Enforces Excel grid, character, and date limits, blocks writing to non-anchor merged cells, keeps Excel Table headers in sync with `xl/tables/table*.xml`, and warns when editing PivotTable output ranges.
* **Sheet renaming:** Updates `workbook.xml`, formulas, defined names, charts, pivot cache definitions, and `docProps/app.xml`.
* **Recalculation control:** Sets `fullCalcOnLoad` by default so formulas recalculate on open without triggering external connection refreshes (`refreshOnLoad` is never touched).
* **Dry-run & inspection:** Preview diffs and validate XML before writing to disk.

## Usage

### Inspect a workbook
```bash
python xlsx_surgical_patch.py --input model.xlsx --inspect --sheet "Summary" --cells B5 C10
```

### Single-sheet patch (with dry-run)
```bash
python xlsx_surgical_patch.py \
  --input model.xlsx \
  --output model_out.xlsx \
  --sheet "Summary" \
  --updates '{"B5": 12500, "B7": {"date": "2027-01-31"}, "C5": {"value": "Cleared", "fill": "00B050"}, "D5": {"formula": "=SUM(D1:D4)"}}' \
  --dry-run
```

### Multi-sheet atomic patch & sheet rename
```bash
python xlsx_surgical_patch.py \
  --input model.xlsx \
  --output model_out.xlsx \
  --multi-updates '{"NOV 2026": {"B5": 42}, "Control": {"A2": "Final"}}' \
  --rename-sheets '{"NOV 2026": "DEC 2026"}'
```

### Useful flags
| Flag | Description |
| :--- | :--- |
| `--protect-formulas` | Skip formula cells instead of overwriting them |
| `--no-full-calc` | Do not set `fullCalcOnLoad` on `<calcPr>` |
| `--block-sheets [...]` | Optional case-insensitive tab name patterns to block from editing |
| `--expected-labels '{...}'` | Verify anchor cell text before patching (e.g. `'{"A5": "Period"}'`) |

## License
MIT
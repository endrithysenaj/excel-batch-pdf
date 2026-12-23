# Examples

All workbook data and paths used here are fictional. The demo generator creates files locally; no real workbooks or generated PDFs are tracked.

## Generate sample workbooks

From the repository root, with Python dependencies installed:

```bash
python examples/generate_demo.py --output demo/input
```

This creates:

- `Region North/Client A/report.xlsx` with January and February worksheets.
- `Region South/Client B/report.xlsx` with one March worksheet.
- A hidden Lookup sheet in each workbook, referenced by a formula and deliberately assigned a print area to exercise per-sheet isolation.

Visible reports have a reference in B1, a status label/value in A2/B2, a reviewer label/value in A4/B4, formatting and print settings. The generator will not overwrite existing workbook paths.

## Recipes that run on the demo

| Configuration | Goal | Expected outputs |
|---|---|---|
| [pdf-only.json](configs/pdf-only.json) | Export visible worksheets unchanged | 3 PDFs, no Excel copies |
| [batch-reporting.json](configs/batch-reporting.json) | Set the period/status, append reviewer and use a report ID in filenames | 3 PDFs + 2 Excel copies, 6 cell operations, output grouped by workbook |
| [excel-only.json](configs/excel-only.json) | Substitute status text and prepend a reviewer | 2 Excel copies, no PDFs, 6 cell operations |

Choose different output directories for each recipe:

```bash
excel-batch-pdf --config examples/configs/pdf-only.json --input demo/input --output demo/pdf-only --dry-run
excel-batch-pdf --config examples/configs/pdf-only.json --input demo/input --output demo/pdf-only

excel-batch-pdf --config examples/configs/batch-reporting.json --input demo/input --output demo/reports --var period=2030-Q2 --var "reviewer=Demo Team" --dry-run
excel-batch-pdf --config examples/configs/batch-reporting.json --input demo/input --output demo/reports --var period=2030-Q2 --var "reviewer=Demo Team"

excel-batch-pdf --config examples/configs/excel-only.json --input demo/input --output demo/edited --dry-run
excel-batch-pdf --config examples/configs/excel-only.json --input demo/input --output demo/edited
```

Always use the original demo/input, not a previous edited copy.

## Recipes to adapt to your templates

- [tagged-reports.json](configs/tagged-reports.json): demonstrates the legacy structured-filename mode. Create a workbook with a literal filename marker such as `A101_Export Project Summary (%)_Sample Project_2030.xlsx` and worksheets such as `Client Alpha (East)` and `Client Beta (West)`. The tag map selects the site suffix based on the original sheet title. This recipe does not expect the generated demo's names.
- [multiple-matches.json](configs/multiple-matches.json): an Excel-only job for Invoice worksheets. It replaces every cell that begins with the reporting-year label and demonstrates a relative offset from an optional Reviewer label. Adapt these rules to your own template; the generated demonstration's tab names are different.

Use `--inspect` to discover your worksheet names, and `--validate-config` to verify that edits and placeholders are structurally valid.

## Docker usage

Set Compose's `CONFIG_FILE` to whichever recipe you want and set the input/output bind mounts in your local `.env`. The config file is mounted as `/data/config.json` inside the container, so you do not need to pass the host config path as a CLI flag.

For example, from a Linux/WSL shell with the demo data generated and `demo/reports-docker` created empty:

```bash
INPUT_DIR=./demo/input OUTPUT_DIR=./demo/reports-docker CONFIG_FILE=./examples/configs/batch-reporting.json docker compose run --rm batch --dry-run
```

Use the same environment values when running without `--dry-run`. On Windows PowerShell, edit `.env` instead of using shell-prefix variables. If you copy a recipe to the repository root as `config.json`, change the optional `$schema` path to `./schema/config.schema.json`.

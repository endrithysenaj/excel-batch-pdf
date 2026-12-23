# Excel Batch PDF

**Automate Excel workbook updates and worksheet PDF exports — locally, from a reusable JSON configuration.**

Python 3.12+ · Windows / Linux / macOS · Docker Compose · MIT · v1.1.0

Excel Batch PDF processes spreadsheets across an entire directory tree. Apply repeatable text updates, select the worksheets that matter, and generate individually named PDFs and/or edited workbook copies. The originals are never intentionally overwritten.

The project is designed for repeatable business-document workflows such as invoices, quotations, periodic reports, product specifications, and certificate or template renewals. It uses targeted edits to Excel's Open XML package, rather than saving a reconstructed workbook through a spreadsheet library. LibreOffice Calc handles PDF rendering.

## Features

- **Three job modes:** export PDFs, update Excel files, or do both.
- **Recursive discovery:** select files by relative-path glob, optionally scan only the top-level directory, and explicitly skip unsupported spreadsheet formats.
- **Worksheet selection:** include/exclude tab-name globs, allow hidden tabs when needed, or use literal markers in worksheet names.
- **Flexible text operations:** replace, append, prepend, or substitute literal substrings; locate a fixed cell or search for a label, and update one or all matching locations.
- **Template-aware targeting:** address cells beside, above, below, or offset from a matched label. Handle merged label ranges and optionally redirect merged targets to their top-left cell.
- **Reusable jobs:** use per-rule worksheet filters, optional labels, named variables, and command-line variable overrides.
- **PDF naming:** combine workbook and sheet names, aliases for several cell values, custom variables, or keyword-based tags.
- **Output layout:** mirror source folders, flatten into one directory, or group by workbook.
- **Safety:** inspect and preview before writing; reject ambiguous matches, formula/locked-cell modifications, output collisions and nonempty output folders; stage results and check original file hashes.
- **Formatting:** preserve untouched package parts, original cell style declarations, print settings, and as much edited rich-text formatting as possible. Font availability is audited optionally; PDFs are checked without rewriting them.
- **Local operation:** run with Docker Compose or use your own installed LibreOffice. Excel-only jobs do not need LibreOffice at all.

## How it works

```mermaid
flowchart TD
    A[Input folder] --> B[Discover files and select worksheets]
    C[JSON config + CLI variables] --> B
    B --> D[Preflight: edits, filenames, collisions]
    D --> E[Dry-run preview]
    D --> F[Targeted Open XML edits on copies]
    F --> G[Optional Excel copies]
    F --> H[Optional isolated sheet exports via LibreOffice]
    G --> I[Staged results]
    H --> I
    I --> J[Validate and publish to separate output folder]
    J --> K[JSON manifest]
```

The workbook reader is openpyxl; the editing layer changes only the necessary XML inside a copied workbook. Calc renders the PDF with the selected sheet's print area and pagination. Other sheet data is retained in temporary rendering copies so cross-sheet references can still be evaluated.

## Quick start

Choose **Docker** if you want the renderer and Python dependencies bundled. Choose **native execution** if you already have a LibreOffice installation that renders your documents the way you expect (particularly on Windows), or if you only need Excel updates.

Download or clone this repository and open a terminal in the project root.

### Option A — Docker Desktop / Docker Engine

Requirements: Docker with Compose v2, an input folder, and a separate empty output folder. Building the image downloads dependencies; the job container runs without network access.

On Linux, macOS, or Windows through WSL, run the following in a **fresh checkout**:

```bash
cp config.example.json config.json
mkdir -p input output fonts
docker compose build batch
```

On PowerShell:

```powershell
Copy-Item config.example.json config.json
New-Item -ItemType Directory -Force input, output, fonts | Out-Null
docker compose build batch
```

Keep your existing configuration if you are upgrading. Do not overwrite a real job config with an example.

1. Put trusted `.xlsx` or `.xlsm` files in `input/` (nested directories are fine).
2. Edit `config.json`, or leave the starter config for PDF-only conversion.
3. Inspect, validate, and preview:

```bash
docker compose run --rm batch --inspect
docker compose run --rm batch --validate-config
docker compose run --rm batch --dry-run
```

4. If the preview is correct, execute:

```bash
docker compose run --rm batch
```

The default output directory is `output/`. Always use a new or empty directory for the next run. For Docker, the host directories and config file must exist before Compose starts; the program will not silently create missing bind mounts.

#### Existing folders and alternate configuration files

Copy `.env.example` to `.env` on a fresh checkout and edit it:

```dotenv
INPUT_DIR=/path/to/originals
OUTPUT_DIR=/path/to/new-empty-output
CONFIG_FILE=./config.json
FONT_DIR=./fonts
BATCH_UID=1000
BATCH_GID=1000
```

On WSL/Linux, use the values from `id -u` and `id -g` for the container's UID/GID, and ensure the output folder is writable by that user. Windows host paths such as `D:/Reports/Originals` can also be used with Docker Desktop. See [troubleshooting](docs/troubleshooting.md) for fonts, file locks, and WSL permissions.

### Option B — Native Python

Requirements:

- Python 3.12 or newer.
- LibreOffice Calc for PDF jobs. No Microsoft Excel installation is needed.
- On Linux, Fontconfig and fonts for your documents are recommended. qpdf and Poppler are useful for diagnostics but optional on native installations.

Example on Debian/Ubuntu:

```bash
sudo apt-get install libreoffice-calc fontconfig fonts-liberation fonts-crosextra-carlito fonts-crosextra-caladea qpdf poppler-utils
```

On Windows or macOS, install [LibreOffice](https://www.libreoffice.org/download/download-libreoffice/) if it is not already installed.

**Linux / macOS:**

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install .
excel-batch-pdf --init-config
excel-batch-pdf --input input --output output --dry-run
excel-batch-pdf --input input --output output
```

**Windows (PowerShell):**

```powershell
py -m venv .venv
.\.venv\Scripts\python.exe -m pip install .
.\.venv\Scripts\python.exe -m excel_batch --init-config
.\.venv\Scripts\python.exe -m excel_batch --input input --output output --dry-run
.\.venv\Scripts\python.exe -m excel_batch --input input --output output
```

Place your source spreadsheets in the input folder before previewing. `--init-config` creates a PDF-only starter and refuses to replace an existing file; skip it if you already have a config.

The installed `excel-batch-pdf` command and `python -m excel_batch` are equivalent. You can also run the source directly after installing `requirements.txt`.

LibreOffice is usually found automatically. To explicitly select your desktop installation:

```powershell
.\.venv\Scripts\python.exe -m excel_batch --soffice "C:\Program Files\LibreOffice\program\soffice.com" --dry-run
```

Use `--soffice` or the `SOFFICE_PATH` environment variable on other platforms. For Windows-native runs, use `"font_check": "warn"` or `"off"`, because the Linux Fontconfig audit is normally unavailable.

## Try the fictional demo

No workbooks, private documents, or binary output reports are committed to the repository. Generate two fictional reporting workbooks with three visible sheets and hidden lookup data. With the virtual environment and package from the native quick start installed:

```bash
python examples/generate_demo.py --output demo/input
excel-batch-pdf --input demo/input --output demo/output --config examples/configs/batch-reporting.json --dry-run
excel-batch-pdf --input demo/input --output demo/output --config examples/configs/batch-reporting.json
```

The generator refuses to overwrite existing demo files. If you are running in PowerShell without activating the environment, use the virtual environment's Python executable for the generator and `-m excel_batch` for the CLI.

The reporting example finds the `Status` and `Reviewer` labels, changes their values, and names each PDF using a report ID, worksheet name, and a configurable reporting period. It also groups outputs by workbook.

Expected directory structure:

```text
demo/output/
├── Region North/
│   └── Client A/
│       └── report/
│           ├── report.xlsx
│           ├── QC-1001_January_2030-Q1.pdf
│           └── QC-1002_February_2030-Q1.pdf
├── Region South/
│   └── Client B/
│       └── report/
│           ├── report.xlsx
│           └── QC-2001_March_2030-Q1.pdf
└── _excel_batch_manifest.json
```

Reuse the same job for a different month or quarter:

```bash
excel-batch-pdf --input demo/input --output demo/output-next --config examples/configs/batch-reporting.json --var period=2030-Q2 --var "reviewer=Example Team" --dry-run
```

For Docker, you can generate the demo on the host (Python and openpyxl are required only for generation), set `INPUT_DIR=./demo/input`, `OUTPUT_DIR=./demo/output` and `CONFIG_FILE=./examples/configs/batch-reporting.json` in your local `.env`, create the empty output directory, and run the usual Compose commands.

## Configuration examples

### PDF conversion only

No cell updates or special naming cell are required. This configuration creates a PDF for each eligible worksheet and does not save Excel copies.

```json
{
  "export_pdfs": true,
  "save_modified_workbooks": false,
  "sheet_selection": {
    "exclude": ["*Lookup*", "*Template*"]
  },
  "pdf_filename": {
    "mode": "template",
    "template": "{workbook}_{sheet}.pdf"
  }
}
```

### Excel updates only

No LibreOffice process or font audit is needed.

```json
{
  "export_pdfs": false,
  "save_modified_workbooks": true,
  "sheet_selection": {"include": ["Invoice*"]},
  "cell_updates": [
    {
      "find": "Status:",
      "target": "right",
      "replace": "Approved"
    },
    {
      "cell": "B7",
      "append": " / Verified"
    }
  ]
}
```

### Reusable update-and-export job

```json
{
  "variables": {"period": "2030-Q1"},
  "file_selection": {
    "include": ["*.xlsx"],
    "exclude": ["Archive/*", "*/Archive/*"]
  },
  "sheet_selection": {"include": ["Report*"], "exclude": ["*Template*"]},
  "cell_updates": [
    {
      "find": "Reporting period:",
      "target": "right",
      "replace": "{period}",
      "expand_variables": true
    },
    {
      "find": "Reviewer:",
      "offset": {"rows": 1, "columns": 2},
      "replace": "Reviewed",
      "required": false
    }
  ],
  "pdf_filename": {
    "mode": "template",
    "template": "{workbook}_{reference}_{department}_{period}.pdf",
    "fields": {
      "reference": "B1",
      "department": {"cell": "A1", "sheet": "Metadata"}
    }
  },
  "export_pdfs": true,
  "save_modified_workbooks": true,
  "output_layout": "by_workbook",
  "resolve_merged_cells": true
}
```

The last example illustrates a custom template; it assumes matching `Report*` sheets and a `Metadata` worksheet. Adapt it to your own workbook structure.

### Configuration at a glance

| Setting | Description |
|---|---|
| `cell_updates` | Any number of text update rules, or an empty list for conversion only |
| `export_pdfs` | Enable one PDF per eligible worksheet (default true) |
| `save_modified_workbooks` | Save Excel copies (default true) |
| `file_selection` | File-path glob filters, recursion and unsupported-file policy |
| `sheet_selection` | Worksheet-name glob filters |
| `included_sheet_markers` | Optional legacy literal substring allow-list |
| `variables` | String variables used in opted-in updates and PDF templates |
| `pdf_filename` | General templates, single-cell legacy templates, or marker-based filenames |
| `output_layout` | `mirror`, `flat`, or `by_workbook` |
| `include_hidden_sheets` | Include hidden and very hidden worksheets only when enabled |
| `resolve_merged_cells` | Allow redirects to merged targets' top-left cells |
| `use_cached_formula_names` | Opt in to saved formula results for filename fields |
| `font_check` | `warn`, `strict`, or `off` |
| `pdf_export` | Optional image, font-embedding and form-field filter settings |
| `pdf_timeout_seconds` | Renderer timeout per sheet (default 180) |

The full [configuration reference](docs/configuration.md) documents every field, default, matching rule, and limitation. The [JSON Schema](schema/config.schema.json) provides editor completion and validation; config files in the repository link to it through `$schema`. The application also performs stricter runtime validation and workbook preflight.

## Command-line interface

| Option | Purpose |
|---|---|
| `--input PATH` | Input root directory (default `input`) |
| `--output PATH` | New or empty output root (default `output`) |
| `--config PATH` | JSON job config (default `config.json`) |
| `--init-config` | Write a starter config without overwriting |
| `--validate-config` | Validate configuration without opening workbooks |
| `--inspect` | Inventory workbooks and selected/skipped worksheets |
| `--inspect --json` | Machine-readable inventory |
| `--dry-run` | Plan changes and output names; do not write results |
| `--redact-values` | Hide before/after cell values in dry-run text; names and labels may still contain sensitive information |
| `--var NAME=VALUE` | Set or override a string variable; repeatable |
| `--soffice PATH` | Specify the LibreOffice executable |
| `--version` | Print the version |
| `--help` | List CLI options |

For example:

```bash
excel-batch-pdf --inspect --json --input input
excel-batch-pdf --config config.json --validate-config
excel-batch-pdf --dry-run --var period=2031-Q1 --redact-values
```

The initialization, validation, inspection, and dry-run modes are mutually exclusive. Inspection does not plan edits or check fonts; it can use a default selection if the default config file is absent. See the [CLI and output reference](docs/configuration.md#9-cli-and-output-manifest) for exit codes and manifest fields.

## Files, formatting, and limitations

- Supported input: standard `.xlsx` and `.xlsm` packages. Macro content is copied when present; macro execution is not required or permitted by the isolated renderer's intended security settings. Complex macro workbooks need real-template testing.
- Older or alternative formats (`.xls`, `.xlsb`, `.ods`, Excel templates) need conversion to supported workbooks first, or an explicit setting to skip them. Encrypted, digitally signed, and unsupported XML packages are not supported.
- Cell edits are **literal text operations**. A numeric-looking replacement becomes text; a string beginning with `=` is not inserted as a formula. Existing formulas are guarded against replacement. Typed numeric/date writes and formula authoring are not part of this release.
- No pixel-identical rendering promise: fonts, LibreOffice versions, operating systems, filters, print settings, formula recalculation, and advanced Excel features can all affect the PDF. Existing rich-text runs are preserved where possible, but arbitrarily rewritten text has no unique character-style mapping.
- Each PDF corresponds to one worksheet, not necessarily one page. Page setup and print area are retained; no automatic one-page scaling is imposed.
- Outputs are staged, collision-checked, and published only after the planned work succeeds. This is not a database transaction or protection from another process modifying the output folder, a power loss, or a machine crash. Run against closed, trusted copies and inspect representative results.
- Missing fonts normally yield warnings, not failures. Strict auditing is optional. If native Windows LibreOffice already renders a document correctly, using that installation often removes a major source of differences versus Docker. See [troubleshooting](docs/troubleshooting.md).

## Privacy and security

This is a local-first CLI, not a web service. It has no required accounts, telemetry, or external conversion service. Docker runs the job with network disabled, a read-only input, a read-only config, and an unprivileged user; it mounts fonts read-only. Native LibreOffice is not a security sandbox: only process trusted workbooks, keep dependencies updated, and be aware of external references and embedded features.

The repository ignores local configs, input/output directories, spreadsheet and PDF binaries, and font files. **Check the actual staged Git files before making any repository public.** A dry run, inventory, manifest, or filename may reveal workbook or customer information.

See [SECURITY.md](SECURITY.md) for reporting and limitations.

## Documentation and development

- [Configuration reference](docs/configuration.md)
- [Architecture and design decisions](docs/architecture.md)
- [Troubleshooting and PDF fidelity](docs/troubleshooting.md)
- [Migration from v1.0.x](docs/migration.md)
- [Use-case recipes and demo instructions](examples/README.md)
- [Testing](TESTING.md)
- [Contributing](CONTRIBUTING.md)
- [Changelog](CHANGELOG.md)
- [Roadmap](docs/roadmap.md)
- [Maintainer publishing checklist](docs/publishing.md)
- [Portfolio project outline](docs/portfolio.md)

For contributors, install the development extras and run the test suite:

```bash
python -m pip install ".[dev]"
python -m unittest discover -s tests -v
python -m build
```

Real LibreOffice integration tests run when Calc is installed. They use only generated fictional workbooks. GitHub Actions is configured for Linux and Windows tests and a Linux Docker Compose smoke test.

## License

[MIT](LICENSE). Third-party dependencies and fonts retain their own licenses; no proprietary fonts are distributed with this repository.

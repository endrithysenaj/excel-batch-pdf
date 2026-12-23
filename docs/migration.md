# Migrating from v1.0.x

Version 1.1.0 generalizes the original tool without requiring existing v1.0.x jobs to be rewritten.

## Safe upgrade

1. Keep a backup of the old project, its real `config.json`, `.env`, source documents, fonts, and output results.
2. Extract the new source into a **new directory** if you plan to publish it on GitHub. It intentionally has no real configs, workbook binaries, PDFs or fonts.
3. For private use, transfer your **existing** config and environment files to the local project (or use `CONFIG_FILE` / `--config` to refer to them outside it).
4. Keep input and output directories separate; choose a fresh empty output location. Reuse licensed fonts as needed.
5. For Docker, use the new package, Dockerfile, Compose configuration, and packaging metadata, then rebuild the image. For native Python, reinstall the package in your venv.
6. Run config validation, inspection and a dry run. Process a representative workbook and compare with the previous expected result before running the full batch.

Do not replace a real job config with `config.example.json`. The latter now defaults to PDF-only conversion.

## Compatibility

| Existing property | Behavior in 1.1 |
|---|---|
| `cell_updates` with `cell` or `find`, append/replace | Same behavior |
| `find.match`, `find.target: "right"` or `"same"` | Same normalized matching and merged-label targeting |
| `included_sheet_markers` | Same literal, case-insensitive inclusion rule |
| `pdf_filename` with `cell` and `{value}` | Same legacy naming |
| `pdf_filename.mode: "workbook_sheet"` | Same ordered marker, sheet separator, cleaned name and tag behavior |
| `resolve_merged_cells`, hidden-sheet setting | Same |
| `save_modified_workbooks` | Same default true |
| `font_check`, `pdf_export`, timeout, cached formula names | Same renderer/audit behavior when exporting |

New optional settings:

- `export_pdfs` (defaults to true); turn it off for Excel-only jobs.
- `file_selection`, `sheet_selection`, and per-rule `sheets` (default no additional filtering).
- `output_layout` (default mirror, preserving the old paths).
- `variables` and opt-in `expand_variables` for updates. Old update strings remain literal, including braces.
- General multi-cell PDF templates, extra text operations, multiple/optional matches and offsets.
- `CONFIG_FILE` for Compose (defaults to the original config path).
- New CLI inspection, initialization and validation modes.

The previously removed `excluded_sheets` setting remains unsupported. If you still use a very early config, migrate exact sheet names to `sheet_selection.exclude`, for example `{"sheet_selection":{"exclude":["Change Log","Lookup"]}}`. Names here are glob patterns, so quote literal bracket characters using glob character class syntax where necessary. Do not confuse a filename naming tag with a worksheet selector.

The manifest remains JSON with the legacy count and workbook/worksheet records, and now includes `manifest_version: 2`, the layout, and additional operation details. A suppressed PDF is represented by null. Downstream parsers should tolerate new fields.

## Public release versus private job

The v1.1 repository intentionally replaces scenario-specific examples with fictional reports and dynamically generated regression data. This does not remove the earlier marker naming functionality. Keep your actual use-case config in an ignored `config.json`, a `*.local.json` file, or a private folder outside the repository. Never add private spreadsheet/PDF/font binaries to a public Git history.

# Troubleshooting and PDF fidelity

Start with configuration validation, inspection, and a dry run against a small set of representative **trusted copies**.

```bash
excel-batch-pdf --validate-config
excel-batch-pdf --inspect
excel-batch-pdf --dry-run
```

For Docker, prefix the same options with `docker compose run --rm batch`.

## No files or worksheets match

- The input is a directory root, not a single filename. Use `file_selection.include` with the relative workbook path to select one workbook.
- Only standard `.xlsx` and `.xlsm` packages are processed. Save legacy workbooks to a supported format using an office application, or explicitly use `file_selection.unsupported: "skip"`.
- Inspect relative paths and sheet names with `--inspect --json`.
- Include/exclude globs match the full relative file path or full worksheet name. Excludes win, and a literal `included_sheet_markers` allow-list combines with sheet globs.
- Hidden tabs are skipped unless enabled. Chart-only tabs cannot be rendered by this worksheet pipeline.
- Optional missing labels can result in an intentional no-op in an Excel-only job.

## Missing or ambiguous text labels

A search is normalized for case, whitespace and spaces around a colon. It matches actual text cells, not a formula result or a cell's rendered number format. Use `exact` instead of `contains` when one label is a substring of another.

The default rule must match exactly one location per applicable worksheet. Use `occurrence: "all"` only if every match should be edited. Use `required: false` for a label that may be absent on some sheets. Ambiguous one-match rules still fail even if optional.

A merged label's directional destination lies just beyond the entire merged range. Use an explicit offset for more complex layouts, and enable `resolve_merged_cells` only when redirecting a merged destination is intended.

## Collision, nonempty output, or unsupported destination

Check every planned filename in the dry run. Two identical document IDs, duplicate cleaned sheet names, or duplicate workbook basenames in flat layout can produce collisions. Add a unique naming field, use `{workbook}`/`{sheet}` in the template, or select mirror/by_workbook layout. Do not remove the collision check.

Choose a **new or empty output directory**, separate from the input tree. If a previous job produced results, keep them in their original folder and choose a different output path. The tool intentionally does not provide an overwrite switch.

## Docker / WSL file permissions and locks

All bind mount sources must exist on the host: the input, empty output, config file, and fonts directory. In WSL/Linux inspect ownership:

```bash
id -u
id -g
ls -ld input output fonts
```

Set `BATCH_UID` and `BATCH_GID` in the local `.env` to your user/group IDs. Create a fresh output folder as your user and set `OUTPUT_DIR` to that path. Avoid running the batch as root or granting broad write permissions to all files.

Close Excel and LibreOffice documents before the run. The program edits copies and exports temporary workbooks, uses an isolated Calc profile, skips input lock sidecars, and refuses to publish lock files. If an office application reports a locked output, inspect the host folder's ownership and verify the file is not open elsewhere. A copy opening in a normal Windows directory can indicate a filesystem/locking issue; it does not prove that the original file bytes were wrong. Do not delete lock files until you have verified no application owns them.

## Why do automated and manual PDFs differ?

The tool uses **LibreOffice Calc itself** for PDF export. Docker's Linux installation may differ from your desktop in version, available fonts, font substitution, rendering behavior, and saved preferences. The isolated profile and per-sheet temporary copy also differ from a GUI export.

Useful comparison steps:

1. Open a saved, modified workbook copy in the same desktop Calc installation you normally use.
2. Manually export the same sheet with equivalent print settings.
3. Compare both PDFs at the same zoom in the same viewer. Inspect embedded font families and styles (e.g. Acrobat's File Properties / Fonts tab).
4. Compare renderer versions and settings.
5. If necessary, run the native Python CLI with your exact installed desktop LibreOffice executable. It still uses an isolated profile but shares the operating system, installed version and font set.

Inspect Docker's version and embedded PDF fonts:

```bash
docker compose run --rm --entrypoint soffice batch --version
docker compose run --rm --entrypoint pdffonts batch "/data/output/path/to/report.pdf"
```

### Font substitution

PDF export normally works even with missing original fonts: the renderer selects alternatives. Shapes, spacing or pagination can differ. The default `font_check: "warn"` reports a possible substitution with examples of workbook/style locations and continues. It is a conservative declaration-level Linux audit; it can flag fonts outside the printed area and cannot prove exact glyph rendering. Strict mode is opt-in. Use warn or off on native Windows where Fontconfig is not normally installed.

Only mount/install fonts you are licensed to use in that environment. Put the necessary local font files into the ignored `fonts/` directory or configure `FONT_DIR` to a licensed font directory. Installing fonts on Windows does not automatically install them in a Linux container. Some Windows fonts are per-user (under `%LOCALAPPDATA%\Microsoft\Windows\Fonts`), and some Microsoft Office fonts are obtained through its font service rather than the system-wide Fonts folder.

Check what the container resolves:

```bash
docker compose run --rm --entrypoint fc-match batch "Your Font Family"
```

Do not assume every warning needs fixing. Compare actual output with the expected report. The tool recognizes the documented native italic design of Lucida Handwriting when it is declared without an additional italic flag; real substitutions are still checked.

### Rich text, symbols, and pagination

Excel supports different styles within one cell. A replacement maps old rich-text runs to the new characters, rather than imposing bold, regular, or a new font on the whole cell. If a label is bold and its value regular, insertion at that formatting boundary takes the following run's style. Literal substitutions use exact old-text spans, and append/prepend retain neighbouring styles.

A cell with originally mixed formatting will remain mixed. Try rerunning from the originals (not previously modified copies) and compare the source and output rich text. For specialized text templates, review actual output before a large batch.

PDF files can contain several pages per worksheet. The tool retains print settings and does not force everything onto one page. Increase the PDF timeout for legitimately slow sheets; check the original print area, hidden rows/columns, page setup, image sizes and fonts first.

## LibreOffice executable not found

Install LibreOffice Calc (not needed for Excel-only jobs). Use the command-line flag `--soffice` or environment variable `SOFFICE_PATH` to select the executable explicitly. Windows installations commonly include `C:\Program Files\LibreOffice\program\soffice.com`; macOS uses the application's executable inside LibreOffice.app.

For Docker, rebuild after updating the Dockerfile or Python package:

```bash
docker compose build batch
docker compose run --rm batch --dry-run
```

Changing only a mounted JSON configuration or font directory generally does not need an image rebuild.

## openpyxl data-validation extension warning

The workbook reader may warn that an Excel data-validation extension would be removed when saving through openpyxl. This tool uses openpyxl for inspection and writes changes through a targeted ZIP/XML path instead. The original extension subtrees are preserved when unaffected by the edits; regression tests cover this behavior. Advanced Excel features still deserve real-template verification.

## PDF integrity errors or a viewer asking to save on close

PDF validation is read-only. The tool checks output structure with pypdf and additionally invokes qpdf when available. Static-report filter settings can disable interactive exported controls. A viewer may still offer to save for reasons unrelated to these checks (for example, form state, automatic repair, or viewer settings). Compare the actual manual and automated files and see whether the same PDF prompts from another normal local directory.

If the CLI reports a PDF integrity failure, it does not publish the staged batch. Diagnose the source document, renderer version and exact error. Do not bypass the safeguard merely by opening/resaving output through another application.

## Reporting an issue

Use a minimal **fictional** workbook that demonstrates the problem, a sanitized config, version (`--version`), operating system, renderer version, expected behavior and actual error. Remove identifying information from paths, sheet names, fonts' file paths, and filename fields. Never upload confidential workbooks or generated customer PDFs as a public issue.

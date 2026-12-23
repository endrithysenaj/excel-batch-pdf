# Configuration reference

Excel Batch PDF uses UTF-8 JSON configuration files. Properties are case-sensitive; unknown properties and duplicate JSON keys are treated as errors. JSON does not allow comments or trailing commas.

Use `config.example.json` as a starter, or one of the [recipes](../examples/README.md). In a clone of the project, a config at the repository root can include `"$schema": "./schema/config.schema.json"` for editor assistance. A config in another directory needs the corresponding relative or absolute schema path. The CLI accepts this property as metadata and does not download the schema. Its own validator checks rules beyond what JSON Schema can express.

```bash
excel-batch-pdf --config config.json --validate-config
excel-batch-pdf --config config.json --inspect
excel-batch-pdf --config config.json --dry-run
```

## 1. Job modes and defaults

| Property | Type | Default |
|---|---|---|
| `export_pdfs` | boolean | `true` |
| `save_modified_workbooks` | boolean | `true` |
| `cell_updates` | array | `[]` |
| `output_layout` | string | `"mirror"` |

- **PDF only:** set `export_pdfs: true` and `save_modified_workbooks: false`. Set `cell_updates: []` for an untouched export, or configure text updates that affect only the rendering copies.
- **Excel only:** set `export_pdfs: false` and `save_modified_workbooks: true`. At least one update rule is required. The PDF name cells, font audit, and LibreOffice are not used.
- **Both:** enable both outputs. If there are no cell edits for a processed workbook, its requested Excel copy is byte-identical to the source. If there are edits, only the affected XML parts and required bookkeeping are rewritten.

At least one output must be enabled. The starter config intentionally defaults to PDF only, even though the application-level default for saving workbook copies is true for legacy compatibility.

If an Excel-only workbook has no applicable updates (for example, its optional labels are all absent), it is skipped. A job with no eligible worksheets or applicable Excel-only updates finishes without creating results. If no eligible supported input files are found, preflight reports an error.

## 2. File selection

By default, the CLI walks the full input directory tree and processes `.xlsx` and `.xlsm` files. It does not follow linked files, linked directories, or recognized junctions; it skips Excel and LibreOffice lock sidecars.

```json
{
  "file_selection": {
    "include": ["*.xlsx", "*.xlsm"],
    "exclude": ["Archive/*", "*/Archive/*", "*_backup.xlsx"],
    "case_sensitive": false,
    "recursive": true,
    "unsupported": "error"
  }
}
```

| Property | Meaning |
|---|---|
| `include` | Array of glob patterns; empty or absent means all candidate files |
| `exclude` | Array of glob patterns; exclusions take precedence |
| `case_sensitive` | Default false; true requires matching case |
| `recursive` | Default true; false processes only files in the input root |
| `unsupported` | `error` (default) or `skip` for selected legacy/alternative spreadsheet formats |

Patterns apply to the entire path **relative to the input root**, with forward slashes. Matching is Unicode NFC-normalized. Use `*` for any sequence of characters, `?` for one, and character classes such as `[AB]`. These are plain glob patterns, not regular expressions. In this implementation `*` also matches slashes; therefore `*.xlsx` includes files at any scanned depth. An include list is an OR condition; a matching exclusion always wins.

Examples:

| Pattern | Matches |
|---|---|
| `Invoice*.xlsx` | Root-level relative paths starting with Invoice, including any later path separators |
| `North/*.xlsx` | Workbook paths below North, including deeper directories |
| `*/Archive/*` | Files within a nested Archive directory |
| `Reports/Report01.xlsx` | A specific relative workbook path |

The unsupported policy is applied only after filtering. A selected `.xls`, `.xlsb`, `.ods`, `.xlt`, `.xltx`, or `.xltm` normally fails preflight. `"unsupported": "skip"` explicitly allows ignoring those files. Other non-spreadsheet files are ignored.

## 3. Worksheet selection

```json
{
  "sheet_selection": {
    "include": ["Invoice*", "Summary"],
    "exclude": ["*Template*", "*Lookup*"],
    "case_sensitive": false
  },
  "include_hidden_sheets": false
}
```

The same glob semantics apply to whole worksheet names. Empty include lists mean all; excludes win. The hidden-sheet setting defaults to false (both hidden and very-hidden worksheets are skipped). Chart-only sheets are not regular worksheets and are skipped.

For existing marker-based jobs, retain:

```json
{
  "included_sheet_markers": ["(East)", "(East Partner)", "(West)"]
}
```

This is an optional **literal**, case-insensitive substring allow-list, not a glob. If present it must contain at least one nonempty marker. Global worksheet globs and literal markers combine with AND: both tests must pass, and the hidden-sheet rule still applies.

Skipped worksheets remain intact in Excel copies; they simply have no edits or PDF. In temporary rendering copies, other sheets are hidden and their print-area/print-title definitions are removed to prevent extra unwanted pages. Their data is not deleted.

## 4. Cell update rules

A rule has exactly one locator and exactly one operation. There is no limit to the number of different cell updates in a job, apart from Excel's grid/string limits and available resources.

### 4.1 Fixed cell locator

```json
{"cell": "B7", "replace": "Approved"}
```

A1 notation is case-insensitive and may use dollar signs, for example `$B$7`. A rule addresses one cell; ranges such as `B2:B10` are not supported. An empty ordinary cell can be created/filled.

### 4.2 Search locator

```json
{
  "find": "Status:",
  "match": "exact",
  "target": "right",
  "replace": "Approved"
}
```

Searches inspect populated text cells, including rich text, rather than numeric cells, formulas or Excel error values. Search matching is case-insensitive, normalizes Unicode NFC, collapses whitespace (including line breaks and nonbreaking spaces), and normalizes spaces around a colon. The update text itself is not normalized.

| `match` | Meaning |
|---|---|
| `exact` (default) | The complete normalized cell text must equal the label |
| `starts_with` | Text begins with the normalized label |
| `contains` | Text includes the normalized label |

| `target` | Destination |
|---|---|
| `same` (default) | The matching cell |
| `right` | Immediately to the right |
| `left` | Immediately to the left |
| `above` | Immediately above |
| `below` | Immediately below |

Adjacent targeting starts beyond the entire merged label if the label is merged. For a label merged over B6:D7, right is E6, left is A6, above is B5 and below is B8.

For arbitrary relative targeting, specify `offset` **instead of** `target`:

```json
{
  "find": "Reviewer",
  "offset": {"rows": 2, "columns": -1},
  "replace": "Verified"
}
```

Offsets are signed integers relative to the matching cell's top-left/anchor position. Positive rows go down; positive columns go right. Omitted components are zero. Offset targeting differs from the directional targets: it does not automatically jump beyond a merged label's edge. Destinations outside the Excel grid are rejected.

### 4.3 Multiple matches, optional labels, and per-rule filters

The default `"occurrence": "one"` demands exactly one matching text cell in each applicable worksheet. Set `"occurrence": "all"` to update every match:

```json
{
  "find": "Reporting year:",
  "match": "starts_with",
  "occurrence": "all",
  "replace": "Reporting year: 2030",
  "required": false
}
```

Without `required: false`, zero matches is an error, even with occurrence all (which requires at least one). Optional rules skip a missing search label, and optional substitution rules skip a missing literal substring. They do **not** silently ignore ambiguity, invalid targets, protected cells, formulas, or duplicated edit destinations.

Use a rule's `sheets` selection object when sheets have different layouts:

```json
{
  "cell_updates": [
    {
      "cell": "B7",
      "replace": "Approved",
      "sheets": {"include": ["Invoice*"]}
    },
    {
      "cell": "B7",
      "replace": "Published",
      "sheets": {"include": ["Summary*"]}
    }
  ]
}
```

Per-rule filters apply only after global worksheet selection. They have the same include/exclude/case-sensitive fields. Two rules can address the same cell on disjoint sheets, but they cannot resolve to the same cell on the same sheet.

**All locators and substitutions are planned against the original workbook.** Rules are not a script that changes cells and then searches the newly changed text. Duplicate resolved destinations are rejected rather than introducing order-dependent results.

### 4.4 Supported operations

| Operation | Example | Behavior |
|---|---|---|
| `replace` | `{"cell":"B2","replace":"Approved"}` | Replace the entire cell value with literal text |
| `append` | `{"cell":"B2","append":" / Reviewed"}` | Keep the original text and append a nonempty suffix |
| `prepend` | `{"cell":"B2","prepend":"FY2030 - "}` | Keep the original text and add a nonempty prefix |
| `substitute` | `{"cell":"B2","substitute":{"old":"2030","new":"2031"}}` | Replace every literal, case-sensitive, non-overlapping substring match in a text cell |
| Clear text | `{"cell":"B2","replace":""}` | Write an empty string (applications may display/read it as blank) |

Substitution's old string must be nonempty; the new string may be empty. It is independent of the normalized `find` locator. If the old text is absent, the rule fails unless it is optional. Substitution is only for text cells. Replace, append and prepend can write text to ordinary non-formula cells, using a simple stored-value representation for the existing value. They are not typed numeric/date setters and do not emulate every Excel custom display format.

Rich-text append/prepend inherits the last/first run respectively. Substitution uses the exact matched spans; full replacement maps old runs to corresponding new characters, with newly inserted text at a run boundary adopting the following run. An insertion at the end adopts the final run. Arbitrary replacements cannot uniquely determine a new set of mixed character styles.

### 4.5 Merged cells and safe editing

```json
{"resolve_merged_cells": true}
```

Default false. If a target is a non-anchor cell in a merged area, preflight either rejects it (default) or redirects to its top-left anchor. Every redirect is shown in the dry run and manifest. This does not apply to filename source cells, which must explicitly use the anchor.

Existing formulas, error-valued cells, and locked cells in protected worksheets cannot be replaced, appended to, or otherwise updated. Any string, including one beginning with `=`, is stored as literal Excel text. The editor rejects XML-invalid characters and values exceeding Excel's conservative 32,767 UTF-16 code-unit text limit.

## 5. Variables and templates

Define reusable string variables:

```json
{
  "variables": {"period": "2030-Q1", "reviewer": "Demo Team"},
  "cell_updates": [
    {
      "find": "Status",
      "target": "right",
      "replace": "Approved for {period}",
      "expand_variables": true
    },
    {
      "cell": "B4",
      "append": " / {reviewer}",
      "expand_variables": true
    }
  ]
}
```

```bash
excel-batch-pdf --var period=2030-Q2 --var "reviewer=Example Team" --dry-run
```

Overrides replace values of the same name and may define additional names. A variable name must start with an ASCII letter or underscore, then contain letters, digits or underscores. Values are strings. Duplicate CLI variable names are rejected. The CLI validates the expanded result.

Built-in fields:

| Field | In updates | In PDF filename templates |
|---|---|---|
| `{workbook}` | Original workbook stem | Same |
| `{sheet}` | Current selected sheet name | Same |
| `{relative_dir}` | Source parent path, relative to input root (`.` for root) | Same, with unsafe filename characters sanitized |
| `{value}` | Original value of the target cell | Single-cell naming mode's identifier (after edits) |
| Custom variable | Config/CLI value | Config/CLI value |
| Named cell alias | Not available | General template mode only; see section 6 |

These four built-in names are reserved and cannot be redefined. Alias names and variables must be distinct.

Update operation strings **remain literal by default**. Expand placeholders only on a rule with `expand_variables: true`; for substitute, only the new string is a template. Search text, file globs, sheet patterns, and substitute's old string are always literal or their documented glob patterns. To use a literal brace in an expanded string or filename template, double it (`{{` or `}}`). Attribute access, indexing, conversions, format specifiers, automatic positional fields, and expressions are rejected. Template values are never executed.

## 6. PDF filenames

If no `pdf_filename` is specified, the general template `{workbook}_{sheet}.pdf` is used. Filename settings are still structurally validated in Excel-only jobs but cells are not read for PDF naming.

### 6.1 General templates (recommended)

```json
{
  "pdf_filename": {
    "mode": "template",
    "template": "{invoice}_{client}_{sheet}_{period}.pdf",
    "fields": {
      "invoice": "B1",
      "client": {"cell": "C2", "sheet": "Metadata"}
    }
  },
  "variables": {"period": "2030-Q1"}
}
```

You can combine built-in fields, configured variables, and any number of named cell fields. Use a string cell address to reference the current selected sheet, or an object with `cell` and optional `sheet` to read a specific worksheet. Sheet names in explicit references are exact, not patterns; even an excluded/hidden sheet can supply a name value.

Every declared alias must be used by the template. Alias names follow the variable-name rules, cannot conflict with built-ins or custom variables, and referenced cells must contain a usable nonblank value. A cell edited by the job contributes its planned new value, not its previous value.

A static name is allowed, but two outputs cannot use the same path.

### 6.2 Legacy single-cell templates

```json
{
  "pdf_filename": {
    "mode": "cell",
    "cell": "B1",
    "sheet": null,
    "template": "Report_{value}_{sheet}.pdf"
  }
}
```

A config with a `cell` property and no `mode` uses this mode for backwards compatibility. The template must contain `{value}`. An omitted/null `sheet` means the current sheet; set an exact sheet name to use a shared identifier. Workbook stem, worksheet name, custom variables, and relative directory are available as in general templates.

### 6.3 Marker-based filenames

This mode helps with standardized workbook filenames and coded worksheet names.

```json
{
  "included_sheet_markers": ["(East)", "(East Partner)", "(West)"],
  "pdf_filename": {
    "mode": "workbook_sheet",
    "insert_after": ["(%)_", "Export Project Summary_"],
    "sheet_separator": " _",
    "tag_by_keyword": {
      "(East)": "Site-East",
      "(East Partner)": "Site-East",
      "(West)": "Site-West"
    }
  }
}
```

For a workbook named `A101_Export Project Summary (%)_Sample Project_2030.xlsx` and a worksheet `Client Alpha (East)`, the PDF becomes:

```text
A101_Export Project Summary (%)_Client Alpha _Sample Project_2030 (Site-East).pdf
```

- The first matching marker from `insert_after` is used; it must appear literally in the workbook stem and have a nonblank suffix. Supply a string or an ordered list. For legacy jobs the default is `(%)_`.
- All balanced parenthesized groups in the sheet name are removed; remaining whitespace is normalized. Empty or unbalanced names fail.
- The exact configured separator follows the cleaned sheet label. The legacy default is `" _"`.
- Tags are matched against the original sheet title, case-insensitively. Parenthesized keywords match literally; bare keywords use word boundaries. Tag values omit parentheses in JSON; the tool appends parentheses in the filename. A conflicting tag assignment fails; if no tag matches, the filename has no tag and a warning is issued.
- `included_sheet_markers` is a separate selection setting; naming rules do not select sheets.

### 6.4 Name safety and formulas

Windows-invalid filename characters (including path separators) and control characters are replaced with underscores. Blank stems are rejected; reserved Windows device names are prefixed to avoid conflicts; the filename must be at most 240 UTF-8 bytes and 240 UTF-16 code units. The tool detects case-insensitive, NFC-normalized collisions between planned files and directories, including Excel copies and the manifest. It never silently adds a suffix or overwrites an existing result.

A formula in a naming cell is normally rejected. Set `"use_cached_formula_names": true` only if you trust the saved formula result in the source workbook. That value must exist and be usable. It may be stale and is **not** a recalculation after updates; the dry run warns. This setting does not permit editing a formula cell.

## 7. Output layout

Both saved workbooks and PDFs use the selected layout. A source workbook `North/Client A/report.xlsx` with a sheet called `January` and default PDF naming illustrates the difference:

| Layout | Excel copy (if enabled) | PDF |
|---|---|---|
| `mirror` (default) | `North/Client A/report.xlsx` | `North/Client A/report_January.pdf` |
| `flat` | `report.xlsx` | `report_January.pdf` |
| `by_workbook` | `North/Client A/report/report.xlsx` | `North/Client A/report/report_January.pdf` |

All paths are relative to the output root. Source workbook names and mirrored folder names are retained. Previously generated results are never used as input unless explicitly chosen; always start with originals when you want reproducible edits (especially append/prepend).

The input must be a directory and the output must be a distinct, non-overlapping, new or empty directory tree. Create Docker bind-mount directories on the host first. Flat layout is useful for collecting documents, but duplicate basenames are rejected; use mirror/by_workbook or a unique PDF template instead.

## 8. Font audit and PDF filters

| Property | Default | Meaning |
|---|---|---|
| `font_check` | `warn` | Linux Fontconfig reports missing/substituted families and basic bold/italic face differences; export proceeds |
| `font_check: "strict"` | opt-in | Known/unverified substitutions stop preflight |
| `font_check: "off"` | opt-in | Skip the font audit |
| `pdf_timeout_seconds` | 180 | Per-sheet budget, 1–3600 seconds; multiplied by the number of workbooks in a rendering invocation |

Strict audits are conservative, not font/glyph equality proofs. They inspect declarations from selected sheets (including some fonts outside the print area), rich-text runs, row/column styles, Latin theme fonts, and explicit header/footer fonts. Missing fonts, versions, or glyphs in drawing objects may not be fully verifiable. A warning is not proof of a visible PDF problem. The audit is skipped for Excel-only jobs.

Use optional PDF filter settings for static reports:

```json
{
  "pdf_export": {
    "lossless_images": true,
    "embed_standard_fonts": true,
    "export_form_fields": false
  }
}
```

If the object is absent, the tool uses the standard Calc PDF filter defaults. If present, the shown values are the per-property defaults. It requests no image downsampling and no forced single-page-sheet scaling. Keep form fields enabled when interactive PDF controls are intentional. Rendering uses a fresh LibreOffice profile and does not copy your desktop settings. These options cannot guarantee identical PDFs across platforms, or allow embedding fonts whose licenses prohibit it.

The tool checks produced PDFs using strict pypdf parsing and, if installed, read-only qpdf integrity checks. It does not post-process or resave PDFs.

## 9. CLI and output manifest

See [README](../README.md#command-line-interface) for all CLI flags.

`--inspect` reports the discovered workbook paths, worksheet names, visibility, selected status, and skip reasons; `--json` emits the inventory as JSON. It does not read naming cells or plan edits, audit fonts, or invoke LibreOffice.

`--validate-config` checks the config structure and templates, not workbook contents. `--dry-run` also reads workbooks, plans updates, checks collisions, validates non-overlap/empty output paths, and optionally audits fonts. It does not generate workbook/PDF outputs or invoke LibreOffice. Fontconfig may update its local cache. Use `--redact-values` to hide before/after values in preview text; labels, notes, paths, and resulting names can still reveal sensitive data.

Exit codes:

| Code | Meaning |
|---|---|
| 0 | Success, including an intentional no-op due to worksheet filtering |
| 2 | Invalid options/configuration/input or failed preflight |
| 1 | Execution or rendering failure |
| 130 | Interrupted during execution |

Successful jobs with applicable workbooks write `_excel_batch_manifest.json` at the output root. Manifest version 2 retains the earlier fields and adds the output layout. It includes:

- Creation time (UTC), layout, and counts of processed input workbooks, saved workbook copies (`modified_workbooks`, including unchanged copies), PDFs, and planned cell operations.
- Relative source paths and SHA-256 hashes.
- Relative Excel/PDF output paths (null when that output is disabled).
- Worksheet names, edited cell addresses, operation kinds, matched label cells, directional/offset targets, merged redirects, and notices.

The manifest intentionally omits before/after cell text. It is not fully anonymized: names, source paths, search labels and notices may be private. Retain it with the results for verification, not as a public fixture.

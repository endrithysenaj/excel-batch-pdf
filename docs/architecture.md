# Architecture and design

Excel Batch PDF separates configuration, workbook inspection, editing, rendering, and publishing. It is a batch CLI, not a service or a spreadsheet calculation engine.

## Module responsibilities

| Path | Responsibility |
|---|---|
| `excel_batch/__main__.py` | CLI arguments, variable overrides, config initialization, inspection and exit codes |
| `excel_batch/settings.py` | Immutable configuration objects, JSON validation, glob selectors and restricted text templates |
| `excel_batch/core.py` | Directory discovery, read-only planning, worksheet selection, edit resolution, naming, collision checks, manifests and execution |
| `excel_batch/ooxml.py` | Targeted ZIP/Open XML edits, shared and inline strings, rich-text runs, worksheet isolation |
| `excel_batch/fonts.py` | Optional Linux Fontconfig preflight with source-location examples |
| `excel_batch/pdf.py` | Locate LibreOffice, build an isolated profile, invoke Calc's PDF filter, and validate PDFs without rewriting |
| `schema/config.schema.json` | JSON Schema for editing configurations |
| `examples/` | Fictional input generator and reusable job configurations |
| `tests/` | Configuration, planner, Open XML, safeguards, and real export regression tests |

## Planning and execution

```mermaid
sequenceDiagram
    actor User
    participant CLI
    participant Planner
    participant XML as Open XML editor
    participant Calc as LibreOffice
    participant Out as Output staging
    User->>CLI: Config, input, output, variables
    CLI->>Planner: Discover and plan without saving
    Planner-->>CLI: Edits, names, source hashes
    Note over Planner,CLI: Preflight errors stop here
    alt dry run
        CLI-->>User: Preview
    else execution
        CLI->>XML: Check source hashes and edit copies
        XML->>Out: Workbook copies or temporary working copy
        opt PDF output
            XML->>Calc: Isolated per-sheet temporary workbook
            Calc->>Out: PDF, read-only integrity checks
        end
        CLI->>Out: Manifest and staged publish
        Out-->>User: New files in separate output root
    end
```

### Why not save through openpyxl?

Different applications can introduce or drop OOXML extensions when serializing an entire workbook. In this project openpyxl is used to inspect addresses, data types, styles and merged ranges. The output writer instead opens the source ZIP package and replaces the minimum set of XML parts needed for the planned text edits. Nonedited members retain their original decompressed bytes. This helps preserve drawings, tables, stored styles, formulas and extensions without claiming support for every advanced feature of Excel.

A cell edit preserves its original cell style identifier and handles shared strings or inline rich-text runs. Its new text is stored as an inline string. For text replacement the calculation flags may be updated to request recalculation; cached formula values may change when Calc or Excel subsequently opens the file. A workbook saved without edits is copied byte for byte.

### Why a temporary workbook for each PDF?

The desired output is one PDF per selected worksheet, even if a worksheet spans multiple printed pages. A separate temporary workbook preserves the target worksheet and other-sheet cell data/formula references while hiding other sheets and removing *their* print-area/title definitions. The selected sheet's cell formatting and print setup are not intentionally changed. Temporary files are not distributed as the edited workbook copy.

Rendering is performed in bounded groups of temporary inputs using Calc's own PDF export filter, not a custom PDF renderer. The isolated LibreOffice profile and high macro-security setting avoid reusing an open desktop session. The container runs without network access. These measures reduce interference but do not make native document parsing a security sandbox.

### Why preflight and staging?

The planner resolves all searches, merged-cell redirects, naming values and output collisions before beginning exports. Source hashes are checked around processing. Execution stages generated outputs in a temporary directory below the output root, verifies PDFs and refuses existing destination files. Results are moved into the final directory only after all planned work succeeds. Publishing attempts to roll back already moved children on an error; a process crash or competing writer is outside that guarantee.

Use separate, new output folders. This is intentionally simpler and safer than overwriting, resumable partial publication or mutating the source workbooks.

### What can and cannot be guaranteed?

The architecture preserves stored declarations and unedited package members; it cannot guarantee that two different spreadsheet/rendering engines produce identical visual output, formulas, or font choices. Rich-text insertions and literal substitutions have deterministic mappings, but a fully changed string has no unique old character-style mapping. Always validate real templates.

The package exposes a CLI and useful internal Python modules, but a stable plugin/Python library API is not promised yet. Existing v1.0.x JSON configuration semantics are retained. See [migration](migration.md).

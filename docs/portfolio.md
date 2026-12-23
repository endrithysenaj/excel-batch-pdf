# Portfolio project outline

## Suggested title

**Excel Batch PDF: automating repeated document workflows without overwriting originals**

## Short project description

Excel Batch PDF is a local-first, configuration-driven Python CLI for updating Excel workbooks and exporting individual worksheets to PDF. It discovers nested files, selects relevant tabs, applies fixed or search-based text operations, constructs filenames from document data, and writes validated results to a separate directory.

## Problem and solution

A recurring document task can involve opening many workbooks, updating the same kind of field in different locations, exporting specific tabs, naming their PDFs, and recreating the directory hierarchy. This creates repetitive work, inconsistent naming, and opportunities for manual error.

The tool models the task as a reusable JSON job. A dry run resolves every planned edit and filename before processing. Once verified, the same configuration can be applied to an entire folder or reused with different reporting-period variables.

## Engineering aspects to highlight

- **Configuration design:** separate file and sheet selection, cell location/operation, name generation and output layout.
- **Safe execution:** preflight collision/ambiguity checks, immutable originals, hashes and staged output.
- **Format fidelity:** inspect workbooks with openpyxl, perform targeted Open XML edits rather than serializing the whole workbook, and use LibreOffice's PDF renderer.
- **Cross-platform design:** native Python and Docker Compose; explain why identical rendering environments matter.
- **Testing:** regression cases for rich text, merged labels, hidden sheets, repeated text, multiple workbook paths, name collisions and real Calc exports.
- **Maintainability:** installable CLI, JSON Schema, reproducible fixtures, documentation and CI.

## Suggested demonstration (60–90 seconds)

1. Show the fictional input folder with the two generated workbooks.
2. Show the reporting recipe and a period variable.
3. Run `--inspect` to identify eligible sheets.
4. Run `--dry-run` and show the planned updates and collision-safe output names.
5. Execute the job and show the mirrored/per-workbook output tree.
6. Open one resulting PDF and its edited workbook; show the original remained unchanged.
7. Explain the renderer/font limitation and why using the same native LibreOffice installation can matter for visual fidelity.

Use only fictional documents from `examples/generate_demo.py` in screenshots, recordings and website previews. Do not claim time savings without measuring a representative manual workflow. Link the README, source repository and release after publication. The project is suitable for a technical article focused on engineering decisions, not simply a claim that all PDF styling is guaranteed identical.

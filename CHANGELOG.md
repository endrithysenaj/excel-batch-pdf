# Changelog

## 1.1.0 — 2026-12-18

### Added
- Independent PDF and Excel output switches, including no-edit conversion jobs and renderer-free Excel-only jobs.
- General multi-cell and variable-based PDF filename templates, and mirror, flat and per-workbook output layouts.
- File-path and worksheet-name glob selection with exclusions, optional non-recursive scans and an explicit unsupported-format policy.
- Per-rule worksheet filters, optional search labels, multiple matches, directional targets, and relative offsets.
- Prepend and literal substring substitution, including rich-text preservation for exact replacement spans.
- Opt-in text templates, custom variables, and repeatable CLI overrides.
- Config initialization/validation, workbook inventory (text or JSON), value redaction in dry-run previews.
- JSON Schema, installable CLI package, reproducible fictional examples, expanded documentation, and GitHub Actions for tests and Docker smoke checks.

### Changed
- Configuration parsing and template validation are isolated in a dedicated module.
- Empty update lists are valid for PDF conversion. A saved copy with no edits retains original bytes.
- Only worksheet XML with actual planned edits is rewritten.
- Font checks and naming-cell resolution are bypassed for Excel-only jobs.
- Manifest version 2 includes layout and new operation details, retaining prior record/count fields.
- The published source is generic; scenario-specific examples have been replaced with fictional input generation and private data is ignored.

### Compatibility
- Existing v1.0.x marker-based naming, legacy cell templates, label matching, merged targeting, and PDF settings remain compatible.
- Existing literal replacement/append strings are not expanded unless explicitly requested.
- [Migration guide](docs/migration.md)

## 1.0.8
- Corrected rich-text formatting when new text is inserted at a run boundary, preserving the value's style rather than inheriting the preceding label's style.
- Existing text, print settings and output safety behavior retained.

## 1.0.0–1.0.7
- Initial recursive Excel editing and per-sheet PDF conversion; worksheet selection and configurable filenames.
- Targeted Open XML edits, merged-cell handling, dynamic label location, literal replacement and filename collision protection.
- Isolated rendering, font audit, PDF integrity checks and WSL ownership safeguards.

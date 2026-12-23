# Contributing

Contributions, issue reports, documentation improvements and tests are welcome. Please keep the project local-first, predictable and non-destructive.

## Development

Prerequisite: Python 3.12+. LibreOffice Calc enables the real PDF integration tests; other tests can run without it.

```bash
python -m venv .venv
# Activate the environment using your shell's normal method.
python -m pip install -e ".[dev]"
python -m unittest discover -s tests -v
python -m build
```

Use the supplied fictional workbook generator or temporary workbooks from the tests. Do not commit customer documents, real job configs, output reports, or system fonts. New features should include synthetic, reproducible regression fixtures.

## Pull requests

- Describe the problem and why the change is useful for a general-purpose CLI.
- Keep the safety properties: no in-place modification, deterministic preflight, no ambiguous or duplicate destinations, no automatic overwriting.
- Prefer backward-compatible config additions; update the JSON Schema, configuration reference, example recipes and changelog when introducing a new field.
- Test both Excel-only and PDF paths when relevant. Preserve formatting declarations and inspect actual PDF behavior for rendering changes.
- Keep dependencies minimal. Document limitations and external runtime requirements.
- Use readable Python, type annotations for interfaces, focused functions, and descriptive tests.
- Add negative tests for invalid config, ambiguous matches, filename collisions, unsafe target cells and interrupted/failed exports.
- Run the test suite locally and review the GitHub CI results.

Use the GitHub issue tracker for ordinary public issues with sanitized examples. Follow [SECURITY.md](SECURITY.md) for security-sensitive findings.

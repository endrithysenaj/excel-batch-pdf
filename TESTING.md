# Verification

## Local verification of v1.1.0

The release was tested using Python 3.12, Fontconfig and real headless LibreOffice Calc on Linux. All fixtures are fictional and generated locally.

```text
python -m unittest discover -s tests -v
Ran 57 tests in 174.532s
OK
```

Coverage includes:

- Existing v1.0.x cell and marker filename modes, literal inclusion lists, recursive traversal, merged cells, dynamic label searches, rich-text boundary correction, format/print preservation, and source hashes.
- Generic conversion-only jobs, byte-identical unchanged workbook copies, Excel-only jobs with no renderer or font audit, optional no-op behavior and all three output layouts.
- File glob filters, case sensitivity, excluded/hidden sheets, per-rule filters, ambiguity and duplicated-target checks.
- Multiple label matches, directional merged-label targets, offsets, literal substring substitution and prepend with preserved rich formatting.
- Safe variable expansion, multiple named filename cells, updated naming values, unsafe template/config rejection, CLI initialization, inventory and redacted previews.
- Schema validation of all example and regression configurations.
- Real Calc exports of generated workbooks, including cross-sheet formulas, one PDF per selected worksheet, multi-page sheets, excluded tabs, and the new variable-driven reporting recipe.
- Strict read-only PDF parsing and mocked qpdf error handling.
- Font substitution checks and native-italic handling; exact proprietary font files were not bundled or needed for the tests.

The generic reporting demo generated two Excel copies and three individually named PDFs; its six planned changes appeared in the expected outputs. Original source hashes were unchanged. The suite uses no private customer data.

## Distribution and public-repository checks

- Built the Python wheel and source distribution locally with setuptools, without fetching dependencies. The wheel contained the expected console-script entry point and no workbook/PDF/font binaries.
- Installed the wheel in a fresh virtual environment with the already installed runtime dependencies. From outside the source checkout, checked the CLI version, initialization, validation, JSON inventory, and redacted dry run. Ran the Excel-only recipe (2 copied workbooks, 6 updates, no PDFs) and conversion-only recipe (3 real PDFs, no workbook copies, no edits). Verified source hashes and output contents.
- Parsed the Compose and CI workflow YAML and checked the expected service mounts/job structure. The workflow uses the official [checkout](https://github.com/actions/checkout) and [Python setup](https://github.com/actions/setup-python) actions.
- Parsed all three original v1.0.x example configuration profiles using the new loader; verified Unicode-normalized filenames and unsafe-separator handling.
- Initialized a separate scratch Git repository and verified the ignore rules against ten fictional private-file cases. Inspected the public file list, checked relative documentation links, and scanned source, fixture and example text for prior scenario-specific names or workspace paths.

## Test scopes and limitations

- The actual native Windows/macOS office installations and a Docker daemon were not available in the local verification environment. The project includes GitHub Actions jobs for Linux and Windows, plus a Docker Compose smoke test; those will run when the repository is published. Their remote results have not been claimed as passing.
- Native integration tests skip when the LibreOffice executable is not present. POSIX permission tests skip on Windows/root; the fontconfig-specific checks skip when unavailable.
- qpdf was unavailable locally; its invocation/error path is tested with mocks and generated PDFs were validated using pypdf. Docker installs qpdf for real checks.
- Real macro-enabled, encrypted, digitally signed or advanced client workbooks are not supplied; those require case-specific testing (encrypted/signed packages are not supported).
- The tool does not guarantee pixel-identical matching with Excel or another LibreOffice installation. Font files, versions and settings matter. Test the actual templates before production-scale processing.

## Run locally

```bash
python -m pip install ".[dev]"
python -m unittest discover -s tests -v
```

For the Docker smoke test, create a new empty output directory and generate the fictional demo. Set the Compose input, output and config mounts to that demo and use the reporting recipe. Run a dry run and the actual batch; compare the manifest counts (2 inputs, 2 saved copies, 3 PDFs, 6 operations). See [examples](examples/README.md).

# Maintainer launch checklist

This is a proposed public source release. No GitHub repository, registry, or website has been created by the project itself.

## Before making it public

- Use a fresh directory extracted from the release, not the directory containing real job files.
- Review the proposed MIT license and copyright notice. Confirm that you are entitled to publish the code and choose the correct copyright holder before publishing. Third-party dependencies and fonts retain their own licenses.
- Keep real configs outside the repo or in ignored local files. Do not copy confidential examples, actual outputs, proprietary fonts, or any credentials into the public working tree.
- Run the fictional demo locally, confirm its results, and run the test suite. Try the Docker image on a representative synthetic workbook.
- Review the README, examples, issue-reporting guidance and roadmap. Replace any project-profile placeholders in your GitHub settings; no repository URL is hardcoded in the source.
- Verify the files staged for the initial commit. Ignore rules do not remove files that were previously tracked, so avoid publishing an old private Git history.

## Suggested GitHub settings

- Repository name: **excel-batch-pdf**
- Description: **A local, configuration-driven CLI to batch-update Excel workbooks and export individual worksheets as PDFs, without overwriting source files.**
- Topics: `python`, `excel`, `xlsx`, `pdf`, `libreoffice`, `docker`, `automation`, `cli`, `batch-processing`, `document-processing`.
- Enable issues, and enable private vulnerability reporting when appropriate.
- Use the default main branch and run the supplied CI on pull requests. Review/choose your branch protection settings after the first CI run.

## Initial Git history

From the **clean** project directory, initialize a fresh repo if one does not exist:

```bash
git init -b main
git add .
git status --short
git diff --cached --stat
git ls-files
```

Review the complete staged file list (including hidden paths). Remove any unintended files from staging before proceeding. The expected files are program code, documentation, example configs/generator, tests, schema and project metadata. No real workbook, output PDF, private config or font binaries should appear.

```bash
git commit -m "Release v1.1.0: general-purpose Excel batch automation"
```

Create an **empty** public repository named excel-batch-pdf in your GitHub account (without a generated README/license if those files already exist locally). Then replace YOUR_USERNAME in the URL and publish deliberately:

```bash
git remote add origin https://github.com/YOUR_USERNAME/excel-batch-pdf.git
git push -u origin main
```

Inspect the public files and the Actions results. If the repo already exists or has an origin/history, review it rather than reinitializing or force-pushing.

After CI and your manual checks pass:

```bash
git tag -a v1.1.0 -m "Excel Batch PDF v1.1.0"
git push origin v1.1.0
```

Create a GitHub Release using the 1.1.0 changelog. Optionally attach a source ZIP, wheel or sdist produced by the build. Do not promise PyPI or a container registry image until you actually publish and test one.

## Website / portfolio

See [portfolio](portfolio.md) for a suggested project page and demo plan. Link to the actual GitHub repository once it exists, not a placeholder URL.

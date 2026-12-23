# Roadmap

Version 1.1 is a solid, usable configuration-driven CLI. Future capabilities should solve repeatable user problems while maintaining the same safety and formatting goals. The following are proposals, **not implemented features or release promises**.

| Priority | Potential feature | Why |
|---|---|---|
| Next | Typed numeric, boolean and date cell setters; controlled range or table operations | Extend beyond literal text changes without destroying value types |
| Next | Workbook-specific values from an external CSV or JSON mapping | Update hundreds of different documents using row-based input, not one universal value |
| Next | Optional one-PDF-per-workbook or combined PDF output | Cover full reports and multi-tab packages alongside per-sheet export |
| Next | Machine-readable preflight plan and summary | Make CI, internal APIs and UI integrations easier |
| Later | Profile presets, saved run history and performance/resource limits | Improve usability for repeat jobs and large batches |
| Later | Local desktop or browser UI around the existing CLI | Make configuration, tree selection, previews and progress usable by non-developers |
| Later | Optional renderer abstraction, including native Windows alternatives where appropriate | Compare engines without conflating workbook editing with rendering |
| Later | Package/distribution release automation | Make installation and upgrades simpler after users validate the workflow |

Recommended product direction: keep the CLI and configuration format reliable first. Gather feedback on actual report workflows, then add extensions one at a time with tests. A GUI should execute the same validated planning/execution pipeline, not create a separate editing engine. Do not add a cloud upload service simply for the sake of a portfolio demo; local processing is a useful privacy feature.

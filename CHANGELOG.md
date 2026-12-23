# Changelog

## 1.0.0 - 2026-12-23

First public version.

### Fixed

- The orphan scan now also reads data flows, linked services, integration runtimes and change data capture files. Before, it could list a Key Vault linked service or a data flow's dataset as unused while it was still needed.
- Deleting orphans is blocked when any file could not be read.
- Commits are refused if the branch changed after you loaded it, instead of overwriting the newer version.
- Accented and other non-English characters are no longer damaged when committing from Windows PowerShell 5.1.
- Deeply nested settings are no longer cut off when a trigger or dataset is saved.
- Branch names are matched exactly, so `main` can't be confused with `main-old`.
- Cloned schedule triggers get the start time you chose, in the trigger's own time zone.
- Tumbling Window triggers can be edited on the Add/Remove Pipelines tab.
- UTC start times are written in the format ADF expects.
- The clone preview shows the exact names that will be committed.
- A failed commit no longer leaves unsaved changes showing in the tool.

### Changed

- The tenant and organization are optional settings (`-TenantId`, `-Organization`).
- Neutral gray color scheme. Green and red are kept for start and delete actions.

# Changelog

## 2.0.0 - 2026-12-23

A rewrite with a new window.

### Added

- A menu of pages in place of tabs, with filters on every list and light and dark themes.
- A line-by-line diff of every file before it is committed, with an editable commit message.
- Change the settings of an existing trigger on the Create page.
- Move linked services to another integration runtime.
- Add or remove annotations, as well as replace them.
- Export linked services and data flows, and optionally everything the selection uses.
- Bulk clone can create the copies stopped, and can keep the original start time.
- Loads are faster after the first, using a local cache checked against Git file IDs.
- Sign-in with the Windows sign-in box, with the browser as a fallback.
- The tool remembers your last repository, branch and window size.

### Changed

- JSON files are no longer reformatted on edit: each keeps its indent and line endings.
- An edit is refused when that file changed in Git, not whenever the branch changed. Deletes still require an unchanged branch.
- To change an existing trigger, choose it under "Start from". Typing an existing name no longer overwrites it.
- Logs are now one `session.log` per session, next to the script. There is no separate PowerShell transcript or exception file.
- Settings are saved next to the script. Start or stop history carries over from 1.0.0.

### Fixed

- A weekly schedule with one day selected is saved as a list, not as a single word.
- Bulk clone and pipeline editing can no longer leave a tumbling window trigger without its pipeline.
- Changing a trigger from tumbling window to another type no longer leaves the old pipeline entry behind.
- A trigger that runs the same pipeline twice keeps both sets of parameters.
- A tumbling window whose pipeline is missing from the branch can be pointed at another one.
- Changing only the letter case of a trigger's name no longer makes the name differ from the file name.
- After a commit or reload, the Create page no longer works from the old copy of the trigger.
- Selections are cleared when you change repository or branch, and ticks on the Orphans page are cleared after each rescan.
- A reference of an unrecognised type now keeps a resource off the orphan list.
- A commit that failed with a server or connection error says that it may still have been applied.
- Commit messages and review titles count only the files that change.
- Folder names such as `..` cannot write outside the export folder.
- With no organization known, the tool asks for one instead of showing an error.
- Tokens and sign-in challenges are removed from log text.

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

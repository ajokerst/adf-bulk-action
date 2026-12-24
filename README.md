# ADF Bulk Action

A Windows desktop tool for making the same change to many Azure Data Factory (ADF) triggers, pipelines, datasets or linked services at once. It is for people whose data factory is connected to an Azure DevOps Git repository.

It edits the JSON files in that repository and commits them to the branch you choose. It does not call the live data factory: your changes go live when you publish from ADF Studio, or when your release pipeline runs.

![Editing a trigger: two pipelines are being added and one removed](docs/screenshots/edit-trigger.png)

![The review window lists the changed file and shows the exact lines that change before anything is committed](docs/screenshots/review.png)

*Sample data.*

## Pages

| Menu | Page | What it does |
|---|---|---|
| | **Connect** | Sign in, choose the repository and branch, load the files |
| Triggers | **Edit a trigger** | Add or remove pipelines on one trigger, or delete the trigger |
| Triggers | **Create** | Build a Schedule, Tumbling window or Storage event trigger, or change an existing one |
| Triggers | **Bulk clone** | Copy one trigger once per pipeline |
| Triggers | **Start or stop** | Mark every trigger that runs the chosen pipelines as started or stopped |
| Migrate | **Data source** | Point datasets at a different linked service |
| Migrate | **Integration runtime** | Point linked services at a different integration runtime |
| Maintain | **Export** | Save pipelines, triggers, datasets, linked services and data flows to a folder |
| Maintain | **Annotations** | Add, remove or replace annotations on pipelines and triggers |
| Maintain | **Concurrency** | Set pipeline concurrency and activity timeouts |
| Maintain | **Orphans** | Delete triggers, datasets and linked services that nothing uses |

## Requirements

- Windows 10 or 11
- Windows PowerShell 5.1 (included with Windows) or PowerShell 7
- The `Az.Accounts` PowerShell module
- A data factory connected to an **Azure DevOps** Git repository, with the factory folders (`trigger`, `pipeline`, `dataset` and so on) at the **root** of the repository. GitHub repositories and other root folders are not supported.

## Permissions

- To load and export: permission to read the Azure DevOps repository.
- To commit: **Contribute** on the branch, and a branch that allows direct pushes. The tool does not create pull requests.
- No Azure role on the data factory itself is used.

## Install

1. Open the Start menu, type `PowerShell`, and click **Windows PowerShell**.
2. Type this and press Enter:

   ```powershell
   Install-Module Az.Accounts -Scope CurrentUser
   ```

   If you are asked to install the NuGet provider or to trust the repository, type `Y` and press Enter.
3. On this repository's page, open `ADF-BulkAction.ps1` and click the **Download raw file** button.
4. Move the file into a folder of its own, for example `Documents\AdfBulkAction`. The tool writes its settings and logs next to the script.
5. In PowerShell, go to that folder and unblock the downloaded file:

   ```powershell
   cd "$HOME\Documents\AdfBulkAction"
   Unblock-File .\ADF-BulkAction.ps1
   ```

   If your Documents folder is synced to OneDrive, use the path that File Explorer shows for the folder.

## Start the tool

In PowerShell, from the folder that holds the script:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\ADF-BulkAction.ps1
```

| Parameter | Default | Use |
|---|---|---|
| `-TenantId` | Your default tenant | Sign in to a specific Microsoft Entra tenant (ID or domain name) |
| `-Organization` | The last one you loaded, or the only one you have | Select this Azure DevOps organization after sign-in |

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\ADF-BulkAction.ps1 -TenantId contoso.onmicrosoft.com -Organization contoso
```

## Load your data factory

1. Start the tool. It opens on **Connect**. If Azure PowerShell already has a saved sign-in, the tool uses it and you can skip to step 4.
2. Click **Sign in**.
3. Finish in the Windows sign-in box (it can open behind the tool). To sign in with a browser, click **Use the browser instead**.
4. Under **Repository**, choose the **Organization**. If yours is not listed, type its name and press Enter.
5. Choose the **Project**, then the **Repository**, then the **Branch**.
6. Click **Load resources**. Counts of triggers, pipelines, datasets, linked services, data flows and runtimes appear.

Choose a branch other than your main one if you want the changes reviewed in a pull request later.

Files that cannot be read are listed in an amber box, and the tool will not edit them.

## Review and commit

Every change works the same way:

1. Make your selection on a page.
2. Click **Review changes** (on **Orphans** it is **Review deletions**; on **Edit a trigger**, **Delete trigger** also opens the review).
3. The review lists each file that will be added, edited or deleted. Click a file to see its changes line by line. Nothing has been written yet.
4. Edit the **Commit message** if you want.
5. Click **Commit** (the button says **Delete** when every file is a deletion), or **Cancel** or press Esc to go back.
6. In ADF Studio, switch to the same branch, click **Refresh**, check the result, and publish when you are ready.

To undo a commit, open **Repos > Commits** in Azure DevOps, open the commit and choose **Revert**.

## Using each page

Every list has a filter box. In lists with tick boxes, use **Select all** (or **Select N shown** while filtering) and **Clear**. Ticked items stay ticked when the filter hides them, and the count above the list says how many are hidden.

### Edit a trigger

1. Click **Edit a trigger**, then click a trigger on the left.
2. To add pipelines, select them under **Available** and click the left arrow, or double-click one.
3. To remove pipelines, select them under **On this trigger** and click the right arrow, or double-click one.
4. Click **Review changes**, then commit.

To delete a trigger, remove all its pipelines from the list, then click **Delete trigger**. You do not need to commit the removal first.

### Create a trigger, or change one

1. Click **Create**.
2. Leave **Start from** on **A blank trigger** for a new one. To change an existing trigger, pick it there and keep its name. To copy its settings into a new trigger, pick it and type a new name.
3. Enter the **Trigger name** (letters, numbers, spaces, hyphens, underscores).
4. Under **Type**, click **Schedule**, **Tumbling window** or **Storage event**.
5. Fill in the fields:
   - **Schedule**: **Every** (a number and Minute, Hour, Day, Week or Month), **Time zone**, **Starts**, optionally **Ends**. For Week, tick the days. For Day, Week and Month you can give hours and minutes, separated by commas.
   - **Tumbling window**: **Every** (Minute, Hour or Month), **Starts (UTC)**, **Delay**, **Max at once**, **Retries**, **Retry wait**.
   - **Storage event**: the full **Storage account resource ID**, **Path begins with** and/or **Path ends with**, and at least one of the two blob events.
6. Tick **Start it when the factory is published** if you want it started.
7. Under **Runs these pipelines**, tick the pipelines (exactly one for a tumbling window).
8. Click **Review changes**, then commit.

Dates are typed as `2026-12-31 06:00:00`.

### Bulk clone

1. Click **Bulk clone**.
2. Under **Copy this trigger**, click a trigger.
3. Tick the pipelines that should each get a copy.
4. For schedule and tumbling window triggers, set **Start time** to **Same as the original**, **Now** or **Choose a time** (your local time). Tumbling windows default to **Now**, so they do not back-fill old windows.
5. **Start the copies on publish** is ticked by default. Untick it to create them stopped.
6. Optionally tick **Remove these pipelines from the original**. This is not possible for a tumbling window, which must keep its pipeline.
7. Click **Review changes**, then commit.

Each copy is named `PipelineName_` plus 8 random characters. A copy keeps a pipeline's parameters only if the original trigger already ran that pipeline; for other pipelines it has none. Check this if the original passes values such as the window start time.

### Start or stop

1. Click **Start or stop**.
2. Tick pipelines on the left.
3. Click **Start** or **Stop**. The right side shows the affected triggers and whether each will change. A trigger that also runs pipelines you did not tick is marked as such.
4. Click **Review changes**, then commit. ADF applies the new state when you publish.

**History** lists your earlier starts and stops. Click one, then **Use this selection**, to tick the same pipelines again.

### Data source

1. Click **Data source**.
2. Choose **From linked service** and **To linked service**.
3. Tick the datasets to move.
4. Click **Review changes**, then commit. The review warns you if the two linked services are different types.

Only datasets are changed. Activities and data flows that name a linked service directly are not.

### Integration runtime

1. Click **Integration runtime**.
2. Choose **From integration runtime** and **To integration runtime**.
3. Tick the linked services.
4. Click **Review changes**, then commit.

Choosing `AutoResolveIntegrationRuntime` as the target removes the `connectVia` setting.

### Export

1. Click **Export**.
2. On the **Pipelines**, **Triggers**, **Datasets**, **Linked services** and **Data flows** tabs, tick what you want.
3. Optionally tick **Include everything they use** to add referenced datasets, linked services, data flows and child pipelines.
4. Click **Browse** and choose a folder, or type a full path.
5. Click **Export**.

Files are saved in one subfolder per type, and pipelines keep their ADF folders. Existing files with the same names are overwritten without asking. Exported linked services can contain connection details.

### Annotations

1. Click **Annotations**.
2. Tick pipelines and triggers.
3. Click **Add**, **Remove** or **Replace**.
4. Type one annotation per line. With **Replace**, an empty box clears all annotations.
5. Click **Review changes**, then commit.

### Concurrency

1. Click **Concurrency**.
2. Tick pipelines.
3. Tick **Set concurrency** (1 to 50), **Set activity timeout** (10 minutes to 7 days), or both, and enter the values.
4. Click **Review changes**, then commit.

The timeout is written to every activity that has a policy block, including activities inside loops and conditions. That includes some activity types for which ADF Studio shows no timeout setting, so check the review.

### Orphans

1. Click **Orphans**. The list shows triggers with no pipelines, and datasets and linked services that no loaded file refers to.
2. Tick the ones to delete.
3. Click **Review deletions**, then commit.

The scan reads references in pipelines, triggers, datasets, linked services, data flows, integration runtimes, credentials, change data capture files and factory files. It cannot see anything outside the repository (other factories, REST calls, scripts) or names that are only worked out while a pipeline runs. Deleting is turned off if any file could not be downloaded.

## Other controls

- **F5** loads again. **Ctrl+F** moves to the filter box.
- **Dark theme** / **Light theme** at the bottom of the menu switches the colors.
- **Log** shows the activity log, with **Copy** and **Open log folder**.
- **Cancel** in the status bar stops a sign-in or a load.
- **Clear cache** on **Connect** deletes the saved copies of your files.

## What it changes and what it saves

In Azure DevOps it only adds commits to the branch you loaded, and only after you confirm the review.

- An edit is refused if that file changed in Git after you loaded it. A new file is refused if the path already exists.
- A commit that deletes anything is refused if the branch has any newer commit at all.
- Changes made by others to other files do not block your edits.

On your computer:

| Where | What |
|---|---|
| `ADF_BulkAction.settings.json`, next to the script | Theme, window size, last organization, project, repository, branch and export folder |
| `logs\ADFBulkAction\<date_time>\session.log`, next to the script | Activity log with your account name and resource names. Token-like text is removed. The last 30 sessions are kept. If the script's folder cannot be written to, it is `%TEMP%\ADFBulkAction`. |
| `%LOCALAPPDATA%\AdfBulkAction\cache` | **Copies of your factory's JSON files**, including linked service definitions, so later loads are faster. Not encrypted and not cleared automatically. |
| `%APPDATA%\AdfBulkAction_MassStartStop_History.json` | The last 200 Start or stop actions |

`Sign in` uses Azure PowerShell, which may save your sign-in for later PowerShell sessions. Run `Disconnect-AzAccount` to remove it.

## Known limitations

- Azure DevOps only, with the factory at the repository root.
- A file that has two property names differing only in upper or lower case is treated as unreadable.
- When a file is edited, the whole file is rewritten in its own indent and line-ending style. Unusual spacing, optional escapes (such as `\/`) and numbers written like `1e5` are normalised, which the review mentions in a note but does not show line by line.
- Custom event triggers can be edited, cloned, started, stopped and deleted, but not created.
- The time zone list on **Create** is short. A trigger opened from the repository keeps its own zone.
- If a commit fails with a connection or server error, it may still have been applied. Check the branch history before you try again.

## Troubleshooting

| Problem | What to do |
|---|---|
| "The Az.Accounts module is missing" | Run the `Install-Module` command under [Install](#install), then start the tool again |
| The Windows sign-in box fails or never appears | Look behind the window, or click **Use the browser instead** |
| "Azure DevOps did not accept the sign-in" | Click **Switch account**. Check `-TenantId` if your organization is in another tenant |
| The organization list is empty | Type the organization name and press Enter |
| Commit fails with 403 or mentions a policy | You need Contribute permission, or the branch does not allow direct pushes. Load another branch |
| "Git has newer changes, so nothing was committed" | Click **Load again**, then redo the change |
| Counts are zero after loading | Check the branch, and that the factory folders are at the root of the repository |

## Tests

`tests/Test-AdfBulkAction.ps1` checks the parts that need no window and no Azure connection. It needs PowerShell 7.3 or later and runs on Windows, macOS or Linux:

```powershell
pwsh -NoProfile -File .\tests\Test-AdfBulkAction.ps1
```

## License

[MIT](LICENSE)

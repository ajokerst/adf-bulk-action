# ADF Bulk Action

A Windows desktop tool for making the same change to many Azure Data Factory (ADF) triggers, pipelines or datasets at once. It is for people whose data factory is connected to an Azure DevOps Git repository.

It edits the JSON files in that repository and commits them to the branch you choose. It does not change the live data factory: your changes go live when you publish from ADF Studio, or when your release pipeline runs.

## What it can do

| Tab | What it does |
|---|---|
| **Triggers > Add/Remove Pipelines** | Adds pipelines to a trigger, removes them, or deletes an empty trigger |
| **Triggers > Create and Apply** | Creates a Schedule, Tumbling Window or Storage Event trigger for the pipelines you check |
| **Triggers > Bulk Clone** | Copies one trigger once per pipeline, each named `{PipelineName}_{8 characters}` |
| **Triggers > Mass Start/Stop** | Marks every trigger used by the checked pipelines as started or stopped |
| **Migration - Data Source** | Points datasets at a different linked service |
| **Export** | Saves pipelines, triggers and datasets to a local folder as JSON files |
| **Orphaned Cleanup** | Lists triggers with no pipelines, and datasets and linked services nothing refers to, so you can delete them |
| **Annotations** | Replaces the annotations on pipelines and triggers |
| **Concurrency / Timeout** | Sets pipeline concurrency and activity timeouts |

## Requirements

- Windows 10 or 11
- Windows PowerShell 5.1 (included with Windows) or PowerShell 7
- The `Az.Accounts` PowerShell module
- A data factory connected to an **Azure DevOps** Git repository, with the ADF files at the **root** of the repository (`/trigger`, `/pipeline`, `/dataset` and so on). GitHub repositories and other root folders are not supported.
- Azure DevOps permission to read the repository. To commit, you also need **Contribute** permission on the branch, and the branch must allow direct pushes.

## Install

1. Open the Start menu, type `PowerShell`, and open **Windows PowerShell**.
2. Install the module it needs:

   ```powershell
   Install-Module Az.Accounts -Scope CurrentUser
   ```

   If you are asked about installing NuGet or trusting the repository, type `Y` and press Enter.
3. Download `ADF-BulkAction.ps1` from this repository. Windows marks downloaded scripts as blocked, so go to the folder you saved it in and unblock it:

   ```powershell
   cd "$HOME\Downloads"
   Unblock-File .\ADF-BulkAction.ps1
   ```

## Start the tool

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\ADF-BulkAction.ps1
```

| Option | Use it to |
|---|---|
| `-TenantId` | Sign in to a specific Microsoft Entra tenant (ID or domain). Leave it out to use your default. |
| `-Organization` | Select this Azure DevOps organization after sign-in |

Example:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\ADF-BulkAction.ps1 -TenantId contoso.onmicrosoft.com -Organization contoso
```

## Load your data factory

1. On the **General** tab, click **Sign in to Azure** and finish signing in. The sign-in window can open behind the tool.
2. Under **Step 2**, choose the **Organization**, **Project**, **Repository** and **Branch**. If your organization is not listed, type its name and press Enter.
3. Click **Load ADF Resources** and wait for the counts to turn green.

Use a separate branch rather than `main` if you want your changes reviewed in a pull request first.

## Make a change

1. Open the tab for the change you want.
2. Check the pipelines, triggers or datasets to change.
3. Click the button that ends in **(Commit)**, or **Commit to Git** on the Mass Start/Stop tab.
4. Read the list of files in **Review Changes Before Commit**. Nothing has been saved yet. Confirm to commit, or cancel to go back.
5. In ADF Studio, switch to the same branch, click **Refresh**, check the result, and publish when you are ready.

To undo a commit, revert it in Azure DevOps: open **Repos > Commits**, open the commit, and choose **Revert**.

## Good to know

- **Cloned triggers are set to started.** They begin running once published. Stop them first on the Mass Start/Stop tab if you don't want that.
- **Annotations are replaced, not added to.** Leaving the box empty clears them.
- **The activity timeout applies to every activity that has a policy**, including those inside loops and conditions.
- **If someone else pushes to the branch after you load it, commits are refused** until you click **Load ADF Resources** again. This stops the tool from overwriting their work.
- **Check orphans before deleting them.** The scan looks at references in pipelines, datasets, data flows, linked services, integration runtimes and change data capture files. It can't see names built by expressions at run time, or anything outside the repository.
- **Deleting orphans is turned off if any file could not be read**, because a missing file could be the one that uses the resource.

## What it saves on your computer

| Where | What |
|---|---|
| `%TEMP%\AdfBulkAction_<date>_<time>\` | A log, a PowerShell transcript and error details for each session. These include your account name and resource names, but not sign-in tokens. |
| `%APPDATA%\AdfBulkAction_MassStartStop_History.json` | The last 200 Mass Start/Stop actions, shown by the **History** button |

You can delete both at any time.

## Problems and fixes

| Problem | Fix |
|---|---|
| `Az.Accounts` was not found | Run step 2 of [Install](#install), then start the tool again |
| The organization list is empty | Type the organization name and press Enter |
| Commit fails with error 403, or mentions a branch policy | The branch doesn't allow direct pushes, or you need Contribute permission. Choose another branch. |
| "Branch has new commits since you loaded it" | Click **Load ADF Resources**, then make the change again |
| A trigger or pipeline is missing | Check the branch, and that the ADF files are at the root of the repository |

## Tests

`tests/Test-AdfBulkAction.ps1` checks the parts that don't need a window or an Azure connection. It runs on Windows, macOS and Linux in PowerShell 7:

```powershell
pwsh -NoProfile -File .\tests\Test-AdfBulkAction.ps1
```

## License

[MIT](LICENSE)

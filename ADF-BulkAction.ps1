<#
.SYNOPSIS
    ADF Bulk Action Tool  --  Azure Data Factory (via Azure DevOps Git)

.DESCRIPTION
    Bulk trigger management for GIT-managed Azure Data Factory.
      Tab 1 : General  -- Azure login, ADO repo config, load triggers/pipelines
      Tab 2 : Triggers -- three sub-tabs:
                Remove   -- strip pipelines from an existing trigger
                Create   -- build a new trigger (Schedule / Tumbling Window / Blob Event)
                Clone    -- copy a trigger once per pipeline ({PipelineName}_{GUID8})

    ADF Git layout:   /trigger/<TriggerName>.json
                      /pipeline/<PipelineName>.json

    Auth  : Az.Accounts (interactive browser sign-in)
    Commit: direct push to the configured branch (no PR). Every commit is previewed first.

.PARAMETER TenantId
    Optional Microsoft Entra tenant ID (or domain) to sign in to. Leave it out to use your default tenant.

.PARAMETER Organization
    Optional Azure DevOps organization to select after sign-in. Also used if the
    organization list cannot be loaded.

.EXAMPLE
    .\ADF-BulkAction.ps1

.EXAMPLE
    .\ADF-BulkAction.ps1 -TenantId contoso.onmicrosoft.com -Organization contoso
#>
param(
    [string]$TenantId     = '',
    [string]$Organization = ''
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version 2.0

Import-Module Az.Accounts -ErrorAction Stop
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# -----------------------------------------------------------------
# Diagnostics
# -----------------------------------------------------------------
$script:SessionStamp   = Get-Date -Format 'yyyyMMdd_HHmmss'
$script:DiagFolder     = Join-Path $env:TEMP "AdfBulkAction_$($script:SessionStamp)"
$null = New-Item -ItemType Directory -Path $script:DiagFolder -Force
$script:DiagLogFile    = Join-Path $script:DiagFolder 'session.log'
$script:DiagTxtFile    = Join-Path $script:DiagFolder 'exceptions.txt'
$script:DiagTranscript = Join-Path $script:DiagFolder 'transcript.txt'
try { Start-Transcript -Path $script:DiagTranscript -Force | Out-Null } catch {}

# -----------------------------------------------------------------
# Global state
# -----------------------------------------------------------------
$script:TenantId   = $TenantId
$script:DefaultOrg = $Organization

$script:State = @{
    Context         = $null
    Triggers        = @()   # pscustomobject {Name; Path; Raw; Json}
    Pipelines       = @()   # pscustomobject {Name; Path}
    Datasets        = @()   # pscustomobject {Name; Path; Raw; Json; LinkedService}
    LinkedServices  = @()   # string[] of linked service names
    ResourcesLoaded = $false
    Busy            = $false
    SuppressEvents  = $false
    LoadingResources = $false
    LoadedTip       = $null   # branch commit the loaded files came from
    LoadProblems    = @()     # files or folders that could not be read
    OtherResources  = @()     # parsed data flows and linked services (used by the orphan scan)
}

$script:MassStartStopHistoryFile = Join-Path $env:APPDATA 'AdfBulkAction_MassStartStop_History.json'

# -----------------------------------------------------------------
# Logging
# -----------------------------------------------------------------
function Write-FileLine { param([string]$T) try { Add-Content -Path $script:DiagLogFile -Value $T -Encoding UTF8 } catch {} }

function Write-Log {
    param(
        [string]$Message,
        [ValidateSet('INFO','SUCCESS','WARN','ERROR','DEBUG')]
        [string]$Level = 'INFO'
    )
    $ts   = Get-Date -Format 'yyyy-MM-dd HH:mm:ss.fff'
    $line = "[$ts] [$Level] $Message"
    Write-FileLine $line
    if (-not $script:rtbLog) { Write-Host $line; return }
    $color = switch ($Level) {
        'SUCCESS' { [System.Drawing.Color]::FromArgb(22,163,74)  }
        'WARN'    { [System.Drawing.Color]::DarkGoldenrod         }
        'ERROR'   { [System.Drawing.Color]::Firebrick             }
        'DEBUG'   { [System.Drawing.Color]::SteelBlue             }
        default   { [System.Drawing.Color]::FromArgb(40,40,40)   }
    }
    try {
        $script:rtbLog.SelectionStart  = $script:rtbLog.TextLength
        $script:rtbLog.SelectionLength = 0
        $script:rtbLog.SelectionColor  = $color
        $script:rtbLog.AppendText($line + "`r`n")
        $script:rtbLog.SelectionColor  = $script:rtbLog.ForeColor
        $script:rtbLog.ScrollToCaret()
        [System.Windows.Forms.Application]::DoEvents()
    } catch { Write-Host $line }
}

function Write-DebugError {
    param(
        [Parameter(Mandatory)][System.Management.Automation.ErrorRecord]$ErrorRecord,
        [string]$Context = 'Unhandled'
    )
    $lines = [System.Collections.Generic.List[string]]::new()
    $lines.Add("===== ERROR [$Context] =====")
    try { $lines.Add("Time : $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss.fff')") } catch {}
    try { $lines.Add("Msg  : $($ErrorRecord.Exception.Message)") } catch {}
    try { $lines.Add("Type : $($ErrorRecord.Exception.GetType().FullName)") } catch {}
    try { $lines.Add("Line : $($ErrorRecord.InvocationInfo.ScriptLineNumber)") } catch {}
    try { $lines.Add("Cmd  : $($ErrorRecord.InvocationInfo.Line.Trim())") } catch {}
    $inner = $ErrorRecord.Exception.InnerException; $d = 1
    while ($inner) { try { $lines.Add("Inner[$d]: $($inner.Message)") } catch {}; $inner = $inner.InnerException; $d++ }
    $lines.Add("===== END ERROR =====")
    foreach ($l in $lines) { Write-Log $l 'ERROR' }
    try { Add-Content -Path $script:DiagTxtFile -Value (($lines -join "`r`n") + "`r`n`r`n") -Encoding UTF8 } catch {}
}

function Show-Err  { param([string]$M) [System.Windows.Forms.MessageBox]::Show($M,'ADF Bulk Action',[System.Windows.Forms.MessageBoxButtons]::OK,[System.Windows.Forms.MessageBoxIcon]::Error)|Out-Null }
function Show-Info { param([string]$M) [System.Windows.Forms.MessageBox]::Show($M,'ADF Bulk Action',[System.Windows.Forms.MessageBoxButtons]::OK,[System.Windows.Forms.MessageBoxIcon]::Information)|Out-Null }
function Ask-YesNo { param([string]$M,[string]$T='Confirm') ([System.Windows.Forms.MessageBox]::Show($M,$T,[System.Windows.Forms.MessageBoxButtons]::YesNo,[System.Windows.Forms.MessageBoxIcon]::Question)) -eq [System.Windows.Forms.DialogResult]::Yes }

trap { Write-DebugError -ErrorRecord $_ -Context 'TRAP'; continue }

# -----------------------------------------------------------------
# Auth helpers
# -----------------------------------------------------------------
function ConvertTo-PlainText {
    param([System.Security.SecureString]$ss)
    $b = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($ss)
    try   { [Runtime.InteropServices.Marshal]::PtrToStringBSTR($b) }
    finally { if ($b -ne [IntPtr]::Zero) { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($b) } }
}

function Get-AdoToken {
    $t = (Get-AzAccessToken -ResourceUrl '499b84ac-1321-427f-aa17-267ca6975798' -ErrorAction Stop).Token
    if ($t -is [System.Security.SecureString]) { return ConvertTo-PlainText $t }
    return [string]$t
}

# -----------------------------------------------------------------
# ADO REST -- read
# -----------------------------------------------------------------
function Get-RepoBase {
    param([string]$Org,[string]$Project,[string]$Repo)
    "https://dev.azure.com/$Org/$([Uri]::EscapeDataString($Project))/_apis/git/repositories/$([Uri]::EscapeDataString($Repo))"
}

function Invoke-AdoGet {
    param([string]$Url,[string]$Token,[hashtable]$Q=@{})
    $h  = @{ Authorization="Bearer $Token"; Accept='application/json' }
    $qs = ($Q.GetEnumerator() | ForEach-Object { "$([Uri]::EscapeDataString($_.Key))=$([Uri]::EscapeDataString([string]$_.Value))" }) -join '&'
    $u  = if ($qs) { "$Url`?$qs" } else { $Url }
    Invoke-RestMethod -Uri $u -Headers $h -Method Get -ErrorAction Stop
}

function Get-AdoFileRaw {
    param([string]$Org,[string]$Project,[string]$Repo,[string]$Token,[string]$Path,[string]$Branch='')
    $base = Get-RepoBase $Org $Project $Repo
    $q = @{ path=$Path; 'api-version'='7.1'; download='true' }
    if ($Branch) { $q['versionDescriptor.version']=$Branch; $q['versionDescriptor.versionType']='branch' }
    $qs = ($q.GetEnumerator() | ForEach-Object { "$([Uri]::EscapeDataString($_.Key))=$([Uri]::EscapeDataString([string]$_.Value))" }) -join '&'
    $r = Invoke-WebRequest -Uri "$base/items`?$qs" -Headers @{ Authorization="Bearer $Token" } -Method Get -ErrorAction Stop -UseBasicParsing
    return $r.Content
}

function Get-AdoItems {
    <#
    Lists all non-folder files under a given scope path (recursive).
    Handles ADO continuation tokens for large repos.
    Branch: if empty, uses the repo default branch.
    #>
    param(
        [string]$Org,
        [string]$Project,
        [string]$Repo,
        [string]$Token,
        [string]$ScopePath = '/',
        [string]$Branch    = ''
    )
    $base = Get-RepoBase $Org $Project $Repo
    $url  = "$base/items"
    $all  = [System.Collections.Generic.List[object]]::new()

    $query = @{
        'scopePath'      = $ScopePath
        'recursionLevel' = 'Full'
        'api-version'    = '7.1'
    }
    if ($Branch) {
        $query['versionDescriptor.version']     = $Branch
        $query['versionDescriptor.versionType'] = 'branch'
    }

    do {
        $resp  = Invoke-AdoGet -Url $url -Token $Token -Q $query
        $items = $resp.value
        
        if ($null -ne $items) {
            foreach ($item in $items) {
                # Safely check if properties exist to avoid Set-StrictMode PropertyNotFoundException
                $hasIsFolder = $item.PSObject.Properties.Match('isFolder').Count -gt 0
                $hasGitType  = $item.PSObject.Properties.Match('gitObjectType').Count -gt 0

                $isFolder = $false
                if ($hasIsFolder) {
                    $isFolder = [bool]$item.isFolder
                }
                elseif ($hasGitType) {
                    # Azure DevOps git objects map 'tree' to folders and 'blob' to files
                    $isFolder = ([string]$item.gitObjectType -eq 'tree')
                }

                if (-not $isFolder) { 
                    [void]$all.Add($item) 
                }
            }
        }
        
        # Pagination: ADO returns a header-style property on the response object
        $contToken = $null
        try {
            $contToken = $resp.'x-ms-continuationtoken'
        } catch {}
        if ($contToken) { $query['continuationToken'] = $contToken }
    } while ($contToken)

    return $all.ToArray()
}

function Get-BranchTip {
    param([string]$Org,[string]$Project,[string]$Repo,[string]$Branch,[string]$Token)
    $base = Get-RepoBase $Org $Project $Repo
    $resp = Invoke-AdoGet -Url "$base/refs" -Token $Token -Q @{ filter="heads/$Branch"; 'api-version'='7.1' }
    # The API filter is a prefix match, so "main" also returns "main-old". Keep the exact branch only.
    $ref = @($resp.value | Where-Object { $_.name -ceq "refs/heads/$Branch" })
    if ($ref.Count -eq 0) { throw "Branch '$Branch' not found in repo." }
    return $ref[0].objectId
}

function Invoke-AdoCommit {
    <#
    Commits one or more file changes directly to the branch.
    $Changes = array of @{ Path=string; Content=string; ChangeType='add'|'edit'|'delete' }
    #>
    param(
        [string]$Org,[string]$Project,[string]$Repo,[string]$Branch,
        [string]$Token,[string]$Message,[array]$Changes
    )
    $tip = Get-BranchTip -Org $Org -Project $Project -Repo $Repo -Branch $Branch -Token $Token
    # The new file contents are built from what was loaded earlier. If someone else has pushed
    # since then, committing would silently undo their change, so stop instead.
    if ($script:State.LoadedTip -and $tip -ne $script:State.LoadedTip) {
        throw "Branch '$Branch' has new commits since you loaded it. Click 'Load ADF Resources' again, then redo this change."
    }
    $fileChanges = @(foreach ($c in $Changes) {
        $obj = @{ changeType=$c.ChangeType; item=@{ path=$c.Path } }
        if ($c.ChangeType -ne 'delete') { $obj['newContent'] = @{ content=$c.Content; contentType='rawtext' } }
        $obj
    })
    $body = @{
        refUpdates = @(@{ name="refs/heads/$Branch"; oldObjectId=$tip })
        commits    = @(@{ comment=$Message; changes=$fileChanges })
    } | ConvertTo-Json -Depth 100 -Compress
    $base = Get-RepoBase $Org $Project $Repo
    $h = @{ Authorization="Bearer $Token"; Accept='application/json' }
    # Send UTF-8 bytes. Windows PowerShell 5.1 encodes a string body as Latin-1, which corrupts other characters.
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($body)
    $push = Invoke-RestMethod -Uri "$base/pushes`?api-version=7.1" -Headers $h -Method Post -Body $bytes -ContentType 'application/json; charset=utf-8' -ErrorAction Stop
    $script:State.LoadedTip = [string]@($push.refUpdates)[0].newObjectId
}

# -----------------------------------------------------------------
# ADO dropdown loaders -- inline runspace pattern
# -----------------------------------------------------------------
function Invoke-LoadOrgsBackground {
    Write-Log 'Discovering Azure DevOps organizations...' 'INFO'

    $script:State.SuppressEvents = $true
    try {
        $cmbOrg.Items.Clear(); [void]$cmbOrg.Items.Add('Loading...'); $cmbOrg.SelectedIndex=0; $cmbOrg.Enabled=$false
        foreach ($c in @($cmbProject,$cmbRepo,$cmbBranch)) { $c.Items.Clear(); $c.Enabled=$false }
    } finally { $script:State.SuppressEvents = $false }
    [System.Windows.Forms.Application]::DoEvents()

    $azCtx = Get-AzContext
    $sh = [hashtable]::Synchronized(@{ Done=$false; Success=$false; Error=$null; Orgs=@(); AzCtx=$azCtx })

    $rs = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspace($Host)
    $rs.Open()
    $ps = [System.Management.Automation.PowerShell]::Create()
    $ps.Runspace = $rs
    [void]$ps.AddScript({
        param($SyncHash)
        try {
            Import-Module Az.Accounts -ErrorAction SilentlyContinue
            try { Set-AzContext $SyncHash.AzCtx -ErrorAction SilentlyContinue | Out-Null } catch {}
            $tokenObj = (Get-AzAccessToken -ResourceUrl '499b84ac-1321-427f-aa17-267ca6975798' -ErrorAction Stop).Token
            $token = if ($tokenObj -is [System.Security.SecureString]) {
                $b = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($tokenObj)
                try { [Runtime.InteropServices.Marshal]::PtrToStringBSTR($b) } finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($b) }
            } else { [string]$tokenObj }
            $hdr  = @{ Authorization="Bearer $token"; Accept='application/json' }
            $prof = Invoke-RestMethod -Uri 'https://app.vssps.visualstudio.com/_apis/profile/me?api-version=7.1' -Headers $hdr -ErrorAction Stop
            $acct = Invoke-RestMethod -Uri "https://app.vssps.visualstudio.com/_apis/accounts?memberId=$($prof.id)&api-version=7.1" -Headers $hdr -ErrorAction Stop
            $SyncHash.Orgs    = @($acct.value | Sort-Object accountName | ForEach-Object { $_.accountName })
            $SyncHash.Success = $true
        } catch { $SyncHash.Error=$_.Exception.Message; $SyncHash.Success=$false } finally { $SyncHash.Done=$true }
    }).AddArgument($sh)

    $ar = $ps.BeginInvoke()
    while (-not $sh.Done) { [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 80 }
    $ps.EndInvoke($ar); $ps.Dispose(); $rs.Close(); $rs.Dispose()

    $script:State.SuppressEvents = $true
    try {
        $cmbOrg.Items.Clear()
        if ($sh.Success -and $sh.Orgs.Count -gt 0) {
            foreach ($o in $sh.Orgs) { [void]$cmbOrg.Items.Add($o) }
            $idx = if ($script:DefaultOrg) { $cmbOrg.Items.IndexOf($script:DefaultOrg) } else { -1 }
            $cmbOrg.SelectedIndex = if ($idx -ge 0) { $idx } else { 0 }
            $cmbOrg.Enabled = $true
            Write-Log "Loaded $($sh.Orgs.Count) org(s)." 'SUCCESS'
        } else {
            $cmbOrg.Text = $script:DefaultOrg; $cmbOrg.Enabled = $true
            Write-Log "Could not list your organizations ($($sh.Error)). Type the organization name and press Enter." 'WARN'
        }
    } finally { $script:State.SuppressEvents = $false }

    if (-not [string]::IsNullOrWhiteSpace($cmbOrg.Text)) { Invoke-LoadProjectsBackground -Org ([string]$cmbOrg.Text) }
}

function Invoke-LoadProjectsBackground {
    param([string]$Org)
    $script:State.SuppressEvents = $true
    try {
        $cmbProject.Items.Clear(); [void]$cmbProject.Items.Add('Loading projects...'); $cmbProject.SelectedIndex=0; $cmbProject.Enabled=$false
        $cmbRepo.Items.Clear(); $cmbRepo.Enabled=$false
        $cmbBranch.Items.Clear(); $cmbBranch.Enabled=$false
    } finally { $script:State.SuppressEvents = $false }
    [System.Windows.Forms.Application]::DoEvents()

    $azCtx = Get-AzContext
    $sh = [hashtable]::Synchronized(@{ Done=$false; Success=$false; Error=$null; Projects=@(); Org=$Org; AzCtx=$azCtx })

    $rs = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspace($Host)
    $rs.Open()
    $ps = [System.Management.Automation.PowerShell]::Create()
    $ps.Runspace = $rs
    [void]$ps.AddScript({
        param($SyncHash)
        try {
            Import-Module Az.Accounts -ErrorAction SilentlyContinue
            try { Set-AzContext $SyncHash.AzCtx -ErrorAction SilentlyContinue | Out-Null } catch {}
            $tokenObj = (Get-AzAccessToken -ResourceUrl '499b84ac-1321-427f-aa17-267ca6975798' -ErrorAction Stop).Token
            $token = if ($tokenObj -is [System.Security.SecureString]) {
                $b = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($tokenObj)
                try { [Runtime.InteropServices.Marshal]::PtrToStringBSTR($b) } finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($b) }
            } else { [string]$tokenObj }
            $resp = Invoke-RestMethod -Uri "https://dev.azure.com/$($SyncHash.Org)/_apis/projects?api-version=7.1&stateFilter=wellFormed" `
                -Headers @{ Authorization="Bearer $token"; Accept='application/json' } -ErrorAction Stop
            $SyncHash.Projects = @($resp.value | Sort-Object name | ForEach-Object { $_.name })
            $SyncHash.Success  = $true
        } catch { $SyncHash.Error=$_.Exception.Message; $SyncHash.Success=$false } finally { $SyncHash.Done=$true }
    }).AddArgument($sh)

    $ar = $ps.BeginInvoke()
    while (-not $sh.Done) { [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 80 }
    $ps.EndInvoke($ar); $ps.Dispose(); $rs.Close(); $rs.Dispose()

    $script:State.SuppressEvents = $true
    try {
        $cmbProject.Items.Clear()
        if ($sh.Success -and $sh.Projects.Count -gt 0) {
            [void]$cmbProject.Items.Add('-- Select a project --')
            foreach ($p in $sh.Projects) { [void]$cmbProject.Items.Add($p) }
            $cmbProject.SelectedIndex=0; $cmbProject.Enabled=$true
            Write-Log "Loaded $($sh.Projects.Count) project(s)." 'SUCCESS'
        } else {
            [void]$cmbProject.Items.Add('-- No projects found --'); $cmbProject.SelectedIndex=0
            Write-Log "Project load failed: $($sh.Error)" 'ERROR'
        }
    } finally { $script:State.SuppressEvents = $false }
    Update-ControlStates
}

function Invoke-LoadReposBackground {
    param([string]$Org,[string]$Project)
    $script:State.SuppressEvents = $true
    try {
        $cmbRepo.Items.Clear(); [void]$cmbRepo.Items.Add('Loading repos...'); $cmbRepo.SelectedIndex=0; $cmbRepo.Enabled=$false
        $cmbBranch.Items.Clear(); $cmbBranch.Enabled=$false
    } finally { $script:State.SuppressEvents = $false }
    [System.Windows.Forms.Application]::DoEvents()

    $azCtx = Get-AzContext
    $sh = [hashtable]::Synchronized(@{ Done=$false; Success=$false; Error=$null; Repos=@(); Org=$Org; Project=$Project; AzCtx=$azCtx })

    $rs = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspace($Host)
    $rs.Open()
    $ps = [System.Management.Automation.PowerShell]::Create()
    $ps.Runspace = $rs
    [void]$ps.AddScript({
        param($SyncHash)
        try {
            Import-Module Az.Accounts -ErrorAction SilentlyContinue
            try { Set-AzContext $SyncHash.AzCtx -ErrorAction SilentlyContinue | Out-Null } catch {}
            $tokenObj = (Get-AzAccessToken -ResourceUrl '499b84ac-1321-427f-aa17-267ca6975798' -ErrorAction Stop).Token
            $token = if ($tokenObj -is [System.Security.SecureString]) {
                $b = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($tokenObj)
                try { [Runtime.InteropServices.Marshal]::PtrToStringBSTR($b) } finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($b) }
            } else { [string]$tokenObj }
            $proj = [Uri]::EscapeDataString($SyncHash.Project)
            $resp = Invoke-RestMethod -Uri "https://dev.azure.com/$($SyncHash.Org)/$proj/_apis/git/repositories?api-version=7.1" `
                -Headers @{ Authorization="Bearer $token"; Accept='application/json' } -ErrorAction Stop
            $SyncHash.Repos   = @($resp.value | Sort-Object name | ForEach-Object { $_.name })
            $SyncHash.Success = $true
        } catch { $SyncHash.Error=$_.Exception.Message; $SyncHash.Success=$false } finally { $SyncHash.Done=$true }
    }).AddArgument($sh)

    $ar = $ps.BeginInvoke()
    while (-not $sh.Done) { [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 80 }
    $ps.EndInvoke($ar); $ps.Dispose(); $rs.Close(); $rs.Dispose()

    $script:State.SuppressEvents = $true
    try {
        $cmbRepo.Items.Clear()
        if ($sh.Success -and $sh.Repos.Count -gt 0) {
            [void]$cmbRepo.Items.Add('-- Select a repository --')
            foreach ($r in $sh.Repos) { [void]$cmbRepo.Items.Add($r) }
            $cmbRepo.SelectedIndex=0; $cmbRepo.Enabled=$true
            Write-Log "Loaded $($sh.Repos.Count) repo(s)." 'SUCCESS'
        } else {
            [void]$cmbRepo.Items.Add('-- No repos found --'); $cmbRepo.SelectedIndex=0
            Write-Log "Repo load failed: $($sh.Error)" 'ERROR'
        }
    } finally { $script:State.SuppressEvents = $false }
    Update-ControlStates
}

function Invoke-LoadBranchesBackground {
    param([string]$Org,[string]$Project,[string]$Repo)
    $script:State.SuppressEvents = $true
    try { $cmbBranch.Items.Clear(); [void]$cmbBranch.Items.Add('Loading branches...'); $cmbBranch.SelectedIndex=0; $cmbBranch.Enabled=$false } finally { $script:State.SuppressEvents=$false }
    [System.Windows.Forms.Application]::DoEvents()

    $azCtx = Get-AzContext
    $sh = [hashtable]::Synchronized(@{ Done=$false; Success=$false; Error=$null; Branches=@(); Org=$Org; Project=$Project; Repo=$Repo; AzCtx=$azCtx })

    $rs = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspace($Host)
    $rs.Open()
    $ps = [System.Management.Automation.PowerShell]::Create()
    $ps.Runspace = $rs
    [void]$ps.AddScript({
        param($SyncHash)
        try {
            Import-Module Az.Accounts -ErrorAction SilentlyContinue
            try { Set-AzContext $SyncHash.AzCtx -ErrorAction SilentlyContinue | Out-Null } catch {}
            $tokenObj = (Get-AzAccessToken -ResourceUrl '499b84ac-1321-427f-aa17-267ca6975798' -ErrorAction Stop).Token
            $token = if ($tokenObj -is [System.Security.SecureString]) {
                $b = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($tokenObj)
                try { [Runtime.InteropServices.Marshal]::PtrToStringBSTR($b) } finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($b) }
            } else { [string]$tokenObj }
            $proj = [Uri]::EscapeDataString($SyncHash.Project)
            $repo = [Uri]::EscapeDataString($SyncHash.Repo)
            $resp = Invoke-RestMethod `
                -Uri "https://dev.azure.com/$($SyncHash.Org)/$proj/_apis/git/repositories/$repo/refs?filter=heads/&api-version=7.1" `
                -Headers @{ Authorization="Bearer $token"; Accept='application/json' } -ErrorAction Stop
            $SyncHash.Branches = @($resp.value | Sort-Object name | ForEach-Object { $_.name -replace '^refs/heads/','' })
            $SyncHash.Success  = $true
        } catch { $SyncHash.Error=$_.Exception.Message; $SyncHash.Success=$false } finally { $SyncHash.Done=$true }
    }).AddArgument($sh)

    $ar = $ps.BeginInvoke()
    while (-not $sh.Done) { [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 80 }
    $ps.EndInvoke($ar); $ps.Dispose(); $rs.Close(); $rs.Dispose()

    $script:State.SuppressEvents = $true
    try {
        $cmbBranch.Items.Clear()
        if ($sh.Success -and $sh.Branches.Count -gt 0) {
            foreach ($b in $sh.Branches) { [void]$cmbBranch.Items.Add($b) }
            $pref = @('main','master','collaboration') | Where-Object { $cmbBranch.Items.Contains($_) } | Select-Object -First 1
            $cmbBranch.SelectedIndex = if ($pref) { $cmbBranch.Items.IndexOf($pref) } else { 0 }
            $cmbBranch.Enabled = $true
            Write-Log "Loaded $($sh.Branches.Count) branch(es).  Selected: $($cmbBranch.SelectedItem)" 'SUCCESS'
        } else {
            [void]$cmbBranch.Items.Add('-- No branches --'); $cmbBranch.SelectedIndex=0
            Write-Log "Branch load failed: $($sh.Error)" 'ERROR'
        }
    } finally { $script:State.SuppressEvents = $false }
    Update-ControlStates
}

# -----------------------------------------------------------------
# ADF resource loader
# -----------------------------------------------------------------
function Invoke-LoadAdfResources {
    $org     = [string]$cmbOrg.Text
    if ([string]::IsNullOrWhiteSpace($org)) { Show-Info 'Enter an Azure DevOps organization first.'; return }
    $project = [string]$cmbProject.SelectedItem
    $repo    = [string]$cmbRepo.SelectedItem
    $branch  = [string]$cmbBranch.SelectedItem

    if ($project -like '*--*' -or $repo -like '*--*' -or $branch -like '*--*') {
        Show-Info 'Please configure Org, Project, Repository, and Branch before loading.'
        return
    }

    $script:State.LoadingResources = $true
    Set-Busy $true
    Update-ControlStates
    Write-Log "Loading ADF resources from $org / $project / $repo @ $branch ..." 'INFO'

    try {
        # Fetch the ADO token on the MAIN THREAD where the Az session is active.
        # Passing it into the runspace avoids a Get-AzAccessToken hang in a fresh runspace.
        Write-Log 'Acquiring ADO token...' 'INFO'
        $adoToken = Get-AdoToken
        # Record the commit before scanning, so a push during the scan is noticed at commit time.
        $loadTip = Get-BranchTip -Org $org -Project $project -Repo $repo -Branch $branch -Token $adoToken
        Write-Log 'Token acquired. Starting background scan...' 'INFO'

        $sh = [hashtable]::Synchronized(@{
            Done = $false
            Success = $false
            Error = $null
            Org = $org
            Project = $project
            Repo = $repo
            Branch = $branch
            Token = $adoToken        # <-- pre-fetched, no Az module needed in runspace
            Triggers = @()
            Pipelines = @()
            Datasets = @()
            LinkedServices = @()
            OtherResources = @()
            Problems = [System.Collections.Generic.List[string]]::new()
            TriggerCount = 0
            PipelineCount = 0
            DatasetCount = 0
            LinkedServiceCount = 0
            ScopeWarnings = [System.Collections.Generic.List[string]]::new()
            Phase = 'scan'              # 'scan' (indeterminate) -> 'loading' (determinate) -> 'done'
            Processed = 0               # items downloaded so far (all types)
            Total = 0                   # total items to load (all types)
            CurrentType = ''            # triggers | pipelines | datasets | linked services
            CurrentItem = ''
        })

        $rs = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspace($Host)
        $rs.Open()
        $ps = [System.Management.Automation.PowerShell]::Create()
        $ps.Runspace = $rs
        [void]$ps.AddScript({
            param($syncHash)
            try {
                # Use the pre-fetched token -- no Az module or authentication needed here
                $token = $syncHash.Token
                $hdr = @{ Authorization = "Bearer $token"; Accept = 'application/json' }

                $proj = [uri]::EscapeDataString($syncHash.Project)
                $repo = [uri]::EscapeDataString($syncHash.Repo)
                $base = "https://dev.azure.com/$($syncHash.Org)/$proj/_apis/git/repositories/$repo"

                $allTriggers = New-Object 'System.Collections.Generic.List[object]'
                $allPipelines = New-Object 'System.Collections.Generic.List[object]'
                $allDatasets = New-Object 'System.Collections.Generic.List[object]'
                $allLinkedServices = New-Object 'System.Collections.Generic.List[string]'

                # All file paths are collected during a quick enumeration pass, then downloaded
                # in a single counted phase so the General-tab progress bar reflects the WHOLE
                # ADF load (triggers + pipelines + datasets + linked services).
                $triggerItemPaths  = New-Object 'System.Collections.Generic.List[string]'
                $pipelineItemPaths = New-Object 'System.Collections.Generic.List[string]'
                $datasetItemPaths  = New-Object 'System.Collections.Generic.List[string]'
                $lsItemPaths       = New-Object 'System.Collections.Generic.List[string]'
                $dataflowItemPaths = New-Object 'System.Collections.Generic.List[string]'
                $allOther          = New-Object 'System.Collections.Generic.List[object]'

                # Helper: download a repo file's raw text (BOM-stripped) from the current branch.
                function DownloadRaw([string]$filePath) {
                    $q  = @{ path=$filePath; 'api-version'='7.1'; download='true'; 'versionDescriptor.version'=$syncHash.Branch; 'versionDescriptor.versionType'='branch' }
                    $qs = ($q.GetEnumerator() | ForEach-Object { "{0}={1}" -f [uri]::EscapeDataString([string]$_.Key), [uri]::EscapeDataString([string]$_.Value) }) -join '&'
                    $bytes = (Invoke-WebRequest -Uri "$base/items?$qs" -Headers @{ Authorization = "Bearer $token" } -Method Get -ErrorAction Stop -UseBasicParsing -TimeoutSec 30).Content
                    if ($bytes -is [byte[]]) { $r = [System.Text.Encoding]::UTF8.GetString($bytes) } else { $r = [string]$bytes }
                    if ($r.Length -gt 0 -and [int][char]$r[0] -eq 0xFEFF) { $r = $r.Substring(1) }
                    return $r
                }

                # ---- Phase 1: enumerate file paths only (no downloads -- fast) ----
                foreach ($scope in @('/trigger','/pipeline','/dataset','/linkedService','/dataflow','/integrationRuntime','/adfcdc')) {
                    $query = @{
                        scopePath = $scope
                        recursionLevel = 'Full'
                        'api-version' = '7.1'
                        'versionDescriptor.version' = $syncHash.Branch
                        'versionDescriptor.versionType' = 'branch'
                    }
                    try {
                        do {
                            $qs = ($query.GetEnumerator() | ForEach-Object { "{0}={1}" -f [uri]::EscapeDataString([string]$_.Key), [uri]::EscapeDataString([string]$_.Value) }) -join '&'
                            $url = "$base/items?$qs"
                            $resp = Invoke-RestMethod -Uri $url -Headers $hdr -Method Get -ErrorAction Stop -TimeoutSec 60
                            foreach ($item in @($resp.value)) {
                                $isFolder = $false
                                if ($item.PSObject.Properties.Match('isFolder').Count -gt 0) { $isFolder = [bool]$item.isFolder }
                                elseif ($item.PSObject.Properties.Match('gitObjectType').Count -gt 0) { $isFolder = ([string]$item.gitObjectType -eq 'tree') }
                                if ($isFolder) { continue }
                                if     ($scope -eq '/trigger'       -and $item.path -match '^/?trigger/.+\.json$')       { [void]$triggerItemPaths.Add([string]$item.path) }
                                elseif ($scope -eq '/pipeline'      -and $item.path -match '^/?pipeline/.+\.json$')      { [void]$pipelineItemPaths.Add([string]$item.path) }
                                elseif ($scope -eq '/dataset'       -and $item.path -match '^/?dataset/.+\.json$')       { [void]$datasetItemPaths.Add([string]$item.path) }
                                elseif ($scope -eq '/linkedService' -and $item.path -match '^/?linkedService/.+\.json$') { [void]$lsItemPaths.Add([string]$item.path) }
                                elseif ($item.path -match '^/?(dataflow|integrationRuntime|adfcdc)/.+\.json$') { [void]$dataflowItemPaths.Add([string]$item.path) }
                            }
                            $cont = $null
                            try { $cont = $resp.'x-ms-continuationtoken' } catch {}
                            if ($cont) { $query['continuationToken'] = $cont }
                        } while ($cont)
                    } catch {
                        # A 404 only means this repo has no such folder. Anything else is a real gap.
                        $status = 0
                        try { $status = [int]$_.Exception.Response.StatusCode } catch {}
                        [void]$syncHash.ScopeWarnings.Add("Scope '$scope' scan failed (HTTP $status): $_")
                        if ($status -ne 404) { [void]$syncHash.Problems.Add("$scope (folder could not be listed)") }
                    }
                }

                # ---- Phase 2: download everything with whole-load progress reporting ----
                $syncHash.Total     = $triggerItemPaths.Count + $pipelineItemPaths.Count + $datasetItemPaths.Count + $lsItemPaths.Count + $dataflowItemPaths.Count
                $syncHash.Processed = 0
                $syncHash.Phase     = 'loading'
                $proc = 0

                # Triggers
                $syncHash.CurrentType = 'triggers'
                foreach ($tp in $triggerItemPaths) {
                    $name = [System.IO.Path]::GetFileNameWithoutExtension($tp)
                    $syncHash.CurrentItem = $name
                    $raw = ''; $json = $null
                    try {
                        $raw = DownloadRaw $tp
                        $json = $raw | ConvertFrom-Json
                        if ($json -is [System.Array] -and $json.Count -gt 0) { $json = $json[0] }
                    } catch { [void]$syncHash.ScopeWarnings.Add("Trigger '$name': could not download/parse -- $_"); [void]$syncHash.Problems.Add("Trigger '$name'") }
                    [void]$allTriggers.Add([pscustomobject]@{ Name=$name; Path=$tp; Raw=$raw; Json=$json })
                    $proc++; $syncHash.Processed = $proc
                }

                # Pipelines (folder + full body retained for the Orphan/Annotation/Concurrency tabs)
                $syncHash.CurrentType = 'pipelines'
                foreach ($pp in $pipelineItemPaths) {
                    $name = [System.IO.Path]::GetFileNameWithoutExtension($pp)
                    $syncHash.CurrentItem = $name
                    $plFolder = ''; $plRaw = ''; $plJson = $null
                    try {
                        $plRaw = DownloadRaw $pp
                        $plJson = $plRaw | ConvertFrom-Json
                        if ($plJson -is [System.Array] -and $plJson.Count -gt 0) { $plJson = $plJson[0] }
                        $folderProp = $null
                        try { $folderProp = $plJson.properties.folder } catch {}
                        if ($null -ne $folderProp) { try { $plFolder = [string]$folderProp.name } catch {} }
                    } catch { [void]$syncHash.ScopeWarnings.Add("Pipeline '$name': could not download/parse -- $_"); [void]$syncHash.Problems.Add("Pipeline '$name'") }
                    [void]$allPipelines.Add([pscustomobject]@{ Name=$name; Path=$pp; Folder=$plFolder; Raw=$plRaw; Json=$plJson })
                    $proc++; $syncHash.Processed = $proc
                }

                # Datasets
                $syncHash.CurrentType = 'datasets'
                foreach ($dp in $datasetItemPaths) {
                    $dsName = [System.IO.Path]::GetFileNameWithoutExtension($dp)
                    $syncHash.CurrentItem = $dsName
                    $dsRaw = ''; $dsJson = $null; $lsRef = ''
                    try {
                        $dsRaw = DownloadRaw $dp
                        $dsJson = $dsRaw | ConvertFrom-Json
                        if ($dsJson -is [System.Array] -and $dsJson.Count -gt 0) { $dsJson = $dsJson[0] }
                        try { $lsRef = [string]$dsJson.properties.linkedServiceName.referenceName } catch {}
                    } catch { [void]$syncHash.ScopeWarnings.Add("Dataset '$dsName': could not download/parse -- $_"); [void]$syncHash.Problems.Add("Dataset '$dsName'") }
                    [void]$allDatasets.Add([pscustomobject]@{ Name=$dsName; Path=$dp; Raw=$dsRaw; Json=$dsJson; LinkedService=$lsRef })
                    $proc++; $syncHash.Processed = $proc
                }

                # Data flows, integration runtimes and change data capture (only their references are needed, for the orphan scan)
                $syncHash.CurrentType = 'other resources'
                foreach ($fp in $dataflowItemPaths) {
                    $dfName = [System.IO.Path]::GetFileNameWithoutExtension($fp)
                    $syncHash.CurrentItem = $dfName
                    try { [void]$allOther.Add((DownloadRaw $fp | ConvertFrom-Json)) }
                    catch { [void]$syncHash.ScopeWarnings.Add("Resource '$dfName': could not download/parse -- $_"); [void]$syncHash.Problems.Add("Resource '$dfName'") }
                    $proc++; $syncHash.Processed = $proc
                }

                # Linked services. The body is read too, because one linked service can use another
                # (for example, a SQL connection that takes its password from a Key Vault connection).
                $syncHash.CurrentType = 'linked services'
                foreach ($lp in $lsItemPaths) {
                    $lsName = [System.IO.Path]::GetFileNameWithoutExtension($lp)
                    $syncHash.CurrentItem = $lsName
                    [void]$allLinkedServices.Add($lsName)
                    try { [void]$allOther.Add((DownloadRaw $lp | ConvertFrom-Json)) }
                    catch { [void]$syncHash.ScopeWarnings.Add("Linked service '$lsName': could not download/parse -- $_"); [void]$syncHash.Problems.Add("Linked service '$lsName'") }
                    $proc++; $syncHash.Processed = $proc
                }
                $syncHash.Phase = 'done'

                $syncHash.Triggers = $allTriggers.ToArray()
                $syncHash.Pipelines = $allPipelines.ToArray()
                $syncHash.Datasets = $allDatasets.ToArray()
                $syncHash.LinkedServices = $allLinkedServices.ToArray()
                $syncHash.OtherResources = $allOther.ToArray()
                $syncHash.TriggerCount = @($syncHash.Triggers).Count
                $syncHash.PipelineCount = @($syncHash.Pipelines).Count
                $syncHash.DatasetCount = @($syncHash.Datasets).Count
                $syncHash.LinkedServiceCount = @($syncHash.LinkedServices).Count
                $syncHash.Success = $true
            }
            catch {
                $syncHash.Error = $_
                $syncHash.Success = $false
            }
            finally {
                $syncHash.Done = $true
            }
        }).AddArgument($sh)

        # Show the progress bar (indeterminate until the pipeline-download phase begins)
        try {
            $script:pbLoad.Style = 'Marquee'; $script:pbLoad.MarqueeAnimationSpeed = 30
            $script:pbLoad.Visible = $true
            $script:lblLoadProgress.Visible = $true
            $script:lblLoadProgress.Text = 'Scanning repository...'
            $lblResourceSummary.Text = 'Loading...'
            $lblResourceSummary.ForeColor = [System.Drawing.Color]::FromArgb(60,60,60)
        } catch {}

        $async = $ps.BeginInvoke()
        while (-not $sh.Done) {
            try {
                if ([string]$sh.Phase -eq 'loading' -and [int]$sh.Total -gt 0) {
                    $tot = [int]$sh.Total
                    if ($script:pbLoad.Style -ne 'Continuous') { $script:pbLoad.Style = 'Continuous' }
                    if ($script:pbLoad.Maximum -ne $tot) { $script:pbLoad.Maximum = $tot }
                    $v = [int]$sh.Processed
                    if ($v -lt 0) { $v = 0 } elseif ($v -gt $tot) { $v = $tot }
                    $script:pbLoad.Value = $v
                    $pct = [int](100.0 * $v / $tot)
                    $script:lblLoadProgress.Text = "Loading $([string]$sh.CurrentType): $v / $tot  ($pct%)"
                }
                elseif ([string]$sh.Phase -eq 'scan') {
                    $script:lblLoadProgress.Text = 'Scanning repository...'
                }
            } catch {}
            [System.Windows.Forms.Application]::DoEvents()
            Start-Sleep -Milliseconds 120
        }
        $ps.EndInvoke($async)
        $ps.Dispose()
        $rs.Close()
        $rs.Dispose()

        if (-not $sh.Success) { throw $sh.Error }

        # Flush any per-scope diagnostics / warnings from the runspace
        foreach ($w in $sh.ScopeWarnings) { Write-Log $w 'DEBUG' }

        Write-Log ("Found {0} trigger file(s)." -f $sh.TriggerCount) 'INFO'
        Write-Log ("Found {0} pipeline file(s)." -f $sh.PipelineCount) 'INFO'
        Write-Log ("Found {0} dataset file(s)." -f $sh.DatasetCount) 'INFO'
        Write-Log ("Found {0} linked service file(s)." -f $sh.LinkedServiceCount) 'INFO'
        $script:State.Triggers = @($sh.Triggers)
        $script:State.Pipelines = @($sh.Pipelines)
        $script:State.Datasets = @($sh.Datasets)
        $script:State.LinkedServices = @($sh.LinkedServices)
        $script:State.OtherResources = @($sh.OtherResources)
        $script:State.LoadProblems   = @($sh.Problems)
        $script:State.LoadedTip      = $loadTip
        if ($script:State.LoadProblems.Count -gt 0) {
            Write-Log "Could not read $($script:State.LoadProblems.Count) item(s): $($script:State.LoadProblems -join '; ')" 'WARN'
        }
        Write-Log ("Loaded {0} trigger(s)." -f @($script:State.Triggers).Count) 'SUCCESS'
        Write-Log ("Loaded {0} pipeline(s)." -f @($script:State.Pipelines).Count) 'SUCCESS'
        Write-Log ("Loaded {0} dataset(s)." -f @($script:State.Datasets).Count) 'SUCCESS'
        Write-Log ("Loaded {0} linked service(s)." -f @($script:State.LinkedServices).Count) 'SUCCESS'

        $script:State.ResourcesLoaded = $true
        $lblResourceSummary.Text = "Triggers: $(@($script:State.Triggers).Count)   |   Pipelines: $(@($script:State.Pipelines).Count)   |   Datasets: $(@($script:State.Datasets).Count)   |   Linked Services: $(@($script:State.LinkedServices).Count)"
        $lblResourceSummary.ForeColor = [System.Drawing.Color]::FromArgb(22,163,74)
        Refresh-TriggerLists
        Refresh-MigrationLinkedServices
        Refresh-ExportPipelineTree
        Refresh-ExportTriggerList
        Refresh-ExportDatasetList
        Refresh-AnnotationTargets
        Refresh-ConcurrencyTree
        Refresh-OrphanScan
        Write-Log 'ADF resources loaded successfully.' 'SUCCESS'
    }
    catch {
        Write-DebugError -ErrorRecord $_ -Context 'LoadAdfResources'
        Show-Err "Failed to load ADF resources.`r`n$($_.Exception.Message)"
    }
    finally {
        try {
            $script:pbLoad.Visible = $false
            $script:pbLoad.Style   = 'Marquee'
            $script:lblLoadProgress.Visible = $false
        } catch {}
        $script:State.LoadingResources = $false
        Set-Busy $false
        Update-ControlStates
    }
}

function Invoke-RemovePipelinesFromTrigger {
    $org=$([string]$cmbOrg.Text); $proj=$([string]$cmbProject.SelectedItem)
    $repo=$([string]$cmbRepo.SelectedItem); $branch=$([string]$cmbBranch.SelectedItem)

    if ($lbxRemoveTrigger.SelectedIndex -lt 0) { Show-Info 'Select a trigger first.'; return }
    $trig = $script:State.Triggers | Where-Object { $_.Name -eq ([string]$lbxRemoveTrigger.SelectedItem) } | Select-Object -First 1

    # Final state = whatever is in the "On Trigger" list
    $finalList = @($lbxOnTrigger.Items | ForEach-Object { [string]$_ })

    # Compute what changed vs original
    $originalNames = Get-TriggerPipelineNames $trig
    $originalSet   = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($n in $originalNames) { [void]$originalSet.Add($n) }
    $finalSet = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($n in $finalList) { [void]$finalSet.Add($n) }

    $added   = @($finalList   | Where-Object { -not $originalSet.Contains($_) })
    $removed = @($originalNames | Where-Object { -not $finalSet.Contains($_) })

    if ($added.Count -eq 0 -and $removed.Count -eq 0) { Show-Info 'No changes -- the pipeline list is unchanged.'; return }

    $detail  = ''
    if ($removed.Count -gt 0) { $detail += "Removing ($($removed.Count)):  $($removed -join ', ')`r`n" }
    if ($added.Count   -gt 0) { $detail += "Adding   ($($added.Count)):   $($added   -join ', ')`r`n" }
    $detail += "Final list ($($finalList.Count) pipelines)"
    $previewChanges = @(@{ Path=$trig.Path; ChangeType='edit'; Detail=$detail })
    if (-not (Show-CommitPreview -OperationTitle "Update pipelines on trigger: $($trig.Name)" -Branch $branch -Changes $previewChanges)) { return }

    Set-Busy $true
    try {
        Set-StrictMode -Off
        $updated = $trig.Raw | ConvertFrom-Json
        if ($updated -is [System.Array] -and $updated.Count -gt 0) { $updated = $updated[0] }
        $isTumbling = ([string]$updated.properties.type -eq 'TumblingWindowTrigger')
        if ($isTumbling -and $finalList.Count -gt 1) { throw 'A Tumbling Window trigger can run only one pipeline.' }
        $existing = @(if ($isTumbling) { $updated.properties.pipeline } else { $updated.properties.pipelines }) | Where-Object { $null -ne $_ }
        # Keep existing entries that are in finalList, then add any brand-new ones
        $newList = [System.Collections.Generic.List[object]]::new()
        foreach ($p in $existing) { if ($finalList -contains $p.pipelineReference.referenceName) { [void]$newList.Add($p) } }
        $existingNames = @($existing | ForEach-Object { $_.pipelineReference.referenceName })
        foreach ($n in $finalList) {
            if ($existingNames -notcontains $n) {
                [void]$newList.Add([pscustomobject]@{ pipelineReference=[pscustomobject]@{ referenceName=$n; type='PipelineReference' }; parameters=[pscustomobject]@{} })
            }
        }
        if ($isTumbling) {
            $only = if ($newList.Count -gt 0) { $newList[0] } else { $null }
            $updated.properties | Add-Member -NotePropertyName 'pipeline' -NotePropertyValue $only -Force
        } else {
            $updated.properties | Add-Member -NotePropertyName 'pipelines' -NotePropertyValue $newList.ToArray() -Force
        }
        Set-StrictMode -Version 2.0
        $newJson  = $updated | ConvertTo-Json -Depth 100
        $token    = Get-AdoToken
        Invoke-AdoCommit -Org $org -Project $proj -Repo $repo -Branch $branch -Token $token `
            -Message "ADF Bulk Action: updated pipelines on trigger $($trig.Name) (added=$($added.Count) removed=$($removed.Count))" `
            -Changes @(@{ Path=$trig.Path; Content=$newJson; ChangeType='edit' })
        Write-Log "Committed: trigger '$($trig.Name)' updated (added=$($added.Count) removed=$($removed.Count))." 'SUCCESS'
        $trig.Raw=$newJson; $trig.Json=$updated
        Refresh-TriggerLists
        Show-Info "Done! Trigger '$($trig.Name)' committed to branch '$branch'.`r`nAdded: $($added.Count)   Removed: $($removed.Count)   Final: $($finalList.Count) pipeline(s)."
    } catch {
        Write-DebugError -ErrorRecord $_ -Context 'RemovePipelines'
        Show-Err "Operation failed:`r`n$($_.Exception.Message)"
    } finally { Set-Busy $false }
}

# Operation 2: Create & apply trigger
function Build-ScheduleTriggerJson {
    param([string]$Name,[array]$PipelineNames)
    $freq=$([string]$cmbSchedFreq.SelectedItem); $interval=[int]$nudSchedInterval.Value
    $startDt=$dtpSchedStart.Value.ToString('yyyy-MM-ddTHH:mm:ss'); $tz=$([string]$cmbSchedTz.SelectedItem)
    $z = if ($tz -eq 'UTC') { 'Z' } else { '' }   # ADF wants the Z suffix for UTC only
    $startDt += $z
    $recurrence = [ordered]@{ frequency=$freq; interval=$interval; startTime=$startDt; timeZone=$tz }
    if ($freq -eq 'Week') {
        $days = @()
        foreach ($chk in @($chkMon,$chkTue,$chkWed,$chkThu,$chkFri,$chkSat,$chkSun)) { if ($chk.Checked) { $days += $chk.Tag } }
        if ($days.Count -gt 0) { $recurrence['schedule'] = @{ weekDays=$days } }
    }
    if ($chkSchedEnd.Checked) { $recurrence['endTime'] = $dtpSchedEnd.Value.ToString('yyyy-MM-ddTHH:mm:ss') + $z }
    $pipelines = @(foreach ($n in $PipelineNames) { @{ pipelineReference=@{ referenceName=$n; type='PipelineReference' }; parameters=@{} } })
    return [ordered]@{
        name=$Name; properties=[ordered]@{ type='ScheduleTrigger'; pipelines=$pipelines; typeProperties=[ordered]@{ recurrence=$recurrence } }
    } | ConvertTo-Json -Depth 100
}

function Build-TumblingWindowJson {
    param([string]$Name,[array]$PipelineNames)
    $freq=[string]$cmbTWFreq.SelectedItem; $interval=[int]$nudTWInterval.Value
    $startDt=$dtpTWStart.Value.ToString('yyyy-MM-ddTHH:mm:ss') + 'Z'   # tumbling windows are always UTC
    $delay='{0:D2}:{1:D2}:{2:D2}' -f ([int]$nudDelayH.Value),([int]$nudDelayM.Value),([int]$nudDelayS.Value)
    $pipeline = if ($PipelineNames.Count -gt 0) { @{ pipelineReference=@{ referenceName=$PipelineNames[0]; type='PipelineReference' }; parameters=@{} } } else { $null }
    return [ordered]@{
        name=$Name
        properties=[ordered]@{
            type='TumblingWindowTrigger'; pipeline=$pipeline
            typeProperties=[ordered]@{
                frequency=$freq; interval=$interval; startTime=$startDt; delay=$delay
                maxConcurrency=[int]$nudTWMaxConc.Value
                retryPolicy=@{ intervalInSeconds=[int]$nudTWRetry.Value }
            }
        }
    } | ConvertTo-Json -Depth 100
}

function Build-BlobEventJson {
    param([string]$Name,[array]$PipelineNames)
    $scope=[string]$txtBlobScope.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($scope)) { throw 'Storage Account Resource ID is required.' }
    $events=@()
    if ($chkBlobCreated.Checked) { $events += 'Microsoft.Storage.BlobCreated' }
    if ($chkBlobDeleted.Checked) { $events += 'Microsoft.Storage.BlobDeleted' }
    if ($events.Count -eq 0) { throw 'Select at least one event (Created or Deleted).' }
    $pipelines=@(foreach ($n in $PipelineNames) { @{ pipelineReference=@{ referenceName=$n; type='PipelineReference' }; parameters=@{} } })
    return [ordered]@{
        name=$Name
        properties=[ordered]@{
            type='BlobEventsTrigger'; pipelines=$pipelines
            typeProperties=[ordered]@{
                blobPathBeginsWith=[string]$txtBlobBegins.Text.Trim()
                blobPathEndsWith=[string]$txtBlobEnds.Text.Trim()
                ignoreEmptyBlobs=$chkBlobIgnoreEmpty.Checked
                events=$events; scope=$scope
            }
        }
    } | ConvertTo-Json -Depth 100
}

function Invoke-CreateTrigger {
    $org=$([string]$cmbOrg.Text); $proj=$([string]$cmbProject.SelectedItem)
    $repo=$([string]$cmbRepo.SelectedItem); $branch=$([string]$cmbBranch.SelectedItem)
    $name=[string]$txtCreateName.Text.Trim(); $type=[string]$cmbCreateType.SelectedItem
    if ([string]::IsNullOrWhiteSpace($name))  { Show-Info 'Enter a trigger name.'; return }
    if ($name -match '[\\/:*?"<>|]')           { Show-Info 'Trigger name contains invalid characters.'; return }
    $selectedPipelines = @(for ($i=0;$i-lt$clbCreatePipelines.Items.Count;$i++) { if ($clbCreatePipelines.GetItemChecked($i)) { $clbCreatePipelines.Items[$i] } })
    if ($selectedPipelines.Count -eq 0 -and $type -ne 'Tumbling Window') { Show-Info 'Select at least one pipeline.'; return }
    if ($type -eq 'Tumbling Window' -and $selectedPipelines.Count -ne 1) { Show-Info 'Tumbling Window triggers support exactly one pipeline. Please select exactly one.'; return }
    $path = "/trigger/$name.json"
    $exists = $script:State.Triggers | Where-Object { $_.Name -eq $name }
    $changeType = if ($exists) { 'edit' } else { 'add' }

    # Build preview before generating JSON so user can cancel first
    $plList = ($selectedPipelines | Sort-Object) -join ', '
    $settingsDetail = switch ($type) {
        'Schedule' {
            $f = [string]$cmbSchedFreq.SelectedItem; $i = [int]$nudSchedInterval.Value
            $s = $dtpSchedStart.Value.ToString('yyyy-MM-dd HH:mm:ss'); $tz = [string]$cmbSchedTz.SelectedItem
            "Schedule:  Every $i $f(s)    Start: $s    Timezone: $tz"
        }
        'Tumbling Window' {
            $f = [string]$cmbTWFreq.SelectedItem; $i = [int]$nudTWInterval.Value
            $s = $dtpTWStart.Value.ToString('yyyy-MM-dd HH:mm:ss'); $mc = [int]$nudTWMaxConc.Value
            "Schedule:  Every $i $f(s)    Start: $s    Max Concurrency: $mc"
        }
        'Storage Event' {
            $events = @(); if ($chkBlobCreated.Checked) { $events += 'BlobCreated' }; if ($chkBlobDeleted.Checked) { $events += 'BlobDeleted' }
            "Events:  $($events -join ', ')    Path begins: $($txtBlobBegins.Text.Trim())"
        }
        default { '' }
    }
    $previewDetail = "Type:      $type`r`n$settingsDetail`r`nPipelines ($($selectedPipelines.Count)):  $plList"
    $previewChanges = @(@{ Path=$path; ChangeType=$changeType; Detail=$previewDetail })
    if (-not (Show-CommitPreview -OperationTitle "$(if($changeType -eq 'add'){'Create'}else{'Overwrite'}) $type trigger: $name" -Branch $branch -Changes $previewChanges)) { return }

    Set-Busy $true
    try {
        $json = switch ($type) {
            'Schedule'        { Build-ScheduleTriggerJson -Name $name -PipelineNames $selectedPipelines }
            'Tumbling Window' { Build-TumblingWindowJson  -Name $name -PipelineNames $selectedPipelines }
            'Storage Event'   { Build-BlobEventJson       -Name $name -PipelineNames $selectedPipelines }
            default           { throw "Unknown type: $type" }
        }
        $token = Get-AdoToken
        Invoke-AdoCommit -Org $org -Project $proj -Repo $repo -Branch $branch -Token $token `
            -Message "ADF Bulk Action: create $type trigger '$name' ($($selectedPipelines.Count) pipeline(s))" `
            -Changes @(@{ Path=$path; Content=$json; ChangeType=$changeType })
        Write-Log "Committed: $type trigger '$name' ($($selectedPipelines.Count) pipeline(s))." 'SUCCESS'
        $newObj=[pscustomobject]@{ Name=$name; Path=$path; Raw=$json; Json=($json|ConvertFrom-Json) }
        if ($exists) { $exists.Raw=$json; $exists.Json=$newObj.Json } else { $script:State.Triggers=@($script:State.Triggers)+$newObj }
        Refresh-TriggerLists
        Show-Info "Trigger '$name' created and committed to branch '$branch'."
    } catch { Write-DebugError -ErrorRecord $_ -Context 'CreateTrigger'; Show-Err "Create failed:`r`n$($_.Exception.Message)" }
    finally { Set-Busy $false }
}

# Schedule triggers keep their start time inside "recurrence", in the trigger's own time zone.
# Tumbling window triggers keep it at the top level, always in UTC. Event triggers have none.
function Set-TriggerStartTime {
    param($TriggerObject, [datetime]$StartUtc)
    Set-StrictMode -Off
    $tp = $TriggerObject.properties.typeProperties
    if ($null -eq $tp) { return }
    if ($null -ne $tp.recurrence) {
        $tz = [string]$tp.recurrence.timeZone
        if ([string]::IsNullOrWhiteSpace($tz) -or $tz -eq 'UTC') {
            $text = $StartUtc.ToString('yyyy-MM-ddTHH:mm:ssZ')
        } else {
            $text = [System.TimeZoneInfo]::ConvertTimeBySystemTimeZoneId([datetime]::SpecifyKind($StartUtc, 'Utc'), $tz).ToString('yyyy-MM-ddTHH:mm:ss')
        }
        $tp.recurrence | Add-Member -NotePropertyName 'startTime' -NotePropertyValue $text -Force
    }
    elseif ([string]$TriggerObject.properties.type -eq 'TumblingWindowTrigger') {
        $tp | Add-Member -NotePropertyName 'startTime' -NotePropertyValue $StartUtc.ToString('yyyy-MM-ddTHH:mm:ssZ') -Force
    }
}

# Copy edited files into memory only after the commit has gone through, so a failed
# commit never leaves the tool showing changes that were not saved.
function Set-CommittedState {
    param([System.Collections.Generic.List[hashtable]]$Pending)
    foreach ($p in $Pending) {
        $p.Target.Raw = $p.Raw; $p.Target.Json = $p.Json
        if ($p.ContainsKey('LinkedService')) { $p.Target.LinkedService = $p.LinkedService }
    }
}

# Operation 3: Clone trigger per pipeline
function Invoke-CloneTrigger {
    $org=$([string]$cmbOrg.Text); $proj=$([string]$cmbProject.SelectedItem)
    $repo=$([string]$cmbRepo.SelectedItem); $branch=$([string]$cmbBranch.SelectedItem)
    if ($lbxCloneTrigger.SelectedIndex -lt 0) { Show-Info 'Select a trigger to clone.'; return }
    $srcTrig = $script:State.Triggers | Where-Object { $_.Name -eq ([string]$lbxCloneTrigger.SelectedItem) } | Select-Object -First 1
    $targets = @(for ($i=0;$i-lt$clbClonePipelines.Items.Count;$i++) { if ($clbClonePipelines.GetItemChecked($i)) { $clbClonePipelines.Items[$i] } })
    if ($targets.Count -eq 0) { Show-Info 'Select at least one pipeline to clone for.'; return }
    $removeOrig = $chkCloneRemoveOriginal.Checked

    # Get source trigger details for the preview
    $srcType = Get-TriggerType $srcTrig
    $srcSched = ''; $srcDelay = ''; $srcMaxConc = ''; $srcRetryCount = ''; $srcRetryInt = ''
    Set-StrictMode -Off
    try {
        $jc = $srcTrig.Raw
        if ($jc -is [byte[]]) { $jc = [System.Text.Encoding]::UTF8.GetString($jc) }
        $jc = $jc | ConvertFrom-Json; if ($jc -is [System.Array]) { $jc = $jc[0] }
        $tp = $jc.properties.typeProperties
        if ($null -ne $tp.recurrence)  { $srcSched = "Every $($tp.recurrence.interval) $($tp.recurrence.frequency)(s)" }
        elseif ($null -ne $tp.frequency) { $srcSched = "Every $($tp.interval) $($tp.frequency)(s)" }
        $srcDelay      = if ($null -ne $tp.delay)          { [string]$tp.delay }          else { '00:00:00' }
        $srcMaxConc    = if ($null -ne $tp.maxConcurrency) { [string]$tp.maxConcurrency } else { '1' }
        $srcRetryCount = if ($null -ne $tp.retryPolicy -and $null -ne $tp.retryPolicy.count) { [string]$tp.retryPolicy.count } else { '0' }
        $srcRetryInt   = if ($null -ne $tp.retryPolicy -and $null -ne $tp.retryPolicy.intervalInSeconds) { [string]$tp.retryPolicy.intervalInSeconds } else { '30' }
    } catch {}
    Set-StrictMode -Version 2.0

    # startTime that will be written
    $previewStartTime = if ($chkCloneResetStart.Checked) {
        (Get-Date).ToUniversalTime().ToString('yyyy-MM-dd HH:mm:ss') + ' UTC  (NOW)'
    } else {
        $dtpCloneStart.Value.ToUniversalTime().ToString('yyyy-MM-dd HH:mm:ss') + ' UTC'
    }

    # Build preview -- show every new file that will be created
    $previewChanges = [System.Collections.Generic.List[hashtable]]::new()
    $cloneIds = @{}   # same names in the preview and in the commit
    foreach ($plName in $targets) {
        $previewGuid = ([guid]::NewGuid().ToString('N').Substring(0,8))
        $cloneIds[$plName] = $previewGuid
        [void]$previewChanges.Add(@{
            Path       = "/trigger/${plName}_${previewGuid}.json"
            ChangeType = 'add'
            Detail     = "Source:          $($srcTrig.Name)`r`nType:            $srcType`r`nSchedule:        $srcSched`r`nStart Time:      $previewStartTime`r`nDelay:           $srcDelay`r`nMax Concurrency: $srcMaxConc`r`nRetry Count:     $srcRetryCount`r`nRetry Interval:  ${srcRetryInt}s`r`nTarget pipeline: $plName"
        })
    }
    if ($removeOrig) {
        [void]$previewChanges.Add(@{
            Path       = $srcTrig.Path
            ChangeType = 'edit'
            Detail     = "Remove $($targets.Count) cloned pipeline(s) from original trigger"
        })
    }
    if (-not (Show-CommitPreview -OperationTitle "Bulk Clone: $($srcTrig.Name)  ($($targets.Count) clones)" -Branch $branch -Changes $previewChanges.ToArray())) { return }

    Set-Busy $true
    try {
        $token   = Get-AdoToken
        $changes = [System.Collections.Generic.List[hashtable]]::new()
        $newTrigs= [System.Collections.Generic.List[pscustomobject]]::new()
        $cloneNames=[System.Collections.Generic.List[string]]::new()
        foreach ($plName in $targets) {
            $guid8   = $cloneIds[$plName]
            $newName = "${plName}_${guid8}"
            $newPath = "/trigger/$newName.json"
            Set-StrictMode -Off
            $raw = $srcTrig.Raw
            if ($raw -is [byte[]]) { $raw = [System.Text.Encoding]::UTF8.GetString($raw) }
            $clone = $raw | ConvertFrom-Json
            if ($clone -is [System.Array] -and $clone.Count -gt 0) { $clone = $clone[0] }
            $clone.name = $newName

            # Build pipeline reference as PSCustomObject so ConvertTo-Json serialises it correctly
            $plRef = [pscustomobject]@{
                pipelineReference = [pscustomobject]@{ referenceName=$plName; type='PipelineReference' }
                parameters        = [pscustomobject]@{}
            }

            if ($clone.properties.type -eq 'TumblingWindowTrigger') {
                # Use Add-Member -Force so the property is definitely updated/created
                $clone.properties | Add-Member -NotePropertyName 'pipeline' -NotePropertyValue $plRef -Force
                # Remove plural 'pipelines' if present
                if ($clone.properties.PSObject.Properties.Match('pipelines').Count -gt 0) {
                    $clone.properties.PSObject.Properties.Remove('pipelines')
                }
            } else {
                $clone.properties | Add-Member -NotePropertyName 'pipelines' -NotePropertyValue @($plRef) -Force
            }

            # Set runtimeState to Started so ADF activates the trigger immediately on publish
            $clone.properties | Add-Member -NotePropertyName 'runtimeState' -NotePropertyValue 'Started' -Force

            # Set startTime: use NOW if checkbox is ticked, otherwise use the picker value
            $startUtc = if ($chkCloneResetStart.Checked) { (Get-Date).ToUniversalTime() } else { $dtpCloneStart.Value.ToUniversalTime() }
            Set-TriggerStartTime -TriggerObject $clone -StartUtc $startUtc

            Set-StrictMode -Version 2.0
            $cloneJson = $clone | ConvertTo-Json -Depth 100
            [void]$changes.Add(@{ Path=$newPath; Content=$cloneJson; ChangeType='add' })
            $newTrigs.Add([pscustomobject]@{ Name=$newName; Path=$newPath; Raw=$cloneJson; Json=$clone })
            [void]$cloneNames.Add($newName)
            Write-Log "  Prepared clone: $newName -> $plName" 'INFO'
        }
        if ($removeOrig) {
            $orig = $srcTrig.Raw | ConvertFrom-Json
            if ($orig -is [System.Array] -and $orig.Count -gt 0) { $orig = $orig[0] }
            Set-StrictMode -Off
            if ([string]$orig.properties.type -eq 'TumblingWindowTrigger') {
                if ($targets -contains $orig.properties.pipeline.pipelineReference.referenceName) {
                    $orig.properties | Add-Member -NotePropertyName 'pipeline' -NotePropertyValue $null -Force
                }
            } else {
                $keep = @(@($orig.properties.pipelines) | Where-Object { $null -ne $_ -and $targets -notcontains $_.pipelineReference.referenceName })
                $orig.properties | Add-Member -NotePropertyName 'pipelines' -NotePropertyValue $keep -Force
            }
            Set-StrictMode -Version 2.0
            $origJson = $orig | ConvertTo-Json -Depth 100
            [void]$changes.Add(@{ Path=$srcTrig.Path; Content=$origJson; ChangeType='edit' })
        }
        Invoke-AdoCommit -Org $org -Project $proj -Repo $repo -Branch $branch -Token $token `
            -Message "ADF Bulk Action: cloned '$($srcTrig.Name)' for $($targets.Count) pipeline(s)" `
            -Changes $changes.ToArray()
        Write-Log "Committed $($changes.Count) file change(s)." 'SUCCESS'
        foreach ($nt in $newTrigs) { $script:State.Triggers=@($script:State.Triggers)+$nt }
        if ($removeOrig) { $oc=$changes|Where-Object{$_.Path -eq $srcTrig.Path}; $srcTrig.Raw=$oc.Content; $srcTrig.Json=$oc.Content|ConvertFrom-Json }
        Refresh-TriggerLists
        $cloneList = ($cloneNames -join "`r`n")
        Show-Info "Cloned '$($srcTrig.Name)' for $($targets.Count) pipeline(s) and committed to '$branch'.`r`n`r`nNew trigger names:`r`n$cloneList"
    } catch { Write-DebugError -ErrorRecord $_ -Context 'CloneTrigger'; Show-Err "Clone failed:`r`n$($_.Exception.Message)" }
    finally { Set-Busy $false }
}

# -----------------------------------------------------------------
# Migration -- Data Source helpers
# -----------------------------------------------------------------
function Refresh-MigrationLinkedServices {
    $script:State.SuppressEvents = $true
    try {
        $sorted = @($script:State.LinkedServices | Sort-Object)
        $cmbMigSrcLS.Items.Clear()
        $cmbMigTgtLS.Items.Clear()
        [void]$cmbMigSrcLS.Items.Add('-- Select source linked service --')
        [void]$cmbMigTgtLS.Items.Add('-- Select target linked service --')
        foreach ($ls in $sorted) {
            [void]$cmbMigSrcLS.Items.Add($ls)
            [void]$cmbMigTgtLS.Items.Add($ls)
        }
        $cmbMigSrcLS.SelectedIndex = 0
        $cmbMigTgtLS.SelectedIndex = 0
        $cmbMigSrcLS.Enabled = ($sorted.Count -gt 0)
        $cmbMigTgtLS.Enabled = ($sorted.Count -gt 0)
    } finally { $script:State.SuppressEvents = $false }
    $clbMigDatasets.Items.Clear()
    $grpMigDatasets.Text = 'Datasets on Source Linked Service (0 found)'
}

function Update-MigrationDatasetList {
    $srcLS = [string]$cmbMigSrcLS.SelectedItem
    $clbMigDatasets.Items.Clear()
    if ($srcLS -like '*--*' -or [string]::IsNullOrWhiteSpace($srcLS)) {
        $grpMigDatasets.Text = 'Datasets on Source Linked Service (0 found)'
        return
    }
    $matching = @($script:State.Datasets | Where-Object { $_.LinkedService -eq $srcLS } | Sort-Object Name)
    $script:State.SuppressEvents = $true
    try {
        foreach ($ds in $matching) { [void]$clbMigDatasets.Items.Add($ds.Name, $false) }
    } finally { $script:State.SuppressEvents = $false }
    $grpMigDatasets.Text = "Datasets on '$srcLS' ($($matching.Count) found)"
}

function Invoke-MigrateDataSource {
    $org    = [string]$cmbOrg.Text
    $proj   = [string]$cmbProject.SelectedItem
    $repo   = [string]$cmbRepo.SelectedItem
    $branch = [string]$cmbBranch.SelectedItem

    $srcLS = [string]$cmbMigSrcLS.SelectedItem
    $tgtLS = [string]$cmbMigTgtLS.SelectedItem

    if ($srcLS -like '*--*' -or [string]::IsNullOrWhiteSpace($srcLS)) { Show-Info 'Select a source linked service.'; return }
    if ($tgtLS -like '*--*' -or [string]::IsNullOrWhiteSpace($tgtLS)) { Show-Info 'Select a target linked service.'; return }
    if ($srcLS -eq $tgtLS)                                             { Show-Info 'Source and target linked services must be different.'; return }

    $selected = @(for ($i = 0; $i -lt $clbMigDatasets.Items.Count; $i++) {
        if ($clbMigDatasets.GetItemChecked($i)) { [string]$clbMigDatasets.Items[$i] }
    })
    if ($selected.Count -eq 0) { Show-Info 'Select at least one dataset to migrate.'; return }

    $previewChanges = @(foreach ($dsName in $selected) {
        @{
            Path       = "/dataset/$dsName.json"
            ChangeType = 'edit'
            Detail     = "linkedServiceName: $srcLS  -->  $tgtLS"
        }
    })

    if (-not (Show-CommitPreview -OperationTitle "Migrate $($selected.Count) dataset(s):  $srcLS  -->  $tgtLS" -Branch $branch -Changes $previewChanges)) { return }

    Set-Busy $true
    try {
        $token   = Get-AdoToken
        $changes = [System.Collections.Generic.List[hashtable]]::new()
        $pending = [System.Collections.Generic.List[hashtable]]::new()

        foreach ($dsName in $selected) {
            $ds = $script:State.Datasets | Where-Object { $_.Name -eq $dsName } | Select-Object -First 1
            if ($null -eq $ds) { Write-Log "Dataset '$dsName' not found in state -- skipping." 'WARN'; continue }

            Set-StrictMode -Off
            $raw = $ds.Raw
            if ($raw -is [byte[]]) { $raw = [System.Text.Encoding]::UTF8.GetString($raw) }
            if ($raw.Length -gt 0 -and [int][char]$raw[0] -eq 0xFEFF) { $raw = $raw.Substring(1) }
            $dsJson = $raw | ConvertFrom-Json
            if ($dsJson -is [System.Array] -and $dsJson.Count -gt 0) { $dsJson = $dsJson[0] }
            $dsJson.properties.linkedServiceName | Add-Member -NotePropertyName 'referenceName' -NotePropertyValue $tgtLS -Force
            Set-StrictMode -Version 2.0

            $newJson = $dsJson | ConvertTo-Json -Depth 100
            [void]$changes.Add(@{ Path = $ds.Path; Content = $newJson; ChangeType = 'edit' })
            [void]$pending.Add(@{ Target=$ds; Raw=$newJson; Json=$dsJson; LinkedService=$tgtLS })
            Write-Log "Prepared dataset '$dsName': $srcLS -> $tgtLS" 'INFO'
        }

        if ($changes.Count -eq 0) { Show-Info 'No valid datasets to commit.'; return }

        Invoke-AdoCommit -Org $org -Project $proj -Repo $repo -Branch $branch -Token $token `
            -Message "ADF Bulk Action: migrated $($changes.Count) dataset(s) from '$srcLS' to '$tgtLS'" `
            -Changes $changes.ToArray()
        Set-CommittedState $pending

        Write-Log "Committed: $($changes.Count) dataset(s) migrated from '$srcLS' to '$tgtLS'." 'SUCCESS'
        Update-MigrationDatasetList
        Show-Info "Migrated $($changes.Count) dataset(s) from '$srcLS' to '$tgtLS' and committed to branch '$branch'."
    } catch {
        Write-DebugError -ErrorRecord $_ -Context 'MigrateDataSource'
        Show-Err "Migration failed:`r`n$($_.Exception.Message)"
    } finally { Set-Busy $false }
}

# -----------------------------------------------------------------
# UI state helpers
# -----------------------------------------------------------------
function Set-Busy {
    param([bool]$Busy)
    $script:State.Busy = $Busy
    try { $form.UseWaitCursor = $Busy } catch {}
    try {
        if ($Busy) { $ssiStatus.Text='Working...'; $ssiProgress.Style='Marquee' }
        else        { $ssiStatus.Text='Ready';      $ssiProgress.Style='Blocks'; $ssiProgress.Value=0 }
    } catch {}
    [System.Windows.Forms.Application]::DoEvents()
}

function Update-ControlStates {
    $loggedIn = $null -ne $script:State.Context
    $hasPrj   = $loggedIn -and $cmbProject.SelectedIndex -gt 0 -and ([string]$cmbProject.SelectedItem) -notlike '*--*' -and ([string]$cmbProject.SelectedItem) -notlike '*Loading*'
    $hasRepo  = $hasPrj   -and $cmbRepo.SelectedIndex   -gt 0 -and ([string]$cmbRepo.SelectedItem)    -notlike '*--*' -and ([string]$cmbRepo.SelectedItem)    -notlike '*Loading*'
    $hasBranch= $hasRepo  -and $cmbBranch.SelectedIndex -ge 0 -and ([string]$cmbBranch.SelectedItem)  -notlike '*--*' -and ([string]$cmbBranch.SelectedItem)  -notlike '*Loading*'
    $loaded   = $script:State.ResourcesLoaded
    $busy     = ($script:State.Busy -or $script:State.LoadingResources)
    try { $cmbOrg.Enabled             = $loggedIn -and (-not $busy) } catch {}
    try { $cmbProject.Enabled         = $loggedIn -and (-not $busy) } catch {}
    try { $cmbRepo.Enabled            = $hasPrj   -and (-not $busy) } catch {}
    try { $cmbBranch.Enabled          = $hasRepo  -and (-not $busy) } catch {}
    try { $btnLoadResources.Enabled   = $hasBranch -and (-not $busy) } catch {}
    try { $btnRemoveApply.Enabled     = $loaded -and (-not $busy) } catch {}
    try { $btnCreateTrigger.Enabled   = $loaded -and (-not $busy) } catch {}
    try { $btnClone.Enabled           = $loaded -and (-not $busy) } catch {}
    try { $cmbMigSrcLS.Enabled        = $loaded -and (-not $busy) } catch {}
    try { $cmbMigTgtLS.Enabled        = $loaded -and (-not $busy) } catch {}
    try { $btnMigrate.Enabled         = $loaded -and (-not $busy) } catch {}
    try { if ($null -ne $script:btnExport) { $script:btnExport.Enabled = $loaded -and (-not $busy) } } catch {}
    # Mass Start/Stop commit button is enabled only when there are affected triggers and not busy
    try {
        if ($null -ne $script:btnMassCommit) {
            $hasTriggers = ($null -ne $script:lbxAffectedTriggers -and $script:lbxAffectedTriggers.Items.Count -gt 0)
            $script:btnMassCommit.Enabled = $loaded -and (-not $busy) -and $hasTriggers
        }
    } catch {}
}

function Refresh-TriggerLists {
    $sorted  = @($script:State.Triggers  | Sort-Object Name)
    $plNames = @($script:State.Pipelines | Sort-Object Name | ForEach-Object { $_.Name })
    $script:State.SuppressEvents = $true
    try {
        $lbxRemoveTrigger.Items.Clear(); foreach ($t in $sorted) { [void]$lbxRemoveTrigger.Items.Add($t.Name) }
        $lbxOnTrigger.Items.Clear(); $lbxAvailable.Items.Clear()
        $lblOnTrigHdr.Text = 'On Trigger (0)'; $lblAvailHdr.Text = "Available ($($plNames.Count))"
        $clbCreatePipelines.Items.Clear(); foreach ($n in $plNames) { [void]$clbCreatePipelines.Items.Add($n,$false) }
        $lbxCloneTrigger.Items.Clear();  foreach ($t in $sorted) { [void]$lbxCloneTrigger.Items.Add($t.Name) }
        $clbClonePipelines.Items.Clear(); foreach ($n in $plNames) { [void]$clbClonePipelines.Items.Add($n,$false) }
        # Populate the "Load existing" dropdown on the Create tab
        $cmbLoadExisting.Items.Clear()
        [void]$cmbLoadExisting.Items.Add('-- new trigger --')
        foreach ($t in $sorted) { [void]$cmbLoadExisting.Items.Add($t.Name) }
        $cmbLoadExisting.SelectedIndex = 0
    } finally { $script:State.SuppressEvents = $false }
    # Refresh the Mass Start/Stop pipeline tree
    Refresh-MassStartStopPipelineTree
}

function Update-RemovePipelineList {
    if ($lbxRemoveTrigger.SelectedIndex -lt 0 -or [string]::IsNullOrWhiteSpace($lbxRemoveTrigger.SelectedItem)) { $lbxOnTrigger.Items.Clear(); $lbxAvailable.Items.Clear(); $lblRemoveTriggerType.Text=''; return }
    $trig = $script:State.Triggers | Where-Object { $_.Name -eq ([string]$lbxRemoveTrigger.SelectedItem) } | Select-Object -First 1
    if ($null -eq $trig) { $lbxOnTrigger.Items.Clear(); $lbxAvailable.Items.Clear(); $lblRemoveTriggerType.Text='Trigger not found.'; return }
    $pipelineNames = Get-TriggerPipelineNames $trig
    $onTrigger = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($n in $pipelineNames) { [void]$onTrigger.Add($n) }

    $script:State.SuppressEvents = $true
    try {
        $lbxOnTrigger.BeginUpdate(); $lbxOnTrigger.Items.Clear()
        $lbxAvailable.BeginUpdate(); $lbxAvailable.Items.Clear()
        foreach ($p in ($script:State.Pipelines | Sort-Object Name)) {
            if ($onTrigger.Contains($p.Name)) { [void]$lbxOnTrigger.Items.Add($p.Name) }
            else                               { [void]$lbxAvailable.Items.Add($p.Name) }
        }
        # Pipelines on trigger not found in loaded list (show them too)
        foreach ($name in ($onTrigger | Sort-Object)) {
            if (-not ($script:State.Pipelines | Where-Object { $_.Name -eq $name })) {
                [void]$lbxOnTrigger.Items.Add($name)
            }
        }
        $lbxOnTrigger.EndUpdate(); $lbxAvailable.EndUpdate()
        $lblOnTrigHdr.Text  = "On Trigger ($($lbxOnTrigger.Items.Count))"
        $lblAvailHdr.Text   = "Available ($($lbxAvailable.Items.Count))"
    } finally { $script:State.SuppressEvents = $false }

    Update-DeleteButtonState
    $typeStr = Get-TriggerType $trig
    $schedStr = ''
    Set-StrictMode -Off
    try {
        $j = $trig.Raw; if ($j -is [byte[]]) { $j = [System.Text.Encoding]::UTF8.GetString($j) }
        $j = $j | ConvertFrom-Json; if ($j -is [System.Array]) { $j = $j[0] }
        $tp = $j.properties.typeProperties
        if ($null -ne $tp.recurrence)  { $schedStr = "Every $($tp.recurrence.interval) $($tp.recurrence.frequency)(s)" }
        elseif ($null -ne $tp.frequency) { $schedStr = "Every $($tp.interval) $($tp.frequency)(s)" }
    } catch {}
    Set-StrictMode -Version 2.0
    $lblRemDetName.Text       = $trig.Name
    $lblRemoveTriggerType.Text= $typeStr
    $lblRemDetPipelines.Text  = "$($onTrigger.Count)"
    $lblRemDetSched.Text      = $schedStr
}

function Update-CloneSummary {
    if ($lbxCloneTrigger.SelectedIndex -lt 0 -or [string]::IsNullOrWhiteSpace($lbxCloneTrigger.SelectedItem)) { $lblCloneSummary.Text=''; return }
    $trig = $script:State.Triggers | Where-Object { $_.Name -eq ([string]$lbxCloneTrigger.SelectedItem) } | Select-Object -First 1
    if ($null -eq $trig) { $lblCloneSummary.Text='Trigger not found.'; return }
    $typeStr  = Get-TriggerType $trig
    $plNames  = Get-TriggerPipelineNames $trig
    $count    = $plNames.Count
    $freq     = ''
    Set-StrictMode -Off
    try {
        $j = $trig.Raw | ConvertFrom-Json
        if ($j -is [System.Array] -and $j.Count -gt 0) { $j = $j[0] }
        if ($null -ne $j -and $null -ne $j.properties -and $null -ne $j.properties.typeProperties) {
            $tp = $j.properties.typeProperties
            if ($null -ne $tp.recurrence)  { $freq = "Every $($tp.recurrence.interval) $($tp.recurrence.frequency)(s)" }
            elseif ($null -ne $tp.frequency) { $freq = "Every $($tp.interval) $($tp.frequency)(s)" }
        }
    } catch {}
    Set-StrictMode -Version 2.0
    $lblCloneDetName.Text      = $trig.Name
    $lblCloneSummary.Text      = $typeStr
    $lblCloneDetPipelines.Text = "$count"
    $lblCloneDetSched.Text     = $freq
}

function Show-CommitPreview {
    <#
    Shows a preview dialog of what will be committed to Git.
    Returns $true if user clicks Commit, $false if they cancel.

    $Changes = array of @{ Path; ChangeType ('add'|'edit'|'delete'); Detail (string) }
    #>
    param(
        [string]$OperationTitle,
        [string]$Branch,
        [array]$Changes
    )

    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text            = 'Review Changes Before Commit'
    $dlg.Size            = New-Object System.Drawing.Size(780, 520)
    $dlg.MinimumSize     = New-Object System.Drawing.Size(600, 400)
    $dlg.StartPosition   = 'CenterParent'
    $dlg.FormBorderStyle = 'Sizable'

    # --- Build all controls first, then add in correct Dock order ---

    # Header (no Dock -- explicit position set in Load)
    $pnlDlgHeader = New-Object System.Windows.Forms.Panel
    $pnlDlgHeader.Height = 60
    $lblDlgOp = New-Object System.Windows.Forms.Label
    $lblDlgOp.Text = $OperationTitle
    $lblDlgOp.Font = New-Object System.Drawing.Font('Segoe UI',11,[System.Drawing.FontStyle]::Bold)
    $lblDlgOp.Location = New-Object System.Drawing.Point(8,6); $lblDlgOp.AutoSize = $true
    $lblDlgBranch = New-Object System.Windows.Forms.Label
    $lblDlgBranch.Text = "Target branch:  $Branch   |   $($Changes.Count) file change(s)"
    $lblDlgBranch.Font = New-Object System.Drawing.Font('Segoe UI',9)
    $lblDlgBranch.ForeColor = [System.Drawing.Color]::FromArgb(80,80,80)
    $lblDlgBranch.Location = New-Object System.Drawing.Point(8,32); $lblDlgBranch.AutoSize = $true
    $pnlDlgHeader.Controls.AddRange(@($lblDlgOp,$lblDlgBranch))

    # Button bar (no Dock -- explicit position set in Load)
    $pnlDlgBtns = New-Object System.Windows.Forms.Panel
    $pnlDlgBtns.Height = 48
    $pnlDlgBtns.BackColor = [System.Drawing.SystemColors]::Control
    $btnDoCommit = New-Object System.Windows.Forms.Button
    $btnDoCommit.Text = 'Commit to Git'; $btnDoCommit.Size = New-Object System.Drawing.Size(140,32)
    $btnDoCommit.Location = New-Object System.Drawing.Point(8,8)
    $btnDoCommit.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $btnDoCommit.BackColor = [System.Drawing.Color]::FromArgb(22,163,74); $btnDoCommit.ForeColor = [System.Drawing.Color]::White
    $btnDoCommit.FlatStyle = 'Flat'; $btnDoCommit.FlatAppearance.BorderSize = 0
    $btnDoCommit.Font = New-Object System.Drawing.Font('Segoe UI',9)
    $btnDlgCancel = New-Object System.Windows.Forms.Button
    $btnDlgCancel.Text = 'Cancel'; $btnDlgCancel.Size = New-Object System.Drawing.Size(90,32)
    $btnDlgCancel.Location = New-Object System.Drawing.Point(156,8)
    $btnDlgCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $btnDlgCancel.FlatStyle = 'Flat'
    $pnlDlgBtns.Controls.AddRange(@($btnDoCommit,$btnDlgCancel))
    $dlg.AcceptButton = $btnDoCommit; $dlg.CancelButton = $btnDlgCancel

    # Change list -- no Dock, explicit position + Anchor so layout is unambiguous
    $rtbChanges = New-Object System.Windows.Forms.RichTextBox
    $rtbChanges.ReadOnly    = $true
    $rtbChanges.Font        = New-Object System.Drawing.Font('Consolas',9)
    $rtbChanges.BorderStyle = 'None'
    $rtbChanges.BackColor   = [System.Drawing.Color]::White
    $rtbChanges.ScrollBars  = 'Vertical'
    # Position set in Load event once ClientSize is known
    $dlg.Add_Load({
        $pnlDlgHeader.Location = New-Object System.Drawing.Point(0, 0)
        $pnlDlgHeader.Size     = New-Object System.Drawing.Size($dlg.ClientSize.Width, 60)
        $pnlDlgHeader.Anchor   = 'Top,Left,Right'
        $pnlDlgBtns.Location   = New-Object System.Drawing.Point(0, ($dlg.ClientSize.Height - 48))
        $pnlDlgBtns.Size       = New-Object System.Drawing.Size($dlg.ClientSize.Width, 48)
        $pnlDlgBtns.Anchor     = 'Bottom,Left,Right'
        $rtbChanges.Location   = New-Object System.Drawing.Point(4, 62)
        $rtbChanges.Size       = New-Object System.Drawing.Size(($dlg.ClientSize.Width - 8), ($dlg.ClientSize.Height - 62 - 50))
        $rtbChanges.Anchor     = 'Top,Bottom,Left,Right'
    })

    $dlg.Controls.AddRange(@($pnlDlgHeader, $pnlDlgBtns, $rtbChanges))

    # Build text -- use bracket notation for hashtable keys (safe under Set-StrictMode)
    Set-StrictMode -Off
    $sb = [System.Text.StringBuilder]::new()
    foreach ($c in $Changes) {
        $ct  = [string]$c['ChangeType']
        $pth = [string]$c['Path']
        $det = [string]$c['Detail']
        $tag = switch ($ct) { 'add'{'[ADD]   '} 'edit'{'[EDIT]  '} 'delete'{'[DELETE]'} default{'[?]     '} }
        [void]$sb.AppendLine("$tag  $pth")
        if (-not [string]::IsNullOrWhiteSpace($det)) {
            foreach ($line in ($det -split "`r?`n")) {
                if (-not [string]::IsNullOrWhiteSpace($line)) {
                    [void]$sb.AppendLine("           $line")
                }
            }
        }
        [void]$sb.AppendLine('')
    }
    Set-StrictMode -Version 2.0
    $rtbChanges.Text = $sb.ToString()

    $result = $dlg.ShowDialog()
    $dlg.Dispose()
    return ($result -eq [System.Windows.Forms.DialogResult]::OK)
}

function Get-TriggerPipelineNames {
    param($Trig)
    $names = [System.Collections.Generic.List[string]]::new()
    if ($null -eq $Trig) { return ,$names }
    Set-StrictMode -Off
    try {
        $raw = $Trig.Raw
        # PS5 + UseBasicParsing + octet-stream returns byte[] instead of string -- decode it
        if ($raw -is [byte[]]) { $raw = [System.Text.Encoding]::UTF8.GetString($raw) }
        # Strip UTF-8 BOM if present
        if ($raw.Length -gt 0 -and [int][char]$raw[0] -eq 0xFEFF) { $raw = $raw.Substring(1) }
        $j = $raw | ConvertFrom-Json
        if ($j -is [System.Array] -and $j.Count -gt 0) { $j = $j[0] }
        if ($null -ne $j -and $null -ne $j.properties) {
            if ($null -ne $j.properties.pipelines) {
                foreach ($p in @($j.properties.pipelines)) {
                    if ($null -ne $p -and $null -ne $p.pipelineReference) {
                        $n = [string]$p.pipelineReference.referenceName
                        if ($n -ne '') { [void]$names.Add($n) }
                    }
                }
            }
            if ($null -ne $j.properties.pipeline -and $null -ne $j.properties.pipeline.pipelineReference) {
                $n = [string]$j.properties.pipeline.pipelineReference.referenceName
                if ($n -ne '') { [void]$names.Add($n) }
            }
        }
    } catch {}
    Set-StrictMode -Version 2.0
    return ,$names
}

function Get-TriggerType {
    param($Trig)
    if ($null -eq $Trig -or $null -eq $Trig.Raw) { return '' }
    Set-StrictMode -Off
    try {
        $raw = $Trig.Raw
        if ($raw -is [byte[]]) { $raw = [System.Text.Encoding]::UTF8.GetString($raw) }
        if ($raw.Length -gt 0 -and [int][char]$raw[0] -eq 0xFEFF) { $raw = $raw.Substring(1) }
        $j = $raw | ConvertFrom-Json
        if ($j -is [System.Array] -and $j.Count -gt 0) { $j = $j[0] }
        if ($null -ne $j -and $null -ne $j.properties) { return [string]$j.properties.type }
    } catch {}
    Set-StrictMode -Version 2.0
    return ''
}

function Update-DeleteButtonState {
    # Delete is only allowed when On Trigger list is fully empty (safety gate)
    try {
        $btnDeleteTrigger.Enabled = ($lbxRemoveTrigger.SelectedIndex -ge 0 -and $lbxOnTrigger.Items.Count -eq 0)
    } catch {}
}

function Invoke-DeleteTrigger {
    if ($lbxRemoveTrigger.SelectedIndex -lt 0) { return }
    $trig = $script:State.Triggers | Where-Object { $_.Name -eq ([string]$lbxRemoveTrigger.SelectedItem) } | Select-Object -First 1
    if ($null -eq $trig) { return }

    if ($lbxOnTrigger.Items.Count -gt 0) {
        Show-Info "Remove all pipelines from the trigger first before deleting it."
        return
    }

    $org    = [string]$cmbOrg.Text
    $proj   = [string]$cmbProject.SelectedItem
    $repo   = [string]$cmbRepo.SelectedItem
    $branch = [string]$cmbBranch.SelectedItem

    $previewChanges = @(@{
        Path       = $trig.Path
        ChangeType = 'delete'
        Detail     = "Permanently deletes this trigger file from the repository.`r`nThis cannot be undone without restoring from Git history."
    })
    if (-not (Show-CommitPreview -OperationTitle "DELETE trigger: $($trig.Name)" -Branch $branch -Changes $previewChanges)) { return }

    Set-Busy $true
    try {
        $token = Get-AdoToken
        Invoke-AdoCommit -Org $org -Project $proj -Repo $repo -Branch $branch -Token $token `
            -Message "ADF Bulk Action: deleted trigger $($trig.Name)" `
            -Changes @(@{ Path=$trig.Path; ChangeType='delete'; Content='' })
        Write-Log "Committed: deleted trigger '$($trig.Name)'." 'SUCCESS'
        # Remove from in-memory state
        $script:State.Triggers = @($script:State.Triggers | Where-Object { $_.Name -ne $trig.Name })
        Refresh-TriggerLists
        $lbxOnTrigger.Items.Clear(); $lbxAvailable.Items.Clear()
        $lblOnTrigHdr.Text='On Trigger (0)'; $lblAvailHdr.Text='Available (0)'
        $lblRemoveTriggerType.Text=''; $lblRemDetName.Text=''; $lblRemoveTriggerType.Text=''
        Update-DeleteButtonState
        Show-Info "Trigger '$($trig.Name)' deleted and committed to branch '$branch'."
    } catch {
        Write-DebugError -ErrorRecord $_ -Context 'DeleteTrigger'
        Show-Err "Delete failed:`r`n$($_.Exception.Message)"
    } finally { Set-Busy $false }
}

function Update-TriggerTypePanel {
    $type = [string]$cmbCreateType.SelectedItem
    $pnlSchedule.Visible      = ($type -eq 'Schedule')
    $pnlTumblingWindow.Visible = ($type -eq 'Tumbling Window')
    $pnlBlobEvent.Visible      = ($type -eq 'Storage Event')
}

# -----------------------------------------------------------------
# Mass Start/Stop helpers
# -----------------------------------------------------------------

function Save-MassStartStopHistory {
    param([array]$History)
    try {
        $History | ConvertTo-Json -Depth 10 | Set-Content -Path $script:MassStartStopHistoryFile -Encoding UTF8 -Force
    } catch { Write-Log "Could not save Mass Start/Stop history: $_" 'WARN' }
}

function Load-MassStartStopHistory {
    if (-not (Test-Path $script:MassStartStopHistoryFile)) { return @() }
    try {
        $raw = Get-Content -Path $script:MassStartStopHistoryFile -Raw -Encoding UTF8
        if ([string]::IsNullOrWhiteSpace($raw)) { return @() }
        $arr = $raw | ConvertFrom-Json
        if ($null -eq $arr) { return @() }
        if ($arr -isnot [array]) { return @($arr) }
        return $arr
    } catch { Write-Log "Could not load Mass Start/Stop history: $_" 'WARN'; return @() }
}

function Get-PipelineFolderParts {
    param([string]$Path)
    # Path: /pipeline/[FolderA/[FolderB/]]PipelineName.json
    # Use , prefix to force array return -- prevents PS unwrapping single-element arrays to scalars
    $rel = $Path -replace '^/?pipeline/', '' -replace '\.json$', ''
    return ,($rel -split '/')
}

function Refresh-MassStartStopPipelineTree {
    if ($null -eq $script:tvMassPipelines) { return }
    $script:State.SuppressEvents = $true
    try {
        $script:tvMassPipelines.BeginUpdate()
        $script:tvMassPipelines.Nodes.Clear()

        # folderDict maps full folder path (e.g. "Sales/Prod") to its TreeNode
        $folderDict = [System.Collections.Generic.Dictionary[string, System.Windows.Forms.TreeNode]]::new([StringComparer]::OrdinalIgnoreCase)

        # Sort by folder then name so folders appear grouped
        $sorted = @($script:State.Pipelines | Sort-Object { [string]$_.Folder }, Name)

        foreach ($pl in $sorted) {
            $plName    = $pl.Name
            $folderStr = ''
            try { $folderStr = [string]$pl.Folder } catch {}  # Folder property may be absent in old loads

            if ([string]::IsNullOrWhiteSpace($folderStr)) {
                # Root-level pipeline (no ADF folder)
                $n     = New-Object System.Windows.Forms.TreeNode($plName)
                $n.Tag = $plName
                [void]$script:tvMassPipelines.Nodes.Add($n)
            } else {
                # ADF folder can be nested, e.g. "Sales/Prod" -- split on /
                $folderParts      = $folderStr -split '/'
                $parentCollection = $script:tvMassPipelines.Nodes
                $pathSoFar        = ''
                foreach ($fp in $folderParts) {
                    $pathSoFar = if ($pathSoFar) { "$pathSoFar/$fp" } else { $fp }
                    if (-not $folderDict.ContainsKey($pathSoFar)) {
                        $fn           = New-Object System.Windows.Forms.TreeNode($fp)
                        $fn.Tag       = "__FOLDER__:$pathSoFar"
                        $fn.NodeFont  = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
                        $fn.ForeColor = [System.Drawing.Color]::FromArgb(64, 64, 64)
                        [void]$parentCollection.Add($fn)
                        $folderDict[$pathSoFar] = $fn
                    }
                    $parentCollection = $folderDict[$pathSoFar].Nodes
                }
                $n     = New-Object System.Windows.Forms.TreeNode($plName)
                $n.Tag = $plName
                [void]$parentCollection.Add($n)
            }
        }

        $script:tvMassPipelines.EndUpdate()
        # Expand top-level nodes only -- ExpandAll() with CheckBoxes=true freezes on large trees
        foreach ($n in $script:tvMassPipelines.Nodes) { $n.Expand() }
    } finally {
        $script:State.SuppressEvents = $false
    }
    [System.Windows.Forms.Application]::DoEvents()
    Update-AffectedTriggersList
}

function Get-CheckedPipelineNames {
    $names = [System.Collections.Generic.List[string]]::new()
    $stack = [System.Collections.Generic.Stack[System.Windows.Forms.TreeNode]]::new()
    foreach ($n in $script:tvMassPipelines.Nodes) { $stack.Push($n) }
    while ($stack.Count -gt 0) {
        $n = $stack.Pop()
        $tag = [string]$n.Tag
        if (-not $tag.StartsWith('__FOLDER__')) {
            if ($n.Checked) { [void]$names.Add($tag) }
        }
        foreach ($child in $n.Nodes) { $stack.Push($child) }
    }
    # Return the list WITHOUT , prefix so PS enumerates it into the pipeline.
    # Callers wrap in @() to collect into a true array (handles empty/scalar safely).
    return $names
}

function Set-TreeNodeCheckedRecursive {
    param($Node, [bool]$Checked)
    $Node.Checked = $Checked
    foreach ($child in $Node.Nodes) { Set-TreeNodeCheckedRecursive $child $Checked }
}

# -----------------------------------------------------------------
# Export tab -- populate helpers
# -----------------------------------------------------------------
function Refresh-ExportPipelineTree {
    if ($null -eq $script:tvExportPipelines) { return }
    $script:State.SuppressEvents = $true
    try {
        $script:tvExportPipelines.BeginUpdate()
        $script:tvExportPipelines.Nodes.Clear()
        $folderDict = [System.Collections.Generic.Dictionary[string, System.Windows.Forms.TreeNode]]::new([StringComparer]::OrdinalIgnoreCase)
        $sorted = @($script:State.Pipelines | Sort-Object { [string]$_.Folder }, Name)
        foreach ($pl in $sorted) {
            $plName    = $pl.Name
            $folderStr = ''
            try { $folderStr = [string]$pl.Folder } catch {}
            if ([string]::IsNullOrWhiteSpace($folderStr)) {
                $n = New-Object System.Windows.Forms.TreeNode($plName); $n.Tag = $plName
                [void]$script:tvExportPipelines.Nodes.Add($n)
            } else {
                $folderParts = $folderStr -split '/'; $parentCollection = $script:tvExportPipelines.Nodes; $pathSoFar = ''
                foreach ($fp in $folderParts) {
                    $pathSoFar = if ($pathSoFar) { "$pathSoFar/$fp" } else { $fp }
                    if (-not $folderDict.ContainsKey($pathSoFar)) {
                        $fn = New-Object System.Windows.Forms.TreeNode($fp)
                        $fn.Tag = "__FOLDER__:$pathSoFar"
                        $fn.NodeFont  = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
                        $fn.ForeColor = [System.Drawing.Color]::FromArgb(64, 64, 64)
                        [void]$parentCollection.Add($fn); $folderDict[$pathSoFar] = $fn
                    }
                    $parentCollection = $folderDict[$pathSoFar].Nodes
                }
                $n = New-Object System.Windows.Forms.TreeNode($plName); $n.Tag = $plName
                [void]$parentCollection.Add($n)
            }
        }
        $script:tvExportPipelines.EndUpdate()
        foreach ($n in $script:tvExportPipelines.Nodes) { $n.Expand() }
    } finally { $script:State.SuppressEvents = $false }
    [System.Windows.Forms.Application]::DoEvents()
}

function Refresh-ExportTriggerList {
    if ($null -eq $script:clbExportTriggers) { return }
    $script:clbExportTriggers.Items.Clear()
    foreach ($t in ($script:State.Triggers | Sort-Object Name)) { [void]$script:clbExportTriggers.Items.Add($t.Name, $false) }
}

function Refresh-ExportDatasetList {
    if ($null -eq $script:clbExportDatasets) { return }
    $script:clbExportDatasets.Items.Clear()
    foreach ($d in ($script:State.Datasets | Sort-Object Name)) { [void]$script:clbExportDatasets.Items.Add($d.Name, $false) }
}

function Get-ExportCheckedPipelineNames {
    $names = [System.Collections.Generic.List[string]]::new()
    $stack = [System.Collections.Generic.Stack[System.Windows.Forms.TreeNode]]::new()
    foreach ($n in $script:tvExportPipelines.Nodes) { $stack.Push($n) }
    while ($stack.Count -gt 0) {
        $n = $stack.Pop(); $tag = [string]$n.Tag
        if (-not $tag.StartsWith('__FOLDER__')) { if ($n.Checked) { [void]$names.Add($tag) } }
        foreach ($child in $n.Nodes) { $stack.Push($child) }
    }
    return $names
}

function Invoke-ExportAdfResources {
    $selectedPipelines = @(Get-ExportCheckedPipelineNames)
    $selectedTriggers  = @(for ($i = 0; $i -lt $script:clbExportTriggers.Items.Count; $i++) { if ($script:clbExportTriggers.GetItemChecked($i)) { [string]$script:clbExportTriggers.Items[$i] } })
    $selectedDatasets  = @(for ($i = 0; $i -lt $script:clbExportDatasets.Items.Count; $i++) { if ($script:clbExportDatasets.GetItemChecked($i)) { [string]$script:clbExportDatasets.Items[$i] } })

    if ($selectedPipelines.Count -eq 0 -and $selectedTriggers.Count -eq 0 -and $selectedDatasets.Count -eq 0) {
        Show-Info 'Select at least one pipeline, trigger, or dataset to export.'; return
    }

    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    $dlg.Description = 'Select the directory where exported JSON files will be saved'
    $dlg.ShowNewFolderButton = $true
    if ($dlg.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { return }
    $exportDir = $dlg.SelectedPath

    Set-Busy $true
    $script:lblExportStatus.Text = 'Exporting...'
    [System.Windows.Forms.Application]::DoEvents()
    $exportedCount = 0

    try {
        $org    = [string]$cmbOrg.Text
        $proj   = [string]$cmbProject.SelectedItem
        $repo   = [string]$cmbRepo.SelectedItem
        $branch = [string]$cmbBranch.SelectedItem
        $token  = Get-AdoToken

        # --- Pipelines (re-download from ADO) ---
        foreach ($plName in $selectedPipelines) {
            $pl = $script:State.Pipelines | Where-Object { $_.Name -eq $plName } | Select-Object -First 1
            if ($null -eq $pl) { Write-Log "Export: pipeline '$plName' not found in state, skipping." 'WARN'; continue }
            Write-Log "Exporting pipeline: $plName" 'INFO'
            $raw = Get-AdoFileRaw -Org $org -Project $proj -Repo $repo -Token $token -Path $pl.Path -Branch $branch
            if ($raw -is [byte[]]) { $raw = [System.Text.Encoding]::UTF8.GetString($raw) }
            $folderStr = ''
            try { $folderStr = [string]$pl.Folder } catch {}
            if ([string]::IsNullOrWhiteSpace($folderStr)) {
                $outPath = Join-Path (Join-Path $exportDir 'pipeline') "$plName.json"
            } else {
                $subPath = $folderStr -replace '/', [System.IO.Path]::DirectorySeparatorChar
                $outPath = Join-Path (Join-Path (Join-Path $exportDir 'pipeline') $subPath) "$plName.json"
            }
            $null = New-Item -ItemType Directory -Force -Path ([System.IO.Path]::GetDirectoryName($outPath))
            [System.IO.File]::WriteAllText($outPath, $raw, [System.Text.Encoding]::UTF8)
            $exportedCount++
        }

        # --- Triggers (use cached Raw) ---
        foreach ($trigName in $selectedTriggers) {
            $trig = $script:State.Triggers | Where-Object { $_.Name -eq $trigName } | Select-Object -First 1
            if ($null -eq $trig) { Write-Log "Export: trigger '$trigName' not found in state, skipping." 'WARN'; continue }
            Write-Log "Exporting trigger: $trigName" 'INFO'
            $outPath = Join-Path (Join-Path $exportDir 'trigger') "$trigName.json"
            $null = New-Item -ItemType Directory -Force -Path ([System.IO.Path]::GetDirectoryName($outPath))
            [System.IO.File]::WriteAllText($outPath, $trig.Raw, [System.Text.Encoding]::UTF8)
            $exportedCount++
        }

        # --- Datasets (use cached Raw) ---
        foreach ($dsName in $selectedDatasets) {
            $ds = $script:State.Datasets | Where-Object { $_.Name -eq $dsName } | Select-Object -First 1
            if ($null -eq $ds) { Write-Log "Export: dataset '$dsName' not found in state, skipping." 'WARN'; continue }
            Write-Log "Exporting dataset: $dsName" 'INFO'
            $outPath = Join-Path (Join-Path $exportDir 'dataset') "$dsName.json"
            $null = New-Item -ItemType Directory -Force -Path ([System.IO.Path]::GetDirectoryName($outPath))
            [System.IO.File]::WriteAllText($outPath, $ds.Raw, [System.Text.Encoding]::UTF8)
            $exportedCount++
        }

        $script:lblExportStatus.Text = "Exported $exportedCount item(s) to: $exportDir"
        Write-Log "Export complete: $exportedCount item(s) saved to '$exportDir'" 'SUCCESS'
        Show-Info "Export complete!`r`n$exportedCount item(s) saved to:`r`n$exportDir"
    } catch {
        Write-DebugError -ErrorRecord $_ -Context 'ExportAdfResources'
        $script:lblExportStatus.Text = "Export failed: $($_.Exception.Message)"
        Show-Err "Export failed:`r`n$($_.Exception.Message)"
    } finally {
        Set-Busy $false
        Update-ControlStates
    }
}

function Update-AffectedTriggersList {
    if ($null -eq $script:lbxAffectedTriggers) { return }
    $checkedPipelines   = @(Get-CheckedPipelineNames)
    $affectedSet        = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)

    foreach ($trig in $script:State.Triggers) {
        $plNames = Get-TriggerPipelineNames $trig
        foreach ($pn in $plNames) {
            if ($checkedPipelines -contains $pn) { [void]$affectedSet.Add($trig.Name); break }
        }
    }

    $script:State.SuppressEvents = $true
    try {
        $script:lbxAffectedTriggers.BeginUpdate()
        $script:lbxAffectedTriggers.Items.Clear()
        foreach ($t in ($affectedSet | Sort-Object)) { [void]$script:lbxAffectedTriggers.Items.Add($t) }
        $script:lbxAffectedTriggers.EndUpdate()
        $script:grpAffectedTriggers.Text = "Affected Triggers ($($affectedSet.Count))"
    } finally { $script:State.SuppressEvents = $false }

    try { $script:btnMassCommit.Enabled = ($script:State.ResourcesLoaded -and -not $script:State.Busy -and $affectedSet.Count -gt 0) } catch {}
}

function Invoke-MassStartStop {
    $org    = [string]$cmbOrg.Text
    $proj   = [string]$cmbProject.SelectedItem
    $repo   = [string]$cmbRepo.SelectedItem
    $branch = [string]$cmbBranch.SelectedItem

    if (-not $script:rbMassStart.Checked -and -not $script:rbMassStop.Checked) {
        Show-Info 'Select Start or Stop before committing.'; return
    }
    $action      = if ($script:rbMassStart.Checked) { 'Started' } else { 'Stopped' }
    $actionLabel = if ($action -eq 'Started') { 'Start' } else { 'Stop' }

    $checkedPipelines = @(Get-CheckedPipelineNames)
    if ($checkedPipelines.Count -eq 0) { Show-Info 'Select at least one pipeline.'; return }

    # Compute affected triggers
    $affectedTrigObjs = [System.Collections.Generic.List[object]]::new()
    $affectedNames    = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($trig in $script:State.Triggers) {
        $plNames = Get-TriggerPipelineNames $trig
        $matched = $false
        foreach ($pn in $plNames) { if ($checkedPipelines -contains $pn) { $matched = $true; break } }
        if ($matched) { [void]$affectedTrigObjs.Add($trig); [void]$affectedNames.Add($trig.Name) }
    }
    if ($affectedNames.Count -eq 0) { Show-Info 'No triggers are associated with the selected pipelines.'; return }

    $previewChanges = @(foreach ($trig in $affectedTrigObjs) {
        @{ Path=$trig.Path; ChangeType='edit'; Detail="runtimeState  -->  $action" }
    })
    $title = "Mass ${actionLabel}: $($affectedNames.Count) trigger(s) across $($checkedPipelines.Count) pipeline(s)"
    if (-not (Show-CommitPreview -OperationTitle $title -Branch $branch -Changes $previewChanges)) { return }

    Set-Busy $true
    try {
        $token   = Get-AdoToken
        $changes = [System.Collections.Generic.List[hashtable]]::new()
        $pending = [System.Collections.Generic.List[hashtable]]::new()
        foreach ($trig in $affectedTrigObjs) {
            Set-StrictMode -Off
            $raw = $trig.Raw
            if ($raw -is [byte[]]) { $raw = [System.Text.Encoding]::UTF8.GetString($raw) }
            if ($raw.Length -gt 0 -and [int][char]$raw[0] -eq 0xFEFF) { $raw = $raw.Substring(1) }
            $j = $raw | ConvertFrom-Json
            if ($j -is [System.Array] -and $j.Count -gt 0) { $j = $j[0] }
            $j.properties | Add-Member -NotePropertyName 'runtimeState' -NotePropertyValue $action -Force
            Set-StrictMode -Version 2.0
            $newJson = $j | ConvertTo-Json -Depth 100
            [void]$changes.Add(@{ Path=$trig.Path; Content=$newJson; ChangeType='edit' })
            [void]$pending.Add(@{ Target=$trig; Raw=$newJson; Json=$j })
            Write-Log "  Prepared '$($trig.Name)' -> runtimeState=$action" 'INFO'
        }
        Invoke-AdoCommit -Org $org -Project $proj -Repo $repo -Branch $branch -Token $token `
            -Message "ADF Bulk Action: Mass $actionLabel $($changes.Count) trigger(s) for $($checkedPipelines.Count) pipeline(s)" `
            -Changes $changes.ToArray()
        Set-CommittedState $pending
        Write-Log "Committed: Mass $actionLabel $($changes.Count) trigger(s)." 'SUCCESS'

        # Persist history entry
        $histEntry = [ordered]@{
            Timestamp         = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
            Action            = $actionLabel
            SelectedPipelines = @($checkedPipelines)
            AffectedTriggers  = @($affectedNames)
        }
        $hist = @(Load-MassStartStopHistory) + $histEntry
        if ($hist.Count -gt 200) { $hist = $hist[-200..-1] }
        Save-MassStartStopHistory -History $hist

        Show-Info "Mass $actionLabel committed to branch '$branch'.`r`n$($changes.Count) trigger(s) updated for $($checkedPipelines.Count) selected pipeline(s)."
    } catch {
        Write-DebugError -ErrorRecord $_ -Context 'MassStartStop'
        Show-Err "Mass $actionLabel failed:`r`n$($_.Exception.Message)"
    } finally { Set-Busy $false }
}

function Show-MassStartStopHistory {
    Set-StrictMode -Off   # JSON-deserialized PSCustomObjects don't play well with StrictMode
    $hist = @(Load-MassStartStopHistory)

    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text            = 'Mass Start/Stop History'
    $dlg.Size            = New-Object System.Drawing.Size(860, 540)
    $dlg.MinimumSize     = New-Object System.Drawing.Size(600, 380)
    $dlg.StartPosition   = 'CenterParent'
    $dlg.FormBorderStyle = 'Sizable'

    $lblHint = New-Object System.Windows.Forms.Label
    $lblHint.Text      = 'Double-click an entry to restore its pipeline selection, affected triggers, and action in the Mass Start/Stop tab.'
    $lblHint.Dock      = 'Top'
    $lblHint.Height    = 26
    $lblHint.Font      = New-Object System.Drawing.Font('Segoe UI', 8.5, [System.Drawing.FontStyle]::Italic)
    $lblHint.ForeColor = [System.Drawing.Color]::FromArgb(90, 90, 90)
    $lblHint.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $lblHint.Padding   = New-Object System.Windows.Forms.Padding(8, 0, 0, 0)

    $lv = New-Object System.Windows.Forms.ListView
    $lv.Dock          = 'Fill'
    $lv.View          = 'Details'
    $lv.FullRowSelect = $true
    $lv.GridLines     = $true
    $lv.Font          = New-Object System.Drawing.Font('Segoe UI', 9)
    [void]$lv.Columns.Add('Timestamp',    140)
    [void]$lv.Columns.Add('Action',        60)
    [void]$lv.Columns.Add('Pipelines',     70)
    [void]$lv.Columns.Add('Triggers',      70)
    [void]$lv.Columns.Add('Pipeline List', 460)

    # Newest first -- use [Array]::Reverse instead of range slicing (range quirks on 0/1 element arrays)
    $histArr = [System.Collections.ArrayList]::new()
    foreach ($h in $hist) { [void]$histArr.Add($h) }
    $histArr.Reverse()

    foreach ($entry in $histArr) {
        $ts  = try { [string]$entry.Timestamp } catch { '' }
        $act = try { [string]$entry.Action }    catch { '' }
        $pls = try { @($entry.SelectedPipelines) } catch { @() }
        $trs = try { @($entry.AffectedTriggers)  } catch { @() }
        $plCount = if ($null -ne $pls) { $pls.Count } else { 0 }
        $trCount = if ($null -ne $trs) { $trs.Count } else { 0 }
        $plList  = if ($null -ne $pls -and $pls.Count -gt 0) { $pls -join ', ' } else { '' }
        $item = New-Object System.Windows.Forms.ListViewItem($ts)
        [void]$item.SubItems.Add($act)
        [void]$item.SubItems.Add([string]$plCount)
        [void]$item.SubItems.Add([string]$trCount)
        [void]$item.SubItems.Add($plList)
        $item.Tag = $entry
        $item.ForeColor = if ($act -eq 'Start') { [System.Drawing.Color]::FromArgb(22, 163, 74) } else { [System.Drawing.Color]::Firebrick }
        [void]$lv.Items.Add($item)
    }

    $pnlBtn = New-Object System.Windows.Forms.Panel
    $pnlBtn.Dock   = 'Bottom'
    $pnlBtn.Height = 44
    $btnClose = New-Object System.Windows.Forms.Button
    $btnClose.Text         = 'Close'
    $btnClose.Size         = New-Object System.Drawing.Size(90, 30)
    $btnClose.Location     = New-Object System.Drawing.Point(8, 7)
    $btnClose.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $btnClose.FlatStyle    = 'Flat'
    $pnlBtn.Controls.Add($btnClose)
    $dlg.CancelButton = $btnClose
    $dlg.Controls.AddRange(@($pnlBtn, $lv, $lblHint))

    # Capture outer-scope references for use inside the closure
    $outerTv         = $script:tvMassPipelines
    $outerRbStart    = $script:rbMassStart
    $outerRbStop     = $script:rbMassStop
    $outerSubTab     = $subTabControl
    $outerMassTab    = $tabMassStartStop

    $lv.Add_DoubleClick({
        if ($lv.SelectedItems.Count -eq 0) { return }
        $entry = $lv.SelectedItems[0].Tag
        Set-StrictMode -Off
        $pipelines = try { @($entry.SelectedPipelines) } catch { @() }
        $action    = try { [string]$entry.Action }       catch { '' }
        Set-StrictMode -Version 2.0
        $dlg.Close()

        # Restore tree checks
        $stack = [System.Collections.Generic.Stack[System.Windows.Forms.TreeNode]]::new()
        foreach ($n in $outerTv.Nodes) { $stack.Push($n) }
        $script:State.SuppressEvents = $true
        try {
            while ($stack.Count -gt 0) {
                $n   = $stack.Pop()
                $tag = [string]$n.Tag
                if (-not $tag.StartsWith('__FOLDER__')) { $n.Checked = $pipelines -contains $tag }
                foreach ($child in $n.Nodes) { $stack.Push($child) }
            }
        } finally { $script:State.SuppressEvents = $false }

        Update-AffectedTriggersList
        if ($action -eq 'Start') { $outerRbStart.Checked = $true }
        elseif ($action -eq 'Stop') { $outerRbStop.Checked = $true }
        $outerSubTab.SelectedTab = $outerMassTab
    })

    $dlg.ShowDialog() | Out-Null
    $dlg.Dispose()
    Set-StrictMode -Version 2.0   # restore for the rest of the script
}

# -----------------------------------------------------------------
# UI factory helpers  (ASCII only -- no Unicode/emoji)
# -----------------------------------------------------------------
# =================================================================
# Shared helpers for the new tabs (Orphan / Annotation / Concurrency)
# =================================================================

# Generic: build the pipeline-by-folder TreeView into any target TreeView.
# Mirrors Refresh-MassStartStopPipelineTree but parameterised so several tabs can reuse it.
function Build-PipelineTreeInto {
    param($Tree)
    if ($null -eq $Tree) { return }
    $script:State.SuppressEvents = $true
    try {
        $Tree.BeginUpdate()
        $Tree.Nodes.Clear()
        $folderDict = [System.Collections.Generic.Dictionary[string, System.Windows.Forms.TreeNode]]::new([StringComparer]::OrdinalIgnoreCase)
        $sorted = @($script:State.Pipelines | Sort-Object { [string]$_.Folder }, Name)
        foreach ($pl in $sorted) {
            $plName    = $pl.Name
            $folderStr = ''
            try { $folderStr = [string]$pl.Folder } catch {}
            if ([string]::IsNullOrWhiteSpace($folderStr)) {
                $n = New-Object System.Windows.Forms.TreeNode($plName); $n.Tag = $plName
                [void]$Tree.Nodes.Add($n)
            } else {
                $folderParts = $folderStr -split '/'; $parentCollection = $Tree.Nodes; $pathSoFar = ''
                foreach ($fp in $folderParts) {
                    $pathSoFar = if ($pathSoFar) { "$pathSoFar/$fp" } else { $fp }
                    if (-not $folderDict.ContainsKey($pathSoFar)) {
                        $fn = New-Object System.Windows.Forms.TreeNode($fp)
                        $fn.Tag       = "__FOLDER__:$pathSoFar"
                        $fn.NodeFont  = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
                        $fn.ForeColor = [System.Drawing.Color]::FromArgb(64, 64, 64)
                        [void]$parentCollection.Add($fn)
                        $folderDict[$pathSoFar] = $fn
                    }
                    $parentCollection = $folderDict[$pathSoFar].Nodes
                }
                $n = New-Object System.Windows.Forms.TreeNode($plName); $n.Tag = $plName
                [void]$parentCollection.Add($n)
            }
        }
        $Tree.EndUpdate()
        foreach ($n in $Tree.Nodes) { $n.Expand() }
    } finally {
        $script:State.SuppressEvents = $false
    }
}

# Generic: collect checked (leaf) pipeline names from any pipeline TreeView.
function Get-CheckedPipelineNamesFromTree {
    param($Tree)
    $names = [System.Collections.Generic.List[string]]::new()
    if ($null -eq $Tree) { return $names }
    $stack = [System.Collections.Generic.Stack[System.Windows.Forms.TreeNode]]::new()
    foreach ($n in $Tree.Nodes) { $stack.Push($n) }
    while ($stack.Count -gt 0) {
        $n = $stack.Pop()
        $tag = [string]$n.Tag
        if (-not $tag.StartsWith('__FOLDER__')) { if ($n.Checked) { [void]$names.Add($tag) } }
        foreach ($child in $n.Nodes) { $stack.Push($child) }
    }
    return $names
}

# Recursively walk an ADF JSON object graph collecting every *Reference referenceName,
# bucketed by reference type. Robust to nested activities / parameters / typeProperties.
function Add-AdfReferences {
    param($Node, $Datasets, $LinkedServices, $Pipelines)
    if ($null -eq $Node) { return }
    if ($Node -is [ValueType] -or $Node -is [string]) { return }
    if ($Node -is [System.Collections.IEnumerable]) {
        foreach ($el in $Node) { Add-AdfReferences $el $Datasets $LinkedServices $Pipelines }
        return
    }
    $props = $null
    try { $props = $Node.PSObject.Properties } catch { return }
    if ($null -eq $props) { return }
    $type = $null; $ref = $null
    foreach ($p in $props) {
        if     ($p.Name -eq 'type')          { $type = [string]$p.Value }
        elseif ($p.Name -eq 'referenceName') { $ref  = [string]$p.Value }
    }
    if ($ref -and $type) {
        switch ($type) {
            'DatasetReference'       { [void]$Datasets.Add($ref) }
            'LinkedServiceReference' { [void]$LinkedServices.Add($ref) }
            'PipelineReference'      { [void]$Pipelines.Add($ref) }
        }
    }
    foreach ($p in $props) { Add-AdfReferences $p.Value $Datasets $LinkedServices $Pipelines }
}

# -----------------------------------------------------------------
# Orphaned Resource Cleanup
# -----------------------------------------------------------------
function Refresh-OrphanScan {
    if ($null -eq $script:tvOrphans) { return }
    Set-StrictMode -Off
    try {
        # Build the set of everything referenced by any loaded pipeline.
        $refDatasets       = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        $refLinkedServices = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        $refPipelines      = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)

        foreach ($pl in $script:State.Pipelines) {
            $j = $pl.Json
            if ($null -eq $j -and $null -ne $pl.Raw) {
                try {
                    $r = $pl.Raw
                    if ($r -is [byte[]]) { $r = [System.Text.Encoding]::UTF8.GetString($r) }
                    if ($r.Length -gt 0 -and [int][char]$r[0] -eq 0xFEFF) { $r = $r.Substring(1) }
                    $j = $r | ConvertFrom-Json
                    if ($j -is [System.Array] -and $j.Count -gt 0) { $j = $j[0] }
                } catch {}
            }
            if ($null -ne $j) { Add-AdfReferences $j $refDatasets $refLinkedServices $refPipelines }
        }

        # Datasets also reference linked services directly.
        foreach ($ds in $script:State.Datasets) {
            if (-not [string]::IsNullOrWhiteSpace([string]$ds.LinkedService)) { [void]$refLinkedServices.Add([string]$ds.LinkedService) }
            if ($null -ne $ds.Json) { Add-AdfReferences $ds.Json $refDatasets $refLinkedServices $refPipelines }
        }

        # Data flows use datasets and linked services, and linked services can use each other.
        foreach ($other in $script:State.OtherResources) { Add-AdfReferences $other $refDatasets $refLinkedServices $refPipelines }

        # --- Orphans ---
        $orphanTriggers = @($script:State.Triggers | Where-Object { @(Get-TriggerPipelineNames $_).Count -eq 0 })
        $orphanDatasets = @($script:State.Datasets  | Where-Object { -not $refDatasets.Contains([string]$_.Name) })
        $orphanLs       = @($script:State.LinkedServices | Where-Object { -not $refLinkedServices.Contains([string]$_) })

        $script:State.SuppressEvents = $true
        $script:tvOrphans.BeginUpdate()
        $script:tvOrphans.Nodes.Clear()

        $catTrig = New-Object System.Windows.Forms.TreeNode("Triggers with 0 pipelines ($($orphanTriggers.Count))")
        $catTrig.Tag = '__CAT__'; $catTrig.NodeFont = New-Object System.Drawing.Font('Segoe UI',9,[System.Drawing.FontStyle]::Bold); $catTrig.ForeColor=[System.Drawing.Color]::FromArgb(64, 64, 64)
        foreach ($t in ($orphanTriggers | Sort-Object Name)) {
            $cn = New-Object System.Windows.Forms.TreeNode($t.Name)
            $cn.Tag = [pscustomobject]@{ Kind='Trigger'; Name=$t.Name; Path=$t.Path }
            [void]$catTrig.Nodes.Add($cn)
        }

        $catDs = New-Object System.Windows.Forms.TreeNode("Unreferenced datasets ($($orphanDatasets.Count))")
        $catDs.Tag = '__CAT__'; $catDs.NodeFont = New-Object System.Drawing.Font('Segoe UI',9,[System.Drawing.FontStyle]::Bold); $catDs.ForeColor=[System.Drawing.Color]::FromArgb(64, 64, 64)
        foreach ($d in ($orphanDatasets | Sort-Object Name)) {
            $cn = New-Object System.Windows.Forms.TreeNode($d.Name)
            $cn.Tag = [pscustomobject]@{ Kind='Dataset'; Name=$d.Name; Path=$d.Path }
            [void]$catDs.Nodes.Add($cn)
        }

        $catLs = New-Object System.Windows.Forms.TreeNode("Unreferenced linked services ($($orphanLs.Count))")
        $catLs.Tag = '__CAT__'; $catLs.NodeFont = New-Object System.Drawing.Font('Segoe UI',9,[System.Drawing.FontStyle]::Bold); $catLs.ForeColor=[System.Drawing.Color]::FromArgb(64, 64, 64)
        foreach ($l in ($orphanLs | Sort-Object)) {
            $cn = New-Object System.Windows.Forms.TreeNode([string]$l)
            $cn.Tag = [pscustomobject]@{ Kind='LinkedService'; Name=[string]$l; Path="/linkedService/$([string]$l).json" }
            [void]$catLs.Nodes.Add($cn)
        }

        [void]$script:tvOrphans.Nodes.Add($catTrig)
        [void]$script:tvOrphans.Nodes.Add($catDs)
        [void]$script:tvOrphans.Nodes.Add($catLs)
        foreach ($n in $script:tvOrphans.Nodes) { $n.Expand() }
        $script:tvOrphans.EndUpdate()
        $script:State.SuppressEvents = $false

        $total = $orphanTriggers.Count + $orphanDatasets.Count + $orphanLs.Count
        if ($null -ne $script:lblOrphanStatus) {
            if ($script:State.ResourcesLoaded) {
                $script:lblOrphanStatus.Text = "$total orphaned resource(s) found.  Check items and click Delete to commit."
            } else {
                $script:lblOrphanStatus.Text = 'Load ADF resources on the General tab first, then scan.'
            }
        }
    } catch {
        Write-Log "Orphan scan failed: $_" 'WARN'
    } finally {
        Set-StrictMode -Version 2.0
        $script:State.SuppressEvents = $false
    }
}

function Get-CheckedOrphanSpecs {
    $specs = [System.Collections.Generic.List[object]]::new()
    if ($null -eq $script:tvOrphans) { return $specs }
    foreach ($cat in $script:tvOrphans.Nodes) {
        foreach ($child in $cat.Nodes) {
            if ($child.Checked -and $child.Tag -isnot [string]) { [void]$specs.Add($child.Tag) }
        }
    }
    return $specs
}

function Invoke-OrphanDelete {
    if (-not $script:State.ResourcesLoaded) { Show-Info 'Load ADF resources first.'; return }
    if (@($script:State.LoadProblems).Count -gt 0) {
        Show-Err "Deleting is turned off because some files could not be read, so a resource shown here may still be in use:`r`n`r`n$($script:State.LoadProblems -join "`r`n")`r`n`r`nLoad the ADF resources again, then retry."
        return
    }
    $specs = @(Get-CheckedOrphanSpecs)
    if ($specs.Count -eq 0) { Show-Info 'Check at least one orphaned resource to delete.'; return }

    $org=[string]$cmbOrg.Text; $proj=[string]$cmbProject.SelectedItem
    $repo=[string]$cmbRepo.SelectedItem; $branch=[string]$cmbBranch.SelectedItem

    $previewChanges = @(foreach ($s in $specs) {
        @{ Path=$s.Path; ChangeType='delete'; Detail="Orphaned $($s.Kind) -- permanently removed from the repository." }
    })
    if (-not (Show-CommitPreview -OperationTitle "DELETE $($specs.Count) orphaned resource(s)" -Branch $branch -Changes $previewChanges)) { return }

    Set-Busy $true
    try {
        $token = Get-AdoToken
        $changes = @(foreach ($s in $specs) { @{ Path=$s.Path; ChangeType='delete'; Content='' } })
        Invoke-AdoCommit -Org $org -Project $proj -Repo $repo -Branch $branch -Token $token `
            -Message "ADF Bulk Action: deleted $($specs.Count) orphaned resource(s)" `
            -Changes $changes
        Write-Log "Committed: deleted $($specs.Count) orphaned resource(s)." 'SUCCESS'

        # Prune from in-memory state
        $delTrig = @($specs | Where-Object { $_.Kind -eq 'Trigger' }       | ForEach-Object { $_.Name })
        $delDs   = @($specs | Where-Object { $_.Kind -eq 'Dataset' }       | ForEach-Object { $_.Name })
        $delLs   = @($specs | Where-Object { $_.Kind -eq 'LinkedService' } | ForEach-Object { $_.Name })
        if ($delTrig.Count) { $script:State.Triggers       = @($script:State.Triggers       | Where-Object { $delTrig -notcontains $_.Name }) }
        if ($delDs.Count)   { $script:State.Datasets        = @($script:State.Datasets        | Where-Object { $delDs   -notcontains $_.Name }) }
        if ($delLs.Count)   { $script:State.LinkedServices  = @($script:State.LinkedServices  | Where-Object { $delLs   -notcontains $_ }) }

        $lblResourceSummary.Text = "Triggers: $(@($script:State.Triggers).Count)   |   Pipelines: $(@($script:State.Pipelines).Count)   |   Datasets: $(@($script:State.Datasets).Count)   |   Linked Services: $(@($script:State.LinkedServices).Count)"
        Refresh-TriggerLists; Refresh-MigrationLinkedServices; Refresh-AnnotationTargets; Refresh-OrphanScan
        Show-Info "Deleted $($specs.Count) orphaned resource(s) and committed to branch '$branch'."
    } catch {
        Write-DebugError -ErrorRecord $_ -Context 'OrphanDelete'
        Show-Err "Orphan delete failed:`r`n$($_.Exception.Message)"
    } finally { Set-Busy $false }
}

# -----------------------------------------------------------------
# Tag and Annotation Manager
# -----------------------------------------------------------------
function Refresh-AnnotationTargets {
    Build-PipelineTreeInto $script:tvAnnPipelines
    if ($null -ne $script:clbAnnTriggers) {
        $script:State.SuppressEvents = $true
        try {
            $script:clbAnnTriggers.BeginUpdate(); $script:clbAnnTriggers.Items.Clear()
            foreach ($t in (@($script:State.Triggers) | Sort-Object Name)) { [void]$script:clbAnnTriggers.Items.Add($t.Name) }
            $script:clbAnnTriggers.EndUpdate()
        } finally { $script:State.SuppressEvents = $false }
    }
}

function Invoke-ApplyAnnotations {
    if (-not $script:State.ResourcesLoaded) { Show-Info 'Load ADF resources first.'; return }

    # Parse the annotation array -- one entry per line, blanks ignored.
    $lines = @()
    if ($null -ne $script:txtAnnotations) { $lines = @($script:txtAnnotations.Text -split "`r?`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' }) }

    $checkedPls   = @(Get-CheckedPipelineNamesFromTree $script:tvAnnPipelines)
    $checkedTrigs = @()
    if ($null -ne $script:clbAnnTriggers) { $checkedTrigs = @($script:clbAnnTriggers.CheckedItems | ForEach-Object { [string]$_ }) }

    if ($checkedPls.Count -eq 0 -and $checkedTrigs.Count -eq 0) { Show-Info 'Select at least one pipeline or trigger.'; return }

    $org=[string]$cmbOrg.Text; $proj=[string]$cmbProject.SelectedItem
    $repo=[string]$cmbRepo.SelectedItem; $branch=[string]$cmbBranch.SelectedItem

    $annText = if ($lines.Count -gt 0) { '[' + (($lines | ForEach-Object { '"' + $_ + '"' }) -join ', ') + ']' } else { '[] (cleared)' }
    $targetPls   = @($script:State.Pipelines | Where-Object { $checkedPls   -contains $_.Name })
    $targetTrigs = @($script:State.Triggers  | Where-Object { $checkedTrigs -contains $_.Name })

    $previewChanges = @(
        foreach ($p in $targetPls)   { @{ Path=$p.Path; ChangeType='edit'; Detail="annotations = $annText" } }
        foreach ($t in $targetTrigs) { @{ Path=$t.Path; ChangeType='edit'; Detail="annotations = $annText" } }
    )
    if ($previewChanges.Count -eq 0) { Show-Info 'Nothing resolved to commit.'; return }
    if (-not (Show-CommitPreview -OperationTitle "Set annotations on $($targetPls.Count) pipeline(s) + $($targetTrigs.Count) trigger(s)" -Branch $branch -Changes $previewChanges)) { return }

    Set-Busy $true
    try {
        $token = Get-AdoToken
        $changes = [System.Collections.Generic.List[hashtable]]::new()
        $annArray = [string[]]$lines
        $pending = [System.Collections.Generic.List[hashtable]]::new()

        $apply = {
            param($obj)
            Set-StrictMode -Off
            $raw = $obj.Raw
            if ($raw -is [byte[]]) { $raw = [System.Text.Encoding]::UTF8.GetString($raw) }
            if ($raw.Length -gt 0 -and [int][char]$raw[0] -eq 0xFEFF) { $raw = $raw.Substring(1) }
            $j = $raw | ConvertFrom-Json
            if ($j -is [System.Array] -and $j.Count -gt 0) { $j = $j[0] }
            if ($null -eq $j.properties) { $j | Add-Member -NotePropertyName 'properties' -NotePropertyValue ([pscustomobject]@{}) -Force }
            $j.properties | Add-Member -NotePropertyName 'annotations' -NotePropertyValue $annArray -Force
            Set-StrictMode -Version 2.0
            $newJson = $j | ConvertTo-Json -Depth 100
            [void]$pending.Add(@{ Target=$obj; Raw=$newJson; Json=$j })
            return $newJson
        }

        foreach ($p in $targetPls)   { $nj = & $apply $p; [void]$changes.Add(@{ Path=$p.Path; Content=$nj; ChangeType='edit' }) }
        foreach ($t in $targetTrigs) { $nj = & $apply $t; [void]$changes.Add(@{ Path=$t.Path; Content=$nj; ChangeType='edit' }) }

        Invoke-AdoCommit -Org $org -Project $proj -Repo $repo -Branch $branch -Token $token `
            -Message "ADF Bulk Action: set annotations on $($changes.Count) resource(s)" `
            -Changes $changes.ToArray()
        Set-CommittedState $pending
        Write-Log "Committed: annotations on $($changes.Count) resource(s)." 'SUCCESS'
        Show-Info "Annotations applied to $($changes.Count) resource(s) and committed to branch '$branch'."
    } catch {
        Write-DebugError -ErrorRecord $_ -Context 'ApplyAnnotations'
        Show-Err "Apply annotations failed:`r`n$($_.Exception.Message)"
    } finally { Set-Busy $false }
}

# -----------------------------------------------------------------
# Concurrency and Timeout Controls
# -----------------------------------------------------------------
function Refresh-ConcurrencyTree { Build-PipelineTreeInto $script:tvConcPipelines }

# Recursively set policy.timeout on every activity that already carries a policy object.
function Set-ActivityTimeoutsRecursive {
    param($Node, [string]$Timeout, [ref]$Count)
    if ($null -eq $Node) { return }
    if ($Node -is [ValueType] -or $Node -is [string]) { return }
    if ($Node -is [System.Collections.IEnumerable]) {
        foreach ($el in $Node) { Set-ActivityTimeoutsRecursive $el $Timeout $Count }
        return
    }
    $props = $null
    try { $props = $Node.PSObject.Properties } catch { return }
    if ($null -eq $props) { return }
    $hasPolicy=$false; $hasType=$false; $hasName=$false
    foreach ($p in $props) {
        if     ($p.Name -eq 'policy') { $hasPolicy = $true }
        elseif ($p.Name -eq 'type')   { $hasType   = $true }
        elseif ($p.Name -eq 'name')   { $hasName   = $true }
    }
    if ($hasPolicy -and $hasType -and $hasName) {
        $pol = $Node.policy
        if ($null -ne $pol -and $pol -isnot [ValueType] -and $pol -isnot [string]) {
            $pol | Add-Member -NotePropertyName 'timeout' -NotePropertyValue $Timeout -Force
            $Count.Value++
        }
    }
    foreach ($p in $props) { Set-ActivityTimeoutsRecursive $p.Value $Timeout $Count }
}

function Invoke-ApplyConcurrencyTimeout {
    if (-not $script:State.ResourcesLoaded) { Show-Info 'Load ADF resources first.'; return }

    $setConc = ($null -ne $script:chkSetConcurrency -and $script:chkSetConcurrency.Checked)
    $setTo   = ($null -ne $script:chkSetTimeout     -and $script:chkSetTimeout.Checked)
    if (-not $setConc -and -not $setTo) { Show-Info 'Enable Concurrency and/or Activity timeout before committing.'; return }

    $checkedPls = @(Get-CheckedPipelineNamesFromTree $script:tvConcPipelines)
    if ($checkedPls.Count -eq 0) { Show-Info 'Select at least one pipeline.'; return }

    $concVal = [int]$script:nudConcurrency.Value
    $d = [int]$script:nudTimeoutDays.Value; $h = [int]$script:nudTimeoutHours.Value; $m = [int]$script:nudTimeoutMins.Value
    $timeoutStr = '{0}.{1:D2}:{2:D2}:00' -f $d, $h, $m   # ADF d.hh:mm:ss

    $org=[string]$cmbOrg.Text; $proj=[string]$cmbProject.SelectedItem
    $repo=[string]$cmbRepo.SelectedItem; $branch=[string]$cmbBranch.SelectedItem

    $detailBits = @()
    if ($setConc) { $detailBits += "concurrency = $concVal" }
    if ($setTo)   { $detailBits += "all activity policy.timeout = $timeoutStr" }
    $detail = $detailBits -join '   |   '

    $targetPls = @($script:State.Pipelines | Where-Object { $checkedPls -contains $_.Name })
    $previewChanges = @(foreach ($p in $targetPls) { @{ Path=$p.Path; ChangeType='edit'; Detail=$detail } })
    if (-not (Show-CommitPreview -OperationTitle "Update $($targetPls.Count) pipeline(s):  $detail" -Branch $branch -Changes $previewChanges)) { return }

    Set-Busy $true
    try {
        $token = Get-AdoToken
        $changes = [System.Collections.Generic.List[hashtable]]::new()
        $pending = [System.Collections.Generic.List[hashtable]]::new()
        foreach ($p in $targetPls) {
            Set-StrictMode -Off
            $raw = $p.Raw
            if ($raw -is [byte[]]) { $raw = [System.Text.Encoding]::UTF8.GetString($raw) }
            if ($raw.Length -gt 0 -and [int][char]$raw[0] -eq 0xFEFF) { $raw = $raw.Substring(1) }
            $j = $raw | ConvertFrom-Json
            if ($j -is [System.Array] -and $j.Count -gt 0) { $j = $j[0] }
            if ($null -eq $j.properties) { $j | Add-Member -NotePropertyName 'properties' -NotePropertyValue ([pscustomobject]@{}) -Force }
            if ($setConc) { $j.properties | Add-Member -NotePropertyName 'concurrency' -NotePropertyValue $concVal -Force }
            $toCount = 0
            if ($setTo) { $c=[ref]$toCount; Set-ActivityTimeoutsRecursive $j.properties $timeoutStr $c }
            Set-StrictMode -Version 2.0
            $newJson = $j | ConvertTo-Json -Depth 100
            [void]$pending.Add(@{ Target=$p; Raw=$newJson; Json=$j })
            [void]$changes.Add(@{ Path=$p.Path; Content=$newJson; ChangeType='edit' })
            Write-Log "  Prepared '$($p.Name)' -> $detail (activities touched: $toCount)" 'INFO'
        }
        Invoke-AdoCommit -Org $org -Project $proj -Repo $repo -Branch $branch -Token $token `
            -Message "ADF Bulk Action: concurrency/timeout update on $($changes.Count) pipeline(s)" `
            -Changes $changes.ToArray()
        Set-CommittedState $pending
        Write-Log "Committed: concurrency/timeout on $($changes.Count) pipeline(s)." 'SUCCESS'
        Show-Info "Updated $($changes.Count) pipeline(s) and committed to branch '$branch'."
    } catch {
        Write-DebugError -ErrorRecord $_ -Context 'ApplyConcurrencyTimeout'
        Show-Err "Concurrency/timeout update failed:`r`n$($_.Exception.Message)"
    } finally { Set-Busy $false }
}

function New-Lbl {
    param([string]$Text,[int]$X,[int]$Y,[int]$W=150,[int]$H=22,[bool]$Bold=$false,[string]$Font='Segoe UI',[float]$Size=9)
    $l=New-Object System.Windows.Forms.Label
    $l.Text=$Text; $l.Location=New-Object System.Drawing.Point($X,$Y); $l.Size=New-Object System.Drawing.Size($W,$H)
    $l.TextAlign=[System.Drawing.ContentAlignment]::MiddleLeft
    $style=if($Bold){[System.Drawing.FontStyle]::Bold}else{[System.Drawing.FontStyle]::Regular}
    $l.Font=New-Object System.Drawing.Font($Font,$Size,$style)
    return $l
}
function New-Cmb {
    param([int]$X,[int]$Y,[int]$W=200)
    $c=New-Object System.Windows.Forms.ComboBox; $c.Location=New-Object System.Drawing.Point($X,$Y)
    $c.Size=New-Object System.Drawing.Size($W,26); $c.DropDownStyle='DropDownList'; $c.Enabled=$false; return $c
}
function New-Btn {
    param([string]$Text,[int]$X,[int]$Y,[int]$W=150,[int]$H=30,[string]$HexColor='#525252')
    $b=New-Object System.Windows.Forms.Button; $b.Text=$Text
    $b.Location=New-Object System.Drawing.Point($X,$Y); $b.Size=New-Object System.Drawing.Size($W,$H)
    $b.FlatStyle='Flat'; $b.FlatAppearance.BorderSize=0
    $b.BackColor=[System.Drawing.ColorTranslator]::FromHtml($HexColor); $b.ForeColor=[System.Drawing.Color]::White
    $b.Font=New-Object System.Drawing.Font('Segoe UI',9); $b.Cursor=[System.Windows.Forms.Cursors]::Hand; return $b
}
function New-Grp {
    param([string]$Title,[int]$X,[int]$Y,[int]$W,[int]$H)
    $g=New-Object System.Windows.Forms.GroupBox; $g.Text=$Title
    $g.Location=New-Object System.Drawing.Point($X,$Y); $g.Size=New-Object System.Drawing.Size($W,$H)
    $g.Font=New-Object System.Drawing.Font('Segoe UI Semibold',9.5); $g.BackColor=[System.Drawing.Color]::White; return $g
}
function New-NUD {
    param([int]$X,[int]$Y,[int]$W=70,[int]$Min=0,[int]$Max=9999,[int]$Val=1)
    $n=New-Object System.Windows.Forms.NumericUpDown; $n.Location=New-Object System.Drawing.Point($X,$Y)
    $n.Size=New-Object System.Drawing.Size($W,24); $n.Minimum=$Min; $n.Maximum=$Max; $n.Value=$Val; return $n
}


# =================================================================
# Build the form
# =================================================================
$form = New-Object System.Windows.Forms.Form
$form.Text          = 'ADF Bulk Action Tool'
$form.StartPosition = 'CenterScreen'
$form.Size          = New-Object System.Drawing.Size(1024,768)
$form.MinimumSize   = New-Object System.Drawing.Size(800,600)

# Keep rtbLog so Write-Log still works (output goes to transcript/host if not visible)
$script:rtbLog = $null

# Stub variables so Set-Busy doesn't throw
$ssiStatus   = $null
$ssiProgress = $null

# =================================================================
# Main TabControl -- added DIRECTLY to form, nothing else in between
# =================================================================
$mainTabControl = New-Object System.Windows.Forms.TabControl
$mainTabControl.Dock = 'Fill'

# =================================================================
# TAB 1 -- General
# =================================================================
$tabGeneral = New-Object System.Windows.Forms.TabPage
$tabGeneral.Text = 'General'

$genFlow = New-Object System.Windows.Forms.Panel
$genFlow.Dock='Fill'; $genFlow.AutoScroll=$true
$tabGeneral.Controls.Add($genFlow)

$grpLogin = New-Grp 'Step 1 -- Sign in to Azure' 0 0 960 110
$btnLogin = New-Btn 'Sign in to Azure' 14 34 160 36 '#525252'
$lblAccount = New-Lbl 'Not signed in' 188 42 700 26
$lblSignInHint = New-Lbl 'A browser window will open for authentication. Complete sign-in there, then return here.' 14 76 800 18
$lblSignInHint.Font=New-Object System.Drawing.Font('Segoe UI',8.5,[System.Drawing.FontStyle]::Italic)
$grpLogin.Controls.AddRange(@($btnLogin,$lblAccount,$lblSignInHint))
$grpLogin.Location=New-Object System.Drawing.Point(8,8)
$genFlow.Controls.Add($grpLogin)

$grpRepo = New-Grp 'Step 2 -- Configure ADF Repository (Azure DevOps Git)' 0 0 960 220
$grpRepo.Controls.Add((New-Lbl 'Organization:' 14 38 110))
$cmbOrg = New-Cmb 128 35 200; $cmbOrg.DropDownStyle='DropDown'; $grpRepo.Controls.Add($cmbOrg)
$grpRepo.Controls.Add((New-Lbl 'Project:' 348 38 72))
$cmbProject = New-Cmb 424 35 270; $grpRepo.Controls.Add($cmbProject)
$grpRepo.Controls.Add((New-Lbl 'Repository:' 14 84 110))
$cmbRepo = New-Cmb 128 81 330; $grpRepo.Controls.Add($cmbRepo)
$grpRepo.Controls.Add((New-Lbl 'Branch:' 476 84 70))
$cmbBranch = New-Cmb 550 81 270; $grpRepo.Controls.Add($cmbBranch)
$lblBranchNote = New-Lbl 'Changes will be committed directly to the selected branch.' 14 128 800 20
$lblBranchNote.Font=New-Object System.Drawing.Font('Segoe UI',8.5,[System.Drawing.FontStyle]::Italic)
$grpRepo.Controls.Add($lblBranchNote)
$grpRepo.Location=New-Object System.Drawing.Point(8,($grpLogin.Bottom+10))
$genFlow.Controls.Add($grpRepo)

$grpLoad = New-Grp 'Step 3 -- Load ADF Triggers and Pipelines from Git' 0 0 960 160
$btnLoadResources = New-Btn 'Load ADF Resources' 14 36 180 36 '#525252'
$btnLoadResources.Enabled=$false
$lblResourceSummary = New-Lbl 'Not loaded yet.' 210 44 600 22
$script:pbLoad = New-Object System.Windows.Forms.ProgressBar
$script:pbLoad.Location = New-Object System.Drawing.Point(14,80)
$script:pbLoad.Size     = New-Object System.Drawing.Size(700,18)
$script:pbLoad.Style    = 'Marquee'
$script:pbLoad.Visible  = $false
$script:lblLoadProgress = New-Lbl '' 724 79 222 20
$script:lblLoadProgress.ForeColor = [System.Drawing.Color]::FromArgb(82, 82, 82)
$script:lblLoadProgress.Visible = $false
$lblLoadNote = New-Lbl 'Scans /trigger/*.json and /pipeline/*.json on the selected branch. Large repos may take a moment.' 14 108 930 22
$lblLoadNote.Font=New-Object System.Drawing.Font('Segoe UI',8.5,[System.Drawing.FontStyle]::Italic)
$grpLoad.Controls.AddRange(@($btnLoadResources,$lblResourceSummary,$script:pbLoad,$script:lblLoadProgress,$lblLoadNote))
$grpLoad.Location=New-Object System.Drawing.Point(8,($grpRepo.Bottom+10))
$genFlow.Controls.Add($grpLoad)

# =================================================================
# TAB 2 -- Triggers
# =================================================================
$tabTriggers = New-Object System.Windows.Forms.TabPage
$tabTriggers.Text = 'Triggers'

$subTabControl = New-Object System.Windows.Forms.TabControl
$subTabControl.Dock = 'Fill'

# --- Remove ---
$tabRemove = New-Object System.Windows.Forms.TabPage
$tabRemove.Text = 'Add/Remove Pipelines'
$splitRemove = New-Object System.Windows.Forms.SplitContainer
$splitRemove.Dock='Fill'; $splitRemove.SplitterDistance=220
$tabRemove.Controls.Add($splitRemove)
$grpRemTrig = New-Grp 'Select Trigger' 6 6 344 2000; $grpRemTrig.Anchor='Top,Bottom,Left,Right'
$lbxRemoveTrigger = New-Object System.Windows.Forms.ListBox
$lbxRemoveTrigger.Dock='Fill'; $lbxRemoveTrigger.Font=New-Object System.Drawing.Font('Consolas',9); $lbxRemoveTrigger.HorizontalScrollbar=$true; $lbxRemoveTrigger.HorizontalExtent=600
$grpRemTrig.Controls.Add($lbxRemoveTrigger); $splitRemove.Panel1.Controls.Add($grpRemTrig)
$pnlRemRight = New-Object System.Windows.Forms.Panel; $pnlRemRight.Dock='Fill'; $pnlRemRight.AutoScroll=$true
$splitRemove.Panel2.Controls.Add($pnlRemRight)

# -- Right panel: fixed coordinates, exactly like tabs_V2.ps1 --
# GroupBox at top
$grpRemDetails = New-Grp 'Selected Trigger' 10 10 480 108
$grpRemDetails.Font = New-Object System.Drawing.Font('Segoe UI',8.5)
$col1=8; $col2=76; $rh=18; $r1=22; $r2=42; $r3=62; $r4=82
$grpRemDetails.Controls.Add((New-Lbl 'Name:'      $col1 $r1 64 $rh))
$lblRemDetName        = New-Lbl '' $col2 $r1 400 $rh; $lblRemDetName.Font=New-Object System.Drawing.Font('Segoe UI',8.5,[System.Drawing.FontStyle]::Bold)
$grpRemDetails.Controls.Add($lblRemDetName)
$grpRemDetails.Controls.Add((New-Lbl 'Type:'      $col1 $r2 64 $rh))
$lblRemoveTriggerType = New-Lbl '' $col2 $r2 400 $rh; $grpRemDetails.Controls.Add($lblRemoveTriggerType)
$grpRemDetails.Controls.Add((New-Lbl 'Schedule:'  $col1 $r3 64 $rh))
$lblRemDetSched       = New-Lbl '' $col2 $r3 400 $rh; $grpRemDetails.Controls.Add($lblRemDetSched)
$grpRemDetails.Controls.Add((New-Lbl 'Pipelines:' $col1 $r4 64 $rh))
$lblRemDetPipelines   = New-Lbl '' $col2 $r4 80 $rh; $lblRemDetPipelines.Font=New-Object System.Drawing.Font('Segoe UI',8.5,[System.Drawing.FontStyle]::Bold)
$grpRemDetails.Controls.Add($lblRemDetPipelines)

# Lists panel placed below GroupBox -- ALL fixed coords, zero Dock, zero SizeChanged
$listsPanel = New-Object System.Windows.Forms.Panel
$listsPanel.Location   = New-Object System.Drawing.Point(10, 128)
$listsPanel.Size       = New-Object System.Drawing.Size(480, 350)

# Fixed column widths
$lw = 190   # each list width
$cX = 198   # center arrows X
$rX = 268   # right list X

$lblOnTrigHdr = New-Object System.Windows.Forms.Label
$lblOnTrigHdr.Text='On Trigger (0)'; $lblOnTrigHdr.Location=New-Object System.Drawing.Point(0,0); $lblOnTrigHdr.Size=New-Object System.Drawing.Size($lw, 28)
$lblOnTrigHdr.Font=New-Object System.Drawing.Font('Segoe UI',9.5,[System.Drawing.FontStyle]::Bold)
$lblOnTrigHdr.BackColor=[System.Drawing.Color]::FromArgb(22,163,74); $lblOnTrigHdr.ForeColor=[System.Drawing.Color]::White
$lblOnTrigHdr.TextAlign=[System.Drawing.ContentAlignment]::MiddleCenter

$lbxOnTrigger = New-Object System.Windows.Forms.ListBox
$lbxOnTrigger.Location=New-Object System.Drawing.Point(0,30); $lbxOnTrigger.Size=New-Object System.Drawing.Size($lw, 310)
$lbxOnTrigger.Font=New-Object System.Drawing.Font('Consolas',9); $lbxOnTrigger.SelectionMode='MultiSimple'; $lbxOnTrigger.BorderStyle='FixedSingle'; $lbxOnTrigger.HorizontalScrollbar=$true; $lbxOnTrigger.HorizontalExtent=600

$btnMoveRight = New-Btn '->' $cX 100 62 28 '#525252'
$btnMoveLeft  = New-Btn '<-' $cX 134 62 28 '#525252'

$lblAvailHdr = New-Object System.Windows.Forms.Label
$lblAvailHdr.Text='Available (0)'; $lblAvailHdr.Location=New-Object System.Drawing.Point($rX, 0); $lblAvailHdr.Size=New-Object System.Drawing.Size($lw, 28)
$lblAvailHdr.Font=New-Object System.Drawing.Font('Segoe UI',9.5,[System.Drawing.FontStyle]::Bold)
$lblAvailHdr.BackColor=[System.Drawing.Color]::FromArgb(90, 90, 90); $lblAvailHdr.ForeColor=[System.Drawing.Color]::White
$lblAvailHdr.TextAlign=[System.Drawing.ContentAlignment]::MiddleCenter

$lbxAvailable = New-Object System.Windows.Forms.ListBox
$lbxAvailable.Location=New-Object System.Drawing.Point($rX, 30); $lbxAvailable.Size=New-Object System.Drawing.Size($lw, 310)
$lbxAvailable.Font=New-Object System.Drawing.Font('Consolas',9); $lbxAvailable.SelectionMode='MultiSimple'; $lbxAvailable.BorderStyle='FixedSingle'; $lbxAvailable.HorizontalScrollbar=$true; $lbxAvailable.HorizontalExtent=600

$listsPanel.Controls.AddRange(@($lblOnTrigHdr,$lbxOnTrigger,$btnMoveRight,$btnMoveLeft,$lblAvailHdr,$lbxAvailable))

# Buttons below the lists panel
$btnRemoveApply = New-Btn 'Apply Changes (Commit)' 10 490 210 30 '#DC2626'
$btnRemoveApply.Enabled=$false

$btnDeleteTrigger = New-Btn 'Delete Trigger (Commit)' 230 490 200 30 '#7F1D1D'
$btnDeleteTrigger.Enabled=$false   # only enabled when On Trigger list is empty

$pnlRemRight.Controls.AddRange(@($grpRemDetails, $listsPanel, $btnRemoveApply, $btnDeleteTrigger))

# --- Create ---
$tabCreate = New-Object System.Windows.Forms.TabPage
$tabCreate.Text = 'Create and Apply'
$splitCreate = New-Object System.Windows.Forms.SplitContainer
$splitCreate.Dock='Fill'; $splitCreate.SplitterDistance=700
$tabCreate.Controls.Add($splitCreate)
$pnlCreateLeft = New-Object System.Windows.Forms.Panel; $pnlCreateLeft.Dock='Fill'; $pnlCreateLeft.AutoScroll=$true
$splitCreate.Panel1.Controls.Add($pnlCreateLeft)
$grpCreateMeta = New-Grp 'Trigger Identity' 6 6 685 120
# Row 1: Name + Type
$grpCreateMeta.Controls.Add((New-Lbl 'Name:' 10 26 58))
$txtCreateName = New-Object System.Windows.Forms.TextBox
$txtCreateName.Location=New-Object System.Drawing.Point(72,23); $txtCreateName.Size=New-Object System.Drawing.Size(290,24)
$txtCreateName.Font=New-Object System.Drawing.Font('Consolas',9.5); $grpCreateMeta.Controls.Add($txtCreateName)
$grpCreateMeta.Controls.Add((New-Lbl 'Type:' 376 26 50))
$cmbCreateType = New-Object System.Windows.Forms.ComboBox
$cmbCreateType.Location=New-Object System.Drawing.Point(430,23); $cmbCreateType.Size=New-Object System.Drawing.Size(200,24); $cmbCreateType.DropDownStyle='DropDownList'
foreach ($f in @('Schedule','Tumbling Window','Storage Event')) { [void]$cmbCreateType.Items.Add($f) }
$cmbCreateType.SelectedIndex=0; $grpCreateMeta.Controls.Add($cmbCreateType)
# Row 2: Load from existing trigger (pre-fills name, type, and pipeline selection)
$grpCreateMeta.Controls.Add((New-Lbl 'Load existing:' 10 62 100))
$cmbLoadExisting = New-Object System.Windows.Forms.ComboBox
$cmbLoadExisting.Location=New-Object System.Drawing.Point(114,59); $cmbLoadExisting.Size=New-Object System.Drawing.Size(400,24); $cmbLoadExisting.DropDownStyle='DropDownList'
[void]$cmbLoadExisting.Items.Add('-- new trigger --')
$cmbLoadExisting.SelectedIndex=0; $grpCreateMeta.Controls.Add($cmbLoadExisting)
$lblLoadHint = New-Lbl 'Fills name, type, and pre-checks current pipelines.' 520 64 200 18
$lblLoadHint.Font=New-Object System.Drawing.Font('Segoe UI',7.5,[System.Drawing.FontStyle]::Italic)
$lblLoadHint.ForeColor=[System.Drawing.Color]::FromArgb(115, 115, 115)
$grpCreateMeta.Controls.Add($lblLoadHint)
$pnlCreateLeft.Controls.Add($grpCreateMeta)
# Schedule panel
$pnlSchedule = New-Object System.Windows.Forms.Panel; $pnlSchedule.Location=New-Object System.Drawing.Point(6,130); $pnlSchedule.Size=New-Object System.Drawing.Size(690,380)
$grpSched = New-Grp 'Schedule Settings' 0 0 690 380; $pnlSchedule.Controls.Add($grpSched)
$grpSched.Controls.Add((New-Lbl 'Frequency:' 10 30 90))
$cmbSchedFreq = New-Object System.Windows.Forms.ComboBox; $cmbSchedFreq.Location=New-Object System.Drawing.Point(104,27); $cmbSchedFreq.Size=New-Object System.Drawing.Size(120,24); $cmbSchedFreq.DropDownStyle='DropDownList'
foreach ($f in @('Minute','Hour','Day','Week','Month')) { [void]$cmbSchedFreq.Items.Add($f) }; $cmbSchedFreq.SelectedIndex=2; $grpSched.Controls.Add($cmbSchedFreq)
$grpSched.Controls.Add((New-Lbl 'Interval:' 244 30 70)); $nudSchedInterval=New-NUD 318 27 70 1 999 1; $grpSched.Controls.Add($nudSchedInterval)
$grpSched.Controls.Add((New-Lbl 'Start Time:' 10 66 90))
$dtpSchedStart=New-Object System.Windows.Forms.DateTimePicker; $dtpSchedStart.Location=New-Object System.Drawing.Point(104,63); $dtpSchedStart.Size=New-Object System.Drawing.Size(230,24); $dtpSchedStart.Format='Custom'; $dtpSchedStart.CustomFormat='yyyy-MM-dd HH:mm:ss'; $dtpSchedStart.Value=(Get-Date).Date.AddDays(1); $grpSched.Controls.Add($dtpSchedStart)
$grpSched.Controls.Add((New-Lbl 'Timezone:' 10 102 90))
$cmbSchedTz=New-Object System.Windows.Forms.ComboBox; $cmbSchedTz.Location=New-Object System.Drawing.Point(104,99); $cmbSchedTz.Size=New-Object System.Drawing.Size(270,24); $cmbSchedTz.DropDownStyle='DropDownList'
foreach ($tz in @('UTC','Eastern Standard Time','Central Standard Time','Mountain Standard Time','Pacific Standard Time','GMT Standard Time','W. Europe Standard Time')) { [void]$cmbSchedTz.Items.Add($tz) }
$cmbSchedTz.SelectedIndex=0; $grpSched.Controls.Add($cmbSchedTz)
$chkSchedEnd=New-Object System.Windows.Forms.CheckBox; $chkSchedEnd.Text='End Time (optional):'; $chkSchedEnd.AutoSize=$true; $chkSchedEnd.Location=New-Object System.Drawing.Point(10,138)
$dtpSchedEnd=New-Object System.Windows.Forms.DateTimePicker; $dtpSchedEnd.Location=New-Object System.Drawing.Point(210,136); $dtpSchedEnd.Size=New-Object System.Drawing.Size(220,24); $dtpSchedEnd.Format='Custom'; $dtpSchedEnd.CustomFormat='yyyy-MM-dd HH:mm:ss'; $dtpSchedEnd.Enabled=$false; $dtpSchedEnd.Value=(Get-Date).Date.AddYears(1)
$chkSchedEnd.Add_CheckedChanged({ $dtpSchedEnd.Enabled=$chkSchedEnd.Checked })
$grpSched.Controls.AddRange(@($chkSchedEnd,$dtpSchedEnd))
$pnlWeekDays=New-Object System.Windows.Forms.Panel; $pnlWeekDays.Location=New-Object System.Drawing.Point(6,174); $pnlWeekDays.Size=New-Object System.Drawing.Size(660,36); $pnlWeekDays.Visible=$false
$grpSched.Controls.Add($pnlWeekDays)
$dX=0; foreach ($day in @('Mon','Tue','Wed','Thu','Fri','Sat','Sun')) { $chk=New-Object System.Windows.Forms.CheckBox; $chk.Text=$day; $chk.AutoSize=$true; $chk.Location=New-Object System.Drawing.Point($dX,6); $chk.Tag=switch($day){'Mon'{'Monday'}'Tue'{'Tuesday'}'Wed'{'Wednesday'}'Thu'{'Thursday'}'Fri'{'Friday'}'Sat'{'Saturday'}'Sun'{'Sunday'}}; $chk.Checked=(@('Mon','Tue','Wed','Thu','Fri') -contains $day); $pnlWeekDays.Controls.Add($chk); $dX+=80; Set-Variable -Name "chk$day" -Value $chk -Scope Script }
$cmbSchedFreq.Add_SelectedIndexChanged({ $pnlWeekDays.Visible=([string]$cmbSchedFreq.SelectedItem -eq 'Week') })
$pnlCreateLeft.Controls.Add($pnlSchedule)
# Tumbling Window panel
$pnlTumblingWindow=New-Object System.Windows.Forms.Panel; $pnlTumblingWindow.Location=New-Object System.Drawing.Point(6,130); $pnlTumblingWindow.Size=New-Object System.Drawing.Size(690,320); $pnlTumblingWindow.Visible=$false
$grpTW=New-Grp 'Tumbling Window Settings' 0 0 690 320; $pnlTumblingWindow.Controls.Add($grpTW)
$grpTW.Controls.Add((New-Lbl 'Frequency:' 10 30 90)); $cmbTWFreq=New-Object System.Windows.Forms.ComboBox; $cmbTWFreq.Location=New-Object System.Drawing.Point(104,27); $cmbTWFreq.Size=New-Object System.Drawing.Size(100,24); $cmbTWFreq.DropDownStyle='DropDownList'; foreach ($f in @('Minute','Hour')) { [void]$cmbTWFreq.Items.Add($f) }; $cmbTWFreq.SelectedIndex=1; $grpTW.Controls.Add($cmbTWFreq)
$grpTW.Controls.Add((New-Lbl 'Interval:' 220 30 70)); $nudTWInterval=New-NUD 294 27 70 1 999 1; $grpTW.Controls.Add($nudTWInterval)
$grpTW.Controls.Add((New-Lbl 'Start (UTC):' 10 68 90)); $dtpTWStart=New-Object System.Windows.Forms.DateTimePicker; $dtpTWStart.Location=New-Object System.Drawing.Point(104,65); $dtpTWStart.Size=New-Object System.Drawing.Size(230,24); $dtpTWStart.Format='Custom'; $dtpTWStart.CustomFormat='yyyy-MM-dd HH:mm:ss'; $dtpTWStart.Value=(Get-Date).Date.AddDays(-1); $grpTW.Controls.Add($dtpTWStart)
$grpTW.Controls.Add((New-Lbl 'Delay (H:M:S):' 10 106 112)); $nudDelayH=New-NUD 126 103 56 0 23 0; $grpTW.Controls.Add($nudDelayH); $grpTW.Controls.Add((New-Lbl ':' 185 108 12 18)); $nudDelayM=New-NUD 200 103 56 0 59 0; $grpTW.Controls.Add($nudDelayM); $grpTW.Controls.Add((New-Lbl ':' 259 108 12 18)); $nudDelayS=New-NUD 274 103 56 0 59 0; $grpTW.Controls.Add($nudDelayS)
$grpTW.Controls.Add((New-Lbl 'Max Concurrency:' 10 144 130)); $nudTWMaxConc=New-NUD 144 141 70 1 50 1; $grpTW.Controls.Add($nudTWMaxConc)
$grpTW.Controls.Add((New-Lbl 'Retry Interval (sec):' 10 180 148)); $nudTWRetry=New-NUD 162 177 70 30 3600 30; $grpTW.Controls.Add($nudTWRetry)
$pnlCreateLeft.Controls.Add($pnlTumblingWindow)
# Blob Event panel
$pnlBlobEvent=New-Object System.Windows.Forms.Panel; $pnlBlobEvent.Location=New-Object System.Drawing.Point(6,130); $pnlBlobEvent.Size=New-Object System.Drawing.Size(690,300); $pnlBlobEvent.Visible=$false
$grpBlob=New-Grp 'Storage Event (Blob) Settings' 0 0 690 300; $pnlBlobEvent.Controls.Add($grpBlob)
$grpBlob.Controls.Add((New-Lbl 'Storage Account Resource ID:' 10 28 220 16))
$txtBlobScope=New-Object System.Windows.Forms.TextBox; $txtBlobScope.Location=New-Object System.Drawing.Point(10,50); $txtBlobScope.Size=New-Object System.Drawing.Size(660,24); $grpBlob.Controls.Add($txtBlobScope)
$grpBlob.Controls.Add((New-Lbl 'Path Begins With:' 10 88 130)); $txtBlobBegins=New-Object System.Windows.Forms.TextBox; $txtBlobBegins.Location=New-Object System.Drawing.Point(144,85); $txtBlobBegins.Size=New-Object System.Drawing.Size(250,24); $txtBlobBegins.Text='/'; $grpBlob.Controls.Add($txtBlobBegins)
$grpBlob.Controls.Add((New-Lbl 'Path Ends With:' 10 124 130)); $txtBlobEnds=New-Object System.Windows.Forms.TextBox; $txtBlobEnds.Location=New-Object System.Drawing.Point(144,121); $txtBlobEnds.Size=New-Object System.Drawing.Size(250,24); $grpBlob.Controls.Add($txtBlobEnds)
$chkBlobCreated=New-Object System.Windows.Forms.CheckBox; $chkBlobCreated.Text='BlobCreated'; $chkBlobCreated.Checked=$true; $chkBlobCreated.AutoSize=$true; $chkBlobCreated.Location=New-Object System.Drawing.Point(10,162); $grpBlob.Controls.Add($chkBlobCreated)
$chkBlobDeleted=New-Object System.Windows.Forms.CheckBox; $chkBlobDeleted.Text='BlobDeleted'; $chkBlobDeleted.AutoSize=$true; $chkBlobDeleted.Location=New-Object System.Drawing.Point(150,162); $grpBlob.Controls.Add($chkBlobDeleted)
$chkBlobIgnoreEmpty=New-Object System.Windows.Forms.CheckBox; $chkBlobIgnoreEmpty.Text='Ignore Empty Blobs'; $chkBlobIgnoreEmpty.Checked=$true; $chkBlobIgnoreEmpty.AutoSize=$true; $chkBlobIgnoreEmpty.Location=New-Object System.Drawing.Point(10,194); $grpBlob.Controls.Add($chkBlobIgnoreEmpty)
$pnlCreateLeft.Controls.Add($pnlBlobEvent)
# Pipeline list (right panel of Create split)
$pnlCreateRight=New-Object System.Windows.Forms.Panel; $pnlCreateRight.Dock='Fill'; $splitCreate.Panel2.Controls.Add($pnlCreateRight)
# Buttons at bottom -- add FIRST so Dock=Fill group gets remaining space
$pnlCreateBtns=New-Object System.Windows.Forms.Panel; $pnlCreateBtns.Dock='Bottom'; $pnlCreateBtns.Height=38
$btnCreateSelAll  =New-Btn 'Select All'             2 4  90 30 '#737373'
$btnCreateClearAll=New-Btn 'Clear All'              98 4  90 30 '#737373'
$btnCreateTrigger =New-Btn 'Create Trigger (Commit)' 196 4 200 30 '#15803D'; $btnCreateTrigger.Enabled=$false
$pnlCreateBtns.Controls.AddRange(@($btnCreateSelAll,$btnCreateClearAll,$btnCreateTrigger))
$pnlCreateRight.Controls.Add($pnlCreateBtns)   # Bottom -- FIRST
# Checklist fills the rest
$grpCreatePL=New-Grp 'Apply to Pipelines' 0 0 100 100; $grpCreatePL.Dock='Fill'
$clbCreatePipelines=New-Object System.Windows.Forms.CheckedListBox; $clbCreatePipelines.Dock='Fill'
$clbCreatePipelines.Font=New-Object System.Drawing.Font('Consolas',9); $clbCreatePipelines.CheckOnClick=$true
$grpCreatePL.Controls.Add($clbCreatePipelines); $pnlCreateRight.Controls.Add($grpCreatePL)  # Fill -- LAST

# --- Clone ---
$tabClone = New-Object System.Windows.Forms.TabPage
$tabClone.Text = 'Bulk Clone'
$splitClone=New-Object System.Windows.Forms.SplitContainer; $splitClone.Dock='Fill'; $splitClone.SplitterDistance=360
$tabClone.Controls.Add($splitClone)
$grpCloneSrc=New-Grp 'Source Trigger' 6 6 344 2000; $grpCloneSrc.Anchor='Top,Bottom,Left,Right'
$lbxCloneTrigger=New-Object System.Windows.Forms.ListBox; $lbxCloneTrigger.Dock='Fill'; $lbxCloneTrigger.Font=New-Object System.Drawing.Font('Consolas',9)
$grpCloneSrc.Controls.Add($lbxCloneTrigger); $splitClone.Panel1.Controls.Add($grpCloneSrc)
$pnlCloneRight=New-Object System.Windows.Forms.Panel; $pnlCloneRight.Dock='Fill'; $splitClone.Panel2.Controls.Add($pnlCloneRight)
# Buttons at bottom -- FIRST
$pnlCloneBtns=New-Object System.Windows.Forms.Panel; $pnlCloneBtns.Dock='Bottom'; $pnlCloneBtns.Height=110
$chkCloneRemoveOriginal=New-Object System.Windows.Forms.CheckBox
$chkCloneRemoveOriginal.Text='Remove cloned pipelines from the original trigger after cloning'
$chkCloneRemoveOriginal.AutoSize=$true; $chkCloneRemoveOriginal.Location=New-Object System.Drawing.Point(4,4)

# Start time row: label + picker + "use NOW" checkbox
$lblCloneStartLbl = New-Object System.Windows.Forms.Label
$lblCloneStartLbl.Text='Start Time:'; $lblCloneStartLbl.Location=New-Object System.Drawing.Point(4,29); $lblCloneStartLbl.Size=New-Object System.Drawing.Size(72,20)
$lblCloneStartLbl.Font=New-Object System.Drawing.Font('Segoe UI',8.5)

$dtpCloneStart = New-Object System.Windows.Forms.DateTimePicker
$dtpCloneStart.Location=New-Object System.Drawing.Point(80,26); $dtpCloneStart.Size=New-Object System.Drawing.Size(200,24)
$dtpCloneStart.Format='Custom'; $dtpCloneStart.CustomFormat='yyyy-MM-dd HH:mm:ss'
$dtpCloneStart.Value=(Get-Date)   # default: right now (same as "Use NOW" but editable)
$dtpCloneStart.Enabled=$false   # disabled when checkbox is checked

# Live UTC preview label so the user sees exactly what will be committed
$lblCloneUtcPreview = New-Object System.Windows.Forms.Label
$lblCloneUtcPreview.Location = New-Object System.Drawing.Point(80, 50)
$lblCloneUtcPreview.Size     = New-Object System.Drawing.Size(400, 18)
$lblCloneUtcPreview.Font     = New-Object System.Drawing.Font('Segoe UI',8,[System.Drawing.FontStyle]::Italic)
$lblCloneUtcPreview.ForeColor= [System.Drawing.Color]::FromArgb(90, 90, 90)
$lblCloneUtcPreview.Text     = ''

function Update-UtcPreview {
    if ($chkCloneResetStart.Checked) {
        $lblCloneUtcPreview.Text = "Will commit as: $(((Get-Date).ToUniversalTime().ToString('yyyy-MM-dd HH:mm:ss'))) UTC  (current time)"
    } else {
        $lblCloneUtcPreview.Text = "Will commit as: $($dtpCloneStart.Value.ToUniversalTime().ToString('yyyy-MM-dd HH:mm:ss')) UTC"
    }
}
$dtpCloneStart.Add_ValueChanged({ Update-UtcPreview })

$chkCloneResetStart=New-Object System.Windows.Forms.CheckBox
$chkCloneResetStart.Text='Use NOW'
$chkCloneResetStart.AutoSize=$true; $chkCloneResetStart.Location=New-Object System.Drawing.Point(288,28)
$chkCloneResetStart.Add_CheckedChanged({ Update-UtcPreview })
$chkCloneResetStart.Checked=$true   # on by default -- safest choice
$chkCloneResetStart.Add_CheckedChanged({
    $dtpCloneStart.Enabled = -not $chkCloneResetStart.Checked
})
$btnCloneSelAll =New-Btn 'Select All'              2  76  90 30 '#737373'
$btnCloneClearAll=New-Btn 'Clear All'              98  76  90 30 '#737373'
$btnClone       =New-Btn 'Clone Trigger(s) (Commit)' 196 76 220 30 '#525252'; $btnClone.Enabled=$false
$pnlCloneBtns.Controls.AddRange(@($chkCloneRemoveOriginal,$lblCloneStartLbl,$dtpCloneStart,$chkCloneResetStart,$lblCloneUtcPreview,$btnCloneSelAll,$btnCloneClearAll,$btnClone))
$pnlCloneRight.Controls.Add($pnlCloneBtns)   # Bottom -- FIRST
# Info labels -- SECOND
$pnlCloneInfo=New-Object System.Windows.Forms.Panel; $pnlCloneInfo.Dock='Top'; $pnlCloneInfo.Height=116

$grpCloneDetails = New-Grp 'Source Trigger Details' 4 2 500 108
$grpCloneDetails.Dock = 'Fill'
$grpCloneDetails.Font = New-Object System.Drawing.Font('Segoe UI',8.5)

$col1=8; $col2=76; $rh=18; $r1=22; $r2=42; $r3=62; $r4=82
$grpCloneDetails.Controls.Add((New-Lbl 'Name:'      $col1 $r1 64 $rh))
$lblCloneDetName      = New-Lbl '' $col2 $r1 400 $rh; $lblCloneDetName.Font=New-Object System.Drawing.Font('Segoe UI',8.5,[System.Drawing.FontStyle]::Bold)
$grpCloneDetails.Controls.Add($lblCloneDetName)

$grpCloneDetails.Controls.Add((New-Lbl 'Type:'      $col1 $r2 64 $rh))
$lblCloneSummary      = New-Lbl '' $col2 $r2 400 $rh
$grpCloneDetails.Controls.Add($lblCloneSummary)

$grpCloneDetails.Controls.Add((New-Lbl 'Schedule:'  $col1 $r3 64 $rh))
$lblCloneDetSched     = New-Lbl '' $col2 $r3 400 $rh
$grpCloneDetails.Controls.Add($lblCloneDetSched)

$grpCloneDetails.Controls.Add((New-Lbl 'Pipelines:' $col1 $r4 64 $rh))
$lblCloneDetPipelines = New-Lbl '' $col2 $r4 80  $rh; $lblCloneDetPipelines.Font=New-Object System.Drawing.Font('Segoe UI',8.5,[System.Drawing.FontStyle]::Bold)
$grpCloneDetails.Controls.Add($lblCloneDetPipelines)

$pnlCloneInfo.Controls.Add($grpCloneDetails)
$pnlCloneRight.Controls.Add($pnlCloneInfo)   # Top -- SECOND

$pnlCloneNote=New-Object System.Windows.Forms.Panel; $pnlCloneNote.Dock='Top'; $pnlCloneNote.Height=22
$lblCloneNote=New-Lbl 'Each clone is named {PipelineName}_{8-char GUID} and targets only that one pipeline.' 8 2 900 18
$lblCloneNote.Font=New-Object System.Drawing.Font('Segoe UI',8,[System.Drawing.FontStyle]::Italic)
$lblCloneNote.ForeColor=[System.Drawing.Color]::FromArgb(115, 115, 115)
$pnlCloneNote.Controls.Add($lblCloneNote)
$pnlCloneRight.Controls.Add($pnlCloneNote)   # Top -- THIRD
# Checklist fills the rest -- LAST
$grpClonePL=New-Grp 'Clone for Pipelines' 0 0 100 100; $grpClonePL.Dock='Fill'
$clbClonePipelines=New-Object System.Windows.Forms.CheckedListBox; $clbClonePipelines.Dock='Fill'
$clbClonePipelines.Font=New-Object System.Drawing.Font('Consolas',9); $clbClonePipelines.CheckOnClick=$true
$grpClonePL.Controls.Add($clbClonePipelines); $pnlCloneRight.Controls.Add($grpClonePL)  # Fill -- LAST

# --- Mass Start/Stop ---
$tabMassStartStop = New-Object System.Windows.Forms.TabPage
$tabMassStartStop.Text = 'Mass Start/Stop'

$splitMass = New-Object System.Windows.Forms.SplitContainer
$splitMass.Dock              = 'Fill'
$splitMass.SplitterDistance  = 480
$tabMassStartStop.Controls.Add($splitMass)

# ---- Left panel: Pipeline TreeView ----
$pnlMassLeft = New-Object System.Windows.Forms.Panel
$pnlMassLeft.Dock = 'Fill'
$splitMass.Panel1.Controls.Add($pnlMassLeft)

$pnlMassTreeBtns = New-Object System.Windows.Forms.Panel
$pnlMassTreeBtns.Dock   = 'Bottom'
$pnlMassTreeBtns.Height = 38
$btnMassSelectAll  = New-Btn 'Select All'   2  4 100 30 '#737373'
$btnMassClearAll   = New-Btn 'Clear All'  108  4 100 30 '#737373'
$pnlMassTreeBtns.Controls.AddRange(@($btnMassSelectAll, $btnMassClearAll))
$pnlMassLeft.Controls.Add($pnlMassTreeBtns)   # Bottom first

$grpMassPipelines = New-Grp 'Select Pipelines (by ADF folder)' 0 0 100 100
$grpMassPipelines.Dock = 'Fill'

$script:tvMassPipelines = New-Object System.Windows.Forms.TreeView
$script:tvMassPipelines.Dock         = 'Fill'
$script:tvMassPipelines.CheckBoxes   = $true
$script:tvMassPipelines.Font         = New-Object System.Drawing.Font('Consolas', 9)
$script:tvMassPipelines.HideSelection= $false
$tvMassPipelines = $script:tvMassPipelines   # local alias for UI wiring below

$grpMassPipelines.Controls.Add($script:tvMassPipelines)
$pnlMassLeft.Controls.Add($grpMassPipelines)   # Fill last

# ---- Right panel ----
$pnlMassRight = New-Object System.Windows.Forms.Panel
$pnlMassRight.Dock = 'Fill'
$splitMass.Panel2.Controls.Add($pnlMassRight)

# Action panel at bottom of right side
$pnlMassAction = New-Object System.Windows.Forms.Panel
$pnlMassAction.Dock        = 'Bottom'
$pnlMassAction.Height      = 136
$pnlMassAction.BackColor   = [System.Drawing.Color]::White

$grpMassAction = New-Grp 'Action' 4 4 500 124
$grpMassAction.Anchor = 'Top,Left,Right'

$script:rbMassStart = New-Object System.Windows.Forms.RadioButton
$script:rbMassStart.Text      = 'Start Triggers  (set runtimeState = Started)'
$script:rbMassStart.AutoSize  = $true
$script:rbMassStart.Location  = New-Object System.Drawing.Point(12, 26)
$script:rbMassStart.Font      = New-Object System.Drawing.Font('Segoe UI', 9.5)
$script:rbMassStart.ForeColor = [System.Drawing.Color]::FromArgb(22, 163, 74)

$script:rbMassStop = New-Object System.Windows.Forms.RadioButton
$script:rbMassStop.Text       = 'Stop Triggers  (set runtimeState = Stopped)'
$script:rbMassStop.AutoSize   = $true
$script:rbMassStop.Location   = New-Object System.Drawing.Point(12, 54)
$script:rbMassStop.Font       = New-Object System.Drawing.Font('Segoe UI', 9.5)
$script:rbMassStop.ForeColor  = [System.Drawing.Color]::Firebrick

$script:btnMassCommit = New-Btn 'Commit to Git' 12 86 150 30 '#DC2626'
$script:btnMassCommit.Enabled = $false

$script:btnMassHistory = New-Btn 'History' 170 86 90 30 '#737373'
# local aliases for event wiring
$rbMassStart   = $script:rbMassStart
$rbMassStop    = $script:rbMassStop
$btnMassCommit = $script:btnMassCommit
$btnMassHistory= $script:btnMassHistory

$grpMassAction.Controls.AddRange(@($script:rbMassStart, $script:rbMassStop, $script:btnMassCommit, $script:btnMassHistory))
$pnlMassAction.Controls.Add($grpMassAction)
$pnlMassRight.Controls.Add($pnlMassAction)   # Bottom first

# Affected triggers group fills the rest
$script:grpAffectedTriggers = New-Grp 'Affected Triggers (0)' 0 0 100 100
$script:grpAffectedTriggers.Dock = 'Fill'
$grpAffectedTriggers = $script:grpAffectedTriggers  # local alias

$script:lbxAffectedTriggers = New-Object System.Windows.Forms.ListBox
$script:lbxAffectedTriggers.Dock               = 'Fill'
$script:lbxAffectedTriggers.Font               = New-Object System.Drawing.Font('Consolas', 9)
$script:lbxAffectedTriggers.HorizontalScrollbar= $true
$script:lbxAffectedTriggers.HorizontalExtent   = 600
$lbxAffectedTriggers = $script:lbxAffectedTriggers  # local alias

$script:grpAffectedTriggers.Controls.Add($script:lbxAffectedTriggers)
$pnlMassRight.Controls.Add($script:grpAffectedTriggers)   # Fill last

# Assemble
$subTabControl.Controls.AddRange(@($tabRemove,$tabCreate,$tabClone,$tabMassStartStop))
$tabTriggers.Controls.Add($subTabControl)

# =================================================================
# Migration - Data Source
# =================================================================
$tabMigration = New-Object System.Windows.Forms.TabPage
$tabMigration.Text = 'Migration - Data Source'

$pnlMigOuter = New-Object System.Windows.Forms.Panel
$pnlMigOuter.Dock = 'Fill'
$tabMigration.Controls.Add($pnlMigOuter)

# Top config
$pnlMigTop = New-Object System.Windows.Forms.Panel
$pnlMigTop.Dock      = 'Top'
$pnlMigTop.Height    = 118
$pnlMigTop.BackColor = [System.Drawing.Color]::White

$grpMigConfig = New-Grp 'Data Source Migration' 8 8 200 100
$grpMigConfig.Dock = 'Fill'
$grpMigConfig.Controls.Add((New-Lbl 'Source Linked Service:' 10 30 158))
$cmbMigSrcLS = New-Cmb 172 27 340
$grpMigConfig.Controls.Add($cmbMigSrcLS)
$grpMigConfig.Controls.Add((New-Lbl 'Target Linked Service:' 528 30 158))
$cmbMigTgtLS = New-Cmb 690 27 340
$grpMigConfig.Controls.Add($cmbMigTgtLS)
$lblMigHint = New-Lbl 'Select source and target linked services, then choose which datasets to migrate below.' 10 72 900 20
$lblMigHint.Font = New-Object System.Drawing.Font('Segoe UI',8.5,[System.Drawing.FontStyle]::Italic)
$lblMigHint.ForeColor = [System.Drawing.Color]::FromArgb(115, 115, 115)
$grpMigConfig.Controls.Add($lblMigHint)
$pnlMigTop.Controls.Add($grpMigConfig)

# Bottom buttons
$pnlMigBtns = New-Object System.Windows.Forms.Panel
$pnlMigBtns.Dock      = 'Bottom'
$pnlMigBtns.Height    = 48
$pnlMigBtns.BackColor = [System.Drawing.SystemColors]::Control
$btnMigSelAll   = New-Btn 'Select All' 8 9 90 30 '#737373'
$btnMigClearAll = New-Btn 'Clear All' 104 9 90 30 '#737373'
$btnMigrate     = New-Btn 'Migrate Selected Datasets (Commit)' 204 9 280 30 '#525252'
$btnMigrate.Enabled = $false
$pnlMigBtns.Controls.AddRange(@($btnMigSelAll,$btnMigClearAll,$btnMigrate))

# Middle content area
$pnlMigCenter = New-Object System.Windows.Forms.Panel
$pnlMigCenter.Dock = 'Fill'

$pnlMigListHdr = New-Object System.Windows.Forms.Panel
$pnlMigListHdr.Dock      = 'Top'
$pnlMigListHdr.Height    = 36
$pnlMigListHdr.BackColor = [System.Drawing.Color]::FromArgb(64, 64, 64)

$grpMigDatasets = New-Object System.Windows.Forms.Label
$grpMigDatasets.Text      = 'Datasets on Source Linked Service (0 found)'
$grpMigDatasets.Dock      = 'Fill'
$grpMigDatasets.Font      = New-Object System.Drawing.Font('Segoe UI',9.5,[System.Drawing.FontStyle]::Bold)
$grpMigDatasets.ForeColor = [System.Drawing.Color]::White
$grpMigDatasets.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
$grpMigDatasets.Padding   = New-Object System.Windows.Forms.Padding(8,0,0,0)
$pnlMigListHdr.Controls.Add($grpMigDatasets)

$clbMigDatasets = New-Object System.Windows.Forms.CheckedListBox
$clbMigDatasets.Dock           = 'Fill'
$clbMigDatasets.Font           = New-Object System.Drawing.Font('Consolas',9)
$clbMigDatasets.CheckOnClick   = $true
$clbMigDatasets.BorderStyle    = 'FixedSingle'
$clbMigDatasets.IntegralHeight = $false

$pnlMigCenter.Controls.Add($clbMigDatasets)
$pnlMigCenter.Controls.Add($pnlMigListHdr)

# Assemble in order
$pnlMigOuter.Controls.Add($pnlMigCenter)
$pnlMigOuter.Controls.Add($pnlMigBtns)
$pnlMigOuter.Controls.Add($pnlMigTop)

# =================================================================
# Export
# =================================================================
$tabExport = New-Object System.Windows.Forms.TabPage
$tabExport.Text = 'Export'

$pnlExportOuter = New-Object System.Windows.Forms.Panel
$pnlExportOuter.Dock = 'Fill'
$tabExport.Controls.Add($pnlExportOuter)

# Bottom action strip
$pnlExportBottom = New-Object System.Windows.Forms.Panel
$pnlExportBottom.Dock      = 'Bottom'
$pnlExportBottom.Height    = 50
$pnlExportBottom.BackColor = [System.Drawing.Color]::White

$script:btnExport = New-Btn 'Export Selected' 8 10 160 30 '#525252'
$script:btnExport.Enabled = $false

$script:lblExportStatus = New-Object System.Windows.Forms.Label
$script:lblExportStatus.Location  = New-Object System.Drawing.Point(180, 14)
$script:lblExportStatus.Size      = New-Object System.Drawing.Size(700, 22)
$script:lblExportStatus.Font      = New-Object System.Drawing.Font('Segoe UI', 9)
$script:lblExportStatus.ForeColor = [System.Drawing.Color]::FromArgb(60, 60, 60)
$script:lblExportStatus.Text      = 'Load ADF resources first, then select items to export.'

$pnlExportBottom.Controls.AddRange(@($script:btnExport, $script:lblExportStatus))
$pnlExportOuter.Controls.Add($pnlExportBottom)   # Bottom first

# Sub-tab control fills the rest
$subExportTabCtrl = New-Object System.Windows.Forms.TabControl
$subExportTabCtrl.Dock = 'Fill'
$pnlExportOuter.Controls.Add($subExportTabCtrl)   # Fill last

# ---- Sub-tab: Pipelines ----
$tabExpPipelines = New-Object System.Windows.Forms.TabPage
$tabExpPipelines.Text = 'Pipelines'

$pnlExpPlOuter = New-Object System.Windows.Forms.Panel; $pnlExpPlOuter.Dock = 'Fill'
$tabExpPipelines.Controls.Add($pnlExpPlOuter)

$pnlExpPlBtns = New-Object System.Windows.Forms.Panel; $pnlExpPlBtns.Dock = 'Bottom'; $pnlExpPlBtns.Height = 38
$btnExpPlSelAll  = New-Btn 'Select All'  2  4 100 30 '#737373'
$btnExpPlClearAll= New-Btn 'Clear All' 108  4 100 30 '#737373'
$pnlExpPlBtns.Controls.AddRange(@($btnExpPlSelAll, $btnExpPlClearAll))
$pnlExpPlOuter.Controls.Add($pnlExpPlBtns)   # Bottom first

$grpExpPipelines = New-Grp 'Select Pipelines (by ADF folder)' 0 0 100 100; $grpExpPipelines.Dock = 'Fill'
$script:tvExportPipelines = New-Object System.Windows.Forms.TreeView
$script:tvExportPipelines.Dock          = 'Fill'
$script:tvExportPipelines.CheckBoxes    = $true
$script:tvExportPipelines.Font          = New-Object System.Drawing.Font('Consolas', 9)
$script:tvExportPipelines.HideSelection = $false
$grpExpPipelines.Controls.Add($script:tvExportPipelines)
$pnlExpPlOuter.Controls.Add($grpExpPipelines)   # Fill last

# ---- Sub-tab: Triggers ----
$tabExpTriggers = New-Object System.Windows.Forms.TabPage
$tabExpTriggers.Text = 'Triggers'

$pnlExpTrigOuter = New-Object System.Windows.Forms.Panel; $pnlExpTrigOuter.Dock = 'Fill'
$tabExpTriggers.Controls.Add($pnlExpTrigOuter)

$pnlExpTrigBtns = New-Object System.Windows.Forms.Panel; $pnlExpTrigBtns.Dock = 'Bottom'; $pnlExpTrigBtns.Height = 38
$btnExpTrigSelAll  = New-Btn 'Select All'  2  4 100 30 '#737373'
$btnExpTrigClearAll= New-Btn 'Clear All' 108  4 100 30 '#737373'
$pnlExpTrigBtns.Controls.AddRange(@($btnExpTrigSelAll, $btnExpTrigClearAll))
$pnlExpTrigOuter.Controls.Add($pnlExpTrigBtns)   # Bottom first

$grpExpTriggers = New-Grp 'Select Triggers' 0 0 100 100; $grpExpTriggers.Dock = 'Fill'
$script:clbExportTriggers = New-Object System.Windows.Forms.CheckedListBox
$script:clbExportTriggers.Dock           = 'Fill'
$script:clbExportTriggers.Font           = New-Object System.Drawing.Font('Consolas', 9)
$script:clbExportTriggers.CheckOnClick   = $true
$script:clbExportTriggers.BorderStyle    = 'FixedSingle'
$script:clbExportTriggers.IntegralHeight = $false
$grpExpTriggers.Controls.Add($script:clbExportTriggers)
$pnlExpTrigOuter.Controls.Add($grpExpTriggers)   # Fill last

# ---- Sub-tab: Datasets ----
$tabExpDatasets = New-Object System.Windows.Forms.TabPage
$tabExpDatasets.Text = 'Datasets'

$pnlExpDsOuter = New-Object System.Windows.Forms.Panel; $pnlExpDsOuter.Dock = 'Fill'
$tabExpDatasets.Controls.Add($pnlExpDsOuter)

$pnlExpDsBtns = New-Object System.Windows.Forms.Panel; $pnlExpDsBtns.Dock = 'Bottom'; $pnlExpDsBtns.Height = 38
$btnExpDsSelAll  = New-Btn 'Select All'  2  4 100 30 '#737373'
$btnExpDsClearAll= New-Btn 'Clear All' 108  4 100 30 '#737373'
$pnlExpDsBtns.Controls.AddRange(@($btnExpDsSelAll, $btnExpDsClearAll))
$pnlExpDsOuter.Controls.Add($pnlExpDsBtns)   # Bottom first

$grpExpDatasets = New-Grp 'Select Datasets' 0 0 100 100; $grpExpDatasets.Dock = 'Fill'
$script:clbExportDatasets = New-Object System.Windows.Forms.CheckedListBox
$script:clbExportDatasets.Dock           = 'Fill'
$script:clbExportDatasets.Font           = New-Object System.Drawing.Font('Consolas', 9)
$script:clbExportDatasets.CheckOnClick   = $true
$script:clbExportDatasets.BorderStyle    = 'FixedSingle'
$script:clbExportDatasets.IntegralHeight = $false
$grpExpDatasets.Controls.Add($script:clbExportDatasets)
$pnlExpDsOuter.Controls.Add($grpExpDatasets)   # Fill last

$subExportTabCtrl.Controls.AddRange(@($tabExpPipelines, $tabExpTriggers, $tabExpDatasets))

# =================================================================
# Orphaned Resource Cleanup
# =================================================================
$tabOrphan = New-Object System.Windows.Forms.TabPage
$tabOrphan.Text = 'Orphaned Cleanup'

$pnlOrphanOuter = New-Object System.Windows.Forms.Panel; $pnlOrphanOuter.Dock = 'Fill'
$tabOrphan.Controls.Add($pnlOrphanOuter)

$pnlOrphanBottom = New-Object System.Windows.Forms.Panel; $pnlOrphanBottom.Dock = 'Bottom'; $pnlOrphanBottom.Height = 50; $pnlOrphanBottom.BackColor = [System.Drawing.Color]::White
$btnOrphanScan          = New-Btn 'Rescan'                  8 10  90 30 '#737373'
$btnOrphanSelAll        = New-Btn 'Select All'            104 10  90 30 '#737373'
$btnOrphanClearAll      = New-Btn 'Clear All'             200 10  90 30 '#737373'
$script:btnOrphanDelete = New-Btn 'Delete Selected (Commit)' 300 10 210 30 '#DC2626'
$pnlOrphanBottom.Controls.AddRange(@($btnOrphanScan,$btnOrphanSelAll,$btnOrphanClearAll,$script:btnOrphanDelete))

$pnlOrphanTop = New-Object System.Windows.Forms.Panel; $pnlOrphanTop.Dock = 'Top'; $pnlOrphanTop.Height = 30; $pnlOrphanTop.BackColor = [System.Drawing.Color]::White
$script:lblOrphanStatus = New-Lbl 'Load ADF resources on the General tab first, then scan.' 8 6 980 20
$script:lblOrphanStatus.ForeColor = [System.Drawing.Color]::FromArgb(60,60,60)
$pnlOrphanTop.Controls.Add($script:lblOrphanStatus)

$grpOrphans = New-Grp 'Orphaned Resources (zero inbound references)' 0 0 100 100; $grpOrphans.Dock = 'Fill'
$script:tvOrphans = New-Object System.Windows.Forms.TreeView
$script:tvOrphans.Dock = 'Fill'; $script:tvOrphans.CheckBoxes = $true
$script:tvOrphans.Font = New-Object System.Drawing.Font('Consolas',9); $script:tvOrphans.HideSelection = $false
$grpOrphans.Controls.Add($script:tvOrphans)

$pnlOrphanOuter.Controls.Add($grpOrphans)       # Fill first
$pnlOrphanOuter.Controls.Add($pnlOrphanBottom)  # Bottom
$pnlOrphanOuter.Controls.Add($pnlOrphanTop)     # Top

# =================================================================
# Tag and Annotation Manager
# =================================================================
$tabAnnot = New-Object System.Windows.Forms.TabPage
$tabAnnot.Text = 'Annotations'

$splitAnn = New-Object System.Windows.Forms.SplitContainer
$splitAnn.Dock = 'Fill'; $splitAnn.SplitterDistance = 460
$tabAnnot.Controls.Add($splitAnn)

# Left: pipeline tree
$pnlAnnLeft = New-Object System.Windows.Forms.Panel; $pnlAnnLeft.Dock = 'Fill'
$splitAnn.Panel1.Controls.Add($pnlAnnLeft)
$pnlAnnLeftBtns = New-Object System.Windows.Forms.Panel; $pnlAnnLeftBtns.Dock = 'Bottom'; $pnlAnnLeftBtns.Height = 38
$btnAnnSelAll   = New-Btn 'Select All'   2 4 100 30 '#737373'
$btnAnnClearAll = New-Btn 'Clear All'  108 4 100 30 '#737373'
$pnlAnnLeftBtns.Controls.AddRange(@($btnAnnSelAll,$btnAnnClearAll))
$grpAnnPipelines = New-Grp 'Select Pipelines (by ADF folder)' 0 0 100 100; $grpAnnPipelines.Dock = 'Fill'
$script:tvAnnPipelines = New-Object System.Windows.Forms.TreeView
$script:tvAnnPipelines.Dock = 'Fill'; $script:tvAnnPipelines.CheckBoxes = $true
$script:tvAnnPipelines.Font = New-Object System.Drawing.Font('Consolas',9); $script:tvAnnPipelines.HideSelection = $false
$grpAnnPipelines.Controls.Add($script:tvAnnPipelines)
$pnlAnnLeft.Controls.Add($grpAnnPipelines)   # Fill first
$pnlAnnLeft.Controls.Add($pnlAnnLeftBtns)    # Bottom

# Right: action (bottom) + triggers (fill)
$pnlAnnRight = New-Object System.Windows.Forms.Panel; $pnlAnnRight.Dock = 'Fill'
$splitAnn.Panel2.Controls.Add($pnlAnnRight)

$pnlAnnAction = New-Object System.Windows.Forms.Panel; $pnlAnnAction.Dock = 'Bottom'; $pnlAnnAction.Height = 196; $pnlAnnAction.BackColor = [System.Drawing.Color]::White
$grpAnnText = New-Grp 'Annotations  (one per line -- REPLACES the existing array)' 4 4 500 150
$grpAnnText.Anchor = 'Top,Left,Right'
$script:txtAnnotations = New-Object System.Windows.Forms.TextBox
$script:txtAnnotations.Multiline = $true; $script:txtAnnotations.ScrollBars = 'Vertical'
$script:txtAnnotations.Font = New-Object System.Drawing.Font('Consolas',9)
$script:txtAnnotations.Location = New-Object System.Drawing.Point(12,24)
$script:txtAnnotations.Size = New-Object System.Drawing.Size(476,116)
$script:txtAnnotations.Anchor = 'Top,Left,Right'
$grpAnnText.Controls.Add($script:txtAnnotations)
$script:btnAnnApply = New-Btn 'Apply Annotations (Commit)' 4 160 230 30 '#525252'
$pnlAnnAction.Controls.AddRange(@($grpAnnText,$script:btnAnnApply))

$grpAnnTriggers = New-Grp 'Also apply to Triggers (optional)' 0 0 100 100; $grpAnnTriggers.Dock = 'Fill'
$script:clbAnnTriggers = New-Object System.Windows.Forms.CheckedListBox
$script:clbAnnTriggers.Dock = 'Fill'; $script:clbAnnTriggers.Font = New-Object System.Drawing.Font('Consolas',9)
$script:clbAnnTriggers.CheckOnClick = $true; $script:clbAnnTriggers.BorderStyle = 'FixedSingle'; $script:clbAnnTriggers.IntegralHeight = $false
$grpAnnTriggers.Controls.Add($script:clbAnnTriggers)
$pnlAnnRight.Controls.Add($grpAnnTriggers)   # Fill first
$pnlAnnRight.Controls.Add($pnlAnnAction)     # Bottom

# =================================================================
# Concurrency and Timeout Controls
# =================================================================
$tabConc = New-Object System.Windows.Forms.TabPage
$tabConc.Text = 'Concurrency / Timeout'

$splitConc = New-Object System.Windows.Forms.SplitContainer
$splitConc.Dock = 'Fill'; $splitConc.SplitterDistance = 460
$tabConc.Controls.Add($splitConc)

# Left: pipeline tree
$pnlConcLeft = New-Object System.Windows.Forms.Panel; $pnlConcLeft.Dock = 'Fill'
$splitConc.Panel1.Controls.Add($pnlConcLeft)
$pnlConcLeftBtns = New-Object System.Windows.Forms.Panel; $pnlConcLeftBtns.Dock = 'Bottom'; $pnlConcLeftBtns.Height = 38
$btnConcSelAll   = New-Btn 'Select All'   2 4 100 30 '#737373'
$btnConcClearAll = New-Btn 'Clear All'  108 4 100 30 '#737373'
$pnlConcLeftBtns.Controls.AddRange(@($btnConcSelAll,$btnConcClearAll))
$grpConcPipelines = New-Grp 'Select Pipelines (by ADF folder)' 0 0 100 100; $grpConcPipelines.Dock = 'Fill'
$script:tvConcPipelines = New-Object System.Windows.Forms.TreeView
$script:tvConcPipelines.Dock = 'Fill'; $script:tvConcPipelines.CheckBoxes = $true
$script:tvConcPipelines.Font = New-Object System.Drawing.Font('Consolas',9); $script:tvConcPipelines.HideSelection = $false
$grpConcPipelines.Controls.Add($script:tvConcPipelines)
$pnlConcLeft.Controls.Add($grpConcPipelines)   # Fill first
$pnlConcLeft.Controls.Add($pnlConcLeftBtns)    # Bottom

# Right: settings panel
$pnlConcRight = New-Object System.Windows.Forms.Panel; $pnlConcRight.Dock = 'Fill'; $pnlConcRight.BackColor = [System.Drawing.Color]::White
$splitConc.Panel2.Controls.Add($pnlConcRight)

$grpConcSetting = New-Grp 'Pipeline Concurrency' 8 10 500 70; $grpConcSetting.Anchor = 'Top,Left,Right'
$script:chkSetConcurrency = New-Object System.Windows.Forms.CheckBox
$script:chkSetConcurrency.Text = 'Set properties.concurrency'; $script:chkSetConcurrency.AutoSize = $true
$script:chkSetConcurrency.Location = New-Object System.Drawing.Point(12,28); $script:chkSetConcurrency.Font = New-Object System.Drawing.Font('Segoe UI',9.5)
$script:nudConcurrency = New-NUD 230 26 70 1 50 1
$grpConcSetting.Controls.AddRange(@($script:chkSetConcurrency,$script:nudConcurrency))

$grpConcTimeout = New-Grp 'Activity Timeout  (written to every activity that has a policy)' 8 90 500 90; $grpConcTimeout.Anchor = 'Top,Left,Right'
$script:chkSetTimeout = New-Object System.Windows.Forms.CheckBox
$script:chkSetTimeout.Text = 'Set policy.timeout (d.hh:mm:ss)'; $script:chkSetTimeout.AutoSize = $true
$script:chkSetTimeout.Location = New-Object System.Drawing.Point(12,26); $script:chkSetTimeout.Font = New-Object System.Drawing.Font('Segoe UI',9.5)
$lblToD = New-Lbl 'Days'  12 56 36; $script:nudTimeoutDays  = New-NUD 50  54 50 0 365 0
$lblToH = New-Lbl 'Hours' 110 56 40; $script:nudTimeoutHours = New-NUD 156 54 50 0 23 2
$lblToM = New-Lbl 'Mins'  216 56 36; $script:nudTimeoutMins  = New-NUD 256 54 50 0 59 0
$grpConcTimeout.Controls.AddRange(@($script:chkSetTimeout,$lblToD,$script:nudTimeoutDays,$lblToH,$script:nudTimeoutHours,$lblToM,$script:nudTimeoutMins))

$script:btnConcApply = New-Btn 'Apply to Selected Pipelines (Commit)' 8 192 280 30 '#525252'

$lblConcHint = New-Lbl 'Concurrency = max parallel pipeline runs. Timeout is applied per-activity; control activities (no policy) are skipped.' 8 232 480 40
$lblConcHint.Font = New-Object System.Drawing.Font('Segoe UI',8.5,[System.Drawing.FontStyle]::Italic)
$lblConcHint.ForeColor = [System.Drawing.Color]::FromArgb(115, 115, 115); $lblConcHint.Anchor = 'Top,Left,Right'

$pnlConcRight.Controls.AddRange(@($grpConcSetting,$grpConcTimeout,$script:btnConcApply,$lblConcHint))

$mainTabControl.Controls.AddRange(@($tabGeneral,$tabTriggers,$tabMigration,$tabExport,$tabOrphan,$tabAnnot,$tabConc))
$form.Controls.Add($mainTabControl)

# =================================================================
# Resize
# =================================================================
function Update-GenGroupBoxWidths {
    try {
        $w=[Math]::Max(600,$tabGeneral.ClientSize.Width-24)
        $grpLogin.Width=$w; $grpRepo.Width=$w; $grpLoad.Width=$w
        $grpLogin.Location=New-Object System.Drawing.Point(8,8)
        $grpRepo.Location=New-Object System.Drawing.Point(8,($grpLogin.Bottom+10))
        $grpLoad.Location=New-Object System.Drawing.Point(8,($grpRepo.Bottom+10))
        $genFlow.AutoScrollMinSize=New-Object System.Drawing.Size(0,($grpLoad.Bottom+32))
    } catch {}
}
$form.Add_Resize({ Update-GenGroupBoxWidths })

# =================================================================
# Event handlers
# =================================================================
$btnLogin.Add_Click({
    Set-Busy $true
    $lblAccount.Text='Signing in... complete authentication in the browser window.'
    [System.Windows.Forms.Application]::DoEvents()
    try {
        Write-Log 'Initiating Azure login...' 'INFO'
        $connect = @{ ErrorAction = 'Stop' }
        if ($script:TenantId) { $connect['TenantId'] = $script:TenantId }
        $null = Connect-AzAccount @connect
        $script:State.Context=Get-AzContext
        $lblAccount.Text="Signed in as: $($script:State.Context.Account.Id)"
        Write-Log "Signed in as: $($script:State.Context.Account.Id)" 'SUCCESS'
        Invoke-LoadOrgsBackground
    } catch {
        Write-DebugError -ErrorRecord $_ -Context 'Login'
        $lblAccount.Text="Login failed: $($_.Exception.Message)"
        Show-Err "Login failed:`r`n$($_.Exception.Message)"
    } finally { Set-Busy $false; Update-ControlStates }
})
$cmbOrg.Add_SelectedIndexChanged({ if (-not $script:State.SuppressEvents) { $org=[string]$cmbOrg.Text; if (-not [string]::IsNullOrWhiteSpace($org)) { Invoke-LoadProjectsBackground -Org $org } } })
$cmbOrg.Add_Leave({                if (-not $script:State.SuppressEvents) { $org=[string]$cmbOrg.Text; if (-not [string]::IsNullOrWhiteSpace($org)) { Invoke-LoadProjectsBackground -Org $org } } })
$cmbOrg.Add_KeyUp({ if ($_.KeyCode -eq [System.Windows.Forms.Keys]::Return -and -not $script:State.SuppressEvents) { $org=[string]$cmbOrg.Text; if (-not [string]::IsNullOrWhiteSpace($org)) { Invoke-LoadProjectsBackground -Org $org } } })
$cmbProject.Add_SelectedIndexChanged({ if (-not $script:State.SuppressEvents) { $proj=[string]$cmbProject.SelectedItem; if ($proj -notlike '*--*' -and $proj -notlike '*Loading*') { Invoke-LoadReposBackground -Org ([string]$cmbOrg.Text) -Project $proj } } })
$cmbRepo.Add_SelectedIndexChanged({    if (-not $script:State.SuppressEvents) { $repo=[string]$cmbRepo.SelectedItem;  if ($repo -notlike '*--*' -and $repo -notlike '*Loading*') { Invoke-LoadBranchesBackground -Org ([string]$cmbOrg.Text) -Project ([string]$cmbProject.SelectedItem) -Repo $repo } } })
$cmbBranch.Add_SelectedIndexChanged({ if (-not $script:State.SuppressEvents) { Update-ControlStates } })
$btnLoadResources.Add_Click({ Invoke-LoadAdfResources })
$cmbCreateType.Add_SelectedIndexChanged({ Update-TriggerTypePanel })

$cmbLoadExisting.Add_SelectedIndexChanged({
    if ($script:State.SuppressEvents) { return }
    $selName = [string]$cmbLoadExisting.SelectedItem
    if ([string]::IsNullOrWhiteSpace($selName) -or $selName -eq '-- new trigger --') { return }
    $existing = $script:State.Triggers | Where-Object { $_.Name -eq $selName } | Select-Object -First 1
    if ($null -eq $existing) { return }

    # Pre-fill name
    $txtCreateName.Text = $existing.Name

    # Pre-fill type
    $typeMap = @{
        'ScheduleTrigger'       = 'Schedule'
        'TumblingWindowTrigger' = 'Tumbling Window'
        'BlobEventsTrigger'     = 'Storage Event'
    }
    $adfType = Get-TriggerType $existing
    if ($typeMap.ContainsKey($adfType)) {
        $script:State.SuppressEvents = $true
        try { $cmbCreateType.SelectedItem = $typeMap[$adfType] } finally { $script:State.SuppressEvents = $false }
        Update-TriggerTypePanel
    }

    # Pre-check the pipelines already on this trigger
    $plNames  = Get-TriggerPipelineNames $existing
    $onTrigger = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($n in $plNames) { [void]$onTrigger.Add($n) }

    $script:State.SuppressEvents = $true
    try {
        for ($i = 0; $i -lt $clbCreatePipelines.Items.Count; $i++) {
            $clbCreatePipelines.SetItemChecked($i, $onTrigger.Contains([string]$clbCreatePipelines.Items[$i]))
        }
    } finally { $script:State.SuppressEvents = $false }
})
$lbxRemoveTrigger.Add_SelectedIndexChanged({ if (-not $script:State.SuppressEvents) { Update-RemovePipelineList } })

# Arrow buttons: move selected items between On Trigger and Available
$btnMoveRight.Add_Click({
    # On Trigger → Available  (-> points right, removes from trigger)
    $selected = @($lbxOnTrigger.SelectedItems | ForEach-Object { [string]$_ })
    foreach ($item in $selected) {
        $lbxOnTrigger.Items.Remove($item)
        [void]$lbxAvailable.Items.Add($item)
    }
    $lblOnTrigHdr.Text = "On Trigger ($($lbxOnTrigger.Items.Count))"
    $lblAvailHdr.Text  = "Available ($($lbxAvailable.Items.Count))"
    Update-DeleteButtonState
})
$btnMoveLeft.Add_Click({
    # Available → On Trigger  (<- points left, adds to trigger)
    $selected = @($lbxAvailable.SelectedItems | ForEach-Object { [string]$_ })
    foreach ($item in $selected) {
        $lbxAvailable.Items.Remove($item)
        [void]$lbxOnTrigger.Items.Add($item)
    }
    $lblOnTrigHdr.Text = "On Trigger ($($lbxOnTrigger.Items.Count))"
    $lblAvailHdr.Text  = "Available ($($lbxAvailable.Items.Count))"
    Update-DeleteButtonState
})
$btnDeleteTrigger.Add_Click({ Invoke-DeleteTrigger })
$btnRemoveApply.Add_Click({ Invoke-RemovePipelinesFromTrigger })
$btnCreateSelAll.Add_Click({   for ($i=0;$i-lt$clbCreatePipelines.Items.Count;$i++){$clbCreatePipelines.SetItemChecked($i,$true)} })
$btnCreateClearAll.Add_Click({ for ($i=0;$i-lt$clbCreatePipelines.Items.Count;$i++){$clbCreatePipelines.SetItemChecked($i,$false)} })
$btnCreateTrigger.Add_Click({ Invoke-CreateTrigger })
$lbxCloneTrigger.Add_SelectedIndexChanged({ if (-not $script:State.SuppressEvents) { Update-CloneSummary } })
$btnCloneSelAll.Add_Click({   for ($i=0;$i-lt$clbClonePipelines.Items.Count;$i++){$clbClonePipelines.SetItemChecked($i,$true)} })
$btnCloneClearAll.Add_Click({ for ($i=0;$i-lt$clbClonePipelines.Items.Count;$i++){$clbClonePipelines.SetItemChecked($i,$false)} })
$btnClone.Add_Click({ Invoke-CloneTrigger })

# Migration tab events
$cmbMigSrcLS.Add_SelectedIndexChanged({ if (-not $script:State.SuppressEvents) { Update-MigrationDatasetList } })
$btnMigSelAll.Add_Click({   for ($i=0; $i -lt $clbMigDatasets.Items.Count; $i++) { $clbMigDatasets.SetItemChecked($i, $true) } })
$btnMigClearAll.Add_Click({ for ($i=0; $i -lt $clbMigDatasets.Items.Count; $i++) { $clbMigDatasets.SetItemChecked($i, $false) } })
$btnMigrate.Add_Click({ Invoke-MigrateDataSource })

# --- Mass Start/Stop events ---

# AfterCheck: cascade folder checks to children, then refresh trigger list
$script:tvMassPipelines.Add_AfterCheck({
    param($sender, $e)
    if ($script:State.SuppressEvents) { return }
    $script:State.SuppressEvents = $true
    try {
        $tag = [string]$e.Node.Tag
        if ($tag.StartsWith('__FOLDER__')) {
            Set-TreeNodeCheckedRecursive $e.Node $e.Node.Checked
        }
    } finally { $script:State.SuppressEvents = $false }
    Update-AffectedTriggersList
})

$btnMassSelectAll.Add_Click({
    $script:State.SuppressEvents = $true
    try {
        $stack = [System.Collections.Generic.Stack[System.Windows.Forms.TreeNode]]::new()
        foreach ($n in $script:tvMassPipelines.Nodes) { $stack.Push($n) }
        while ($stack.Count -gt 0) {
            $n = $stack.Pop()
            $n.Checked = $true
            foreach ($child in $n.Nodes) { $stack.Push($child) }
        }
    } finally { $script:State.SuppressEvents = $false }
    Update-AffectedTriggersList
})

$btnMassClearAll.Add_Click({
    $script:State.SuppressEvents = $true
    try {
        $stack = [System.Collections.Generic.Stack[System.Windows.Forms.TreeNode]]::new()
        foreach ($n in $script:tvMassPipelines.Nodes) { $stack.Push($n) }
        while ($stack.Count -gt 0) {
            $n = $stack.Pop()
            $n.Checked = $false
            foreach ($child in $n.Nodes) { $stack.Push($child) }
        }
    } finally { $script:State.SuppressEvents = $false }
    Update-AffectedTriggersList
})

$script:btnMassCommit.Add_Click({ Invoke-MassStartStop })
$script:btnMassHistory.Add_Click({ Show-MassStartStopHistory })

# Export tab events
$script:tvExportPipelines.Add_AfterCheck({
    param($sender, $e)
    if ($script:State.SuppressEvents) { return }
    $script:State.SuppressEvents = $true
    try {
        if (([string]$e.Node.Tag).StartsWith('__FOLDER__')) { Set-TreeNodeCheckedRecursive $e.Node $e.Node.Checked }
    } finally { $script:State.SuppressEvents = $false }
})

$btnExpPlSelAll.Add_Click({
    $script:State.SuppressEvents = $true
    try {
        $stack = [System.Collections.Generic.Stack[System.Windows.Forms.TreeNode]]::new()
        foreach ($n in $script:tvExportPipelines.Nodes) { $stack.Push($n) }
        while ($stack.Count -gt 0) { $n = $stack.Pop(); $n.Checked = $true; foreach ($child in $n.Nodes) { $stack.Push($child) } }
    } finally { $script:State.SuppressEvents = $false }
})
$btnExpPlClearAll.Add_Click({
    $script:State.SuppressEvents = $true
    try {
        $stack = [System.Collections.Generic.Stack[System.Windows.Forms.TreeNode]]::new()
        foreach ($n in $script:tvExportPipelines.Nodes) { $stack.Push($n) }
        while ($stack.Count -gt 0) { $n = $stack.Pop(); $n.Checked = $false; foreach ($child in $n.Nodes) { $stack.Push($child) } }
    } finally { $script:State.SuppressEvents = $false }
})

$btnExpTrigSelAll.Add_Click({   for ($i = 0; $i -lt $script:clbExportTriggers.Items.Count; $i++) { $script:clbExportTriggers.SetItemChecked($i, $true) } })
$btnExpTrigClearAll.Add_Click({ for ($i = 0; $i -lt $script:clbExportTriggers.Items.Count; $i++) { $script:clbExportTriggers.SetItemChecked($i, $false) } })

$btnExpDsSelAll.Add_Click({   for ($i = 0; $i -lt $script:clbExportDatasets.Items.Count; $i++) { $script:clbExportDatasets.SetItemChecked($i, $true) } })
$btnExpDsClearAll.Add_Click({ for ($i = 0; $i -lt $script:clbExportDatasets.Items.Count; $i++) { $script:clbExportDatasets.SetItemChecked($i, $false) } })

$script:btnExport.Add_Click({ Invoke-ExportAdfResources })

# --- Orphaned Cleanup events ---
$script:tvOrphans.Add_AfterCheck({
    param($sender, $e)
    if ($script:State.SuppressEvents) { return }
    $script:State.SuppressEvents = $true
    try { if (([string]$e.Node.Tag) -eq '__CAT__') { foreach ($c in $e.Node.Nodes) { $c.Checked = $e.Node.Checked } } }
    finally { $script:State.SuppressEvents = $false }
})
$btnOrphanScan.Add_Click({ Refresh-OrphanScan })
$btnOrphanSelAll.Add_Click({
    $script:State.SuppressEvents = $true
    try { foreach ($cat in $script:tvOrphans.Nodes) { $cat.Checked = $true; foreach ($c in $cat.Nodes) { $c.Checked = $true } } }
    finally { $script:State.SuppressEvents = $false }
})
$btnOrphanClearAll.Add_Click({
    $script:State.SuppressEvents = $true
    try { foreach ($cat in $script:tvOrphans.Nodes) { $cat.Checked = $false; foreach ($c in $cat.Nodes) { $c.Checked = $false } } }
    finally { $script:State.SuppressEvents = $false }
})
$script:btnOrphanDelete.Add_Click({ Invoke-OrphanDelete })

# --- Annotation Manager events ---
$script:tvAnnPipelines.Add_AfterCheck({
    param($sender, $e)
    if ($script:State.SuppressEvents) { return }
    $script:State.SuppressEvents = $true
    try { if (([string]$e.Node.Tag).StartsWith('__FOLDER__')) { Set-TreeNodeCheckedRecursive $e.Node $e.Node.Checked } }
    finally { $script:State.SuppressEvents = $false }
})
$btnAnnSelAll.Add_Click({
    $script:State.SuppressEvents = $true
    try { $stack=[System.Collections.Generic.Stack[System.Windows.Forms.TreeNode]]::new(); foreach ($n in $script:tvAnnPipelines.Nodes){$stack.Push($n)}; while ($stack.Count -gt 0){$n=$stack.Pop();$n.Checked=$true;foreach($c in $n.Nodes){$stack.Push($c)}} }
    finally { $script:State.SuppressEvents = $false }
})
$btnAnnClearAll.Add_Click({
    $script:State.SuppressEvents = $true
    try { $stack=[System.Collections.Generic.Stack[System.Windows.Forms.TreeNode]]::new(); foreach ($n in $script:tvAnnPipelines.Nodes){$stack.Push($n)}; while ($stack.Count -gt 0){$n=$stack.Pop();$n.Checked=$false;foreach($c in $n.Nodes){$stack.Push($c)}} }
    finally { $script:State.SuppressEvents = $false }
})
$script:btnAnnApply.Add_Click({ Invoke-ApplyAnnotations })

# --- Concurrency / Timeout events ---
$script:tvConcPipelines.Add_AfterCheck({
    param($sender, $e)
    if ($script:State.SuppressEvents) { return }
    $script:State.SuppressEvents = $true
    try { if (([string]$e.Node.Tag).StartsWith('__FOLDER__')) { Set-TreeNodeCheckedRecursive $e.Node $e.Node.Checked } }
    finally { $script:State.SuppressEvents = $false }
})
$btnConcSelAll.Add_Click({
    $script:State.SuppressEvents = $true
    try { $stack=[System.Collections.Generic.Stack[System.Windows.Forms.TreeNode]]::new(); foreach ($n in $script:tvConcPipelines.Nodes){$stack.Push($n)}; while ($stack.Count -gt 0){$n=$stack.Pop();$n.Checked=$true;foreach($c in $n.Nodes){$stack.Push($c)}} }
    finally { $script:State.SuppressEvents = $false }
})
$btnConcClearAll.Add_Click({
    $script:State.SuppressEvents = $true
    try { $stack=[System.Collections.Generic.Stack[System.Windows.Forms.TreeNode]]::new(); foreach ($n in $script:tvConcPipelines.Nodes){$stack.Push($n)}; while ($stack.Count -gt 0){$n=$stack.Pop();$n.Checked=$false;foreach($c in $n.Nodes){$stack.Push($c)}} }
    finally { $script:State.SuppressEvents = $false }
})
$script:btnConcApply.Add_Click({ Invoke-ApplyConcurrencyTimeout })

$form.Add_Load({
    if (-not ($script:State.Keys -contains 'LoadingResources')) { $script:State['LoadingResources']=$false }
    Update-GenGroupBoxWidths
    Update-ControlStates
    Update-TriggerTypePanel
    Update-UtcPreview
    Write-Log 'ADF Bulk Action Tool started.' 'INFO'
    Write-Log "Diagnostics: $script:DiagFolder" 'INFO'
})

# -----------------------------------------------------------------
# Launch
# -----------------------------------------------------------------
$form.ShowDialog() | Out-Null
try { Stop-Transcript } catch {}

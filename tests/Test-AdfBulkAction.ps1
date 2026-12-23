Set-StrictMode -Version 2.0; $ErrorActionPreference='Stop'
$ast=[System.Management.Automation.Language.Parser]::ParseFile((Join-Path (Split-Path $PSScriptRoot -Parent) 'ADF-BulkAction.ps1'),[ref]$null,[ref]$null)
$want='Get-RepoBase','Invoke-AdoGet','Get-BranchTip','Invoke-AdoCommit','Set-TriggerStartTime','Set-CommittedState','Add-AdfReferences','Get-TriggerPipelineNames','Build-ScheduleTriggerJson','Build-TumblingWindowJson','Set-ActivityTimeoutsRecursive','Get-TriggerType'
$ast.FindAll({param($n)$n -is [System.Management.Automation.Language.FunctionDefinitionAst]},$true)|?{$want -contains $_.Name}|%{Invoke-Expression $_.Extent.Text}
$f=0; function ok($c,$m){ if($c){"PASS $m"}else{"FAIL $m";$script:f++} }
$script:State=@{LoadedTip=$null}
$script:refs=@([pscustomobject]@{name='refs/heads/main-old';objectId='OLD'},[pscustomobject]@{name='refs/heads/main';objectId='A1'})
function Invoke-RestMethod { param($Uri,$Headers,$Method,$Body,$ContentType,$ErrorAction) if($Uri -match '/refs\?'){return [pscustomobject]@{value=$script:refs}} $script:sent=$Body;$script:ct=$ContentType; [pscustomobject]@{refUpdates=@([pscustomobject]@{newObjectId='B2'})} }
ok ((Get-BranchTip o p r main t) -eq 'A1') 'exact branch chosen over prefix match'
$threw=$false; try{Get-BranchTip o p r mai t}catch{$threw=$true}; ok $threw 'missing branch reported'
$script:State.LoadedTip='A1'
Invoke-AdoCommit -Org o -Project p -Repo r -Branch main -Token t -Message 'Größe' -Changes @(@{Path='/trigger/a.json';Content='{"d":"naïve 日本"}';ChangeType='edit'})|Out-Null
ok ($script:sent -is [byte[]] -and [Text.Encoding]::UTF8.GetString($script:sent) -match '日本') 'body sent as UTF-8 bytes'
ok ($script:State.LoadedTip -eq 'B2') 'tip advances after commit'
$threw=$false; try{Invoke-AdoCommit -Org o -Project p -Repo r -Branch main -Token t -Message m -Changes @()}catch{$threw=$_ -match 'new commits'}; ok $threw 'commit refused when branch moved'
$u=[datetime]::SpecifyKind([datetime]'2026-01-15T15:00:00','Utc')
$s='{"properties":{"type":"ScheduleTrigger","typeProperties":{"recurrence":{"frequency":"Day","timeZone":"UTC"}}}}'|ConvertFrom-Json; Set-TriggerStartTime $s $u
ok ($s.properties.typeProperties.recurrence.startTime -eq '2026-01-15T15:00:00Z' -and -not $s.properties.typeProperties.PSObject.Properties['startTime']) 'schedule start goes in recurrence'
$b='{"properties":{"type":"BlobEventsTrigger","typeProperties":{"scope":"x"}}}'|ConvertFrom-Json; Set-TriggerStartTime $b $u; ok (-not $b.properties.typeProperties.PSObject.Properties['startTime']) 'event trigger gets no start time'
$w='{"properties":{"type":"TumblingWindowTrigger","typeProperties":{"frequency":"Hour"}}}'|ConvertFrom-Json; Set-TriggerStartTime $w $u; ok ($w.properties.typeProperties.startTime -eq '2026-01-15T15:00:00Z') 'tumbling start in UTC'
$ls='{"name":"Sql1","properties":{"type":"AzureSqlDatabase","typeProperties":{"password":{"type":"AzureKeyVaultSecret","store":{"referenceName":"KV1","type":"LinkedServiceReference"}}}}}'|ConvertFrom-Json
$df='{"properties":{"typeProperties":{"sources":[{"dataset":{"referenceName":"DS9","type":"DatasetReference"}}]}}}'|ConvertFrom-Json
$d=[Collections.Generic.HashSet[string]]::new();$l=[Collections.Generic.HashSet[string]]::new();$p=[Collections.Generic.HashSet[string]]::new()
foreach($x in $ls,$df){Add-AdfReferences $x $d $l $p}; ok ($l.Contains('KV1') -and $d.Contains('DS9')) 'key vault and data flow references found'
$t=[pscustomobject]@{Raw='old';Json=$null}; $pend=[Collections.Generic.List[hashtable]]::new(); $pend.Add(@{Target=$t;Raw='new';Json=1}); Set-CommittedState $pend; ok ($t.Raw -eq 'new') 'memory updated after commit'
"$f failure(s)"; exit $f

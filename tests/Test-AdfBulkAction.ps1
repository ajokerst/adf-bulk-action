<#
    Checks the parts of ADF-BulkAction.ps1 that need no window and no Azure connection:
    the JSON reader/writer, diff, git ids, list model, XAML, and the functions that decide what gets written.
    Nothing is downloaded or committed. Run:  pwsh -NoProfile -File .\tests\Test-AdfBulkAction.ps1
    Needs PowerShell 7.3 or later.
#>
$ErrorActionPreference = 'Stop'
$script:Path = Join-Path (Split-Path $PSScriptRoot -Parent) 'ADF-BulkAction.ps1'
$errs = $null
$ast = [System.Management.Automation.Language.Parser]::ParseFile($script:Path, [ref]$null, [ref]$errs)
$script:fail = 0; $script:pass = 0
function ok { param($Condition, [string]$Name) if ($Condition) { $script:pass++; "PASS $Name" } else { $script:fail++; "FAIL $Name" } }
function throws { param([scriptblock]$Do, [string]$Like = '*') try { & $Do | Out-Null; $false } catch { "$_" -like $Like } }
ok ($errs.Count -eq 0) 'script parses'

# ---- pull the pieces out of the script without running it ----
function Get-Assigned { param([string]$Var) $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq $Var }, $true) | Select-Object -First 1 }
$typeSource = (Get-Assigned '$script:TypeSource').Right.Expression.Value
Add-Type -TypeDefinition $typeSource -CompilerOptions '-langversion:5' -IgnoreWarnings -WarningAction SilentlyContinue
ok ([bool]('AdfTool.Json' -as [type])) 'embedded C# compiles as C# 5 (what Windows PowerShell 5.1 has)'
. ([scriptblock]::Create(((Get-Assigned '$script:Lib').Right.Expression.ScriptBlock.EndBlock.Extent.Text)))
foreach ($f in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false)) { . ([scriptblock]::Create($f.Extent.Text)) }
foreach ($f in $ast.EndBlock.Statements | Where-Object { $_ -is [System.Management.Automation.Language.FunctionDefinitionAst] }) { . ([scriptblock]::Create($f.Extent.Text)) }
foreach ($v in '$script:RefFolder', '$script:TypeNames', '$script:Days', '$script:DateForms', '$script:Themes', '$script:Jobs.Commit') { . ([scriptblock]::Create($(if ($v -eq '$script:Jobs.Commit') { '$script:Jobs = @{}; ' } else { '' }) + (Get-Assigned $v).Extent.Text)) }

# ---- JSON ----
function Test-Round { param([string]$Text, [string]$Name) ok ([AdfTool.Json]::WriteLike([AdfTool.Json]::Parse($Text), $Text) -ceq $Text) $Name }
$sample = @'
{
	"name": "Pipe é 日本 😀",
	"properties": {
		"activities": [
			{
				"name": "Copy",
				"type": "Copy",
				"policy": {
					"timeout": "0.12:00:00",
					"retry": 0
				},
				"typeProperties": {
					"query": {
						"value": "select 'a\\b' as \"c\"\r\n\tfrom t\b\f\u0001",
						"type": "Expression"
					},
					"__type": "kept",
					"big": 9007199254740993,
					"huge": 123456789012345678901234,
					"decimal": 1.50,
					"negative": -12,
					"zero": 0.0,
					"flags": [
						true,
						false,
						null
					],
					"emptyObject": {},
					"emptyArray": [],
					"one": [
						"x"
					],
					"date": "2026-01-01T00:00:00Z",
					"html": "<a href='x'>&</a>"
				}
			}
		],
		"annotations": []
	}
}
'@.Replace("`r`n", "`n")
Test-Round $sample 'round trip, tabs and LF, byte for byte'
Test-Round ($sample.Replace("`n", "`r`n")) 'round trip, CRLF'
Test-Round ($sample.Replace("`t", '    ') + "`n") 'round trip, four spaces and final newline'
$deep = '{"a":' * 60 + '1' + '}' * 60
ok (([AdfTool.Json]::Write([AdfTool.Json]::Parse($deep), '', '') -replace '\s', '') -eq $deep) 'deep nesting is not cut off'
ok ([AdfTool.Json]::Write([AdfTool.Json]::Parse('["\/\u00e9",1e2]'), '', '') -ceq '["/é",100]') 'known rewrite: optional escapes and exponent numbers are normalised'
foreach ($bad in '', '{"a":1,}', '{"a":1}x', '{"A":1,"a":2}', '{"a":"b', '[1 2]') { ok (throws { [AdfTool.Json]::Parse($bad) }) "rejects bad JSON: $bad" }
ok ([AdfTool.Json]::Parse("$([char]0xFEFF){}") -ne $null) 'byte order mark is accepted'

# ---- git ids and diff ----
ok ([AdfTool.Git]::BlobId([byte[]]@()) -eq 'e69de29bb2d1d6434b8b29ae775ad8c2e48c5391') 'git id of an empty file'
ok ([AdfTool.Git]::BlobId([Text.Encoding]::ASCII.GetBytes("hello`n")) -eq 'ce013625030ba8dba906f756967f9e9ca394464a') 'git id of hello'
$rand = New-Object Random 7; $good = $true
foreach ($round in 1..200) {
    $a = @(1..$rand.Next(1, 30) | ForEach-Object { "l$($rand.Next(8))" }); $b = @(1..$rand.Next(1, 30) | ForEach-Object { "l$($rand.Next(8))" })
    $d = [AdfTool.Diff]::Compare(($a -join "`n"), ($b -join "`n"), -1)
    $old = @($d.Lines | Where-Object { $_.Kind -ne 'Add' } | ForEach-Object Text) -join ','
    $new = @($d.Lines | Where-Object { $_.Kind -ne 'Del' } | ForEach-Object Text) -join ','
    if ($old -cne ($a -join ',') -or $new -cne ($b -join ',')) { $good = $false }
}
ok $good 'diff rebuilds both sides (200 random pairs)'
$d = [AdfTool.Diff]::Compare("1`n2`n3`n4`n5`n6`n7`n8`n9", "1`n2`n3`n4`nX`n6`n7`n8`n9", 2)
ok ($d.Added -eq 1 -and $d.Removed -eq 1 -and @($d.Lines | Where-Object Kind -eq 'Skip').Count -eq 2) 'diff counts and folds unchanged lines'

# ---- list model ----
$p = New-Object AdfTool.Picker
$null = $p.Add('F/G', 'alpha', '', 1); $null = $p.Add('', 'beta', '', 2); $null = $p.Add('F', 'gamma', '', 3)
$p.SetFilter('alp'); $p.CheckVisible($true)
ok (($p.CheckedNames() -join ',') -eq 'alpha' -and $p.VisibleCount -eq 1) 'filter then select all ticks only what is shown'
$p.SetFilter('gamma'); ok ($p.HiddenCheckedCount -eq 1) 'hidden ticks are counted'
$p.SetFilter(''); $p.CheckOnly([string[]]@('gamma', 'beta')); ok ($p.CheckedCount -eq 2 -and $p.Roots[0].IsChecked -eq $null) 'folder shows a mixed state'

# ---- XAML ----
$script:Xaml = $null
$inXaml = $false
foreach ($s in $ast.EndBlock.Statements) {
    if ($s.Extent.Text -like 'function Get-PickerXaml*') { $inXaml = $true }
    if ($inXaml) { . ([scriptblock]::Create($s.Extent.Text)) }
    if ($s.Extent.Text -like '$script:Xaml =*') { break }
}
$doc = $null; try { $doc = [xml]$script:Xaml } catch { Write-Host $_ }
ok ($null -ne $doc) 'the window XAML is well formed'
$names = @([regex]::Matches($script:Xaml, 'x:Name="(\w+)"') | ForEach-Object { $_.Groups[1].Value })
$text = $ast.Extent.Text
$used = @([regex]::Matches($text, '\$ui\.(\w+)') | ForEach-Object { $_.Groups[1].Value } | Where-Object { $_ -notin 'ContainsKey', 'Keys', 'Count' })
$used += @([regex]::Matches($text, "\`$ui\['(\w+)'\]|(?:On-Click|On-Pick|On-Tick)\s+'(\w+)'") | ForEach-Object { $_.Groups[1].Value + $_.Groups[2].Value })
$pages = 'Connect', 'Edit', 'Create', 'Clone', 'Mass', 'MigDs', 'MigIr', 'Export', 'Orphan', 'Annot', 'Conc'
$used += $pages | ForEach-Object { "Nav$_"; "Pg$_" }
$used += 'Cr', 'Cl', 'Ms', 'MigDs', 'MigIr', 'ExPl', 'ExTr', 'ExDs', 'ExLs', 'ExDf', 'Or', 'AnPl', 'AnTr', 'Co' | ForEach-Object { "${_}Tree"; "${_}All"; "${_}None"; "${_}Search"; "${_}Count"; "${_}Title"; "${_}Empty" }
$used += 'EdTrig', 'ClTrig', 'MsHit', 'EdOn', 'EdOff' | ForEach-Object { "${_}List"; "${_}Search"; "${_}Count"; "${_}Empty" }
$used += $script:Days | ForEach-Object { "D$_" }
$used += 'Pl', 'Tr', 'Ds', 'Ls', 'Df' | ForEach-Object { "ExTab$_"; "Ex${_}Card" }
$used += 'ScInt', 'ScStart', 'ScEnd', 'ScHours', 'ScMins', 'TwInt', 'TwStart', 'TwDelay', 'TwConc', 'TwRetry', 'TwWait', 'BlScope', 'BlBegin', 'BlEnd', 'ClStart', 'CoConc', 'CoDays', 'CoHours', 'CoMins', 'MigDsFrom', 'MigDsTo', 'MigIrFrom', 'MigIrTo', 'MigDsNote', 'MigIrNote', 'BtnMigDs', 'BtnMigIr'
$missing = @($used | Sort-Object -Unique | Where-Object { $names -cnotcontains $_ })
ok ($missing.Count -eq 0) "every control the code uses exists ($($missing -join ', '))"
ok (@($names | Group-Object | Where-Object { $_.Count -gt 1 -and $_.Name -notin 'b', 'p', 't', 'r', 'ex', 'kids', 'ph', 'ck', 'mx', 'bar', 'i', 'tb', 'cp', 'run', 'tt', 'sb', 'PART_ContentHost', 'PART_EditableTextBox', 'PART_Popup', 'PART_Track', 'PART_Indicator', 'PART_Header', 'PART_VerticalScrollBar', 'PART_HorizontalScrollBar' }).Count -eq 0) 'window control names are unique'
$keys = @([regex]::Matches($script:Xaml, 'DynamicResource (\w+)') | ForEach-Object { $_.Groups[1].Value } | Sort-Object -Unique)
ok (@($keys | Where-Object { -not $script:Themes.Light[$_] -or -not $script:Themes.Dark[$_] }).Count -eq 0) 'both themes define every colour the window asks for'
$static = @([regex]::Matches($script:Xaml, 'StaticResource (\w+)\}') | ForEach-Object { $_.Groups[1].Value } | Sort-Object -Unique)
$defined = @([regex]::Matches($script:Xaml, 'x:Key="(\w+)"') | ForEach-Object { $_.Groups[1].Value })
ok (@($static | Where-Object { $defined -notcontains $_ }).Count -eq 0) 'every static resource is defined'

# contrast (WCAG)
function Get-Lum { param([string]$Hex) $h = $Hex.Substring($Hex.Length - 6); $c = 0, 2, 4 | ForEach-Object { $v = [Convert]::ToInt32($h.Substring($_, 2), 16) / 255; if ($v -le 0.03928) { $v / 12.92 } else { [Math]::Pow(($v + 0.055) / 1.055, 2.4) } }; 0.2126 * $c[0] + 0.7152 * $c[1] + 0.0722 * $c[2] }
function Get-Ratio { param($A, $B) $x = Get-Lum $A; $y = Get-Lum $B; ([Math]::Max($x, $y) + 0.05) / ([Math]::Min($x, $y) + 0.05) }
foreach ($n in 'Light', 'Dark') {
    $t = $script:Themes[$n]
    $low = @(foreach ($pair in @('Text:Bg', 'Text:Surface', 'Text:AccentSoft', 'Text2:Surface', 'Text2:Bg', 'OnAccent:Accent', 'OnAccent:AccentHover', 'AccentText:Surface', 'OnDanger:Danger', 'DangerText:Surface', 'Success:SuccessSoft', 'WarnText:WarnSoft', 'ToastText:ToastBg', 'Text:AddBg', 'Text:DelBg')) { $f, $b = $pair -split ':'; if ((Get-Ratio $t[$f] $t[$b]) -lt 4.5) { $pair } })
    ok ($low.Count -eq 0) "$n theme text contrast is at least 4.5:1 $($low -join ' ')"
    ok ((Get-Ratio $t.Accent $t.Surface) -ge 3) "$n theme focus ring contrast is at least 3:1"
}

# ---- stubs for the functions that change things ----
function Write-Log { param($Message, $Level) }
function Show-Message { $script:Said = $args[1]; $script:SaidTitle = $args[0]; $false }
function Show-Toast { param($Text) $script:Toast = $Text }
function Test-Problems { $script:Problems.Count -eq 0 }
function Add-Problem { param($Name, $Text) $script:Problems.Add($Text) }
$script:Problems = New-Object 'System.Collections.Generic.List[string]'
$script:RealSubmit = ${function:Submit-Changes}
function Submit-Changes { param($Title, $Message, [array]$Changes, $Sub, $NoChange) $script:Got = @($Changes | Where-Object { $_ }); $script:Title = $Title; $script:Msg = $Message; $true }
$script:n = 0
function New-Res { param($Folder, $Name, $Json) $script:n++; New-AdfResource $Folder "/$Folder/$Name.json" ('{0:x40}' -f $script:n) $Json '' }
function Get-New { param($Change) [AdfTool.Json]::Parse($Change.NewText) }
function New-Trigger { param($Name, $Type, $State, [string[]]$Pipes)
    $refs = @($Pipes | ForEach-Object { '{"pipelineReference":{"referenceName":"' + $_ + '","type":"PipelineReference"},"parameters":{"k":"' + $_ + '"}}' }) -join ','
    $body = if ($Type -eq 'TumblingWindowTrigger') { '"pipeline":' + $refs + ',"typeProperties":{"frequency":"Hour","interval":1,"startTime":"2026-01-01T00:00:00Z"}' }
            else { '"pipelines":[' + $refs + '],"typeProperties":{"recurrence":{"frequency":"Week","interval":1,"startTime":"2026-01-01T06:00:00Z","timeZone":"UTC","schedule":{"weekDays":["Monday","Friday"]}}}' }
    New-Res 'trigger' $Name ('{"name":"' + $Name + '","properties":{"annotations":[],"runtimeState":"' + $State + '",' + $body + ',"type":"' + $Type + '"}}')
}
function New-Pipe { param($Name) New-Res 'pipeline' $Name ('{"name":"' + $Name + '","properties":{"activities":[{"name":"loop","type":"ForEach","typeProperties":{"activities":[{"name":"c","type":"Copy","policy":{"retry":1}}]}},{"name":"w","type":"Wait"}],"annotations":["Old"]}}') }
function New-Ctl { [pscustomobject]@{ Text = ''; IsChecked = $false; SelectedItem = $null; SelectedIndex = 0 } }
$ui = @{}; foreach ($x in $names) { $ui[$x] = New-Ctl }
$script:Pick = @{}; foreach ($x in 'Cr', 'Cl', 'Ms', 'AnPl', 'AnTr', 'Co', 'MigDs', 'MigIr', 'Or', 'ExPl', 'ExTr', 'ExDs', 'ExLs', 'ExDf') { $script:Pick[$x] = New-Object AdfTool.Picker }
function Set-Ticks { param($Id, [string[]]$All, [string[]]$On, $Tags) $p = $script:Pick[$Id]; $p.Clear(); foreach ($a in $All) { $null = $p.Add('', $a, '', $(if ($Tags) { $Tags[$a] })) }; $p.CheckOnly([string[]]$On) }

$pipes = @(New-Pipe 'P1'; New-Pipe 'P2'; New-Pipe 'P3')
$t1 = New-Trigger 'T1' 'ScheduleTrigger' 'Stopped' 'P1', 'P2'
$tw = New-Trigger 'TW' 'TumblingWindowTrigger' 'Started' 'P1'
Set-Resources (@($pipes) + $t1 + $tw)
ok (@(Get-Res 'pipeline')[0].Count -eq 3 -and (Get-Res 'dataset').Count -eq 0) 'resource lists'

# pipeline list edits
$j = Copy-Json $t1; Set-TriggerPipelines $j ([string[]]@('P2', 'P3'))
$l = @($j.properties.pipelines)
ok ($l.Count -eq 2 -and $l[0].parameters.k -eq 'P2' -and $l[1].pipelineReference.referenceName -eq 'P3') 'kept entries keep their parameters'
$dup = New-Trigger 'D' 'ScheduleTrigger' 'Stopped' 'P1', 'P1'
$dup.Raw = $dup.Raw.Replace('"k":"P1"}},', '"k":"first"}},')
$j = Copy-Json $dup; Set-TriggerPipelines $j ([string[]]@('P1', 'P1'))
ok ((@($j.properties.pipelines | ForEach-Object { $_.parameters.k }) -join ',') -eq 'first,P1') 'a pipeline listed twice keeps both sets of parameters'
ok (throws { Set-TriggerPipelines (Copy-Json $tw) @() } '*must keep a pipeline*') 'tumbling window cannot lose its pipeline'
ok (throws { Set-TriggerPipelines (Copy-Json $tw) ([string[]]@('P1', 'P2')) } '*only one*') 'tumbling window takes one pipeline'
$j = Copy-Json $tw; $j.properties.type = 'ScheduleTrigger'; Set-TriggerPipelines $j ([string[]]@('P1'))
ok ($null -eq $j.properties.PSObject.Properties['pipeline'] -and @($j.properties.pipelines).Count -eq 1) 'changing type from tumbling drops the single pipeline entry'
ok ($null -eq (New-Change 'edit' $t1 -Json (Copy-Json $t1))) 'an edit that changes nothing is skipped'

# start and stop
Set-Ticks 'Ms' 'P1', 'P2', 'P3' 'P1'
function Get-MassState { 'Started' }
function Read-History { }
$script:HistoryFile = Join-Path ([IO.Path]::GetTempPath()) "adf-hist-$PID.json"
ok ((@(Get-MassTriggers | ForEach-Object Name) -join ',') -eq 'T1,TW') 'triggers found from pipelines'
Submit-Mass
ok ($script:Got.Count -eq 1 -and (Get-New $script:Got[0]).properties.runtimeState -eq 'Started') 'start changes only the stopped trigger'
ok ($script:Got[0].Diff.Added -eq 1 -and $script:Got[0].Diff.Removed -eq 1) 'start changes one line'
ok (@([AdfTool.Json]::Parse([IO.File]::ReadAllText($script:HistoryFile)))[0].AffectedTriggers -join '' -eq 'T1') 'history is written'
Remove-Item $script:HistoryFile

# create and edit
function Set-ScheduleForm {
    $script:Problems.Clear(); foreach ($x in 'CrTumb', 'CrBlob', 'CrStart') { $ui[$x].IsChecked = $false }
    $ui.ScFreq.SelectedItem = 'Week'; $ui.ScTz.SelectedItem = 'UTC'; $ui.ScInt.Text = '1'; $ui.ScStart.Text = '2026-03-01 06:00:00'; $ui.ScEnd.Text = ''; $ui.ScHours.Text = '6'; $ui.ScMins.Text = '0'
    foreach ($d in $script:Days) { $ui["D$d"].IsChecked = $d -eq 'Monday' }
}
$script:CrBase = $null; $script:CrFirst = @{}; Set-ScheduleForm; $ui.CrName.Text = 'New1'; Set-Ticks 'Cr' 'P1', 'P2' 'P2'
Submit-Create
$c = $script:Got[0]
ok ($c.Kind -eq 'add' -and $c.Path -eq '/trigger/New1.json') 'new trigger file'
ok ($c.NewText -match '"weekDays":\s*\[\s*"Monday"\s*\]') 'a single week day is written as a list'
ok ($c.NewText -match '"hours":\s*\[\s*6\s*\]' -and $c.NewText -match '"startTime": "2026-03-01T06:00:00Z"' -and $c.NewText -match '"runtimeState": "Stopped"') 'schedule values'
$ui.CrName.Text = 'bad/name'; $script:Got = @(); Set-ScheduleForm; Submit-Create
ok ($script:Got.Count -eq 0) 'a name with a slash is refused'
$script:CrBase = $t1; Set-ScheduleForm; $ui.CrName.Text = 't1'; Set-Ticks 'Cr' 'P1', 'P2' 'P1', 'P2'
Submit-Create
ok ($script:Got[0].Kind -eq 'edit' -and (Get-New $script:Got[0]).name -ceq 'T1') 'editing keeps the name matching the file'
$script:CrBase = $null; Set-ScheduleForm; $ui.CrBlob.IsChecked = $false; $ui.CrTumb.IsChecked = $true; $ui.CrName.Text = 'TwNew'; Set-Ticks 'Cr' 'P1', 'P2' 'P3'
Set-Ticks 'Cr' 'P1', 'P2' 'P2'; $ui.TwFreq.SelectedItem = 'Hour'; $ui.TwInt.Text = '2'; $ui.TwStart.Text = '2026-03-01 00:00:00'; $ui.TwDelay.Text = '00:05:00'; $ui.TwConc.Text = '1'; $ui.TwRetry.Text = '0'; $ui.TwWait.Text = '30'
Submit-Create
$o = Get-New $script:Got[0]
ok ($o.properties.pipeline.pipelineReference.referenceName -eq 'P2' -and $null -eq $o.properties.PSObject.Properties['pipelines'] -and $o.properties.typeProperties.delay -eq '00:05:00') 'tumbling window trigger'

$orphanTw = New-Trigger 'TwGone' 'TumblingWindowTrigger' 'Stopped' 'Deleted'
$script:CrBase = $orphanTw; $script:Got = @(); Set-ScheduleForm; $ui.CrTumb.IsChecked = $true; $ui.CrName.Text = 'TwGone'; Set-Ticks 'Cr' 'P1', 'P2' 'P2'
Submit-Create
ok ((Get-New $script:Got[0]).properties.pipeline.pipelineReference.referenceName -eq 'P2') 'a tumbling window whose pipeline is gone can be pointed at another'
$script:CrBase = $null

# clone
$ui.ClTrigList.SelectedItem = [pscustomobject]@{ Tag = $t1 }; $ui.ClWhen.SelectedIndex = 0; $ui.ClRun.IsChecked = $true; $ui.ClStrip.IsChecked = $true
Set-Ticks 'Cl' 'P1', 'P2', 'P3' 'P1', 'P3'
Submit-Clone
$adds = @($script:Got | Where-Object Kind -eq 'add'); $edit = @($script:Got | Where-Object Kind -eq 'edit')
ok ($adds.Count -eq 2 -and $adds[0].FileName -match '^P1_[0-9a-f]{8}$' -and (Get-New $adds[0]).name -eq $adds[0].FileName) 'one copy per pipeline'
ok (@((Get-New $edit[0]).properties.pipelines).Count -eq 1) 'original loses the copied pipelines'
$ui.ClTrigList.SelectedItem = [pscustomobject]@{ Tag = $tw }; $script:Got = @(); Set-Ticks 'Cl' 'P1' 'P1'; Submit-Clone
ok ($script:Got.Count -eq 0 -and $script:SaidTitle -like '*keep its pipeline*') 'clone will not empty a tumbling window original'

# annotations, concurrency
$tags = @{ P1 = $pipes[0]; P2 = $pipes[1] }
Set-Ticks 'AnPl' 'P1', 'P2' 'P1', 'P2' $tags; Set-Ticks 'AnTr' 'T1' @()
function Set-Mode { param($m) $ui.AnAdd.IsChecked = $m -eq 'Add'; $ui.AnDel.IsChecked = $m -eq 'Remove' }
Set-Mode 'Add'; $ui.AnText.Text = "old`nNew"; Submit-Annotations
ok (((Get-New $script:Got[0]).properties.annotations -join ',') -ceq 'Old,New') 'add annotations'
Set-Mode 'Remove'; $ui.AnText.Text = 'old'; Submit-Annotations
ok ($script:Got[0].NewText -match '"annotations": \[\]') 'remove the last annotation'
Set-Mode 'Replace'; $ui.AnText.Text = 'Old'; $script:Got = @(); Submit-Annotations
ok ($script:Got.Count -eq 0 -and $script:Title -eq 'Replace annotations on 0 files') 'unchanged files are not counted'
Set-Ticks 'Co' 'P1' 'P1' $tags; $ui.CoDoConc.IsChecked = $true; $ui.CoDoTime.IsChecked = $true; $ui.CoConc.Text = '3'; $ui.CoDays.Text = '0'; $ui.CoHours.Text = '2'; $ui.CoMins.Text = '0'
$script:Problems.Clear(); Submit-Concurrency
$o = Get-New $script:Got[0]
ok ($o.properties.concurrency -eq 3 -and $o.properties.activities[0].typeProperties.activities[0].policy.timeout -eq '0.02:00:00') 'concurrency and nested timeout'

# orphans
function New-Ref { param($Name, $Type) '{"referenceName":"' + $Name + '","type":"' + $Type + '"}' }
$all = @(
    New-Res 'linkedService' 'KV' '{"properties":{"type":"AzureKeyVault"}}'
    New-Res 'linkedService' 'Sql' ('{"properties":{"type":"AzureSqlDatabase","typeProperties":{"password":{"type":"AzureKeyVaultSecret","store":' + (New-Ref 'KV' 'LinkedServiceReference') + '}}}}')
    New-Res 'linkedService' 'Staging' '{"properties":{"type":"AzureBlobStorage"}}'
    New-Res 'linkedService' 'Unused' '{"properties":{"type":"AzureBlobStorage"}}'
    New-Res 'linkedService' 'Odd' '{"properties":{"type":"AzureBlobStorage"}}'
    New-Res 'dataset' 'InPipe' ('{"properties":{"linkedServiceName":' + (New-Ref 'Sql' 'LinkedServiceReference') + '}}')
    New-Res 'dataset' 'InFlow' '{"properties":{}}'
    New-Res 'dataset' 'Broken' '{"properties":{}}'
    New-Res 'dataset' 'Free' '{"properties":{}}'
    New-Res 'dataflow' 'Flow' ('{"properties":{"typeProperties":{"sources":[{"dataset":' + (New-Ref 'InFlow' 'DatasetReference') + '}]}}}')
    New-Res 'integrationRuntime' 'Ssis' ('{"properties":{"typeProperties":{"staging":' + (New-Ref 'Staging' 'LinkedServiceReference') + '}}}')
    New-Res 'factory' 'f' ('{"properties":{"x":' + (New-Ref 'Odd' 'SomethingNewReference') + '}}')
    New-Res 'pipeline' 'Main' ('{"properties":{"activities":[{"inputs":[' + (New-Ref 'InPipe' 'DatasetReference') + ']}]}}')
    New-Res 'pipeline' 'Bad' '{"a":{"referenceName":"Broken"},}'
    New-Trigger 'Empty' 'ScheduleTrigger' 'Stopped' @()
)
Set-Resources $all
function Set-Picker { param($Id, $Rows, [switch]$Fresh) $script:Rows = $Rows }
function Show-If { }
$ui.BtnOrphan = [pscustomobject]@{ IsEnabled = $true }
Update-Orphans
$found = @($script:Rows | ForEach-Object Name) -join ','
ok ($found -eq 'Empty,Free,Unused') "orphans are only the really unused ones ($found)"
ok (-not $script:OrBlocked) 'a file with bad JSON does not block deleting'
Set-Resources ($all + (New-AdfResource 'pipeline' '/pipeline/Lost.json' 'x' '' 'Could not be downloaded.'))
Update-Orphans; ok ($script:OrBlocked) 'a missing download blocks deleting'

# commit: concurrency checks
$script:Remote = @{ '/trigger/T1.json' = 'aaa' }; $script:Tip = 'tip1'; $script:Posted = $null
function New-AdoClient { }
function Get-BranchTip { $script:Tip }
function Get-FolderFiles { $script:Remote.Keys | ForEach-Object { [pscustomobject]@{ Path = $_; ObjectId = $script:Remote[$_] } } }
$script:RealAdo = ${function:Invoke-Ado}
function Invoke-Ado { param($Client, $Method, $Url, $Body) $script:Posted = $Body; [AdfTool.Json]::Parse('{"refUpdates":[{"newObjectId":"tip9"}]}') }
function Invoke-Commit { param($Changes, $Base = 'tip1')
    $sync = [hashtable]::Synchronized(@{ Changes = $Changes; Org = 'o'; Project = 'p'; Repo = 'r'; Branch = 'main'; Message = 'm "q" é'; Conflicts = @(); CommitId = ''; Ids = @{}; BaseTip = $Base; PushedOn = ''; Log = [Collections.ArrayList]@() })
    $script:Posted = $null; & $script:Jobs.Commit $sync; $sync
}
$edit = @{ Path = '/trigger/T1.json'; Folder = 'trigger'; Kind = 'edit'; NewText = "{`n}"; ExpectedId = 'aaa' }
$del = @{ Path = '/trigger/T1.json'; Folder = 'trigger'; Kind = 'delete'; NewText = ''; ExpectedId = 'aaa' }
$s = Invoke-Commit @($edit)
$body = [AdfTool.Json]::Parse($script:Posted)
ok ($s.CommitId -eq 'tip9' -and $body.refUpdates[0].oldObjectId -eq 'tip1' -and $body.commits[0].changes[0].newContent.content -ceq "{`n}" -and $body.commits[0].comment -ceq 'm "q" é') 'commit body'
$script:Tip = 'tip2'
ok ((Invoke-Commit @($edit)).CommitId -eq 'tip9') 'an edit goes through when others changed other files'
$s = Invoke-Commit @($del); ok (@($s.Conflicts).Count -eq 1 -and $null -eq $script:Posted) 'a delete is refused when the branch has moved'
$script:Tip = 'tip1'
ok ((Invoke-Commit @($del)).CommitId -eq 'tip9') 'a delete goes through on an unchanged branch'
$script:Remote['/trigger/T1.json'] = 'bbb'
$s = Invoke-Commit @($edit); ok (@($s.Conflicts) -like '*was changed in Git*' -and $null -eq $script:Posted) 'a file changed in Git is not overwritten'
$s = Invoke-Commit @(@{ Path = '/trigger/T1.json'; Folder = 'trigger'; Kind = 'add'; NewText = '{}' })
ok (@($s.Conflicts) -like '*already exists*') 'a new file does not overwrite an existing one'

# REST retries
${function:Invoke-Ado} = $script:RealAdo
function Start-Sleep { }
function New-Fake { param([int[]]$Codes)
    $c = [pscustomobject]@{ Codes = [Collections.Queue]::new($Codes); Calls = 0 }
    $c | Add-Member -MemberType ScriptMethod -Name SendAsync -Value { param($req) $this.Calls++
        $r = [System.Net.Http.HttpResponseMessage]::new([System.Net.HttpStatusCode]$this.Codes.Dequeue()); $r.Content = [System.Net.Http.StringContent]::new('{"ok":true}')
        [System.Threading.Tasks.Task]::FromResult[System.Net.Http.HttpResponseMessage]($r) }
    $c
}
Add-Type -AssemblyName System.Net.Http
$f = New-Fake 503, 200; $null = Invoke-Ado $f -Url 'https://x/'; ok ($f.Calls -eq 2) 'a read is retried after a server error'
$f = New-Fake 503, 200; ok ((throws { Invoke-Ado $f -Method POST -Url 'https://x/' -Body '{}' } '*may still have been applied*') -and $f.Calls -eq 1) 'a commit is not repeated after a server error'
$f = New-Fake 429, 200; $null = Invoke-Ado $f -Method POST -Url 'https://x/' -Body '{}'; ok ($f.Calls -eq 2) 'a throttled commit is retried'
ok ((Join-Query ([ordered]@{ path = '/a b&c#é' })) -eq 'path=%2Fa%20b%26c%23%C3%A9') 'query values are encoded'

# Submit-Changes moves the loaded tip only when nobody else committed
function Show-Review { 'msg' }
function Get-AdoToken { 'x' }
function Update-Pages { }
function Invoke-Job { param($Name, $Data) [pscustomobject]@{ Conflicts = @(); CommitId = 'new1'; PushedOn = $script:PushedOn; Ids = @{} } }
foreach ($case in @(@('tip1', 'new1'), @('other', 'tip1'))) {
    $script:PushedOn = $case[0]; $script:Target = @{ Tip = 'tip1'; Branch = 'main'; Repo = 'r' }; Set-Resources @($t1)
    $null = & $script:RealSubmit 'x' 'm' @(New-Change 'delete' $t1)
    ok ($script:Target.Tip -eq $case[1]) "loaded tip after a push on $($case[0]) is $($case[1])"
}

# logs and restart
$jwt = 'ey' + 'J0eXAiOiJKV1QifQ.' + 'ey' + 'JhdWQiOiJ4In0.sig_-abc'   # made up, split so secret scanners ignore it
ok ((Protect-LogText "Bearer $jwt and $jwt") -notmatch 'eyJ') 'tokens are removed from log text'
ok ((Protect-LogText 'Run Connect-AzAccount -ClaimsChallenge "abcdefghijklmnopqrstuvwxyz0123456789"') -notmatch 'abcdefghij') 'claims challenges are removed from log text'
$sta = $ast.EndBlock.Statements | Where-Object { $_.Extent.Text -like 'if (*GetApartmentState*' }
function Start-Process { param($FilePath, $ArgumentList) $script:Args2 = $ArgumentList }
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
    # Built as a function so that $PSBoundParameters means the same as it does at the top of the script.
    . ([scriptblock]::Create('function Invoke-Sta { [CmdletBinding()] param($TenantId, $Organization) $file = ''C:\my tools\ADF-BulkAction.ps1''; ' + $sta.Extent.Text.Replace('$PSCommandPath', '$file') + ' }'))
    Invoke-Sta -TenantId 'contoso.onmicrosoft.com' -Organization 'my "org"'
    $line = $script:Args2 -join ' '
    ok ($line -like '*-TenantId "contoso.onmicrosoft.com"*' -and $line -like '*-Organization "my org"*' -and $line -like '*-File "C:\my tools\*') 'parameters survive the restart in STA mode'
}

""
"$($script:pass) passed, $($script:fail) failed"
exit $script:fail

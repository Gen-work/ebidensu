#Requires -Version 5.1
# Test-KadouFlows.ps1 -- the kadou workflows' own contracts, from the PR #201
# review (12/09):
#   1. the first book is copied from a template that ships with the repo
#      (it was .gitignore'd as *.xlsx, so a clean checkout had none): the
#      file is there, is a two-sheet book, and kadou.evidence's own
#      bookList / bookNew steps copy it once and never over a filled book;
#   2. a received file Jenkins answers 404 for does not stop kadou.collect:
#      the B result is already stored, C goes to unknown at the gate;
#   3. kadou.evidence marks a row done only after the book is saved and the
#      operator confirmed it, so a failed save or a quit leaves it pending.

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$here     = Split-Path $MyInvocation.MyCommand.Path
$repoRoot = Split-Path $here -Parent
. (Join-Path $here '_TestCommon.ps1')
. (Join-Path $repoRoot 'kernel/Json.ps1')
. (Join-Path $repoRoot 'kernel/Registry.ps1')
. (Join-Path $repoRoot 'kernel/Profile.ps1')
. (Join-Path $repoRoot 'kernel/Context.ps1')
. (Join-Path $repoRoot 'kernel/Rules.ps1')
. (Join-Path $repoRoot 'kernel/Worklist.ps1')

Reset-Tests 'KadouFlows'

$tmp = Join-Path ([System.IO.Path]::GetTempPath()) ('ebi-kadouf-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
New-Item -ItemType Directory -Path $tmp -Force | Out-Null
$prof = (Read-EbiProfile -Dir (Join-Path $repoRoot 'profiles/jod-kadou')).value
$reg = New-EbiRegistry -ModulesRoot (Join-Path $repoRoot 'modules')
$log = New-Object PSObject
$log | Add-Member -MemberType NoteProperty -Name Lines -Value (New-Object System.Collections.ArrayList)
$log | Add-Member -MemberType ScriptMethod -Name Info -Value { param($m) [void]$this.Lines.Add($m) }
$log | Add-Member -MemberType ScriptMethod -Name Warn -Value { param($m) [void]$this.Lines.Add($m) }
$log | Add-Member -MemberType ScriptMethod -Name Debug -Value { param($m) }
$ctx = @{ WorkDir = $tmp; RunId = 'test'; Profile = $prof; Log = $log; DryRun = $false; Session = @{}; Item = $null; KeyColumns = @('CORREL') }
$loaded = @{}
foreach ($u in @('file.list', 'file.move')) {
    $r = . Import-EbiStep -Registry $reg -Use $u
    if (-not $r['ok']) { throw ('cannot load ' + $u + ': ' + $r['message']) }
    $loaded[$u] = $r['Entry']
}
function Invoke-TestStep {
    param([string]$Use, $With)
    $e = $loaded[$Use]
    $res = Resolve-EbiStepInputs -Manifest $e['Manifest'] -With $With -Session $ctx['Session']
    if (-not $res['ok']) { throw ($Use + ' inputs: ' + $res['message']) }
    return (& $e['Invoke'] $res['In'] $ctx)
}
function Get-KadouStep {
    param($Workflow, [string]$Id)
    foreach ($section in @('setup', 'each', 'teardown')) {
        if (-not $Workflow.Contains($section)) { continue }
        foreach ($s in @($Workflow[$section])) { if ([string]$s['id'] -eq $Id) { return $s } }
    }
    throw ('no step ' + $Id)
}
function Get-KadouIndex {
    param($Workflow, [string]$Id)
    $i = 0
    foreach ($s in @($Workflow['each'])) { if ([string]$s['id'] -eq $Id) { return $i }; $i++ }
    return -1
}

try {
    $collect = (Read-EbiJson -Path (Join-Path $repoRoot 'workflows/kadou.collect.json'))['value']
    $evidence = (Read-EbiJson -Path (Join-Path $repoRoot 'workflows/kadou.evidence.json'))['value']

    # ------------------------------------------------ 1. the template ships
    $tpl = Join-Path $repoRoot ([string]$prof['layout']['template'])
    Assert-True (Test-Path -LiteralPath $tpl -PathType Leaf) ('template: ' + $prof['layout']['template'] + ' is in the repo (not left out by *.xlsx in .gitignore)')
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::OpenRead($tpl)
    try {
        $entry = $zip.GetEntry('xl/workbook.xml')
        $sr = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
        $wbXml = $sr.ReadToEnd(); $sr.Close()
    } finally { $zip.Dispose() }
    $sheetNames = @([regex]::Matches($wbXml, '<sheet [^>]*name="([^"]+)"') | ForEach-Object { $_.Groups[1].Value })
    Assert-Equal (@($prof['layout']['sheets']['recv'], $prof['layout']['sheets']['data']) -join '|') ($sheetNames -join '|') 'template: exactly the two OPEN-side sheets, in layout.json order'
    $git = Get-Command git -ErrorAction SilentlyContinue
    if ($null -ne $git -and (Test-Path -LiteralPath (Join-Path $repoRoot '.git'))) {
        $rel = ([string]$prof['layout']['template']).Replace('\', '/')
        & git -C $repoRoot check-ignore -q $rel 2>$null
        Assert-True ($LASTEXITCODE -ne 0) 'template: git does not ignore it (the !/profiles/*/assets/*.xlsx exception)'
    }

    # the evidence flow's own bookList / bookNew, expanded as the runner does
    $item = @{ JOB = 'JJODWDBF'; CORREL = 'JIDSU86S' }
    $run = @{ toolDir = $repoRoot; date = '2026-12-09'; workDir = $tmp }
    $scope = New-EbiTemplateScope -Profile $prof -Run $run -Item $item -Steps @{} -KeyColumns @('CORREL')
    $listWith = (Expand-EbiTemplate -Value (Get-KadouStep $evidence 'bookList')['with'] -Scope $scope)['value']
    $first = Invoke-TestStep 'file.list' $listWith
    Assert-True ($first['ok'] -and $first['total'] -eq 0) 'first book: a clean work folder has no book (no evidence folder yet is fine)'
    $newStep = Get-KadouStep $evidence 'bookNew'
    $whenScope = New-EbiTemplateScope -Profile $prof -Run $run -Item $item -Steps @{ bookList = $first } -KeyColumns @('CORREL')
    Assert-True (Test-EbiWhen -Parsed (ConvertFrom-EbiWhen ([string]$newStep['when'])) -Scope $whenScope) 'first book: bookNew runs when there is no book'
    $moveWith = (Expand-EbiTemplate -Value $newStep['with'] -Scope $whenScope)['value']
    $mv = Invoke-TestStep 'file.move' $moveWith
    $book = Join-Path (Join-Path $tmp 'evidence') ([string]$prof['layout']['bookPrefix'] + 'JJODWDBF' + [string]$prof['layout']['bookSuffix'])
    Assert-True ($mv['ok'] -and (Test-Path -LiteralPath $book)) ('first book: the template is copied to evidence\<book>: ' + $mv['message'])
    Assert-True (Test-Path -LiteralPath $tpl) 'first book: copied, not moved (the template stays in the repo)'
    $again = Invoke-TestStep 'file.list' $listWith
    $againScope = New-EbiTemplateScope -Profile $prof -Run $run -Item $item -Steps @{ bookList = $again } -KeyColumns @('CORREL')
    Assert-True ($again['total'] -eq 1 -and -not (Test-EbiWhen -Parsed (ConvertFrom-EbiWhen ([string]$newStep['when'])) -Scope $againScope)) 'first book: a second run finds the book and does not copy over it'

    # ------------------------------------------------ 2. a 404 is not a stop
    foreach ($id in @('dataIds', 'dataIgp')) {
        Assert-True ([bool](Get-KadouStep $collect $id)['with']['missingOk']) ('collect: ' + $id + ' takes a 404 as an answer (missingOk), not a failure that ends the item before C')
    }
    $dataWith = (Get-KadouStep $collect 'data')['with']
    Assert-True (-not ($dataWith.Contains('requireFiles') -and [bool]$dataWith['requireFiles'])) 'collect: listing the received file does not fail when there is none'
    Assert-True ((Get-KadouIndex $collect 'bSet') -lt (Get-KadouIndex $collect 'dataIds')) 'collect: the B result is stored before any download is tried'
    $rules = (Get-KadouStep $collect 'verdict')['with']['rules']
    $ok = Invoke-EbiRuleTable -Record @{ b = 'ok'; listed = 'True'; bs = 'ok'; data = '1' } -Rules $rules['rules'] -Default $rules['default']
    Assert-Equal 'ok' $ok['code'] 'collect verdict: B ok, listed, batch ok, the file fetched -> ok'
    $miss = Invoke-EbiRuleTable -Record @{ b = 'ok'; listed = 'True'; bs = 'ok'; data = '0' } -Rules $rules['rules'] -Default $rules['default']
    Assert-True ($miss['code'] -eq 'unknown' -and $miss['message'] -like '*could not be fetched*') ('collect verdict: the received file missing (404) -> unknown, said at the gate: ' + $miss['message'])
    $bNg = Invoke-EbiRuleTable -Record @{ b = 'ng'; listed = 'True'; bs = 'ok'; data = '0' } -Rules $rules['rules'] -Default $rules['default']
    Assert-Equal 'ng' $bNg['code'] 'collect verdict: a failed B run still wins over a missing file'
    $gate = Get-KadouIndex $collect 'look'; $rec = Get-KadouIndex $collect 'record'
    Assert-True ((Get-KadouIndex $collect 'verdict') -lt $gate -and $gate -lt $rec -and $rec -lt (Get-KadouIndex $collect 'checkpoint')) 'collect: verdict -> gate -> collect.json -> checkpoint, so a missing file reaches the operator'

    # ------------------------------------------------ 3. done only after save + confirm
    $iSave = Get-KadouIndex $evidence 'save'; $iLook = Get-KadouIndex $evidence 'look'
    $iRec = Get-KadouIndex $evidence 'record'; $iCp = Get-KadouIndex $evidence 'checkpoint'
    Assert-True ($iSave -ge 0 -and $iSave -lt $iLook -and $iLook -lt $iRec -and $iRec -lt $iCp) 'evidence: save -> confirm gate -> evidence.json -> checkpoint, per transfer'
    Assert-Equal 'excel.tidy' ([string](Get-KadouStep $evidence 'save')['use']) 'evidence: the save step really saves (excel.tidy, save defaults to true)'
    Assert-True (-not ((Get-KadouStep $evidence 'save')['with'].Contains('save'))) 'evidence: the save step does not turn saving off'
    $early = @(for ($i = 0; $i -lt $iSave; $i++) { $s = @($evidence['each'])[$i]; if ([string]$s['use'] -eq 'flow.checkpoint' -or ([string]$s['use'] -eq 'table.set' -and [string]$s['with']['field'] -eq 'evidence') -or ([string]$s['with']['path'] -like '*evidence.json')) { $s['id'] } })
    Assert-Equal 0 $early.Count ('evidence: nothing marks the row or writes its done-file before the save: ' + ($early -join ','))
    $cp = Get-KadouStep $evidence 'checkpoint'
    Assert-True ([string]$cp['when'] -eq 'steps.look.out.action != skip' -and [string]$cp['with']['value'] -eq '{{steps.look.out.code}}') 'evidence: the checkpoint writes the operator''s answer, and nothing when the gate was skipped'
    Assert-True ([string](Get-KadouStep $evidence 'record')['when'] -eq 'steps.look.out.action != skip') 'evidence: no done-file (menu "LOOKS DONE ALREADY") for a row the operator left pending'
    $close = Get-KadouStep $evidence 'close'
    Assert-True ([string]$close['once'] -eq 'groupEnd' -and -not [bool]$close['with']['save']) 'evidence: the group end only closes (the saves happened per transfer)'
    Assert-Equal 'retry' ([string]$evidence['onError']['byFailure']['save_failed']['policy']) 'evidence: a failed save is retried, then asked -- never passed over as done'
    Assert-Equal '!= ok' ([string]$evidence['source']['select']['pendingWhen']) 'evidence: the next run takes every row not marked ok'
    # recovery: a row whose save failed (or that was quit) carries no verdict and is selected again
    $rows = @(@{ CORREL = 'JIDSU86S'; evidence = 'ok' }, @{ CORREL = 'JIGPS86S'; evidence = '' })
    $spec = @{ name = 'evidence'; role = 'verdict'; values = @{ ok = 'ok'; ng = 'ng'; unknown = ''; pending = '' } }
    $sel = Select-EbiWorklistRows -Rows $rows -Field 'evidence' -PendingWhen '!= ok' -Spec $spec -KeyColumns @('CORREL')
    Assert-Equal 'JIGPS86S' ((@($sel['rows']) | ForEach-Object { $_['CORREL'] }) -join ',') 'evidence recovery: the unsaved row is picked up again, the saved one is not'
} finally {
    Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
}

exit (Complete-Tests)

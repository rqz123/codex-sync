[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$scriptPath = Join-Path $root 'codex-session-sync.ps1'
$tempRoot = Join-Path ([IO.Path]::GetTempPath()) ('codex-session-sync-test-' + [guid]::NewGuid().ToString('N'))
$sourceHome = Join-Path $env:USERPROFILE '.codex'

try {
    New-Item -ItemType Directory -Path $tempRoot -Force | Out-Null
    . $scriptPath -TargetDir $tempRoot

    $stateDb = Join-Path $sourceHome $script:StateDbName
    $historyDb = Join-Path $sourceHome $script:HistoryDbName
    $candidates = @(Invoke-SqliteQuery $stateDb "SELECT id, title, cwd, archived, updated_at, updated_at_ms FROM threads WHERE source = 'vscode' ORDER BY updated_at LIMIT 20")
    $candidate = $null
    foreach ($row in $candidates) {
        $count = @(Invoke-SqliteQuery $historyDb 'SELECT COUNT(*) AS n FROM thread_items WHERE thread_id = ?' @([string]$row['id']))
        if ([int64]$count[0]['n'] -gt 0) { $candidate = $row; break }
    }
    if (-not $candidate) { throw 'No database-backed test conversation was found.' }

    $id = [string]$candidate['id']
    $session = [PSCustomObject]@{
        Key = "db:$id"; LastWrite = Get-Date; Title = [string]$candidate['title']; Id = $id
        SizeKB = 0; Cwd = [string]$candidate['cwd']; Root = 'sessions'; RelPath = ''; FullName = ''
        Archived = ([int64]$candidate['archived'] -ne 0); Storage = 'database'; Source = 'test'
        HasRollout = $false; HasDatabase = $true
    }
    $export = Invoke-Export @($session) $sourceHome (Join-Path $tempRoot 'exports') { param($message) }
    $manifest = Read-PackageManifest $export.OutDir
    if ([int]$manifest.format_version -ne 4) { throw 'Expected package format version 4.' }

    # Add a synthetic rollout to the package so path rewriting and repair can be tested
    # without changing the real source CODEX_HOME used to obtain a representative thread.
    $rolloutRel = "2020\01\01\rollout-test-$id.jsonl"
    $packageRollout = Join-Path (Join-Path $export.OutDir 'sessions') $rolloutRel
    New-Item -ItemType Directory -Path (Split-Path -Parent $packageRollout) -Force | Out-Null
    Write-Utf8Lines $packageRollout @('{"type":"session_meta"}')
    $manifest.sessions[0].root = 'sessions'
    $manifest.sessions[0].rel_path = $rolloutRel
    $manifest.sessions[0].rollout_included = $true
    Write-Utf8Lines (Join-Path $export.OutDir 'manifest.json') @(($manifest | ConvertTo-Json -Depth 6))

    $targetHome = Join-Path $tempRoot 'target-home'
    New-Item -ItemType Directory -Path $targetHome -Force | Out-Null
    Copy-Item -LiteralPath $stateDb -Destination (Join-Path $targetHome $script:StateDbName)
    Copy-Item -LiteralPath $historyDb -Destination (Join-Path $targetHome $script:HistoryDbName)

    $targetState = Join-Path $targetHome $script:StateDbName
    $targetHistory = Join-Path $targetHome $script:HistoryDbName
    $targetRollout = Join-Path (Join-Path $targetHome 'sessions') $rolloutRel
    $unrelatedBefore = [int64](@(Invoke-SqliteQuery $targetState 'SELECT COUNT(*) AS n FROM threads WHERE id <> ?' @($id)))[0]['n']
    $sourceItems = [int64](@(Invoke-SqliteQuery $historyDb 'SELECT COUNT(*) AS n FROM thread_items WHERE thread_id = ?' @($id)))[0]['n']

    $item = [PSCustomObject]@{
        Id = $id
        DbDir = Join-Path (Join-Path $export.OutDir 'database') $id
        TargetRolloutPath = $targetRollout
    }
    Import-DbSession $item $targetHome -Replace

    $threadCount = [int64](@(Invoke-SqliteQuery $targetState 'SELECT COUNT(*) AS n FROM threads WHERE id = ?' @($id)))[0]['n']
    $targetItems = [int64](@(Invoke-SqliteQuery $targetHistory 'SELECT COUNT(*) AS n FROM thread_items WHERE thread_id = ?' @($id)))[0]['n']
    $unrelatedAfter = [int64](@(Invoke-SqliteQuery $targetState 'SELECT COUNT(*) AS n FROM threads WHERE id <> ?' @($id)))[0]['n']

    if ($threadCount -ne 1) { throw "Expected one imported thread, got $threadCount." }
    if ($targetItems -ne $sourceItems) { throw "History mismatch: source $sourceItems, target $targetItems." }
    if ($unrelatedAfter -ne $unrelatedBefore) { throw "Unrelated thread count changed: $unrelatedBefore -> $unrelatedAfter." }

    $historyDeleteSql = New-Object 'System.Collections.Generic.List[string]'
    $historyDeleteParams = New-Object 'System.Collections.Generic.List[object[]]'
    foreach ($table in $script:HistoryDbTables) {
        $historyDeleteSql.Add("DELETE FROM `"$table`" WHERE thread_id = ?")
        $historyDeleteParams.Add([object[]]@($id))
    }
    [void](Invoke-SqliteBatch $targetHistory $historyDeleteSql.ToArray() $historyDeleteParams.ToArray())

    $stateDeleteSql = New-Object 'System.Collections.Generic.List[string]'
    $stateDeleteParams = New-Object 'System.Collections.Generic.List[object[]]'
    foreach ($entry in @(
        @('thread_attachments', 'thread_id'), @('thread_dynamic_tools', 'thread_id'),
        @('thread_read_receipts', 'thread_id'), @('session_model_ids', 'session_id')
    )) {
        $stateDeleteSql.Add("DELETE FROM `"$($entry[0])`" WHERE `"$($entry[1])`" = ?")
        $stateDeleteParams.Add([object[]]@($id))
    }
    $stateDeleteSql.Add('DELETE FROM "thread_spawn_edges" WHERE parent_thread_id = ? OR child_thread_id = ?')
    $stateDeleteParams.Add([object[]]@($id, $id))
    $stateDeleteSql.Add('DELETE FROM "threads" WHERE id = ?')
    $stateDeleteParams.Add([object[]]@($id))
    [void](Invoke-SqliteBatch $targetState $stateDeleteSql.ToArray() $stateDeleteParams.ToArray())

    $plan = Get-ImportPlan $export.OutDir $targetHome
    if ($plan.Items.Count -ne 1 -or $plan.Items[0].Status -ne 'New') {
        throw "Expected a New import plan after deleting the test thread."
    }
    function Get-CodexProcess { return @() }
    $import = Invoke-Import $export.OutDir $targetHome -Log { param($message) }
    if ($import.Copied -ne 1) { throw "Expected one incrementally imported conversation, got $($import.Copied)." }

    $newThreadCount = [int64](@(Invoke-SqliteQuery $targetState 'SELECT COUNT(*) AS n FROM threads WHERE id = ?' @($id)))[0]['n']
    $newTargetItems = [int64](@(Invoke-SqliteQuery $targetHistory 'SELECT COUNT(*) AS n FROM thread_items WHERE thread_id = ?' @($id)))[0]['n']
    $newUnrelated = [int64](@(Invoke-SqliteQuery $targetState 'SELECT COUNT(*) AS n FROM threads WHERE id <> ?' @($id)))[0]['n']
    if ($newThreadCount -ne 1 -or $newTargetItems -ne $sourceItems -or $newUnrelated -ne $unrelatedBefore) {
        throw 'Incremental import validation failed.'
    }
    $importedRolloutPath = [string](@(Invoke-SqliteQuery $targetState 'SELECT rollout_path FROM threads WHERE id = ?' @($id)))[0]['rollout_path']
    if (-not (Test-Path -LiteralPath $targetRollout) -or -not (Test-SamePath $importedRolloutPath $targetRollout)) {
        throw 'Rollout copy or target path rewrite failed.'
    }

    Remove-Item -LiteralPath $targetRollout -Force
    $repairPlan = Get-ImportPlan $export.OutDir $targetHome
    if ($repairPlan.Items[0].Status -ne 'Same' -or -not $repairPlan.Items[0].NeedsRolloutRepair) {
        throw 'Expected a same-session rollout repair plan.'
    }
    $repair = Invoke-Import $export.OutDir $targetHome -Log { param($message) }
    if ($repair.Repaired -ne 1 -or -not (Test-Path -LiteralPath $targetRollout)) {
        throw 'Same-session rollout repair failed.'
    }

    # Desktop conversations may retain source=vscode; originator/thread_source are the reliable classifiers.
    [void](Invoke-SqliteExecute $targetState 'UPDATE threads SET source = ?, originator = ?, thread_source = ? WHERE id = ?' @('vscode', 'Codex Desktop', 'user', $id))
    $visible = @(Get-SessionList $targetHome -IncludeArchived)
    $selectedVisible = @($visible | Where-Object { $_.Id -eq $id }).Count -eq 1
    $invalidVisible = @($visible | Where-Object {
        $_.Originator -cne 'Codex Desktop' -or $_.ThreadSource -match '(?i)guardian_review|agent_forked_thread|subagent'
    })
    if (-not $selectedVisible -or $invalidVisible.Count -gt 0) {
        throw "Desktop source filtering failed; visible $($visible.Count), invalid $($invalidVisible.Count)."
    }

    Remove-Item -LiteralPath $targetRollout -Force
    $cwdBackup = Join-Path $targetHome ("sessions\_cwd_backup\" + ([IO.Path]::GetFileName($targetRollout)) + '.bak')
    New-Item -ItemType Directory -Path (Split-Path -Parent $cwdBackup) -Force | Out-Null
    $backupMeta = [ordered]@{ type = 'session_meta'; payload = [ordered]@{ id = $id; cwd = 'C:\test' } }
    Write-Utf8Lines $cwdBackup @(($backupMeta | ConvertTo-Json -Compress -Depth 4), '{"type":"event_msg"}')
    $recoveredSession = @(Get-SessionList $targetHome -IncludeArchived | Where-Object Id -eq $id)
    if ($recoveredSession.Count -ne 1 -or $recoveredSession[0].RolloutSource -ne 'cwd_backup' -or
        $recoveredSession[0].RelPath -ne $rolloutRel -or -not (Test-SamePath $recoveredSession[0].FullName $cwdBackup)) {
        throw 'CWD backup rollout recovery discovery failed.'
    }

    $legacyPackage = Join-Path $tempRoot 'legacy-v2-package'
    $legacyRel = '2020\01\01\rollout-legacy.jsonl'
    $legacySource = Join-Path (Join-Path $legacyPackage 'sessions') $legacyRel
    New-Item -ItemType Directory -Path (Split-Path -Parent $legacySource) -Force | Out-Null
    Write-Utf8Lines $legacySource @('{}')
    $legacyManifest = [ordered]@{
        tool = 'codex-session-sync'; format_version = 2; source_host = 'test'; exported_at = (Get-Date).ToString('o')
        sessions = @([ordered]@{ id = '00000000-0000-0000-0000-000000000001'; title = 'legacy'; root = 'sessions'; rel_path = $legacyRel; cwd = 'C:\test' })
    }
    Write-Utf8Lines (Join-Path $legacyPackage 'manifest.json') @(($legacyManifest | ConvertTo-Json -Depth 6))
    $legacyPlan = Get-ImportPlan $legacyPackage $targetHome
    if ($legacyPlan.Items.Count -ne 1 -or $legacyPlan.Items[0].Storage -ne 'jsonl' -or $legacyPlan.Items[0].Status -ne 'New') {
        throw 'Legacy v2 package compatibility check failed.'
    }

    [PSCustomObject]@{
        Passed = $true
        ThreadId = $id
        HistoryItems = $targetItems
        UnrelatedThreads = $newUnrelated
        FormatVersion = [int]$manifest.format_version
        IncrementalImport = $true
        RolloutRepairPassed = $true
        CwdBackupRecoveryPassed = $true
        LegacyV2Compatible = $true
        SourceFilterPassed = $true
    }
}
finally {
    $resolvedTemp = [IO.Path]::GetFullPath($tempRoot)
    $systemTemp = [IO.Path]::GetFullPath([IO.Path]::GetTempPath())
    if ($resolvedTemp.StartsWith($systemTemp, [StringComparison]::OrdinalIgnoreCase) -and (Test-Path -LiteralPath $resolvedTemp)) {
        Remove-Item -LiteralPath $resolvedTemp -Recurse -Force
    }
}

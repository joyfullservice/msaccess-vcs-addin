<#
    Invoke-SaveVbaUncProbe.ps1

    The save-VBA-project job against a database opened through a MAPPED DRIVE:
    does the job still find the caller's project, and save it?

    THE CASE THIS COVERS
    --------------------
    The VBA editor reports a project's file name in UNC form. A caller whose
    database is open as Z:\db.accdb therefore has a project that reports
    \\server\share\db.accdb, and a plain comparison of the two finds nothing.
    The job would answer "no matching project" for a database that is plainly
    open, and the caller's edits would silently not be saved. The job translates
    the caller's path to UNC before comparing; this probe proves it does.

    HOW IT IS TESTED WITHOUT A NETWORK
    ----------------------------------
    The machine's own administrative share (\\HOST\C$) is reachable without
    elevation, and "net use" maps a real drive letter to it: a genuine network
    drive with a real share name, which is exactly what the translation reads.
    No second machine and no share creation are needed. The fixture must
    therefore live on a local fixed drive the admin share can reach -- which is
    why it is built in the checkout's scratch folder, never in the temp folder
    (Access does not trust the temp folder at all).

    THREE READINGS, because two would not separate the cases
    --------------------------------------------------------
      1. the database opened through the MAPPED path is saved          (the fix)
      2. the same database opened through its LOCAL path is saved      (no regression)
      3. the project's file name is UNC even when opened via the map   (the premise)
    Reading 3 decides whether there is anything to test: if Access reported the
    mapped path itself, the translation would never be needed on this machine,
    and the probe says so (exit 3) instead of passing.

    THE EVIDENCE IS THE FILE, NOT THE JOB'S VERDICT
    -----------------------------------------------
    The job reports "saved" from an in-process reading, and an in-process save
    that reports success while saving nothing is the reason the job exists. So
    a save counts only when the database file itself was written AND the job
    said so. Before each save, the project must read as dirty (a positive
    control), or "it was saved" would mean nothing.

    IT CREATES ITS OWN FIXTURE AND DELETES IT
    -----------------------------------------
    An empty database with one module, built in a folder of its own under the
    checkout's scratch folder and removed afterwards, with the drive mapping.
    No file belonging to anyone else is opened, edited or saved.

    EXIT CODES
    ----------
      0  every assertion passed
      1  an assertion failed
      2  preconditions unmet: the worker is missing, the drive letter is already
         in use, the checkout is not on a local fixed drive, the admin share is
         unreachable, or the fixture could not be built
      3  inconclusive: the editor reported the mapped path, not UNC, so the case
         this probe exists for does not arise here
#>
[CmdletBinding()]
param(
    [string] $WorkerPath,
    [string] $ScratchRoot,
    [string] $DriveLetter = 'T',
    [int]    $SettleMs = 1200
)

$ErrorActionPreference = 'Stop'

# Resolved here rather than in the param block: $PSScriptRoot is not reliably
# populated while parameter defaults are bound under "powershell -File <path>".
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
if (-not $WorkerPath)  { $WorkerPath  = Join-Path $scriptDir '..\Build\MSAccessVCSWorker_win64.exe' }
if (-not $ScratchRoot) { $ScratchRoot = Join-Path $scriptDir '..\..\scratch' }
$DriveLetter = $DriveLetter.TrimEnd(':').ToUpperInvariant()

$script:failed = 0

function Write-Result {
    param([string] $Name, [bool] $Passed, [string] $Detail)
    $tag = if ($Passed) { 'PASS' } else { 'FAIL' }
    if (-not $Passed) { $script:failed++ }
    Write-Host ("{0}  {1}{2}" -f $tag, $Name, $(if ($Detail) { " -- $Detail" } else { '' }))
}

function Write-Unmet([string] $Why) {
    Write-Host "UNMET  $Why"
}

function Get-AccessPid($accessApp) {
    $sig = '[DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr h, out int pid);'
    $t = Add-Type -MemberDefinition $sig -Name ('P' + [Guid]::NewGuid().ToString('N').Substring(0,8)) `
                  -Namespace SaveUncProbe -PassThru
    $thePid = 0
    [void]$t::GetWindowThreadProcessId([IntPtr]$accessApp.hWndAccessApp(), [ref]$thePid)
    return $thePid
}

# Waits for an instance to go, then forces it if it will not. The force is a
# cleanup guarantee, never part of what is measured.
function Stop-AccessPid([int]$accPid) {
    if ($accPid -le 0) { return }
    $deadline = (Get-Date).AddSeconds(20)
    while ((Get-Process -Id $accPid -ErrorAction SilentlyContinue) -and (Get-Date) -lt $deadline) {
        Start-Sleep -Milliseconds 200
    }
    Get-Process -Id $accPid -ErrorAction SilentlyContinue | ForEach-Object {
        try { Stop-Process -Id $_.Id -Force } catch { }
    }
}

# --- preconditions ----------------------------------------------------------

if (-not (Test-Path $WorkerPath)) {
    Write-Unmet "worker not found: $WorkerPath"
    exit 2
}
$WorkerPath = (Resolve-Path $WorkerPath).Path

if (Test-Path "${DriveLetter}:\") {
    Write-Unmet "drive ${DriveLetter}: is already in use; pass -DriveLetter with a free letter"
    exit 2
}

New-Item -ItemType Directory -Path $ScratchRoot -Force | Out-Null
$ScratchRoot = (Resolve-Path $ScratchRoot).Path
$scratch = Join-Path $ScratchRoot ('probes\saveunc-' + [Guid]::NewGuid().ToString('N').Substring(0,8))

$root = [IO.Path]::GetPathRoot($scratch)
$drive = Get-CimInstance Win32_LogicalDisk -Filter ("DeviceID='" + $root.TrimEnd('\') + "'") -ErrorAction SilentlyContinue
if (-not $drive -or $drive.DriveType -ne 3) {
    Write-Unmet "the scratch folder must be on a local fixed drive for the admin share to reach it: $scratch"
    exit 2
}
$adminShare = '\\' + $env:COMPUTERNAME + '\' + $root.Substring(0,1) + '$'
if (-not (Test-Path $adminShare)) {
    Write-Unmet "the administrative share is not reachable: $adminShare"
    exit 2
}

$moduleName  = 'modSaveUncProbe'
$fixtureName = 'SaveUncProbeTarget.accdb'
$localTarget = Join-Path $scratch $fixtureName
$mappedTarget = "${DriveLetter}:" + $localTarget.Substring(2)

# One save cycle against the database opened by the given path. Returns the
# readings; progress goes to the host, not down the pipeline, so the caller
# receives one object rather than every line printed along the way.
function Test-SaveVia([string]$label, [string]$openPath) {
    $acc = $null
    $accPid = 0
    $reading = [pscustomobject]@{ Label = $label; Reported = ''; Dirty = $false; Envelope = ''; Written = $false }
    try {
        Write-Host "--- $label"
        Write-Host "    opening : $openPath"
        $acc = New-Object -ComObject Access.Application
        $acc.Visible = $false
        $acc.OpenCurrentDatabase($openPath)
        $accPid = Get-AccessPid $acc
        $hwnd = $acc.hWndAccessApp()

        $proj = $null
        foreach ($p in $acc.VBE.VBProjects) {
            try {
                if ($p.FileName -and ($p.FileName -like "*$fixtureName")) { $proj = $p; break }
            } catch { }
        }
        if (-not $proj) { Write-Host '    no project found for the fixture'; return $reading }
        $reading.Reported = $proj.FileName
        Write-Host "    editor reports : $($reading.Reported)"

        $proj.VBComponents($moduleName).CodeModule.InsertLines(1, "' unc probe: $label")
        $reading.Dirty = -not $proj.Saved

        $before = (Get-Item -LiteralPath $localTarget).LastWriteTime
        $resultFile = Join-Path $scratch ('r' + [Guid]::NewGuid().ToString('N').Substring(0,6) + '.result')
        New-Item -ItemType File -Path $resultFile -Force | Out-Null
        $request = Join-Path $scratch ([Guid]::NewGuid().ToString('N').Substring(0,8) + '.json')

        # The payload is the path the CALLER knows: the job must cope with a
        # mapped path, not require a normalised one.
        $json = '{"job_type":"save_vba_project","hwnd":' + $hwnd +
                ',"payload":"' + $openPath.Replace('\', '\\') + '"' +
                ',"result_file":"' + $resultFile.Replace('\', '\\') + '"}'
        Set-Content -LiteralPath $request -Value $json -Encoding UTF8
        & $WorkerPath --job $request | Out-Null
        # The worker publishes its answer to <result>.done; the reserved result
        # file itself stays empty, and reading it returns nothing.
        $text = $null
        if (Test-Path "$resultFile.done") { $text = Get-Content -LiteralPath "$resultFile.done" -Raw }
        if ($text) { $reading.Envelope = $text.Trim() }
        Write-Host "    envelope : $($reading.Envelope)"

        Start-Sleep -Milliseconds 800
        $reading.Written = (Get-Item -LiteralPath $localTarget).LastWriteTime -gt $before
        return $reading
    }
    finally {
        if ($acc) { try { $acc.Quit(2) } catch { } }   # acQuitSaveNone: only the job may save
        Stop-AccessPid $accPid
        Start-Sleep -Milliseconds $SettleMs
    }
}

$mapped = $false
try {
    New-Item -ItemType Directory -Path $scratch -Force | Out-Null

    # --- build the fixture ------------------------------------------------
    $acc = $null
    $accPid = 0
    try {
        $acc = New-Object -ComObject Access.Application
        $acc.Visible = $false
        $acc.NewCurrentDatabase($localTarget, 10)   # 10 = acNewDatabaseFormatAccess2007
        $accPid = Get-AccessPid $acc
        $cmp = $acc.VBE.ActiveVBProject.VBComponents.Add(1)   # 1 = standard module
        $cmp.Name = $moduleName
        $cmp.CodeModule.AddFromString("Option Explicit" + [Environment]::NewLine + "' save unc probe fixture")
        # DoCmd.Save with the object type and name (5 = acModule), not the editor's
        # Save command, which is the very behaviour the job exists to work around.
        $acc.DoCmd.Save(5, $moduleName)
    }
    catch {
        Write-Unmet ("the fixture could not be built: " + $_.Exception.Message.Split([Environment]::NewLine)[0])
        exit 2
    }
    finally {
        if ($acc) { try { $acc.Quit(1) } catch { } }   # acQuitSaveAll: the fixture must persist
        Stop-AccessPid $accPid
        Start-Sleep -Milliseconds $SettleMs
    }
    if (-not (Test-Path $localTarget)) {
        Write-Unmet "the fixture was not created: $localTarget"
        exit 2
    }

    # --- map the drive ----------------------------------------------------
    & cmd /c "net use ${DriveLetter}: `"$adminShare`"" | Out-Null
    if (-not (Test-Path "${DriveLetter}:\")) {
        Write-Unmet "could not map ${DriveLetter}: to $adminShare"
        exit 2
    }
    $mapped = $true
    Write-Host "mapped   : ${DriveLetter}: -> $adminShare"
    Write-Host "local    : $localTarget"
    Write-Host "via map  : $mappedTarget"
    Write-Host ''

    $viaMapped = Test-SaveVia 'opened through the MAPPED drive' $mappedTarget
    $viaLocal  = Test-SaveVia 'opened through the LOCAL path'   $localTarget
    Write-Host ''

    # Reading 3, the premise: decided before the verdict, because without it
    # a pass would mean nothing.
    if ($viaMapped.Reported -and -not $viaMapped.Reported.StartsWith('\\')) {
        Write-Host "INCONCLUSIVE  the editor reported '$($viaMapped.Reported)' for the mapped database, not a UNC path;"
        Write-Host '              the translation this probe tests is never needed on this machine.'
        exit 3
    }
    Write-Result 'EditorReportsUnc'        ($viaMapped.Reported.StartsWith('\\')) $viaMapped.Reported

    Write-Result 'MappedProjectWasDirty'   $viaMapped.Dirty 'positive control before the save'
    Write-Result 'MappedJobReportedSaved'  ($viaMapped.Envelope -match '"saved":true') $viaMapped.Envelope
    Write-Result 'MappedFileWritten'       $viaMapped.Written 'the database file itself changed'

    Write-Result 'LocalProjectWasDirty'    $viaLocal.Dirty 'positive control before the save'
    Write-Result 'LocalJobReportedSaved'   ($viaLocal.Envelope -match '"saved":true') $viaLocal.Envelope
    Write-Result 'LocalFileWritten'        $viaLocal.Written 'the database file itself changed'

    Write-Host ''
    if ($script:failed -eq 0) {
        Write-Host 'All assertions passed.'
        exit 0
    }
    Write-Host ("{0} assertion(s) failed." -f $script:failed)
    exit 1
}
finally {
    if ($mapped) { & cmd /c "net use ${DriveLetter}: /delete /y" | Out-Null }
    Remove-Item -LiteralPath $scratch -Recurse -Force -ErrorAction SilentlyContinue
}

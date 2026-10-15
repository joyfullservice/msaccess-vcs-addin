<#
.SYNOPSIS
    Integration probe for the uninstall job: does it close the session holding a
    database open, and then actually delete the file?

.DESCRIPTION
    The uninstall job is the only one that ENDS the session that asked for it.
    That makes it the only one whose success cannot be reported back to its
    caller -- by the time there is an answer, the asker is gone -- so the job
    collects its own verdict by watching the filesystem, and this probe checks
    that verdict against the filesystem independently.

    WHAT THE UNIT SUITE CANNOT REACH, and therefore what this exists for:

      1. Quitting a REAL Access instance. The suite tests the retry loop against
         a file held open by the test process, which is the right shape but not
         the real mechanism: production's obstacle is Access itself, and the job
         has to close it before the delete can succeed.
      2. The ORDER of those two things. Deleting before the session releases the
         file fails; the suite cannot tell a job that quits first from one that
         got lucky on a file nothing held.

    WHAT IS DELIBERATELY SUBSTITUTED, and why it changes nothing the job can see.
    The target is a disposable database carrying the .accda extension -- NOT a
    registered add-in. Loading a real add-in means registering it with Access,
    and a probe that edits the registry to test a file delete is more ceremony
    than the thing it checks, with more ways to fail. The job takes a path from
    its request and reasons about that path: the extension decides the lock-file
    name, and the file being held decides the retry. Whether Access considers it
    an add-in is invisible from inside the job.

    What that substitution does NOT cover, stated plainly rather than implied: a
    full uninstall-then-reinstall cycle against the genuinely installed add-in.
    That needs the install side to exist as a job too, and until it does, this
    probe covers the uninstall half and no more.

    A MEASUREMENT WORTH KNOWING, taken while building this. A database opened by
    a single session produces NO .laccdb at all -- not on open, not after reading
    data. A lock file arbitrates between concurrent users and one session has
    nobody to arbitrate with. So the lock file is a contingency rather than the
    main obstacle; what actually blocks the delete is the database itself, held
    by the live session.

    DISPOSABLE TARGET ONLY. This probe deletes the database it creates, in a
    folder of its own under the checkout's scratch folder. It never touches an
    installed add-in. Never the temp folder: Access does not trust it, whatever
    Trusted Locations say.

.PARAMETER WorkerPath
    Path to MSAccessVCSWorker_win64.exe. Defaults to the build output beside
    this script.

.PARAMETER ScratchRoot
    Where the probe's own folder is created. Defaults to the checkout's
    scratch folder (gitignored).

.PARAMETER SettleMs
    How long to let the filesystem settle after a process exits.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\Invoke-UninstallProbe.ps1

.NOTES
    Exit codes: 0 all assertions passed, 1 an assertion failed,
    2 preconditions not met (the worker binary was not found).
    "Did not run" and "ran and the job is broken" need different responses.
#>
[CmdletBinding()]
param(
    [string] $WorkerPath,
    [string] $ScratchRoot,
    [int]    $SettleMs = 1500
)

$ErrorActionPreference = 'Stop'

# Resolved here rather than in the param block: $PSScriptRoot is not reliably
# populated while parameter defaults are bound under "powershell -File <path>",
# and Join-Path then fails before the first line of the body runs.
if (-not $WorkerPath) {
    $scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
    $WorkerPath = Join-Path $scriptDir '..\Build\MSAccessVCSWorker_win64.exe'
}

$script:failed = 0

function Write-Result {
    param([string] $Name, [bool] $Passed, [string] $Detail)
    $tag = if ($Passed) { 'PASS' } else { 'FAIL' }
    if (-not $Passed) { $script:failed++ }
    Write-Host ("{0}  {1}{2}" -f $tag, $Name, $(if ($Detail) { " -- $Detail" } else { '' }))
}

function Get-AccessPid($accessApp) {
    $sig = '[DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr h, out int pid);'
    $t = Add-Type -MemberDefinition $sig -Name ('U' + [Guid]::NewGuid().ToString('N').Substring(0,8)) `
                  -Namespace UninstallProbe -PassThru
    $thePid = 0
    [void]$t::GetWindowThreadProcessId([IntPtr]$accessApp.hWndAccessApp(), [ref]$thePid)
    return $thePid
}

# Waits for a process to go, then forces it if it will not. The force is a
# CLEANUP guarantee, never part of what is being measured: the job is supposed
# to close Access itself, and a probe that killed the process would prove its
# own tidiness rather than the job's behaviour.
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

function Test-ProcessAlive([int]$accPid) {
    if ($accPid -le 0) { return $false }
    return [bool](Get-Process -Id $accPid -ErrorAction SilentlyContinue)
}

if (-not (Test-Path $WorkerPath)) {
    Write-Result 'WorkerPresent' $false "not found: $WorkerPath"
    exit 2
}
$WorkerPath = (Resolve-Path $WorkerPath).Path

if (-not $ScratchRoot) {
    $ScratchRoot = Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) '..\..\scratch'
}
$scratch = Join-Path $ScratchRoot ('probes\uninstallprobe-' + [Guid]::NewGuid().ToString('N').Substring(0,8))
New-Item -ItemType Directory -Path $scratch -Force | Out-Null
$scratch = (Resolve-Path $scratch).Path

# The .accda extension is what the job derives its lock-file name from, so the
# disposable target carries it. It is an ordinary database in every other way.
$target     = Join-Path $scratch 'UninstallProbeTarget.accda'
$lockFile   = Join-Path $scratch 'UninstallProbeTarget.laccdb'
$resultFile = Join-Path $scratch 'uninstall.result'
$request    = Join-Path $scratch 'uninstall.request.json'

$accPid = 0

try {
    # ---------------------------------------------------------------------
    # Build the target and hold it open, exactly as an add-in is held.
    # ---------------------------------------------------------------------
    $acc = New-Object -ComObject Access.Application
    $acc.Visible = $false
    $acc.NewCurrentDatabase($target, 10)
    $accPid = Get-AccessPid $acc
    $hwnd   = $acc.hWndAccessApp()

    Write-Result 'TargetCreated' (Test-Path $target) $target
    Write-Result 'SessionIsRunning' (Test-ProcessAlive $accPid) "pid $accPid"

    # THE PRECONDITION THE WHOLE PROBE RESTS ON. If the file were deletable
    # while Access holds it, every later assertion would pass for a job that
    # did nothing about the session at all.
    $heldOpen = $false
    try { Remove-Item -LiteralPath $target -ErrorAction Stop }
    catch { $heldOpen = $true }
    Write-Result 'TargetIsHeldByAccess' $heldOpen `
        'the file cannot be deleted while the session is open'

    # ---------------------------------------------------------------------
    # Run the job. It must close that session and then remove the file.
    #
    # notify is false: a dialog here would block the probe forever, which is
    # the exact failure mode the silent default exists to prevent. That the
    # flag CAN raise one is a decision the unit suite asserts; whether it
    # does is not something an unattended probe can check without hanging.
    # ---------------------------------------------------------------------
    $json = '{"job_type":"uninstall"' +
            ',"hwnd":' + $hwnd +
            ',"notify":false' +
            ',"payload":"'     + $target.Replace('\','\\') + '"' +
            ',"result_file":"' + $resultFile.Replace('\','\\') + '"}'
    Set-Content -LiteralPath $request -Value $json -Encoding UTF8

    & $WorkerPath --job $request | Out-Null
    Start-Sleep -Milliseconds $SettleMs

    # ---------------------------------------------------------------------
    # What actually happened, read from the filesystem rather than the report.
    # ---------------------------------------------------------------------
    $sessionGone = -not (Test-ProcessAlive $accPid)
    Write-Result 'JobClosedTheSession' $sessionGone `
        "pid $accPid $(if ($sessionGone) { 'exited' } else { 'still running' })"

    $fileGone = -not (Test-Path $target)
    Write-Result 'TargetWasRemoved' $fileGone $target

    # A lock file usually never exists (see the note above). Asserting it is
    # ABSENT is still worth doing: if one did exist, leaving it behind is the
    # half-removed install the job exists to prevent.
    Write-Result 'NoLockFileLeftBehind' (-not (Test-Path $lockFile)) $lockFile

    # ---------------------------------------------------------------------
    # And what the job SAID, which must agree with the above. A job whose
    # report disagreed with the filesystem would be worse than one that
    # failed honestly -- it would be believed.
    # ---------------------------------------------------------------------
    $envelope = ''
    # The worker publishes its answer to <result>.done; the reserved result
    # file itself stays empty, and reading it returns nothing.
    $text = $null
    if (Test-Path "$resultFile.done") { $text = Get-Content -LiteralPath "$resultFile.done" -Raw }
    if ($text) { $envelope = $text.Trim() }

    Write-Result 'JobPublishedAResult' ([bool]$envelope) `
        $(if ($envelope) { "envelope: $envelope" } else { 'no result file was written' })

    Write-Result 'JobReportedSuccess' ($envelope -match '"success"\s*:\s*true')
    Write-Result 'JobReportedRemoved' ($envelope -match '"removed"\s*:\s*true')

    # The attempt count is the reading that separates "deleted it" from "found
    # nothing to delete" -- both leave no file, and only one is work. A real
    # uninstall costs at least one attempt.
    $attempts = if ($envelope -match '"attempts"\s*:\s*(\d+)') { [int]$Matches[1] } else { -1 }
    Write-Result 'RemovalCostAtLeastOneAttempt' ($attempts -ge 1) "attempts: $attempts"

    # The started marker proves the worker claimed the channel on entry, which
    # is what lets a later reader tell "never launched" from "died halfway".
    $marker = "$resultFile.started"
    Write-Result 'StartedMarkerWasWritten' (Test-Path $marker) $marker
}
catch {
    Write-Result 'ProbeCompleted' $false $_.Exception.Message
}
finally {
    Stop-AccessPid $accPid
    Start-Sleep -Milliseconds $SettleMs
    Remove-Item -LiteralPath $scratch -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host ''
if ($script:failed -eq 0) {
    Write-Host 'All assertions passed.'
    exit 0
}
Write-Host ("$script:failed assertion(s) failed.")
exit 1

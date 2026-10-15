<#
    Invoke-DialogProbe.ps1

    Integration test for identifying REAL dialogs by their control IDs, and for
    reading and clearing break mode against a REAL suspended VBA session.

    The two belong in one harness because they are the two halves of the same
    claim: a watchdog sees trouble either as a window or as an execution mode,
    and neither channel can see the other's case. Splitting them would let one
    be run and the other quietly skipped.

    WHAT IT TESTS, AND WHY IT CANNOT BE A UNIT TEST
    -----------------------------------------------
    DialogPolicyTests already proves the mapping from a set of control IDs to a
    decision. It proves nothing about whether those IDs are the ones Access
    actually produces -- it asserts a table against itself, and would keep
    passing if every number in it were wrong.

    This script closes that gap. It raises each dialog for real, enumerates the
    live window, and compares what is there against what the table claims. That
    is the assertion the whole branch rests on: both real dismissal failures
    while this table was being established were a control ID that did not exist
    on the dialog it was used against, and in both cases GetDlgItem returned
    null, the click went nowhere, nothing raised an error, and the session
    stayed wedged.

    WHAT IT DOES NOT TEST
    ---------------------
    Localisation. Only an English Access exists on this machine, so every ID
    here is confirmed for en-US and INFERRED elsewhere. That inference is why
    the unrecognised path has to stay loud: on a localised build where these IDs
    differ, this script would pass and the real thing would fail. Do not read a
    green run as evidence about any other language.

    REQUIRES A LIVE ACCESS INSTANCE AND REFUSES TO RUN WITHOUT ONE.
    It does not skip. A skipped integration test is indistinguishable from a
    passing one, and this is the only check that can catch the table drifting
    away from what Access does.

    USAGE
    -----
        Open ONE Access instance with any database, then:
        powershell -File Invoke-DialogProbe.ps1

        You will be asked to raise three dialogs (in any order) and then to
        halt VBA on a Stop statement. The harness waits for each.
#>
[CmdletBinding()]
param(
    [string] $WorkerPath
)

$ErrorActionPreference = 'Stop'

# Resolve the default here rather than in the param block above.
#
# $PSScriptRoot is NOT reliably populated while parameter defaults are being
# bound under "powershell -File <path>" -- it comes back empty, and Join-Path
# then fails before a single line of this script runs. $MyInvocation is
# populated by the time the body executes, so the location is worked out here
# and only if the caller did not supply one.
if (-not $WorkerPath) {
    $scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
    $WorkerPath = Join-Path $scriptDir '..\Build\MSAccessVCSWorker_win64.exe'
}

function Write-Result {
    param([string] $Name, [bool] $Passed, [string] $Detail)
    $tag = if ($Passed) { 'PASS' } else { 'FAIL' }
    "{0}  {1}{2}" -f $tag, $Name, $(if ($Detail) { " -- $Detail" } else { '' })
}

# A terminating error must not leave the exit code at whatever it happened to
# be. Without this the script can abort part-way through -- having run only some
# of its assertions -- and still look like a clean pass to a caller reading the
# exit code.
trap {
    Write-Result 'HarnessCompleted' $false ("the harness itself failed: " + $_.Exception.Message)
    exit 3
}

if (-not (Test-Path $WorkerPath)) {
    Write-Result 'WorkerPresent' $false "not found: $WorkerPath"
    exit 2
}

Add-Type @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
public static class DlgEnum {
    delegate bool EnumProc(IntPtr h, IntPtr p);
    [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc cb, IntPtr p);
    [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr parent, EnumProc cb, IntPtr p);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll")] static extern int GetWindowThreadProcessId(IntPtr h, out int pid);
    [DllImport("user32.dll")] static extern int GetDlgCtrlID(IntPtr h);
    [DllImport("user32.dll")] public static extern IntPtr GetDlgItem(IntPtr h, int id);

    public static List<string> FindByClass(string cls) {
        var found = new List<string>();
        EnumWindows((h, p) => {
            var sb = new StringBuilder(256);
            if (GetClassName(h, sb, 256) > 0 && sb.ToString() == cls) {
                int pid; GetWindowThreadProcessId(h, out pid);
                found.Add(h.ToInt64() + "|" + pid);
            }
            return true;
        }, IntPtr.Zero);
        return found;
    }

    // Dialogs owned by one process, matched on class only. The caption is
    // deliberately never used to decide anything -- it is localised, whereas
    // the class is identical on every build.
    public static List<string> FindDialogsForPid(int wantPid) {
        var found = new List<string>();
        EnumWindows((h, p) => {
            var sb = new StringBuilder(256);
            int pid; GetWindowThreadProcessId(h, out pid);
            if (pid == wantPid && GetClassName(h, sb, 256) > 0 && sb.ToString() == "#32770") {
                var cap = new StringBuilder(512); GetWindowText(h, cap, 512);
                found.Add(h.ToInt64() + "|" + cap.ToString());
            }
            return true;
        }, IntPtr.Zero);
        return found;
    }

    // Every child's control ID, which is the dialog's identity.
    public static List<string> ControlsOf(IntPtr dlg) {
        var found = new List<string>();
        EnumChildWindows(dlg, (h, p) => {
            var txt = new StringBuilder(512); GetWindowText(h, txt, 512);
            found.Add(GetDlgCtrlID(h) + "|" + txt.ToString().Replace("|", " "));
            return true;
        }, IntPtr.Zero);
        return found;
    }
}
'@

$access = @([DlgEnum]::FindByClass('OMain') | ForEach-Object {
    $parts = $_ -split '\|'
    [pscustomobject]@{ Hwnd = $parts[0]; Pid = [int]$parts[1] }
})

"Access instances found: $($access.Count)"
$access | ForEach-Object { "      hwnd=$($_.Hwnd) pid=$($_.Pid)" }

if ($access.Count -lt 1) {
    Write-Result 'AccessPresent' $false `
        "found none; this test needs one Access instance open. Not skipping -- a skipped run looks identical to a passing one, and this is the only check that catches the ID table drifting from what Access actually produces."
    exit 2
}
Write-Result 'AccessPresent' $true "$($access.Count) instance(s)"

$target = $access[0]
$failed = $false

# ---------------------------------------------------------------------------
# The table under test, stated here independently of the worker's copy.
#
# Restating it rather than asking the worker for it is the entire point: if this
# script read the table from DialogPolicy, it would compare the table against
# itself and pass no matter what the numbers were. The duplication is the
# assertion. When a row legitimately changes, BOTH copies must be edited, and
# that is a feature -- it forces the change to be deliberate.
# ---------------------------------------------------------------------------
$expected = @(
    [pscustomobject]@{
        Kind      = 'compile_error'
        Ids       = @(2, 9, 20, 65535)
        Activate  = 2          # OK. Note there is NO control 1 on this dialog.
        MessageId = 65535
        Raise     = 'IdProc = NoSuchFunctionAnywhere()'
        Note      = 'undefined reference'
    },
    [pscustomobject]@{
        Kind      = 'runtime_error'
        Ids       = @(4800, 4801, 4802, 4902, 4803)
        Activate  = 4800       # End. NEVER 4801 (Debug).
        MessageId = 4803
        Raise     = 'Err.Raise 5'
        Note      = 'runtime error'
    },
    [pscustomobject]@{
        Kind      = 'message_box'
        Ids       = @(2, 65535)
        Activate  = 2
        MessageId = 65535
        Raise     = 'MsgBox "probe"'
        Note      = 'plain MsgBox'
    },
    [pscustomobject]@{
        Kind      = 'reset_confirm'
        Ids       = @(1, 2, 9, 20, 65535)
        Activate  = 2          # CANCEL. OK here is 1 and accepting DESTROYS state.
        MessageId = 65535
        Raise     = 'edit a module while halted (Stop, then change a Dim line)'
        Note      = 'reset confirmation -- the one where OK is the WRONG answer'
    }
)

""
"Raise each of these in the target Access instance, in ANY order. The harness"
"identifies whatever appears by its control IDs -- it does not assume which one"
"is coming, which is also how DialogPolicy works at runtime."
""
$expected | ForEach-Object { "    $($_.Kind.PadRight(14)) raise with:  $($_.Raise)" }
""

$seen = @{}

foreach ($round in 1..$expected.Count) {
    "--- waiting for dialog $round of $($expected.Count) ---"

    # Wait for a dialog to appear on the target process.
    $deadline = (Get-Date).AddSeconds(60)
    $dlg = $null
    while ((Get-Date) -lt $deadline) {
        $dialogs = @([DlgEnum]::FindDialogsForPid($target.Pid))
        if ($dialogs.Count -gt 0) { $dlg = $dialogs[0]; break }
        Start-Sleep -Milliseconds 200
    }

    if (-not $dlg) {
        Write-Result "Dialog${round}_Appeared" $false "no #32770 window on pid $($target.Pid) within 60s"
        $failed = $true
        continue
    }

    $parts    = $dlg -split '\|'
    $dlgHwnd  = [IntPtr][int64]$parts[0]
    $caption  = if ($parts.Count -gt 1) { $parts[1] } else { '' }

    # Read the controls FIRST, then decide what this dialog is from its ID set.
    # Identifying before asserting is the whole point: it mirrors what the
    # worker does, and it means an unexpected dialog is reported as unexpected
    # rather than silently compared against the wrong table row.
    $controlsRaw = @([DlgEnum]::ControlsOf($dlgHwnd) | ForEach-Object {
        $c = $_ -split '\|'
        [pscustomobject]@{ Id = [int]$c[0]; Text = $(if ($c.Count -gt 1) { $c[1] } else { '' }) }
    })
    $actualIds = @($controlsRaw | ForEach-Object { $_.Id } | Sort-Object -Unique)

    "    caption='$caption' (recorded, never matched on)"
    "    control ids: $($actualIds -join ',')"
    $controlsRaw | ForEach-Object { "        $($_.Id) = '$($_.Text)'" }

    $row = $expected | Where-Object {
        (($actualIds -join ',') -eq (@($_.Ids | Sort-Object -Unique) -join ','))
    } | Select-Object -First 1

    if (-not $row) {
        # This is the unrecognised path, seen for real. It is not necessarily a
        # defect in the table -- it is what the watchdog would report, and the
        # dump above is exactly what makes it actionable.
        Write-Result "Dialog${round}_MatchesATableRow" $false `
            "control ids [$($actualIds -join ',')] match no catalogued dialog; see the dump above"
        $failed = $true
        "    dismiss it to continue."
        while ([DlgEnum]::FindDialogsForPid($target.Pid).Count -gt 0) { Start-Sleep -Milliseconds 250 }
        ""
        continue
    }

    if ($seen.ContainsKey($row.Kind)) {
        "    (already tested $($row.Kind) -- dismiss and raise a different one)"
        while ([DlgEnum]::FindDialogsForPid($target.Pid).Count -gt 0) { Start-Sleep -Milliseconds 250 }
        ""
        continue
    }
    $seen[$row.Kind] = $true

    Write-Result "$($row.Kind)_IdentifiedFromControlIds" $true "$($row.Note)"

    # NOTE there is deliberately no "the ID set matches the table" assertion
    # here. The row was SELECTED by that comparison, so asserting it again would
    # be a tautology that passes by construction. The real content of that check
    # has already happened: if the live IDs had not matched a row, control would
    # have gone down the unrecognised path above and this line would never have
    # been reached. What follows are the claims selection does NOT cover.
    $controls = $controlsRaw

    # The control the table says to press must actually resolve. A null handle
    # here is the exact failure the dismissal table exists to prevent: the click would
    # go nowhere, silently, and the session would stay wedged.
    $btn = [DlgEnum]::GetDlgItem($dlgHwnd, $row.Activate)
    $btnOk = ($btn -ne [IntPtr]::Zero)
    Write-Result "$($row.Kind)_ActivateControlResolves" $btnOk `
        $(if (-not $btnOk) { "GetDlgItem($($row.Activate)) returned NULL -- a click would go nowhere" })
    if (-not $btnOk) { $failed = $true }

    # The message control must resolve and carry text: once the dialog is
    # dismissed, an unrecorded message cannot be recovered.
    $msg = [DlgEnum]::GetDlgItem($dlgHwnd, $row.MessageId)
    $msgOk = ($msg -ne [IntPtr]::Zero)
    Write-Result "$($row.Kind)_MessageControlResolves" $msgOk `
        $(if (-not $msgOk) { "GetDlgItem($($row.MessageId)) returned NULL" })
    if (-not $msgOk) { $failed = $true }

    # The compile-error dialog specifically must NOT have a control 1. This is
    # the single fact that breaks "press the OK button": on this dialog OK is 2,
    # the value that normally means Cancel, and assuming otherwise is what
    # wedged a session twice.
    if ($row.Kind -eq 'compile_error') {
        $one = [DlgEnum]::GetDlgItem($dlgHwnd, 1)
        $noOne = ($one -eq [IntPtr]::Zero)
        Write-Result 'compile_error_HasNoControl1' $noOne `
            $(if (-not $noOne) { "control 1 exists after all -- the table's central assumption is wrong" })
        if (-not $noOne) { $failed = $true }
    }

    # Debug must exist on the runtime dialog and must never be what the table
    # chose. Asserting it is PRESENT matters: "we never press 4801" is empty if
    # 4801 was not there to be pressed.
    # The reset confirmation is the only dialog where the affirmative button is
    # the WRONG answer: 1 is OK and accepting it discards the project's state.
    # Both facts are asserted against the live window -- that control 1 really
    # is present (so "we avoid it" means something) and that the table did not
    # choose it.
    if ($row.Kind -eq 'reset_confirm') {
        $okBtn = [DlgEnum]::GetDlgItem($dlgHwnd, 1)
        $okPresent = ($okBtn -ne [IntPtr]::Zero)
        Write-Result 'reset_confirm_DestructiveOkIsPresent' $okPresent `
            $(if (-not $okPresent) { "control 1 absent, so 'we never press OK' asserts nothing here" })
        if (-not $okPresent) { $failed = $true }

        Write-Result 'reset_confirm_TableChoosesCancelNotOk' ($row.Activate -eq 2)
        if ($row.Activate -ne 2) { $failed = $true }
    }

    if ($row.Kind -eq 'runtime_error') {
        $dbg = [DlgEnum]::GetDlgItem($dlgHwnd, 4801)
        $dbgPresent = ($dbg -ne [IntPtr]::Zero)
        Write-Result 'runtime_error_DebugControlIsPresent' $dbgPresent `
            $(if (-not $dbgPresent) { "4801 absent, so 'never press Debug' asserts nothing here" })
        Write-Result 'runtime_error_TableDoesNotChooseDebug' ($row.Activate -ne 4801)
        if (-not $dbgPresent) { $failed = $true }
    }

    "    dismiss the dialog to continue to the next case."
    while ([DlgEnum]::FindDialogsForPid($target.Pid).Count -gt 0) { Start-Sleep -Milliseconds 250 }
    ""
}

# ---------------------------------------------------------------------------
# THE OBSERVER THREAD, WHILE THE MAIN THREAD IS GENUINELY BLOCKED.
#
# This is the only check that exercises the watchdog's concurrency. Every unit
# test drives ObserveOnce directly on the main thread, because a test has no
# blocked caller to arrange and cannot step a thread that only runs during a
# hang. So the assertions there cover the observation LOGIC and say nothing
# about whether it works from another thread.
#
# Here the block is real: the worker arms, starts the observer, and then sleeps
# for 12 seconds doing nothing whatsoever. If a dialog is dismissed during that
# window, the observer thread did it -- the main thread was unavailable.
# ---------------------------------------------------------------------------
""
"=============================================================================="
"  OBSERVER THREAD -- the worker will block for 12 seconds."
""
"  When you press Enter, the worker starts and immediately blocks its main"
"  thread. RAISE A DIALOG in the target instance during those 12 seconds"
"  (MsgBox ""guarded"" is ideal) and then WATCH IT."
""
"  If the watchdog works, the dialog disappears on its own within a second or"
"  two, dismissed by a thread running while the main one was asleep."
"=============================================================================="
""
"    Press Enter to start the blocked call..."
[void][Console]::ReadLine()

$guardRaw = (& $WorkerPath --guardprobe $target.Hwnd 2>&1 | Out-String).Trim()
"      $guardRaw"

$gStarted   = ($guardRaw -match '"thread_started"\s*:\s*true')
$gStopped   = ($guardRaw -match '"thread_stopped_cleanly"\s*:\s*true')
$gObserved  = if ($guardRaw -match '"observed_count"\s*:\s*(\d+)')  { [int]$matches[1] } else { 0 }
$gDismissed = if ($guardRaw -match '"dismissed_count"\s*:\s*(\d+)') { [int]$matches[1] } else { 0 }
$gOutcome   = if ($guardRaw -match '"outcome"\s*:\s*"([a-z_]+)"')   { $matches[1] } else { '' }

Write-Result 'Guard_ObserverThreadStarted' $gStarted $(if (-not $gStarted) { $guardRaw })
if (-not $gStarted) { $failed = $true }

# The thread must END when asked. One that outlives its join is a thread still
# polling after its guarded call returned, which would dismiss a dialog
# belonging to whatever runs next.
Write-Result 'Guard_ObserverThreadJoinedCleanly' $gStopped
if (-not $gStopped) { $failed = $true }

Write-Result 'Guard_ObservedWhileMainThreadBlocked' ($gObserved -gt 0) `
    "observed_count=$gObserved -- the main thread was asleep throughout, so anything above zero was seen by the observer thread"
if ($gObserved -le 0) { $failed = $true }

Write-Result 'Guard_DismissedWhileMainThreadBlocked' ($gDismissed -gt 0) `
    "dismissed_count=$gDismissed"
if ($gDismissed -le 0) { $failed = $true }

Write-Result 'Guard_OutcomeIsRecovered' ($gOutcome -eq 'recovered') "outcome=$gOutcome"
if ($gOutcome -ne 'recovered') { $failed = $true }

# The record must carry what the dialog SAID, captured before it was dismissed.
# After dismissal the control holding that text no longer exists, so this text
# cannot have been read afterwards at any price.
$gHasText = ($guardRaw -match '"control_text"\s*:\s*\[[^\]]*guarded')
Write-Result 'Guard_RecordCapturedMessageBeforeDismissal' $gHasText `
    $(if (-not $gHasText) { "the observation record does not carry the dialog's text" })
if (-not $gHasText) { $failed = $true }

""

# ---------------------------------------------------------------------------
# PID SCOPING ACROSS TWO REAL PROCESSES.
#
# The unit suite proves scoping negatively: a made-up process id finds nothing.
# That cannot prove the case that matters, which is that a dialog belonging to a
# DIFFERENT REAL PROCESS is excluded while one belonging to the target is found.
# With two Access sessions open, an unscoped watchdog dismisses windows in a
# session nobody asked it to touch, and every later step then succeeds against
# the wrong instance in silence.
#
# This runs against the dialog already on screen in the target instance, and
# asks the worker to look for it under the WRONG process id -- this harness's
# own. Finding nothing there, while the target search finds it, is the property.
# ---------------------------------------------------------------------------
""
"--- PID scoping across two processes ---"
"    Raise ANY dialog in the target instance (MsgBox ""scope"" will do),"
"    then press Enter here..."
[void][Console]::ReadLine()

$scopeTarget = (& $WorkerPath --findprobe $target.Pid 2>&1 | Out-String).Trim()
$scopeOther  = (& $WorkerPath --findprobe $PID 2>&1 | Out-String).Trim()
"      target pid $($target.Pid): $scopeTarget"
"      this   pid $PID`: $scopeOther"

$foundInTarget = ($scopeTarget -match '"dialog_found"\s*:\s*true')
$foundInOurs   = ($scopeOther  -match '"dialog_found"\s*:\s*true')
$oursEnumerated = if ($scopeOther -match '"windows_visited"\s*:\s*(\d+)') { [int]$matches[1] } else { 0 }

Write-Result 'Scope_FoundInTargetProcess' $foundInTarget `
    $(if (-not $foundInTarget) { "no dialog seen in the target -- was one raised? $scopeTarget" })
if (-not $foundInTarget) { $failed = $true }

Write-Result 'Scope_NotFoundInOtherProcess' (-not $foundInOurs) `
    $(if ($foundInOurs) { "the target's dialog was attributed to THIS process -- scoping is broken" })
if ($foundInOurs) { $failed = $true }

# The negative above is only meaningful if the search actually ran. A scoped
# search that silently did nothing would also report "not found".
Write-Result 'Scope_OtherProcessSearchActuallyRan' ($oursEnumerated -gt 0) `
    "windows_visited=$oursEnumerated"
if ($oursEnumerated -le 0) { $failed = $true }

"    dismiss the dialog to continue."
while ([DlgEnum]::FindDialogsForPid($target.Pid).Count -gt 0) { Start-Sleep -Milliseconds 250 }
""

# ---------------------------------------------------------------------------
# BREAK MODE: the case with NO DIALOG AT ALL.
#
# Everything above needed a dialog to exist. A Stop statement or a breakpoint
# suspends VBA without raising anything, so every check above sees a perfectly
# healthy session -- which is exactly why the mode is read over COM as a second,
# independent channel rather than as a cross-check of the first.
#
# This is also the one assertion that cannot be faked convincingly: the whole
# claim is that VBProject.Mode reports 1 while nothing is on screen.
# ---------------------------------------------------------------------------
""
"=============================================================================="
"  STOP -- THIS PHASE NEEDS YOU TO COME BACK HERE."
""
"  In the target instance, run a procedure containing a bare  Stop  statement."
"  The VBE will halt on it. NOTHING appears on screen -- that is the point, and"
"  it is also why it is easy to walk past this prompt: there is no dialog to"
"  remind you. LEAVE VBA HALTED and return to this window."
""
"  If you resume (F5) before pressing Enter, the probe reads a session that is"
"  no longer halted and the break-mode assertions fail for the wrong reason."
"=============================================================================="
""
"    Press Enter here once VBA is halted..."
[void][Console]::ReadLine()

# Confirm the session really is halted before asserting anything about it.
# Without this, resuming early produces a mode-0 reading and a failure that
# looks like a defect in the mode channel rather than a mis-sequenced run.
$preRaw = (& $WorkerPath --modeprobe $target.Hwnd 2>&1 | Out-String).Trim()
if ($preRaw -notmatch '"mode"\s*:\s*1') {
    Write-Result 'BreakMode_SessionWasActuallyHalted' $false `
        "the session is not in break mode at this point -- was it resumed before Enter was pressed? probe: $preRaw"
    Write-Result 'DialogProbe' $false 'break-mode phase could not run; re-run it with VBA left halted'
    exit 1
}
Write-Result 'BreakMode_SessionWasActuallyHalted' $true

$modeRaw = (& $WorkerPath --modeprobe $target.Hwnd 2>&1 | Out-String).Trim()
"      $modeRaw"

$modeOk = ($modeRaw -match '"success"\s*:\s*true')
Write-Result 'BreakMode_ProbeSucceeded' $modeOk $(if (-not $modeOk) { $modeRaw })
if (-not $modeOk) { $failed = $true }

if ($modeOk) {
    $mode = if ($modeRaw -match '"mode"\s*:\s*(-?\d+)') { [int]$matches[1] } else { -99 }
    $needs = ($modeRaw -match '"needs_recovery"\s*:\s*true')

    Write-Result 'BreakMode_ModeReadsBreak' ($mode -eq 1) "mode=$mode (1 = break)"
    if ($mode -ne 1) { $failed = $true }

    Write-Result 'BreakMode_ReportedAsNeedingRecovery' $needs
    if (-not $needs) { $failed = $true }

    # No dialog is present -- asserted, not assumed. This is the blind spot the
    # dialog detector has and the mode detector covers, and if a dialog HAD
    # appeared the two channels would not be independent in the way claimed.
    $dialogsNow = @([DlgEnum]::FindDialogsForPid($target.Pid))
    Write-Result 'BreakMode_NoDialogPresent' ($dialogsNow.Count -eq 0) `
        $(if ($dialogsNow.Count -gt 0) { "$($dialogsNow.Count) dialog(s) present -- the two channels are not independent here" })
    if ($dialogsNow.Count -gt 0) { $failed = $true }

    # Now clear it, and read the mode BACK. "The Reset was issued" and "the
    # project is no longer suspended" are different claims and only the second
    # one matters.
    $clearRaw = (& $WorkerPath --clearbreak $target.Hwnd 2>&1 | Out-String).Trim()
    "      $clearRaw"

    $issued = ($clearRaw -match '"reset_issued"\s*:\s*true')
    Write-Result 'BreakMode_ResetIssued' $issued $(if (-not $issued) { $clearRaw })
    if (-not $issued) { $failed = $true }

    $before = if ($clearRaw -match '"mode_before"\s*:\s*(-?\d+)') { [int]$matches[1] } else { -99 }
    $after  = if ($clearRaw -match '"mode_after"\s*:\s*(-?\d+)')  { [int]$matches[1] } else { -99 }
    $still  = ($clearRaw -match '"still_needs_recovery"\s*:\s*true')

    Write-Result 'BreakMode_WasStillBrokenBeforeClearing' ($before -eq 1) "mode_before=$before"
    if ($before -ne 1) { $failed = $true }

    # The assertion that matters: confirmed by re-reading, not assumed from a
    # successful Reset call.
    Write-Result 'BreakMode_ClearedConfirmedByRereading' ($after -ne 1) "mode_after=$after"
    if ($after -eq 1) { $failed = $true }

    Write-Result 'BreakMode_NoLongerNeedsRecovery' (-not $still)
    if ($still) { $failed = $true }
}

# Every catalogued dialog must actually have been seen. Without this, raising
# two of the three would run only the assertions those two reach, pass all of
# them, and exit 0 -- a skipped case reading as a pass, which is the precise
# failure this harness exists to avoid. Coverage is an assertion, not a summary.
$missing = @($expected | Where-Object { -not $seen.ContainsKey($_.Kind) } | ForEach-Object { $_.Kind })
if ($missing.Count -gt 0) {
    Write-Result 'AllCataloguedDialogsWereTested' $false `
        ("never raised: " + ($missing -join ', ') + " -- these rows remain asserted only against themselves")
    $failed = $true
} else {
    Write-Result 'AllCataloguedDialogsWereTested' $true "$($seen.Count) of $($expected.Count)"
}

if ($failed) {
    Write-Result 'DialogProbe' $false 'one or more assertions failed'
    exit 1
}
Write-Result 'DialogProbe' $true 'all assertions passed'
exit 0

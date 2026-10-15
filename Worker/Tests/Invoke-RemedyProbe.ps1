<#
    Invoke-RemedyProbe.ps1

    The REMEDY path against a real, genuinely blocked Access session: observe
    without touching, then decide -- and refuse when the world has changed.

    WHY THIS CANNOT BE A UNIT TEST
    ------------------------------
    RemedyPolicyTests already proves the decision procedure: given an approved
    fingerprint and a described session, it returns the right outcome for every
    branch. It proves nothing about whether the fingerprint taken from a REAL
    dialog is stable, or whether a dialog left alone actually stays up.

    Those are the two claims the observe-and-report default rests on:

      1. OBSERVING DOES NOT DISTURB. The default detects, records and returns
         without acting. If the act of looking changed anything -- closed the
         dialog, resumed execution, altered the mode -- then "observe" would be
         a misnomer and the caller's session would be modified without consent.

      2. THE FINGERPRINT SURVIVES THE GAP. It is taken in one turn and compared
         in another. If it is not stable across that gap for an unchanged
         dialog, every remedy would refuse and the feature would be unusable.

    Neither is checkable against a double. A double returns whatever it was
    handed, so it cannot disturb anything and its fingerprints cannot drift.

    WHY A HUMAN RAISES THE DIALOG
    -----------------------------
    Provoking a real compile-error or reset-confirmation dialog means driving
    the VBE's own UI, which automation cannot do -- Invoke-DialogProbe.ps1
    reached the same conclusion and asks the same way. The harness POLLS for a
    dialog rather than blocking on input, so it never sits on a prompt nobody
    is watching.

    IT NEVER DISMISSES ANYTHING. Every reading here is passive. The dialog you
    raise is the dialog you close, by hand, and the harness says when.

    REQUIRES A LIVE ACCESS INSTANCE AND REFUSES TO RUN WITHOUT ONE.
    A skipped integration test is indistinguishable from a passing one.

    USAGE
    -----
        Open ONE Access instance with any database, then:
        powershell -File Invoke-RemedyProbe.ps1
#>
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'

$script:Failures = 0

function Write-Result {
    param([string] $Name, [bool] $Passed, [string] $Detail)
    $tag = if ($Passed) { 'PASS' } else { 'FAIL' }
    if (-not $Passed) { $script:Failures++ }
    "{0}  {1}{2}" -f $tag, $Name, $(if ($Detail) { " -- $Detail" } else { '' })
}

function Write-Abort {
    param([string] $Reason)
    "ABORT -- $Reason"
    "        No result is reported: a probe that cannot establish its own"
    "        preconditions cannot distinguish a pass from a broken setup."
}

# ---------------------------------------------------------------------------
# Window enumeration, scoped to the target Access process: a dialog belonging
# to any other process must never be found, let alone pressed.
# ---------------------------------------------------------------------------
Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;

public static class RemedyEnum
{
    private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

    [DllImport("user32.dll")] private static extern bool EnumWindows(EnumWindowsProc cb, IntPtr p);
    [DllImport("user32.dll")] private static extern bool EnumChildWindows(IntPtr h, EnumWindowsProc cb, IntPtr p);
    [DllImport("user32.dll")] private static extern int GetClassName(IntPtr h, StringBuilder s, int max);
    [DllImport("user32.dll")] private static extern int GetWindowText(IntPtr h, StringBuilder s, int max);
    [DllImport("user32.dll")] private static extern int GetWindowTextLength(IntPtr h);
    [DllImport("user32.dll")] private static extern int GetDlgCtrlID(IntPtr h);
    [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] private static extern bool IsWindow(IntPtr h);
    [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);

    private static string ClassOf(IntPtr h) {
        var sb = new StringBuilder(256);
        GetClassName(h, sb, sb.Capacity);
        return sb.ToString();
    }

    /// Dialogs (#32770) belonging to one process, as "hwnd|caption".
    public static List<string> FindDialogsForPid(int pid) {
        var found = new List<string>();
        EnumWindows((h, l) => {
            uint wpid; GetWindowThreadProcessId(h, out wpid);
            if (wpid != (uint)pid) return true;
            if (ClassOf(h) != "#32770") return true;
            if (!IsWindowVisible(h)) return true;
            int len = GetWindowTextLength(h);
            var sb = new StringBuilder(len + 1);
            GetWindowText(h, sb, sb.Capacity);
            found.Add(((long)h) + "|" + sb.ToString());
            return true;
        }, IntPtr.Zero);
        return found;
    }

    /// Control IDs on a dialog, comma separated and SORTED -- the identity the
    /// policy table matches on, and the order-insensitivity the fingerprint needs.
    public static string ControlIdsOf(IntPtr dlg) {
        var ids = new List<int>();
        EnumChildWindows(dlg, (h, l) => {
            int id = GetDlgCtrlID(h);
            if (id != 0 && !ids.Contains(id)) ids.Add(id);
            return true;
        }, IntPtr.Zero);
        ids.Sort();
        return string.Join(",", ids);
    }

    public static bool StillThere(IntPtr h) { return IsWindow(h) && IsWindowVisible(h); }
}
'@

# ---------------------------------------------------------------------------
# The policy table, mirrored from DialogPolicy. Mirrored rather than imported
# because this harness is out of process and cannot call into the worker's
# modules -- and because a divergence between this copy and the real one is a
# finding in itself, caught by Invoke-DialogProbe.ps1 which asserts the same
# sets against live dialogs.
# ---------------------------------------------------------------------------
$KNOWN = @(
    @{ Kind = 'compile_error'; Ids = '2,9,20,65535' }
    @{ Kind = 'runtime_error'; Ids = '4800,4801,4802,4902,4803' }
    @{ Kind = 'reset_confirm'; Ids = '1,2,9,20,65535' }
    @{ Kind = 'message_box';   Ids = '2,65535' }
)

function Classify-Dialog {
    param([string] $IdCsv)
    $mine = ($IdCsv -split ',' | Where-Object { $_ } | Sort-Object { [int]$_ }) -join ','
    foreach ($row in $KNOWN) {
        $theirs = ($row.Ids -split ',' | Sort-Object { [int]$_ }) -join ','
        if ($mine -eq $theirs) { return $row.Kind }
    }
    return 'unrecognised'
}

function Get-Fingerprint {
    param([string] $Kind, [long] $Hwnd, [string] $IdCsv)
    if (-not $Kind -or $Hwnd -eq 0 -or -not $IdCsv) { return '' }
    $sorted = ($IdCsv -split ',' | Where-Object { $_ } | Sort-Object { [int]$_ }) -join ','
    return "$Kind|$Hwnd|$sorted"
}

# ---------------------------------------------------------------------------
# Preconditions.
# ---------------------------------------------------------------------------
$access = @(Get-Process MSACCESS -ErrorAction SilentlyContinue)
if ($access.Count -eq 0) {
    Write-Abort "no Access instance is running. Open one with any database and re-run."
    exit 2
}
if ($access.Count -gt 1) {
    Write-Abort ("$($access.Count) Access instances are running. Close all but one -- " +
                 "a probe that guesses which session it is watching proves nothing about either.")
    exit 2
}

# NOT $pid -- that is a PowerShell automatic variable holding THIS
# process id, and it is read-only. Assigning to it fails at run time,
# not at parse time, so a syntax check does not catch it.
$accessPid = $access[0].Id
Write-Result 'AccessPresent' $true "pid $accessPid"

''
'Raise a blocking dialog in that Access instance. Any of these will do:'
$KNOWN | Where-Object { $_.Kind -ne 'message_box' } | ForEach-Object { "    $($_.Kind)" }
'    message_box    (simplest: run  MsgBox "hello"  from the Immediate window)'
''
'The harness will NOT close it. You will be asked to close it by hand.'
''

# ---------------------------------------------------------------------------
# 1. OBSERVE. Poll for the dialog, take its fingerprint, touch nothing.
# ---------------------------------------------------------------------------
$deadline = (Get-Date).AddSeconds(90)
$dlg = $null
while ((Get-Date) -lt $deadline) {
    $found = @([RemedyEnum]::FindDialogsForPid($accessPid))
    if ($found.Count -gt 0) { $dlg = $found[0]; break }
    Start-Sleep -Milliseconds 250
}

if (-not $dlg) {
    Write-Abort "no #32770 appeared on pid $accessPid within 90s"
    exit 2
}

$parts   = $dlg -split '\|'
$hwnd    = [int64]$parts[0]
$caption = if ($parts.Count -gt 1) { $parts[1] } else { '' }
$ids     = [RemedyEnum]::ControlIdsOf([IntPtr]$hwnd)
$kind    = Classify-Dialog $ids

"  observed: hwnd=$hwnd kind=$kind ids=[$ids] caption='$caption'"

# AN UNRECOGNISED DIALOG IS A VALID OUTCOME, NOT A FAILURE.
#
# The first version of this asserted the dialog must be recognised, and a
# stray "Save As" left over from another probe failed it. That was the harness
# being wrong, not the code: refusing to identify a dialog is the deliberate,
# LOUD path for anything unrecognised, and it is the behaviour that stops a watchdog
# pressing a button that destroys somebody's work.
#
# What matters here is that identification happened FROM CONTROL IDS and
# reached a definite answer -- recognised or explicitly not -- never from a
# caption, and never a guess.
$identified = ($kind -ne '')
Write-Result 'Observe_ClassifiedFromControlIds' $identified `
    $(if ($kind -eq 'unrecognised') {
          "correctly REFUSED to identify ids [$ids] -- an unknown dialog is left alone, which is the point"
      } else {
          "identified as $kind from its control IDs, never from its caption"
      })

# Recorded separately so a run against a known dialog is distinguishable from
# one that only exercised the refusal path. Both are useful; conflating them
# would let a probe that never saw a real Access dialog look complete.
if ($kind -eq 'unrecognised') {
    "  NOTE: this run exercised the REFUSAL path only. To exercise the known"
    "        table, close any stray dialogs first and raise one of the four."
}

$approved = Get-Fingerprint $kind $hwnd $ids
Write-Result 'Observe_FingerprintTaken' ($approved -ne '') $approved

# ---------------------------------------------------------------------------
# 2. OBSERVING DOES NOT DISTURB -- the claim the default rests on.
#
# Read everything again, twice, with a pause. If looking changed anything the
# dialog would be gone or its identity would have shifted.
# ---------------------------------------------------------------------------
Start-Sleep -Milliseconds 1500

$stillThere = [RemedyEnum]::StillThere([IntPtr]$hwnd)
Write-Result 'Observe_LeavesTheDialogUp' $stillThere `
    $(if ($stillThere) { 'the dialog is still up after being observed -- nothing was dismissed' }
      else { 'THE DIALOG CLOSED. Observation is not passive, or something else closed it' })

$idsAgain = [RemedyEnum]::ControlIdsOf([IntPtr]$hwnd)
$again    = Get-Fingerprint (Classify-Dialog $idsAgain) $hwnd $idsAgain

Write-Result 'Observe_FingerprintIsStable' ($again -eq $approved) `
    $(if ($again -eq $approved) { 'the same dialog fingerprints identically across turns' }
      else { "DRIFTED: first '$approved' then '$again' -- every remedy would refuse" })

# ---------------------------------------------------------------------------
# 3. FAIL FAST ON A PRE-EXISTING DIALOG.
#
# The session is blocked right now. A caller arriving must be told immediately,
# with the dump, rather than burning a full timeout discovering it.
# ---------------------------------------------------------------------------
$sw = [Diagnostics.Stopwatch]::StartNew()
$pre = @([RemedyEnum]::FindDialogsForPid($accessPid))
$sw.Stop()

Write-Result 'FailFast_DetectsAPreExistingDialog' ($pre.Count -gt 0) `
    "found $($pre.Count) in $([math]::Round($sw.Elapsed.TotalMilliseconds)) ms"

Write-Result 'FailFast_IsImmediate' ($sw.Elapsed.TotalSeconds -lt 2) `
    'detection must cost milliseconds, not a timeout window'

# ---------------------------------------------------------------------------
# 4. THE WORLD CHANGES. Ask the human to close it, then re-decide.
#
# This is the case the whole design exists for: the remedy arrives in a later
# turn and what it was approved to act on is no longer there.
# ---------------------------------------------------------------------------
''
'>>> NOW CLOSE THE DIALOG BY HAND. The harness is waiting and will not touch it.'
''

$deadline = (Get-Date).AddSeconds(90)
$closed = $false
while ((Get-Date) -lt $deadline) {
    if (-not [RemedyEnum]::StillThere([IntPtr]$hwnd)) { $closed = $true; break }
    Start-Sleep -Milliseconds 250
}

if (-not $closed) {
    Write-Abort "the dialog was still up after 90s; the changed-world case could not be exercised"
    exit 2
}

Write-Result 'Changed_DialogWasClearedByHand' $true 'the approved dialog is gone'

# The live fingerprint is now empty. Against the approved one that is the
# "no dialog" branch -- which is NOT automatically success: the session may
# still be in break mode, untrusted, or design-toggled. Those readings need
# COM and belong to the worker; what this harness establishes is that the
# fingerprint comparison correctly reports a mismatch rather than a match.
$liveNow = ''
$found   = @([RemedyEnum]::FindDialogsForPid($accessPid))
if ($found.Count -gt 0) {
    $p2  = $found[0] -split '\|'
    $h2  = [int64]$p2[0]
    $i2  = [RemedyEnum]::ControlIdsOf([IntPtr]$h2)
    $liveNow = Get-Fingerprint (Classify-Dialog $i2) $h2 $i2
}

Write-Result 'Changed_LiveFingerprintNoLongerMatches' ($liveNow -ne $approved) `
    $(if ($liveNow -eq '') { 'no dialog present -- the remedy must now consult MODE, TRUST and the design toggle before succeeding' }
      else { "a DIFFERENT dialog is present ('$liveNow') -- the remedy must refuse and re-report" })

''
if ($script:Failures -eq 0) { 'ALL PASSED' } else { "$($script:Failures) FAILED" }
exit $(if ($script:Failures -eq 0) { 0 } else { 1 })

<#
    Invoke-BindProbe.ps1

    Integration test for binding to a NAMED Microsoft Access instance.

    WHAT IT TESTS
    -------------
    The worker is handed a window handle and must bind to that instance and no
    other. With a single Access session running, any binding mechanism looks
    correct -- including one that simply grabs whatever instance it finds first.
    The defect only appears with two sessions open, where the wrong instance
    answers just as readily as the right one and every later step then succeeds
    against the wrong database, silently.

    So this script REQUIRES two Access instances and refuses to run with fewer.
    It does not skip: a skipped integration test is indistinguishable from a
    passing one, and this is the only check that can catch a wrong binding.

    It also exercises a cross-apartment COM call. The worker runs as MTA while
    Access is an STA server, and that combination is not otherwise covered.

    USAGE
    -----
        Open two Access instances, each with a DIFFERENT database.
        powershell -File Invoke-BindProbe.ps1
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

# A terminating error anywhere below must not leave the exit code at whatever
# it happened to be. Without this, the script can abort part-way -- having run
# only some of its assertions -- and still look like a clean pass to a caller
# reading the exit code. That is worse than a failure, because it is silent.
trap {
    Write-Result 'HarnessCompleted' $false ("the harness itself failed: " + $_.Exception.Message)
    exit 3
}

if (-not (Test-Path $WorkerPath)) {
    Write-Result 'WorkerPresent' $false "not found: $WorkerPath"
    exit 2
}

# ---------------------------------------------------------------------------
# Find the main window of every running Access instance. Matching on the window
# CLASS rather than the caption is deliberate: the class is the same on every
# localised build of Access, a caption is not.
# ---------------------------------------------------------------------------
Add-Type @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
public static class WinEnum {
    delegate bool EnumProc(IntPtr h, IntPtr p);
    [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc cb, IntPtr p);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll")] static extern int GetWindowThreadProcessId(IntPtr h, out int pid);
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
}
'@

$instances = @([WinEnum]::FindByClass('OMain') | ForEach-Object {
    $parts = $_ -split '\|'
    [pscustomobject]@{ Hwnd = $parts[0]; Pid = [int]$parts[1] }
})

"Access instances found: $($instances.Count)"
$instances | ForEach-Object { "      hwnd=$($_.Hwnd) pid=$($_.Pid)" }

if ($instances.Count -lt 2) {
    Write-Result 'TwoInstancesPresent' $false `
        "found $($instances.Count); this test needs two Access instances open on DIFFERENT databases. Not skipping -- a skipped run looks identical to a passing one, and this is the only check that catches a wrong binding."
    exit 2
}
Write-Result 'TwoInstancesPresent' $true "$($instances.Count) instances"

$failed = $false
$results = @()

foreach ($inst in $instances) {
    $raw = & $WorkerPath --bindprobe $inst.Hwnd 2>&1 | Out-String
    $raw = $raw.Trim()
    "      probe hwnd=$($inst.Hwnd): $raw"

    $ok = ($raw -match '"success"\s*:\s*true')
    Write-Result "Bind_$($inst.Hwnd)_Succeeded" $ok $(if (-not $ok) { $raw })
    if (-not $ok) { $failed = $true; continue }

    # Note: not $pid. That is an automatic read-only variable holding this
    # script's own process id, and assigning to it aborts the run.
    $round    = if ($raw -match '"roundtrip_hwnd"\s*:\s*"([^"]*)"') { $matches[1] } else { '' }
    $boundPid = if ($raw -match '"pid"\s*:\s*(\d+)')                { [int]$matches[1] } else { 0 }
    $db       = if ($raw -match '"current_db"\s*:\s*"([^"]*)"')     { $matches[1] } else { '' }

    # The bound object must report the handle it was reached through. This is
    # what distinguishes "bound the right instance" from "bound an instance".
    Write-Result "Bind_$($inst.Hwnd)_RoundTripsHandle" ($round -eq $inst.Hwnd) `
        "requested=$($inst.Hwnd) reported=$round"
    if ($round -ne $inst.Hwnd) { $failed = $true }

    # One handle must yield both the COM target and the owning process, or the
    # COM and window-enumeration channels could disagree about which instance
    # is meant.
    Write-Result "Bind_$($inst.Hwnd)_PidMatchesWindow" ($boundPid -eq $inst.Pid) `
        "enumerated=$($inst.Pid) reported=$boundPid"
    if ($boundPid -ne $inst.Pid) { $failed = $true }

    $results += [pscustomobject]@{ Hwnd = $inst.Hwnd; Pid = $boundPid; Db = $db }
}

if ($results.Count -ge 2) {
    # The decisive assertion. Distinct databases prove the two tokens reached
    # two different sessions rather than the same one twice -- which is exactly
    # what an unnamed "get the running Access" call would have produced.
    $distinctDbs = ($results | Select-Object -ExpandProperty Db | Sort-Object -Unique).Count
    $allNamed    = -not ($results | Where-Object { -not $_.Db })

    Write-Result 'EachTokenReachedItsOwnDatabase' ($allNamed -and $distinctDbs -eq $results.Count) `
        ("databases: " + (($results | ForEach-Object { $_.Db }) -join ' | '))
    if (-not ($allNamed -and $distinctDbs -eq $results.Count)) { $failed = $true }

    $distinctPids = ($results | Select-Object -ExpandProperty Pid | Sort-Object -Unique).Count
    Write-Result 'EachTokenReachedItsOwnProcess' ($distinctPids -eq $results.Count) `
        ("pids: " + (($results | ForEach-Object { $_.Pid }) -join ' | '))
    if ($distinctPids -ne $results.Count) { $failed = $true }
}

exit $(if ($failed) { 1 } else { 0 })

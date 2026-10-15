<#
    Watch-AccessShutdown.ps1

    Watches a running Access instance until it exits, and reports HOW it went.

    WHY THIS EXISTS
    ---------------
    The reflection layer acquires a type library, a type info and an accessor
    on every call, and releases them all before returning. Whether it actually
    does is NOT observable at the call site: a leaked reference and an
    over-released one both return the correct answer. The imbalance is settled
    when COM reconciles its counts, which happens at process teardown.

    So the assertion is "Access exits cleanly after N reflection calls", and
    that assertion needs a witness. Closing Access and glancing at it is not a
    measurement:

      - A crash on exit can appear and vanish before anyone reads it, and
        Access may still report exit code 0 to a casual observer.
      - A HANG looks exactly like slow shutdown. Without a timeout there is no
        moment at which it has failed.
      - Windows Error Reporting may silently swallow the fault dialog, leaving
        nothing on screen at all.

    This watches for all three, and distinguishes them.

    WHAT EACH OUTCOME MEANS
    -----------------------
      CLEAN     exited on its own, promptly, no fault logged.
                -> the acquire/release discipline balances.

      CRASH     a fault was logged for this pid, or the exit code is a fault
                code (0xC0000005 access violation, 0xC0000409 stack buffer
                overrun, etc).
                -> an OVER-RELEASE: something was freed that was still in use.
                   The crash is usually not at the fault -- freed memory stays
                   readable for a while -- so teardown is where it surfaces.

      HANG      still running after the timeout.
                -> a LEAK: Access is holding a reference the VBE also believes
                   it owns, and teardown is waiting on it.

    USAGE
    -----
        # 1. Start it BEFORE closing Access. It finds the instance itself.
        powershell -File Watch-AccessShutdown.ps1

        # or name the pid explicitly
        powershell -File Watch-AccessShutdown.ps1 -ProcessId 12345

    Then close Access normally (File > Exit). Do NOT kill the process: a
    killed process cannot crash on shutdown, which destroys the evidence.
#>
[CmdletBinding()]
param(
    [int] $ProcessId = 0,
    [int] $TimeoutSeconds = 90
)

$ErrorActionPreference = 'Stop'

# Fault exit codes worth naming, so the report says what happened rather than
# printing a bare hex number.
$FaultCodes = @{
    0xC0000005 = 'ACCESS_VIOLATION -- dereferenced freed or invalid memory'
    0xC0000409 = 'STACK_BUFFER_OVERRUN -- also used for __fastfail, incl. some COM aborts'
    0xC000041D = 'FATAL_USER_CALLBACK_EXCEPTION -- exception crossing a callback boundary'
    0x80000003 = 'BREAKPOINT -- a debug break with no debugger attached'
    0xC0000374 = 'HEAP_CORRUPTION -- a write past the end of an allocation'
}

# ---------------------------------------------------------------------------
# Find the instance.
# ---------------------------------------------------------------------------
if ($ProcessId -eq 0) {
    $candidates = @(Get-Process MSACCESS -ErrorAction SilentlyContinue)
    if ($candidates.Count -eq 0) {
        "NOTHING TO WATCH -- no MSACCESS.EXE is running."
        "  Start Access, run the stress function, THEN start this watcher."
        exit 2
    }
    if ($candidates.Count -gt 1) {
        "More than one Access instance is running:"
        $candidates | ForEach-Object { "   pid $($_.Id)  started $($_.StartTime)" }
        "  Re-run with -ProcessId to say which one. Watching the newest."
    }
    $proc = $candidates | Sort-Object StartTime -Descending | Select-Object -First 1
} else {
    $proc = Get-Process -Id $ProcessId -ErrorAction SilentlyContinue
    if (-not $proc) { "NOTHING TO WATCH -- no process with pid $ProcessId"; exit 2 }
}

$pidWatched = $proc.Id
$startedAt  = $proc.StartTime

"watching pid $pidWatched (started $startedAt)"
"  timeout: $TimeoutSeconds seconds"
""
"  >>> NOW CLOSE ACCESS NORMALLY (File > Exit, or the X)."
"      Do not kill it -- a killed process cannot crash on shutdown."
""

# A marker so only faults logged AFTER the watch began are attributed to it.
$watchBegan = Get-Date

# ---------------------------------------------------------------------------
# Wait for exit.
# ---------------------------------------------------------------------------
$sw = [Diagnostics.Stopwatch]::StartNew()
$exited = $false
$lastReport = 0

while ($sw.Elapsed.TotalSeconds -lt $TimeoutSeconds) {
    $still = Get-Process -Id $pidWatched -ErrorAction SilentlyContinue
    if (-not $still) { $exited = $true; break }

    # A progress line every 10s, so a long wait is visibly a wait rather than
    # a stuck script.
    $sec = [int]$sw.Elapsed.TotalSeconds
    if ($sec -ge $lastReport + 10) {
        $lastReport = $sec
        $resp = try { if ($still.Responding) { 'responding' } else { 'NOT RESPONDING' } } catch { 'unknown' }
        "   ... $sec s, still running ($resp)"
    }

    Start-Sleep -Milliseconds 400
}

$elapsed = [math]::Round($sw.Elapsed.TotalSeconds, 1)
""

# ---------------------------------------------------------------------------
# Collect any fault logged for this pid while we were watching.
# ---------------------------------------------------------------------------
Start-Sleep -Milliseconds 1200   # WER writes the event slightly after the exit

$fault = $null
try {
    $events = Get-WinEvent -FilterHashtable @{
        LogName      = 'Application'
        ProviderName = 'Application Error', 'Windows Error Reporting', '.NET Runtime'
        StartTime    = $watchBegan.AddSeconds(-5)
    } -ErrorAction SilentlyContinue

    foreach ($e in $events) {
        # Match on the pid, which appears in the message as hex.
        $hexPid = ('0x{0:x}' -f $pidWatched)
        if ($e.Message -match [regex]::Escape($hexPid) -or
            $e.Message -match 'MSACCESS\.EXE') {
            $fault = $e
            break
        }
    }
} catch { }

# ---------------------------------------------------------------------------
# Report.
# ---------------------------------------------------------------------------
if (-not $exited) {
    $still = Get-Process -Id $pidWatched -ErrorAction SilentlyContinue
    $resp = try { if ($still.Responding) { 'responding' } else { 'NOT RESPONDING' } } catch { 'unknown' }

    "RESULT: HANG"
    "  pid $pidWatched was still running after $elapsed seconds ($resp)."
    ""
    "  This is the signature of a LEAK: Access is holding a reference the VBE"
    "  also believes it owns, and teardown is waiting on it. Look for an"
    "  acquisition in VbaReflection.twin with no matching release on some path"
    "  -- most likely a failure path, since the happy path is the one that gets"
    "  exercised and noticed."
    ""
    "  The process is left running deliberately, so it can be inspected."
    exit 1
}

if ($fault) {
    "RESULT: CRASH"
    "  pid $pidWatched faulted after $elapsed seconds."
    ""
    ($fault.Message -split "`n" | Select-Object -First 8) | ForEach-Object { "  $_" }
    ""
    "  This is the signature of an OVER-RELEASE: a reference was released that"
    "  was never taken, so an object was freed while still in use. The fault"
    "  address is usually NOT where the bug is -- freed memory stays readable"
    "  for a while, and teardown is simply where it runs out of road."
    exit 1
}

# Exited, no fault event. Check the exit code anyway -- a fault code can appear
# there even when nothing was logged.
$exitCode = $null
try { $exitCode = $proc.ExitCode } catch { }

if ($null -ne $exitCode -and $exitCode -ne 0) {
    $u = [uint32]($exitCode -band 0xFFFFFFFF)
    $named = $FaultCodes[[int64]$u]
    "RESULT: CRASH (by exit code)"
    "  pid $pidWatched exited after $elapsed seconds with 0x{0:X8}" -f $u
    if ($named) { "  $named" }
    ""
    "  No Application Error event was logged, which happens when Windows Error"
    "  Reporting is suppressed. The exit code is still a fault code."
    exit 1
}

"RESULT: CLEAN"
"  pid $pidWatched exited on its own after $elapsed seconds, no fault logged."
if ($null -ne $exitCode) { "  exit code: $exitCode" }
""
"  The acquire/release discipline balances across the calls that were made."
"  Note what this does and does not establish: it proves the references taken"
"  by THOSE calls were returned. A path not exercised before shutdown is not"
"  covered -- which is why the stress functions cycle the failure paths too."
exit 0

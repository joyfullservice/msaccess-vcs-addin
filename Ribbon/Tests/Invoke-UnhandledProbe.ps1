<#
    Invoke-UnhandledProbe.ps1

    Integration test for the exported-boundary error contract in MSAccessVCSLib.

    WHAT IT TESTS
    -------------
    The library's rule is that a failure must be RETURNED to the caller, never
    raised as UI. An unhandled twinBASIC error can surface as a modal dialog, and
    a modal dialog in a process with no interactive user blocks that process
    until something kills it -- which turns a recoverable error into an
    indefinite hang. That is the failure this test exists to detect.

    WHY IT RUNS IN A CHILD PROCESS
    ------------------------------
    The probe calls a boundary that has no error handler of its own. Should such
    an error ever raise UI instead of coming back to the caller, the call will
    never return. Running it in-process would therefore hang the test host
    itself, and a hung test host reports nothing at all. So the probe runs in a
    child PowerShell that this script can wait on and terminate.

    A dialog cannot be dismissed by the child (nobody is there to click it), so
    the timeout IS the assertion: a probe that has not returned within the
    timeout is treated as blocked. The window-handle check that follows is a
    diagnostic, telling you WHY it blocked rather than merely that it did.

    PASS means: the call came back within the timeout, the child owned no
    top-level window, and the result was a failure reported as data.

    USAGE
    -----
        powershell -File Invoke-UnhandledProbe.ps1
        powershell -File Invoke-UnhandledProbe.ps1 -TimeoutSeconds 30

    Requires MSAccessVCSLib to be registered. Register the dll from the
    directory it is INSTALLED in, not from the build output directory: the
    library resolves its companion files relative to its own location, so a
    registration pointing at the build folder breaks the ribbon and the add-in
    load as well.
#>
[CmdletBinding()]
param(
    [int]    $TimeoutSeconds = 20,
    [string] $ProgId         = 'MSAccessVCSLib.TestRunner'
)

$ErrorActionPreference = 'Stop'

function Write-Result {
    param([string] $Name, [bool] $Passed, [string] $Detail)
    $tag = if ($Passed) { 'PASS' } else { 'FAIL' }
    "{0}  {1}{2}" -f $tag, $Name, $(if ($Detail) { " -- $Detail" } else { '' })
}

# ---------------------------------------------------------------------------
# Resolve the CLSID up front, so a registration problem is reported as such
# rather than as a probe failure.
# ---------------------------------------------------------------------------
$clsidKey = "HKCU:\SOFTWARE\Classes\$ProgId\CLSID"
if (-not (Test-Path $clsidKey)) {
    Write-Result 'Registration' $false "$ProgId is not registered (no key at $clsidKey)"
    exit 2
}
$clsid = (Get-ItemProperty $clsidKey).'(default)'

$server = "HKCU:\SOFTWARE\Classes\CLSID\$clsid\InprocServer32"
$dllPath = if (Test-Path $server) { (Get-ItemProperty $server).'(default)' } else { '<unknown>' }
Write-Result 'Registration' $true "$ProgId -> $clsid"
"      server: $dllPath"

# ---------------------------------------------------------------------------
# The child script. Late-bound activation is used deliberately: PowerShell's
# COM type-library adapter classifies this library's zero-argument functions as
# property getters, so a direct $obj.Method() call fails on a binding
# technicality unrelated to what is being tested here.
# ---------------------------------------------------------------------------
$childScript = @'
param([string] $Clsid)
$t = [Type]::GetTypeFromCLSID([Guid]$Clsid)
$o = [Activator]::CreateInstance($t)
try {
    $r = $t.InvokeMember('RunUnhandledProbe', 'InvokeMethod', $null, $o, @())
    Write-Output ("RETURNED:" + $r)
} catch {
    # The error surfaced as data on the COM channel. That is an acceptable
    # outcome -- it did not become a dialog, which is what matters.
    Write-Output ("RAISED:" + $_.Exception.Message)
}
'@

$childFile = Join-Path $env:TEMP ("unhandled-probe-{0}.ps1" -f [Guid]::NewGuid().ToString('N'))
$outFile   = [System.IO.Path]::ChangeExtension($childFile, '.out')
Set-Content -Path $childFile -Value $childScript -Encoding utf8

$proc = $null
try {
    $proc = Start-Process powershell.exe `
        -ArgumentList '-NoProfile', '-NonInteractive', '-File', "`"$childFile`"", '-Clsid', "`"$clsid`"" `
        -RedirectStandardOutput $outFile -WindowStyle Hidden -PassThru

    $exited = $proc.WaitForExit($TimeoutSeconds * 1000)

    if (-not $exited) {
        # Blocked. Capture why before killing it.
        $proc.Refresh()
        $hadWindow = ($proc.MainWindowHandle -ne [IntPtr]::Zero)
        $title     = $proc.MainWindowTitle
        Write-Result 'ReturnsWithinTimeout' $false `
            "probe did not return within ${TimeoutSeconds}s -- treating as blocked"
        Write-Result 'NoWindowCreated' (-not $hadWindow) `
            $(if ($hadWindow) { "child owns a top-level window, title='$title' -- consistent with a modal dialog" }
              else            { 'no top-level window seen, so it blocked for some other reason' })
        try { $proc.Kill() } catch { }
        exit 1
    }

    Write-Result 'ReturnsWithinTimeout' $true "returned in under ${TimeoutSeconds}s"

    $proc.Refresh()
    Write-Result 'NoWindowCreated' $true 'child exited, so no window is outstanding'

    $output = if (Test-Path $outFile) { (Get-Content $outFile -Raw).Trim() } else { '' }
    if (-not $output) {
        Write-Result 'ReportsFailureAsData' $false 'child produced no output'
        exit 1
    }

    $lines = $output -split "`r?`n"
    $probeLine = ($lines | Where-Object { $_ -like 'RETURNED:*' -or $_ -like 'RAISED:*' } | Select-Object -First 1)
    "      probe: $probeLine"

    if ($probeLine -like 'RETURNED:*') {
        $envelope  = $probeLine.Substring('RETURNED:'.Length)
        $isFailure = ($envelope -match '"success"\s*:\s*false')
        Write-Result 'ReportsFailureAsData' $isFailure `
            $(if ($isFailure) { 'returned a failure envelope' } else { "expected a failure envelope, got: $envelope" })
        exit $(if ($isFailure) { 0 } else { 1 })
    }

    if ($probeLine -like 'RAISED:*') {
        # Acceptable: the contract forbids UI, not error propagation. At a COM
        # entry point the runtime marshals the error back to the caller, which is
        # a reportable failure rather than a hang.
        Write-Result 'ReportsFailureAsData' $true 'error propagated on the COM channel, not as UI'
        exit 0
    }

    Write-Result 'ReportsFailureAsData' $false 'child reported neither a return nor a raise'
    exit 1
}
finally {
    if ($proc -and -not $proc.HasExited) { try { $proc.Kill() } catch { } }
    Remove-Item $childFile, $outFile -ErrorAction SilentlyContinue
}

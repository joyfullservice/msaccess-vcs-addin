<#
    Invoke-RibbonTests.ps1

    Runs MSAccessVCSLib's unit suites and prints the merged JSON result.

    WHY THIS SCRIPT EXISTS
    ----------------------
    The library is an ActiveX DLL, so it has no command line of its own and its
    suites are driven through a COM class. That one call is awkward to run ad hoc:
    typed through a tool that passes it via -Command, a `$_` in a catch block is
    eaten by the outer shell before PowerShell sees it, and the escaping differs
    between callers -- a recurring waste of a round trip that yields a parser
    error rather than a test result. Invoking a FILE has no such quoting layer,
    so the script is the interface and the command line stays fixed.

    DO NOT USE New-Object -ComObject HERE.
    --------------------------------------
    It fails with:

        Item has already been added. Key in dictionary: '{NEWIMPLICITCONSTRUCTOR}'

    That is a defect in .NET's COM interop adapter, NOT in the library -- the same
    adapter whose faults Invoke-ReflectionProbe.ps1 documents at length. It reads
    convincingly like a broken build, which is exactly why it is called out here:
    it cost a wrong conclusion once already, that a byte-identical, shipping,
    known-good dll had "never had its suite run successfully".

    Late binding through GetTypeFromCLSID + InvokeMember does not go through that
    adapter and works. This is the established convention across this repository.

    BITNESS IS PART OF THE TEST, NOT A DETAIL
    -----------------------------------------
    A 64-bit host reaches the 64-bit build and a 32-bit host the 32-bit one, and
    they are registered separately. Asking for a bitness that is not registered
    fails with REGDB_E_CLASSNOTREG (0x80040154), meaning "this build is not
    registered here" -- NOT that the tests failed. Reported separately below,
    because conflating the two is how a suite that never ran reads as a pass.

    USAGE
    -----
        powershell -File Invoke-RibbonTests.ps1
        powershell -File Invoke-RibbonTests.ps1 -Bitness x86
        powershell -File Invoke-RibbonTests.ps1 -ExpectedSuites 3

    EXIT CODES
    ----------
        0  every test passed
        1  one or more tests failed
        2  the runner could not be reached (not registered, or activation failed)
        3  the suite count did not match -ExpectedSuites

    Requires MSAccessVCSLib to be registered. Register the dll from the directory
    it is INSTALLED in, not from the build output: the library resolves companion
    files relative to its own location, so a registration pointing at the build
    folder breaks the ribbon and the add-in load as well.
#>
[CmdletBinding()]
param(
    [ValidateSet('x64', 'x86')]
    [string] $Bitness = 'x64',

    # The number of suites this build should run. The runner publishes what it
    # ACTUALLY ran but cannot verify that itself -- a stale copy reports a stale
    # count just as confidently -- so the comparison is made from out here, by
    # whoever knows how many suites should exist.
    [int] $ExpectedSuites = 0
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$progId = 'MSAccessVCSLib.TestRunner'

# A 32-bit COM server cannot be activated from a 64-bit host, so the request is
# re-launched under the matching PowerShell rather than failing confusingly.
if (($Bitness -eq 'x86') -and [Environment]::Is64BitProcess) {
    $shell = Join-Path $env:SystemRoot 'SysWOW64\WindowsPowerShell\v1.0\powershell.exe'
    if (-not (Test-Path $shell)) {
        Write-Output 'UNAVAILABLE: no 32-bit PowerShell on this machine.'
        exit 2
    }
    & $shell -NoProfile -ExecutionPolicy Bypass -File $PSCommandPath -Bitness x86 -ExpectedSuites $ExpectedSuites
    exit $LASTEXITCODE
}

# Resolve the CLSID from the ProgID, in HKCU then HKLM. Checking only one misses
# a per-machine registration, and a CLSID registered without its ProgID would
# pass a CLSID-only check while still failing the call VBA actually makes.
$clsid = $null
foreach ($root in @('HKCU:\SOFTWARE\Classes', 'HKLM:\SOFTWARE\Classes')) {
    $key = Join-Path $root "$progId\CLSID"
    if (Test-Path $key) {
        $clsid = (Get-ItemProperty $key).'(default)'
        if ($clsid) { break }
    }
}

if (-not $clsid) {
    Write-Output ("UNREACHABLE [{0}]: the ProgID '{1}' is not registered." -f $Bitness, $progId)
    Write-Output 'Register the dll from the folder it is INSTALLED in, then run this again.'
    exit 2
}

$server = $null
foreach ($root in @('HKCU:\SOFTWARE\Classes\CLSID', 'HKLM:\SOFTWARE\Classes\CLSID')) {
    $key = Join-Path $root "$clsid\InprocServer32"
    if (Test-Path $key) {
        $server = (Get-ItemProperty $key).'(default)'
        if ($server) { break }
    }
}
Write-Output ("runner  : {0} {1}" -f $progId, $clsid)
Write-Output ("server  : {0}" -f $(if ($server) { $server } else { '<no InprocServer32>' }))

# LATE BINDING, deliberately -- see the header. New-Object -ComObject fails here
# with {NEWIMPLICITCONSTRUCTOR} for reasons that have nothing to do with the dll.
try {
    $t = [Type]::GetTypeFromCLSID([Guid] $clsid)
    $o = [Activator]::CreateInstance($t)
}
catch {
    # Separated from a test failure on purpose: nothing ran, so there is no result
    # to report, and calling that "0 failures" would read as a pass.
    Write-Output ("UNREACHABLE [{0}]: {1}" -f $Bitness, $_.Exception.Message)
    exit 2
}

try {
    $json = $t.InvokeMember('RunAll', 'InvokeMethod', $null, $o, @())
}
catch {
    Write-Output ("RUN FAILED [{0}]: {1}" -f $Bitness, $_.Exception.Message)
    exit 2
}
finally {
    if ($null -ne $o) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($o) }
}

Write-Output ''
Write-Output $json

try {
    $result = $json | ConvertFrom-Json
}
catch {
    Write-Output 'The runner returned something that is not JSON; treating as a failure.'
    exit 1
}

$run = [int] $result.tests_run
$passed = [int] $result.tests_passed
$failures = @($result.failures)
$suites = if ($result.PSObject.Properties.Name -contains 'suites') { [int] $result.suites } else { -1 }

Write-Output ''
Write-Output ("{0}: {1}/{2} passed, {3} failure(s), {4} suite(s)" -f `
    $Bitness, $passed, $run, $failures.Count, $suites)

foreach ($f in $failures) { Write-Output ("  FAIL  {0}" -f $f) }

# A suite that silently stops being invoked reports every remaining test as
# passing, which is why this check exists at all -- it is the one failure mode
# the numbers above cannot show.
if ($ExpectedSuites -gt 0 -and $suites -ge 0 -and $suites -ne $ExpectedSuites) {
    Write-Output ("SUITE COUNT MISMATCH: expected {0}, ran {1}." -f $ExpectedSuites, $suites)
    exit 3
}

if ($failures.Count -gt 0 -or $passed -ne $run) { exit 1 }
exit 0

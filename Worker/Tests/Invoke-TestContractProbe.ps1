<#
.SYNOPSIS
    Integration probe for the test-result contract both compiled binaries share:
    does each one report every check BY NAME, in the add-in test runner's own
    shape, say which file ran, honour a suite filter, and fail loudly?

.DESCRIPTION
    The worker (MSAccessVCSWorker_win64.exe --test) and the library
    (MSAccessVCSLib.TestRunner.RunAll) run their unit suites and return JSON that
    the add-in's test runner merges into its own results, so each check appears
    there as a test of its own. The runner reads that JSON without sharing any
    code with the binaries, so the contract is checked here from outside, against
    the real built artefacts -- the unit suites can only check it from inside.

    WHAT IS ASSERTED, for each binary:

      1. Identity. "binary" names it, and "path" is the file that actually ran:
         the executable launched, or the DLL the registry resolves to. A result
         that cannot say which build produced it cannot be trusted.
      2. Shape. Every entry in "tests" is keyed <moduleName>.<procName>, its
         module carries the binary's prefix, its folder and sourceType are the
         external ones, and its status is PASSED, FAILED or ERRORED.
      3. Consistency. The summary fields older hosts read agree with the
         entries: tests_run is the number of assertions, tests_passed the number
         that passed, one failure string per failed assertion, and the suite
         count matches the per-suite results.
      4. The filter. Named suites run and nothing else does; case is ignored;
         an unknown name runs NOTHING and reports an error.
      5. The exit code (worker). 0 only when every assertion ran and passed, 1
         otherwise, 2 for a bad request. A script that only checks the exit code
         must get the same answer as one that reads the JSON.
      6. THE NEGATIVE CONTROL. With MSACCESSVCS_TEST_NEGATIVE_CONTROL set, one
         check that always fails appears, by name, as FAILED -- and the worker
         exits non-zero. Without it, that check is absent. A harness that cannot
         be made to fail proves nothing about the runs that pass.

    The library is driven from a CHILD PowerShell for each call, so the
    environment variable can be set per run and the DLL is never left loaded in
    this process.

.PARAMETER WorkerPath
    Path to MSAccessVCSWorker_win64.exe. Defaults to the build output beside
    this script.

.PARAMETER SkipLibrary
    Check the worker only.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\Invoke-TestContractProbe.ps1

.NOTES
    Exit codes: 0 all assertions passed, 1 an assertion failed, 2 preconditions
    not met (worker missing, library not registered), 3 the probe itself broke.
#>
[CmdletBinding()]
param(
    [string] $WorkerPath,
    [switch] $SkipLibrary,
    # Internal: run one library call and print its JSON. Used by this script
    # for its own child processes.
    [switch] $LibraryChild,
    [string] $Filter = ''
)

$ErrorActionPreference = 'Stop'
$ProgId = 'MSAccessVCSLib.TestRunner'
$NegativeControlVar = 'MSACCESSVCS_TEST_NEGATIVE_CONTROL'
$NegativeControlCheck = 'TestRecorderTests.NegativeControl_DeliberateFailure'

function Resolve-LibraryServer {
    foreach ($root in @('HKCU:\SOFTWARE\Classes', 'HKLM:\SOFTWARE\Classes')) {
        $key = Join-Path $root "$ProgId\CLSID"
        if (Test-Path $key) {
            $clsid = (Get-ItemProperty $key).'(default)'
            if ($clsid) {
                foreach ($croot in @('HKCU:\SOFTWARE\Classes\CLSID', 'HKLM:\SOFTWARE\Classes\CLSID')) {
                    $s = Join-Path $croot "$clsid\InprocServer32"
                    if (Test-Path $s) { return [pscustomobject]@{ Clsid = $clsid; Server = (Get-ItemProperty $s).'(default)' } }
                }
                return [pscustomobject]@{ Clsid = $clsid; Server = $null }
            }
        }
    }
    return $null
}

# --- child mode: one late-bound RunAll call, JSON to stdout -----------------
# Late binding, deliberately: New-Object -ComObject fails on this library with
# {NEWIMPLICITCONSTRUCTOR}, a fault in .NET's interop adapter, not in the DLL.
if ($LibraryChild) {
    $reg = Resolve-LibraryServer
    $t = [Type]::GetTypeFromCLSID([Guid] $reg.Clsid)
    $o = [Activator]::CreateInstance($t)
    try { $t.InvokeMember('RunAll', 'InvokeMethod', $null, $o, @($Filter)) }
    finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($o) }
    exit 0
}

trap {
    Write-Output ("PROBE BROKE: {0}" -f $_.Exception.Message)
    Write-Output '  This is a failure of the probe, not a verdict on either binary.'
    exit 3
}

if (-not $WorkerPath) {
    $scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
    $WorkerPath = Join-Path $scriptDir '..\Build\MSAccessVCSWorker_win64.exe'
}
$scriptPath = $MyInvocation.MyCommand.Path

$script:failed = 0
function Assert([string] $name, [bool] $ok, [string] $detail = '') {
    if ($ok) { Write-Output ("  PASS  {0}" -f $name) }
    else { $script:failed++; Write-Output ("  FAIL  {0}{1}" -f $name, $(if ($detail) { " -- $detail" } else { '' })) }
}

function Invoke-Worker([string] $filterArg, [bool] $negative) {
    if ($negative) { Set-Item "env:$NegativeControlVar" '1' } else { Remove-Item "env:$NegativeControlVar" -ErrorAction SilentlyContinue }
    try {
        $argList = @('--test'); if ($filterArg) { $argList += $filterArg }
        $out = & $WorkerPath @argList
        $code = $LASTEXITCODE
    } finally { Remove-Item "env:$NegativeControlVar" -ErrorAction SilentlyContinue }
    [pscustomobject]@{ Text = ($out -join "`n"); Exit = $code }
}

function Invoke-Library([string] $filterArg, [bool] $negative) {
    if ($negative) { Set-Item "env:$NegativeControlVar" '1' } else { Remove-Item "env:$NegativeControlVar" -ErrorAction SilentlyContinue }
    try {
        # An empty argument does not survive the trip to a child process, so the
        # filter is passed only when there is one.
        $childArgs = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $scriptPath, '-LibraryChild')
        if ($filterArg) { $childArgs += @('-Filter', $filterArg) }
        $out = & powershell @childArgs
    } finally { Remove-Item "env:$NegativeControlVar" -ErrorAction SilentlyContinue }
    [pscustomobject]@{ Text = ($out -join "`n"); Exit = $null }
}

function Read-Json([string] $text) {
    try { return ($text | ConvertFrom-Json) } catch { return $null }
}

# The test entries as (key, entry) pairs. ConvertFrom-Json turns the "tests"
# object into properties, one per key.
function Get-Entries($j) {
    if ($null -eq $j -or $null -eq $j.tests) { return @() }
    @($j.tests.PSObject.Properties | ForEach-Object { [pscustomobject]@{ Key = $_.Name; Entry = $_.Value } })
}

function Test-Contract([string] $binary, $result, [string] $expectedPath) {
    $j = Read-Json $result.Text
    Assert "$binary returns JSON" ($null -ne $j) ($result.Text.Substring(0, [Math]::Min(120, $result.Text.Length)))
    if ($null -eq $j) { return }

    Assert "$binary names itself" ($j.binary -eq $binary) "binary=[$($j.binary)]"
    $actualPath = "$($j.path)"
    $samePath = $false
    if ($actualPath) {
        try { $samePath = ((Resolve-Path $actualPath).Path -eq (Resolve-Path $expectedPath).Path) } catch { }
    }
    Assert "$binary reports the file that ran" $samePath "path=[$actualPath] expected=[$expectedPath]"

    $entries = Get-Entries $j
    Assert "$binary reports tests individually" ($entries.Count -gt 0) "tests=$($entries.Count)"
    if ($entries.Count -eq 0) { return }

    $badKey = @($entries | Where-Object { $_.Key -ne ("{0}.{1}" -f $_.Entry.moduleName, $_.Entry.procName) })
    Assert "$binary keys are <module>.<check>" ($badKey.Count -eq 0) (($badKey | Select-Object -First 3 | ForEach-Object Key) -join ', ')
    $badModule = @($entries | Where-Object { -not "$($_.Entry.moduleName)".StartsWith("${binary}_") -or "$($_.Entry.moduleName)".Contains('.') })
    Assert "$binary modules carry the binary, no dot" ($badModule.Count -eq 0) (($badModule | Select-Object -First 3 | ForEach-Object Key) -join ', ')
    $badFolder = @($entries | Where-Object { $_.Entry.folder -ne "Tests.$binary" -or $_.Entry.sourceType -ne 'external' })
    Assert "$binary folder and sourceType" ($badFolder.Count -eq 0) (($badFolder | Select-Object -First 3 | ForEach-Object Key) -join ', ')
    $badStatus = @($entries | Where-Object { @('PASSED', 'FAILED', 'ERRORED') -notcontains $_.Entry.status })
    Assert "$binary statuses are the runner's" ($badStatus.Count -eq 0) (($badStatus | Select-Object -First 3 | ForEach-Object { "$($_.Key)=$($_.Entry.status)" }) -join ', ')

    $assertions = @($entries | ForEach-Object { @($_.Entry.assertions) })
    $passedAssertions = @($assertions | Where-Object { $_.passed -eq $true })
    Assert "$binary tests_run = assertions" ([int]$j.tests_run -eq $assertions.Count) "tests_run=$($j.tests_run) assertions=$($assertions.Count)"
    Assert "$binary tests_passed = passing assertions" ([int]$j.tests_passed -eq $passedAssertions.Count) "tests_passed=$($j.tests_passed) passing=$($passedAssertions.Count)"
    Assert "$binary one failure string per failed assertion" (@($j.failures).Count -eq ($assertions.Count - $passedAssertions.Count)) "failures=$(@($j.failures).Count)"
    Assert "$binary suite count matches suite_results" ([int]$j.suites -eq @($j.suite_results).Count -and [int]$j.suites -gt 0) "suites=$($j.suites) suite_results=$(@($j.suite_results).Count)"
}

function Test-Modules([string] $label, $result, [string[]] $expectedModules) {
    $j = Read-Json $result.Text
    $mods = @(Get-Entries $j | ForEach-Object { $_.Entry.moduleName } | Sort-Object -Unique)
    $want = @($expectedModules | Sort-Object -Unique)
    Assert $label (($mods -join ',') -eq ($want -join ',')) "ran=[$($mods -join ',')]"
}

function Test-Unknown([string] $label, $result) {
    $j = Read-Json $result.Text
    $ok = ($null -ne $j) -and ("$($j.error)" -match 'Zed') -and ((Get-Entries $j).Count -eq 0)
    Assert $label $ok "error=[$($j.error)] tests=$((Get-Entries $j).Count)"
}

function Test-Negative([string] $binary, $withControl, $without) {
    $key = "${binary}_$NegativeControlCheck"
    $jOn = Read-Json $withControl.Text
    $hit = @(Get-Entries $jOn | Where-Object { $_.Key -eq $key })
    Assert "$binary negative control reported FAILED by name" ($hit.Count -eq 1 -and $hit[0].Entry.status -eq 'FAILED') "found=$($hit.Count) status=[$(if ($hit.Count) { $hit[0].Entry.status })]"
    $jOff = Read-Json $without.Text
    $absent = @(Get-Entries $jOff | Where-Object { $_.Key -eq $key })
    # Paired with a positive guard: an empty result would also have no such key.
    Assert "$binary negative control absent from a normal run" ($absent.Count -eq 0 -and (Get-Entries $jOff).Count -gt 0)
}

# ============================================================================
# WORKER
# ============================================================================
if (-not (Test-Path $WorkerPath)) {
    Write-Output "PRECONDITION: worker not found at $WorkerPath"
    exit 2
}
$WorkerPath = (Resolve-Path $WorkerPath).Path
Write-Output "worker : $WorkerPath"

$wAll = Invoke-Worker '' $false
Test-Contract 'Worker' $wAll $WorkerPath
$wJ = Read-Json $wAll.Text
$allGreen = ($null -ne $wJ) -and ([int]$wJ.tests_run -gt 0) -and ([int]$wJ.tests_passed -eq [int]$wJ.tests_run) -and (-not $wJ.error)
Assert 'Worker exit code agrees with the JSON' (($allGreen -and $wAll.Exit -eq 0) -or (-not $allGreen -and $wAll.Exit -eq 1)) "exit=$($wAll.Exit) allGreen=$allGreen"

Test-Modules 'Worker filter runs only the named suites' (Invoke-Worker 'ContractTests,DialogPolicyTests' $false) @('Worker_ContractTests', 'Worker_DialogPolicyTests')
Test-Modules 'Worker filter ignores case' (Invoke-Worker 'contracttests' $false) @('Worker_ContractTests')
$wUnknown = Invoke-Worker 'ContractTests,Zed' $false
Test-Unknown 'Worker unknown suite runs nothing and says so' $wUnknown
Assert 'Worker unknown suite exits 2' ($wUnknown.Exit -eq 2) "exit=$($wUnknown.Exit)"

$wNeg = Invoke-Worker 'TestRecorderTests' $true
Test-Negative 'Worker' $wNeg (Invoke-Worker 'TestRecorderTests' $false)
Assert 'Worker negative control makes the exit code non-zero' ($wNeg.Exit -eq 1) "exit=$($wNeg.Exit)"

# ============================================================================
# LIBRARY
# ============================================================================
if (-not $SkipLibrary) {
    $reg = Resolve-LibraryServer
    if ($null -eq $reg -or -not $reg.Server) {
        Write-Output "PRECONDITION: $ProgId is not registered"
        exit 2
    }
    Write-Output "library: $($reg.Server)"

    $lAll = Invoke-Library '' $false
    Test-Contract 'Library' $lAll $reg.Server
    Test-Modules 'Library filter runs only the named suites' (Invoke-Library 'ContractTests,DialogPolicyTests' $false) @('Library_ContractTests', 'Library_DialogPolicyTests')
    Test-Unknown 'Library unknown suite runs nothing and says so' (Invoke-Library 'ContractTests,Zed' $false)
    Test-Negative 'Library' (Invoke-Library 'TestRecorderTests' $true) (Invoke-Library 'TestRecorderTests' $false)
}

Write-Output ''
if ($script:failed -gt 0) { Write-Output "$($script:failed) assertion(s) failed."; exit 1 }
Write-Output 'All assertions passed.'
exit 0

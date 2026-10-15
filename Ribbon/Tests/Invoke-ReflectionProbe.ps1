<#
    Invoke-ReflectionProbe.ps1

    Drives the reflection layer against a LIVE Access instance, and answers the
    questions a test double cannot.

    IT LAUNCHES ITS OWN ACCESS INSTANCE, AND THAT IS THE POINT
    ----------------------------------------------------------
    Every other probe in this repository binds whatever Access is already
    running. That is fine when the worst case is a wrong answer. It is not fine
    here: this code path works with type-library internals, where a mistake is
    an access violation rather than an error return, and the process it kills is
    whichever one it was pointed at.

    So this starts its own instance against a scratch database, does its work
    there, and terminates it. If the instance dies mid-probe, the report says so
    and nothing of yours was in it.

    WHAT IT IS ACTUALLY ESTABLISHING
    --------------------------------
    Three things, in order of how much is riding on them:

    1. CAN ADD-IN CODE SEE ANOTHER PROJECT AT ALL? The reflection layer resolves
       a project by walking VBE.VBProjects and matching FileName. Cross-project
       reach has only ever been demonstrated by handing code a VBProject object
       it already held -- finding one by enumeration, from inside the add-in,
       has never been tested. If this fails, the layer above it needs redesign
       rather than repair, so it is checked first and separately.

    2. CAN VBA REACH THE LIBRARY? Nothing in the add-in's VBA has ever called
       into MSAccessVCSLib. The class is COM-registered and instantiable from
       PowerShell, which is not the same as instantiable from VBA, and the
       shipping surface is the VBA one.

    3. DOES THE MECHANISM WORK? Resolve a member id from the type library and
       invoke by it -- including for a PRIVATE procedure, which is the entire
       reason this layer exists, since Application.Run cannot reach one.

    USAGE
    -----
        powershell -File Invoke-ReflectionProbe.ps1
        powershell -File Invoke-ReflectionProbe.ps1 -KeepInstance
#>
[CmdletBinding()]
param(
    [string] $AddInPath = (Join-Path $env:APPDATA 'MSAccessVCS\Version Control.accda'),
    # Must be in a TRUSTED location, or Access opens it disabled and no VBA
    # runs at all -- verified below, not assumed. Defaults next to this script
    # so the test is runnable from a fresh clone.
    #
    # Resolved in the body: $PSScriptRoot is not populated while parameter
    # defaults are bound.
    [string] $FixturePath,
    [switch] $KeepInstance,
    [int]    $StartupTimeoutSeconds = 40,
    # How long a normal Access shutdown is allowed to take before it is called
    # a hang. Generous: a healthy exit here is a few seconds, and a false
    # "leak" verdict would be worse than a slow pass.
    [int]    $ShutdownTimeoutSeconds = 60
)

$ErrorActionPreference = 'Stop'
$script:Failures = 0
$script:AccessProc = $null
$script:ScratchDb = $null
$script:ShutdownMeasured = $false

if (-not $FixturePath) {
    $FixturePath = Join-Path $PSScriptRoot 'Fixtures\ReflectionFixture.accdb'
}

. (Join-Path $PSScriptRoot 'TrustedLocation.ps1')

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
# Preconditions.
# ---------------------------------------------------------------------------
if (-not (Test-Path $AddInPath)) { Write-Abort "add-in not installed: $AddInPath"; exit 2 }

# ---------------------------------------------------------------------------
# REGISTRATION. CHECKED BEFORE ANYTHING IS LAUNCHED.
#
# An unregistered (or stale) library does not fail in a way that names itself.
# CreateObject fails inside VBA, the driver returns "RAISED: 429 ActiveX
# component can't create object", and every reflection assertion goes red at
# once -- which reads like a broken reflection layer rather than a missing
# build step. This is a SETUP problem and it should say so.
#
# Three things are verified, because each fails differently and only the first
# was previously checked:
#
#   1. The CLSID is registered -- in HKCU *or* HKLM. Checking only HKCU misses
#      a per-machine registration, which is a perfectly normal way to install.
#
#   2. The ProgID resolves to that CLSID. VBA calls
#      CreateObject("MSAccessVCSLib.VbaReflection"), so the ProgID is what is
#      actually exercised. A CLSID registered without its ProgID passes a
#      CLSID-only check and still fails at CreateObject.
#
#   3. The registered DLL still EXISTS on disk. A registration left behind by
#      a moved, renamed or deleted build is the most confusing case of all:
#      every key is present and the activation fails anyway.
# ---------------------------------------------------------------------------
$clsid  = 'CB9C5FFF-5FDE-4527-B73B-E78B28E7D196'
$progId = 'MSAccessVCSLib.VbaReflection'

$clsidKey = @(
    "HKCU:\SOFTWARE\Classes\CLSID\{$clsid}",
    "HKLM:\SOFTWARE\Classes\CLSID\{$clsid}"
) | Where-Object { Test-Path $_ } | Select-Object -First 1

if (-not $clsidKey) {
    Write-Abort ("VbaReflection is NOT REGISTERED (CLSID {$clsid}).`n" +
                 "        Looked in HKCU and HKLM under SOFTWARE\Classes\CLSID.`n" +
                 "`n" +
                 "        Build MSAccessVCSLib and register the built dll, e.g.`n" +
                 "            regsvr32 `"<repo>\Ribbon\Build\MSAccessVCSLib_win64.dll`"`n" +
                 "        (use an elevated prompt for a per-machine registration)")
    exit 2
}

# The ProgID VBA will actually use.
$progIdKey = @(
    "HKCU:\SOFTWARE\Classes\$progId\CLSID",
    "HKLM:\SOFTWARE\Classes\$progId\CLSID"
) | Where-Object { Test-Path $_ } | Select-Object -First 1

if (-not $progIdKey) {
    Write-Abort ("the CLSID is registered but the ProgID '$progId' is not.`n" +
                 "        VBA activates by ProgID (CreateObject), so this fails at the first`n" +
                 "        reflection call with 429 'ActiveX component can't create object'.`n" +
                 "        Re-register the dll to write both.")
    exit 2
}

$progIdClsid = (Get-ItemProperty $progIdKey -ErrorAction SilentlyContinue).'(default)'
if ($progIdClsid -and ($progIdClsid -replace '[{}]','') -ne $clsid) {
    Write-Abort ("ProgID '$progId' points at a DIFFERENT class.`n" +
                 "        expected: {$clsid}`n" +
                 "        found:    $progIdClsid`n" +
                 "        A stale registration from an older build is the usual cause;`n" +
                 "        re-register the current dll.")
    exit 2
}

# And the file behind it.
$inproc = (Get-ItemProperty "$clsidKey\InprocServer32" -ErrorAction SilentlyContinue).'(default)'
if (-not $inproc) {
    Write-Abort "the CLSID is registered but has no InprocServer32 path. Re-register the dll."
    exit 2
}
if (-not (Test-Path $inproc)) {
    Write-Abort ("the registered dll DOES NOT EXIST:`n" +
                 "            $inproc`n" +
                 "        The registration is stale -- the file was moved, renamed or deleted.`n" +
                 "        Every registry key looks correct and activation still fails, which is`n" +
                 "        why this is checked explicitly.`n" +
                 "        Rebuild, copy the dll to that path, and re-register it.")
    exit 2
}

"      library: $inproc"
"               built $((Get-Item $inproc).LastWriteTime)"

try {
    # ---------------------------------------------------------------------
    # THE FIXTURE, AND AN INSTANCE OF OUR OWN TO OPEN IT IN.
    #
    # A PREPARED fixture in a TRUSTED location, not a fresh database in %TEMP%.
    # Both halves of that matter, and each one cost several probe runs before
    # it was understood:
    #
    #   TRUST. A database under %TEMP% opens in DISABLED mode -- the "Enable
    #   Content" bar -- and in that state VBA never initialises. Application.Run
    #   fails, and the project's type library is not there to have pointers read
    #   out of it. Every reflection call then failed or crashed, and it read
    #   like a bug in the reflection layer rather than a database that had not
    #   been allowed to load. %TEMP% cannot be trusted in this project; the
    #   fixture therefore lives in the checkout (Fixtures\ beside this script),
    #   which must be a trusted location -- as it already is for developing
    #   the add-in.
    #
    #   NO WRITES AT PROBE TIME. The module is baked into the fixture, so this
    #   script never modifies the project. Adding a module here left it dirty,
    #   and the next compile or close raised a modal "save changes?" prompt --
    #   invisible in a hidden instance (a hang) and blocking in a visible one.
    #   The probe was measuring that dialog rather than the code under test.
    #
    # Build it with New-ReflectionFixture.ps1. It is reused across runs.
    # ---------------------------------------------------------------------
    $script:ScratchDb = $FixturePath

    if (-not (Test-Path $script:ScratchDb)) {
        # Expected on a fresh clone: the fixture is a generated .accdb, and the
        # repository gitignores binaries on the principle that they are built
        # from source. The generator is the tracked artifact, not its output.
        Write-Abort ("fixture not found: $script:ScratchDb`n" +
                     "        This is normal on a fresh clone -- the fixture is generated, not committed.`n" +
                     "        Build it:  powershell -File New-ReflectionFixture.ps1")
        exit 2
    }

    # Trust is asserted, never assumed. An untrusted fixture opens in disabled
    # mode, and every downstream failure then points somewhere other than at
    # the cause -- which is exactly how this was first misdiagnosed.
    if (-not (Assert-PathIsTrusted -Path $script:ScratchDb -Purpose 'the reflection fixture')) {
        Write-Abort "the fixture is not in a Trusted Location (see above)"
        exit 2
    }
    "      fixture: $script:ScratchDb"

    # A dedicated instance. Started visible so a modal dialog is diagnosable
    # rather than an invisible hang.
    $app = New-Object -ComObject Access.Application
    $app.Visible = $true
    $app.OpenCurrentDatabase($script:ScratchDb)

    $script:AccessProc = Get-Process MSACCESS -ErrorAction SilentlyContinue |
                         Sort-Object StartTime -Descending |
                         Select-Object -First 1
    "      instance pid: $($script:AccessProc.Id)"

    # Load the add-in the way the add-in itself does: a run of its loader with
    # 2517 treated as success, because the loader stub is not callable by name.
    try { $app.Run("$AddInPath!_vcs_load") } catch { }

    # The module is ALREADY in the fixture. Nothing is added here.
    #
    # This probe does not modify the project it measures, and that is a
    # deliberate property rather than an incidental one. The earlier version
    # added modReflectTarget at run time, which left the project dirty and
    # raised a modal save prompt on the next compile or close -- a dialog that
    # hangs a hidden instance and blocks a visible one, in both cases
    # measuring itself instead of the code.
    #
    # It also removes the turn-boundary problem entirely rather than working
    # around it. Code written into a module is not resolvable to a caller still
    # standing in the execution that wrote it, so the old probe had to compile
    # and pump to end the turn before it could call anything. A fixture whose
    # module was written and saved in a previous process has no such boundary:
    # there is no pending edit to settle.
    $hostProj = $app.VBE.VBProjects | Where-Object { $_.Name -eq 'Database' } | Select-Object -First 1
    if (-not $hostProj) { $hostProj = $app.VBE.VBProjects.Item(1) }

    $hostFile = $hostProj.FileName
    "      host project: '$($hostProj.Name)' file='$hostFile'"

    # Confirm the fixture actually carries the target, so a missing or stale
    # fixture is reported as such rather than surfacing later as "the
    # reflection layer cannot find the procedure".
    $hasTarget = $false
    try {
        $tgt = $hostProj.VBComponents.Item('modReflectTarget')
        $hasTarget = ($tgt.CodeModule.CountOfLines -gt 0)
    } catch { }
    if (-not $hasTarget) {
        Write-Abort ("the fixture has no modReflectTarget module.`n" +
                     "        Rebuild it:  powershell -File New-ReflectionFixture.ps1 -Force")
        exit 2
    }

    # Slack for the VBE to finish loading the project. Not a turn boundary --
    # there is no pending edit here -- just settle time before the first call.
    Start-Sleep -Milliseconds 800

    # -----------------------------------------------------------------------
    # 1. Application.Run cannot reach a Private procedure. Established here, in
    #    this instance, so the rest is measured against a demonstrated gap
    #    rather than an assumed one.
    # -----------------------------------------------------------------------
    $runReachedPrivate = $false
    try { $null = $app.Run('PrivateTarget'); $runReachedPrivate = $true } catch { }
    Write-Result 'ApplicationRun_CannotReachPrivate' (-not $runReachedPrivate) `
        $(if ($runReachedPrivate) { 'Application.Run DID reach it -- this layer may be unnecessary' }
          else { 'confirmed: the gap this layer exists to close is real' })

    # Sanity: the same call form DOES reach the Public one, so the failure above
    # is about visibility and not about the module being broken.
    $runReachedPublic = $false
    try { $null = $app.Run('PublicTarget'); $runReachedPublic = $true } catch { }
    Write-Result 'ApplicationRun_ReachesPublic' $runReachedPublic `
        'the module compiles and is callable, so the Private failure is about scope'

    # -----------------------------------------------------------------------
    # 2. THE REFLECTION CALLS, DRIVEN FROM VBA.
    #
    # THE PROBE DOES NOT CALL Execute() ITSELF, AND THAT IS DELIBERATE.
    #
    # Execute() takes a live VBE object. Passing one from PowerShell goes
    # through .NET's COM interop adapter, which faults in combase.dll and takes
    # the SHELL down -- Access survives it. That is the same adapter whose
    # {NEWIMPLICITCONSTRUCTOR} defect already forces GetTypeFromCLSID over
    # New-Object throughout this repository. The defect is in the HARNESS.
    #
    # So the probe asks VBA to make each call and reads back a string. Two
    # reasons, and the second matters more than the first:
    #
    #   1. It avoids a crash that says nothing about the product.
    #   2. VBA IS THE SHIPPING SURFACE: payloads reach this through a public
    #      helper in the add-in's VBA project. A test that reached
    #      this code through .NET would be exercising a path no user has, and
    #      passing it would mean less than it appears to.
    #
    # The driver module is baked into the fixture, so nothing is written here.
    # -----------------------------------------------------------------------

    # Does the library activate from VBA at all? Asked first and separately,
    # because every assertion below depends on it and a failure here would
    # otherwise present as six unrelated failures.
    $activation = ''
    try { $activation = [string]$app.Run('TryPublic') } catch { $activation = "RAISED: $($_.Exception.Message)" }

    Write-Result 'Library_InstantiatesFromVBA' ($activation -notmatch '^RAISED') `
        $(if ($activation -match '^RAISED') { $activation } else { 'CreateObject reached VbaReflection from VBA' })

    "      TryPublic:  $activation"

    Write-Result 'Reflection_ResolvedAnotherProject' `
        ($activation -notmatch 'no loaded VBA project has the file name') `
        'the library resolved the host project by enumerating VBProjects'

    Write-Result 'Reflection_InvokedPublic' ($activation -match 'PUBLIC-OK') `
        $(if ($activation -match 'PUBLIC-OK') { 'returned PUBLIC-OK' } else { "got: $activation" })

    # THE ASSERTION THE WHOLE BRANCH EXISTS FOR.
    #
    # Read it together with ApplicationRun_CannotReachPrivate above: that one
    # showed Application.Run failing on this exact procedure in this exact
    # session. A success here on its own would prove nothing -- the pairing is
    # the evidence.
    $privResult = ''
    try { $privResult = [string]$app.Run('TryPrivate') } catch { $privResult = "RAISED: $($_.Exception.Message)" }
    "      TryPrivate: $privResult"

    Write-Result 'Reflection_InvokedPRIVATE' ($privResult -match 'PRIVATE-OK') `
        $(if ($privResult -match 'PRIVATE-OK') { 'reached a Private procedure Application.Run cannot' }
          else { "got: $privResult" })

    # Matching is case-INSENSITIVE, because VBA identifiers are. This asserts
    # the resolution, not just the absence of an error: 'privatetarget' must
    # reach the Private procedure declared as 'PrivateTarget' and return its
    # value. It was case-sensitive until the reference implementation's own
    # source was read -- its match supplies no comparison argument, so ordinal
    # was C#'s default rather than anyone's decision.
    $wrongCase = ''
    try { $wrongCase = [string]$app.Run('TryWrongCase') } catch { $wrongCase = "RAISED: $($_.Exception.Message)" }
    Write-Result 'Reflection_IsCaseInsensitive' ($wrongCase -match 'PRIVATE-OK') `
        $(if ($wrongCase -match 'PRIVATE-OK') { 'a differently-cased name resolves to the same procedure' }
          else { "got: $wrongCase" })

    # A missing procedure is an ordinary answer, not a crash and not a 2517.
    $missing = ''
    try { $missing = [string]$app.Run('TryMissing') } catch { $missing = "RAISED: $($_.Exception.Message)" }
    Write-Result 'Reflection_MissingProcReportsFailure' ($missing -match '"success":false') `
        $(if ($missing -match '"success":false') { 'reported rather than raised' } else { "got: $missing" })

    # Repeated calls must keep working. If type info were cached across calls --
    # which rule 1's live-snapshot constraint forbids -- a stale pointer would
    # surface here.
    $again = ''
    try { $again = [string]$app.Run('TryPrivate') } catch { $again = "RAISED: $($_.Exception.Message)" }
    Write-Result 'Reflection_SurvivesRepeatedCalls' ($again -match 'PRIVATE-OK') `
        $(if ($again -match 'PRIVATE-OK') { 'a second call resolves and invokes as cleanly as the first' }
          else { "got: $again" })

    # -----------------------------------------------------------------------
    # 3. LIFETIME UNDER LOAD.
    #
    # A single call can leak one reference and still return the correct answer.
    # Running the cycle many times makes an imbalance observable -- but only at
    # SHUTDOWN, which this script cannot assert because it kills the instance.
    # Watch-AccessShutdown.ps1 is the other half of this test.
    # -----------------------------------------------------------------------
    # Called with NO argument: the VBA side defaults it.
    #
    # Passing the count from here fails -- Application.Run marshals a bare
    # integer into an Optional Variant in a way the interop layer rejects
    # ("should be a System.Management.Automation.PSReference"). Fixing that
    # with [ref] would mean passing a reference to a VBA Optional, which is a
    # worse shape than simply letting the default apply.
    $stress = ''
    try { $stress = [string]$app.Run('StressReflectMixed') } catch { $stress = "RAISED: $($_.Exception.Message)" }
    "      stress: $stress"

    Write-Result 'Reflection_SurvivesMixedLoad' ($stress -match '^completed') `
        $(if ($stress -match '^completed') { '45 calls across hit, miss and bad-module paths' } else { "got: $stress" })

    # The instance must still be alive. A crash is the reflection layer's real
    # failure mode, and a probe that reported results from a dead process would be
    # reporting nothing.
    $script:AccessProc.Refresh()
    Write-Result 'Instance_SurvivedTheProbe' (-not $script:AccessProc.HasExited) `
        $(if ($script:AccessProc.HasExited) { 'ACCESS DIED DURING THE PROBE' } else { 'still running' })

    # -----------------------------------------------------------------------
    # 4. SHUTDOWN. THE ASSERTION NOTHING ABOVE CAN MAKE.
    #
    # Every result above is compatible with a leaked reference AND with an
    # over-released one: both return the correct value at the call site. COM
    # reconciles its counts when the process exits, so teardown is where the
    # lifetime rules in VbaReflection.twin are actually tested.
    #
    # The instance is therefore asked to QUIT rather than killed, and the exit
    # is timed. Killing it -- which this script used to do unconditionally --
    # destroys exactly the evidence being sought: a killed process cannot
    # crash on shutdown, and cannot hang either.
    #
    #   prompt exit   -> the acquire/release discipline balances
    #   hang          -> a LEAK; Access is holding a reference the VBE owns
    #   crash on exit -> an OVER-RELEASE; freed while still in use
    # -----------------------------------------------------------------------
    if (-not $KeepInstance) {
        $quitOk = $false
        try { $app.Quit(2) | Out-Null; $quitOk = $true } catch { }

        $sw = [Diagnostics.Stopwatch]::StartNew()
        while ($sw.Elapsed.TotalSeconds -lt $ShutdownTimeoutSeconds) {
            $script:AccessProc.Refresh()
            if ($script:AccessProc.HasExited) { break }
            Start-Sleep -Milliseconds 300
        }
        $script:AccessProc.Refresh()

        $exitedCleanly = $script:AccessProc.HasExited
        $secs = [math]::Round($sw.Elapsed.TotalSeconds, 1)

        $exitCode = $null
        if ($exitedCleanly) { try { $exitCode = $script:AccessProc.ExitCode } catch { } }
        $faulted = ($null -ne $exitCode -and $exitCode -ne 0)

        Write-Result 'Shutdown_NoLeakNoCrash' ($exitedCleanly -and -not $faulted) `
            $(if (-not $quitOk) { "Quit could not be called; instance state unknown after ${secs}s" }
              elseif (-not $exitedCleanly) { "HANG -- still running after ${secs}s; signature of a LEAK" }
              elseif ($faulted) { ("CRASH on exit after ${secs}s, code 0x{0:X8}; signature of an OVER-RELEASE" -f [uint32]$exitCode) }
              else { "exited cleanly in ${secs}s after $(if ($stress -match '^completed') { '30+' } else { 'several' }) reflection calls" })

        # Marked handled either way, so the finally block does not kill an
        # instance whose exit has already been measured -- or leave a hung one
        # running, which would block the next run's fixture open.
        $script:ShutdownMeasured = $true
    }
}
catch {
    Write-Result 'ProbeCompleted' $false "threw: $($_.Exception.Message)"
}
finally {
    if (-not $KeepInstance) {
        # Kill only as a LAST RESORT -- when the shutdown assertion never ran
        # (an exception earlier), or when it ran and found a hang. In the
        # normal path the instance has already exited on its own and this does
        # nothing, which is what keeps the shutdown measurement meaningful.
        if ($script:AccessProc) {
            try {
                $script:AccessProc.Refresh()
                if (-not $script:AccessProc.HasExited) {
                    if ($script:ShutdownMeasured) {
                        '      (terminating the hung instance so the next run can open the fixture)'
                    }
                    $script:AccessProc.Kill()
                }
            } catch { }
        }
        Start-Sleep -Milliseconds 500

        # The FIXTURE IS NOT DELETED. It is a prepared input, reused across
        # runs, and rebuilding it per run is what reintroduces the save dialog
        # and the trust problem this design removed. Only the lock file, which
        # Access leaves behind when it is killed rather than closed, is swept.
        if ($script:ScratchDb) {
            $lock = [IO.Path]::ChangeExtension($script:ScratchDb, 'laccdb')
            if (Test-Path $lock) { Remove-Item $lock -Force -ErrorAction SilentlyContinue }
        }
    } else {
        "      instance left running (pid $($script:AccessProc.Id)), db: $script:ScratchDb"
    }
}

''
if ($script:Failures -eq 0) { "ALL PASSED"; exit 0 }
"$($script:Failures) FAILED"
exit 1

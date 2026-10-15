<#
    Invoke-ScratchModuleProbe.ps1

    The worker's --scratchprobe against a live Access instance with the
    SCRATCH COMPANION loaded: what the worker finds is compared with what this
    script sees for itself through the same instance.

    WHY IT CANNOT BE A UNIT TEST
    ----------------------------
    The unit suite drives ScratchModule against doubles, which agree with the
    code by construction. Three things here are properties of Access:

      1. The VBE reports the loaded companion under the file it was loaded
         from (upper-cased), so a FileName match finds it.
      2. Finding the module creates nothing: the component count is the same
         before and after.
      3. The line readings the write depends on. WritePayload replaces from
         ProcBodyLine to ProcStartLine + ProcCountLines - 1 (trailing blanks
         trimmed), which is right only if ProcCountLines counts from
         ProcStartLine, including the comment lines above the signature. That
         is checked against the module's ACTUAL text, not the formula restated.

    And, when it can be staged, the reason the lookup is by file: a second copy
    of the companion loaded from another folder carries the same project name.
    The worker must resolve the probe's copy, not the decoy. If Access refuses
    to load the decoy, that check is reported as NOT STAGED -- never as a pass.

    IT OWNS ITS ACCESS, AND COPIES OF THE COMPANION
    -----------------------------------------------
    A hidden Access instance started here, with a fixture host as its current
    database, and copies of the installed companion in the checkout's scratch
    folder. Only this probe's own instance is ever stopped.

    USAGE
    -----
        powershell -File Invoke-ScratchModuleProbe.ps1

    Requires the worker build and an installed companion. Exit 0 when every
    check passes, 1 otherwise, 2 when the setup could not be made.
#>
[CmdletBinding()]
param(
    [string] $CompanionSource = (Join-Path $env:APPDATA 'MSAccessVCS\MSAccessVCSScratch.accda'),
    [string] $ModuleName      = 'modVcsScratch',
    [string] $ModuleProc      = 'MCP_TempFunction',
    [string] $WorkerPath
)

$ErrorActionPreference = 'Stop'
$script:Failures = 0
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
if (-not $WorkerPath) { $WorkerPath = Join-Path $scriptDir '..\Build\MSAccessVCSWorker_win64.exe' }
$checkout = (Resolve-Path (Join-Path $scriptDir '..\..')).Path

function Check([string] $Name, [bool] $Passed, [string] $Detail) {
    if (-not $Passed) { $script:Failures++ }
    "{0}  {1}{2}" -f $(if ($Passed) { 'PASS' } else { 'FAIL' }), $Name, $(if ($Detail) { " -- $Detail" } else { '' })
}

Add-Type -Namespace ScratchModuleProbe -Name W -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint p);'

if (-not (Test-Path $CompanionSource)) { "ABORT -- no installed companion at $CompanionSource"; exit 2 }
if (-not (Test-Path $WorkerPath)) { "ABORT -- no worker at $WorkerPath"; exit 2 }

$dir = Join-Path $checkout 'scratch\scratch-module-probe'
if (Test-Path $dir) { Remove-Item $dir -Recurse -Force }
New-Item -ItemType Directory $dir | Out-Null
$decoyDir = Join-Path $dir 'decoy'
New-Item -ItemType Directory $decoyDir | Out-Null

$companion = Join-Path $dir 'MSAccessVCSScratch.accda'
$decoy     = Join-Path $decoyDir 'MSAccessVCSScratch.accda'
Copy-Item $CompanionSource $companion
Copy-Item $CompanionSource $decoy
$hostDb = Join-Path $dir 'ProbeHost.accdb'

"== Invoke-ScratchModuleProbe  $(Get-Date -Format s)"
"worker    : $WorkerPath  $((Get-Item $WorkerPath).LastWriteTime)"
"companion : copy of $CompanionSource"

function Find-Project($app, [string] $file) {
    $v = $app.VBE.VBProjects
    for ($i = 1; $i -le $v.Count; $i++) { $p = $v.Item($i); try { if ($p.FileName -ieq $file) { return $p } } catch { } }
    $null
}
function Field([string] $json, [string] $name) {
    if ($json -match ('"' + $name + '"\s*:\s*("(?:[^"\\]|\\.)*"|[^,}\]]+)')) { $v = $Matches[1].Trim(); if ($v.StartsWith('"')) { $v.Substring(1, $v.Length - 2) -replace '\\\\', '\' } else { $v } } else { '<absent>' }
}
function Invoke-ScratchProbe($hwnd, [string] $module) {
    ((& $WorkerPath --scratchprobe $hwnd --companion "`"$companion`"" --module $module 2>&1) | Out-String).Trim()
}

$app = $null; $ownPid = 0
try {
    $app = New-Object -ComObject Access.Application
    $app.Visible = $false
    $hwnd = [long]$app.hWndAccessApp()
    $null = [ScratchModuleProbe.W]::GetWindowThreadProcessId([IntPtr]$hwnd, [ref]$ownPid)
    $app.NewCurrentDatabase($hostDb)

    # Loaded as a library, the way Application.Run by path loads it.
    $ping = "$($app.Run("$($companion -replace '\.accda$', '').VcsScratchPing"))"
    if ($ping -ne 'pong') { "ABORT -- the companion copy did not load: $ping"; exit 2 }

    $proj = Find-Project $app $companion
    if (-not $proj) { "ABORT -- no loaded VBProject reports FileName = $companion"; exit 2 }
    Check 'topology: the companion is loaded and found by its file' $true "'$($proj.Name)' at '$($proj.FileName)'"

    # The decoy: same project name, different file. Best effort -- Access may
    # refuse a second library with the same name.
    $decoyStaged = $false
    try {
        $null = $app.Run("$($decoy -replace '\.accda$', '').VcsScratchPing")
        $decoyStaged = [bool](Find-Project $app $decoy)
    } catch { "      decoy did not load: $($_.Exception.Message)" }

    $cm = $proj.VBComponents.Item($ModuleName).CodeModule
    $componentsBefore = $proj.VBComponents.Count

    $raw = Invoke-ScratchProbe $hwnd $ModuleName
    "      worker: $raw"
    Check 'worker: the probe succeeded' ((Field $raw 'success') -eq 'true') ''
    Check 'worker: resolved the same project' ((Field $raw 'project_file') -ieq $proj.FileName) `
        "worker='$(Field $raw 'project_file')' probe='$($proj.FileName)'"
    Check 'worker: found the module' ((Field $raw 'module_found') -eq 'true') ''
    Check 'worker: saw the same module' ((Field $raw 'module_lines') -eq "$($cm.CountOfLines)") `
        "worker=$(Field $raw 'module_lines') probe=$($cm.CountOfLines)"
    Check 'worker: saw the same components' ((Field $raw 'components') -eq "$componentsBefore") `
        "worker=$(Field $raw 'components') probe=$componentsBefore"
    Check 'finding created nothing' ($proj.VBComponents.Count -eq $componentsBefore) `
        "components $componentsBefore -> $($proj.VBComponents.Count)"

    if ($decoyStaged) {
        Check 'decoy: same name, different file' `
            (((Find-Project $app $decoy).Name -eq $proj.Name) -and -not ($decoy -ieq $companion)) ''
        Check 'decoy: the worker resolved the probe''s copy, not the decoy' `
            ((Field $raw 'project_file') -ieq $companion) "worker='$(Field $raw 'project_file')'"
    } else {
        'NOT STAGED  decoy: a second copy could not be loaded, so FileName lookup is not shown NECESSARY here'
    }

    # A module that is not there is reported, and still nothing is created.
    $rawMissing = Invoke-ScratchProbe $hwnd 'modNoSuchModule'
    Check 'missing module: reported as not found' ((Field $rawMissing 'module_found') -eq 'false') ''
    Check 'missing module: a reason is given' ((Field $rawMissing 'last_error').Length -gt 0) ''
    Check 'missing module: nothing was created' ($proj.VBComponents.Count -eq $componentsBefore) ''

    # The block arithmetic, against the module's actual text.
    $wBody  = [int](Field $raw 'proc_body_line')
    $wStart = [int](Field $raw 'proc_start_line')
    $wCount = [int](Field $raw 'proc_count_lines')
    "      line readings: ProcStartLine=$wStart ProcBodyLine=$wBody ProcCountLines=$wCount"

    Check 'ProcBodyLine is not above ProcStartLine' ($wBody -ge $wStart) ''
    $atBody = if ($wBody -ge 1 -and $wBody -le $cm.CountOfLines) { $cm.Lines($wBody, 1) } else { '' }
    Check 'ProcBodyLine is the signature' ($atBody -match ('\b(Function|Sub)\s+' + [regex]::Escape($ModuleProc) + '\b')) "line $wBody = '$($atBody.Trim())'"

    $last = $wStart + $wCount - 1
    while ($last -gt $wBody -and $cm.Lines($last, 1).Trim().Length -eq 0) { $last-- }
    $atLast = if ($last -ge 1 -and $last -le $cm.CountOfLines) { $cm.Lines($last, 1) } else { '' }
    Check 'the replaced block ends on End Function' ($atLast.Trim() -match '^End\s+(Function|Sub)') "line $last = '$($atLast.Trim())'"

    # Nothing between the signature and that End belongs to another procedure.
    $between = if ($last -gt $wBody) { $cm.Lines($wBody + 1, $last - $wBody) } else { '' }
    Check 'the replaced block holds one procedure' (-not ($between -match '(?m)^\s*(Public|Private)?\s*(Function|Sub)\s')) ''
    $cm = $null; $proj = $null
} catch {
    "ABORT -- $($_.Exception.Message) at line $($_.InvocationInfo.ScriptLineNumber)"; $script:Failures++
} finally {
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    if ($app) { try { $app.CloseCurrentDatabase(); $app.Quit(2) } catch { }; try { [Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null } catch { } }
    $app = $null; [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    Start-Sleep 3
    if ($ownPid -and (Get-Process -Id $ownPid -ErrorAction SilentlyContinue)) { "      stopping the probe's own Access (pid $ownPid)"; Stop-Process -Id $ownPid -Force }
}

""
if ($script:Failures) { "$($script:Failures) check(s) FAILED"; exit 1 } else { 'all checks passed'; exit 0 }

<#
    Invoke-DispatchCollectProbe.ps1

    The run_vba job's interactive path, driven as an OUTSIDE CONSUMER would drive it
    -- dispatch through the add-in, then only the worker's command line -- --collect
    for the state, --answer for the dialog -- with no COM call into Access after the
    dispatch.

    WHAT IS BEING TESTED
    --------------------
      - a value-returning payload: collected done, with RunVBA's fields and the job's
      - a MsgBox payload: collected WEDGED while it is blocked, with the dialog's message
        and fingerprint; answered with the default control; then done with its value
      - a Yes/No MsgBox (not catalogued): answered with a NAMED control (No, 7); the
        value shows which button was pressed
      - a stale fingerprint: refused, the dialog still up
      - a long payload with no dialog: collected RUNNING, answered without waiting for
        Access
      - the host reference gone after the jobs

    IT OWNS ITS ACCESS AND ITS FILES
    --------------------------------
    A hidden Access instance started here, with a fixture host as its current database,
    a copy of the checkout's add-in and a copy of the installed companion in the checkout's
    scratch folder (which must be a trusted location). Only this probe's own instance is
    ever stopped.

    USAGE
    -----
        powershell -File Invoke-DispatchCollectProbe.ps1

    Requires the add-in built from this checkout (it embeds the worker the job runs) and an
    installed companion. Exit 0 when every check passes, 1 otherwise, 2 when the setup could
    not be made.
#>
[CmdletBinding()]
param(
    [string] $CompanionSource = (Join-Path $env:APPDATA 'MSAccessVCS\MSAccessVCSScratch.accda'),
    [int]    $TimeoutSeconds  = 120
)

$ErrorActionPreference = 'Stop'
$script:Failures = 0
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$checkout = (Resolve-Path (Join-Path $scriptDir '..\..')).Path
$addinSource = Join-Path $checkout 'Version Control.accda'

function Check([string] $Name, [bool] $Passed, [string] $Detail) {
    if (-not $Passed) { $script:Failures++ }
    "{0}  {1}{2}" -f $(if ($Passed) { 'PASS' } else { 'FAIL' }), $Name, $(if ($Detail -and -not $Passed) { " -- $Detail" } else { '' })
}

Add-Type -Namespace DispatchCollectProbe -Name W -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint p);'

foreach ($f in $addinSource, $CompanionSource) { if (-not (Test-Path $f)) { "ABORT -- not found: $f"; exit 2 } }
$dir = Join-Path $checkout 'scratch\dispatch-collect-probe'
if (Test-Path $dir) { Remove-Item $dir -Recurse -Force }
New-Item -ItemType Directory $dir | Out-Null
$addin = Join-Path $dir 'Version Control.accda'
$companion = Join-Path $dir 'MSAccessVCSScratch.accda'
Copy-Item $addinSource $addin
Copy-Item $CompanionSource $companion
$hostDb = Join-Path $dir 'ProbeHost.accdb'
$bas = Join-Path $dir 'modHost.bas'
[IO.File]::WriteAllText($bas, (@('Attribute VB_Name = "modHost"', 'Option Compare Database', 'Option Explicit', '',
    'Private m_lngCanary As Long', '',
    'Public Sub SetCanary(ByVal lngValue As Long)', '    m_lngCanary = lngValue', 'End Sub', '',
    'Public Function GetCanary() As Long', '    GetCanary = m_lngCanary', 'End Function') -join "`r`n") + "`r`n", [Text.Encoding]::ASCII)

"== Invoke-DispatchCollectProbe  $(Get-Date -Format s)"
"add-in    : copy of $addinSource  $((Get-Item $addinSource).LastWriteTime)"
"companion : copy of $CompanionSource"

function Dispatch($code) {
    # Arguments to Application.Run go by [ref] from PowerShell's COM binder.
    $spec = "$companion|$code"
    $json = "$($app.Run("$($addin -replace '\.accda$', '').DispatchProbe", [ref]$spec))"
    $d = $json | ConvertFrom-Json
    if (-not $d.success) { throw "dispatch failed: $json" }
    $d
}
function Worker($job, [string[]] $argv) { ((& $job.worker_path @argv 2>&1) | Out-String).Trim() }
function Collect($job) { Worker $job @('--collect', "`"$($job.job_file)`"") | ConvertFrom-Json }
function Wait-State($job, [string[]] $states) {
    $sw = [Diagnostics.Stopwatch]::StartNew()
    do { $c = Collect $job; if ($states -contains $c.state) { return $c }; Start-Sleep -Milliseconds 200 } while ($sw.Elapsed.TotalSeconds -lt $TimeoutSeconds)
    $c
}
function Answer($job, [string] $fingerprint, [int] $control = 0) {
    $a = @('--answer', "`"$($job.job_file)`"", '--fingerprint', "`"$fingerprint`"")
    if ($control) { $a += @('--control', "$control") }
    Worker $job $a | ConvertFrom-Json
}
function Host-Referenced {
    $v = $app.VBE.VBProjects
    for ($i = 1; $i -le $v.Count; $i++) {
        $p = $v.Item($i); $f = ''; try { $f = $p.FileName } catch { }
        if ($f -ieq $companion) { for ($j = 1; $j -le $p.References.Count; $j++) { $x = ''; try { $x = $p.References.Item($j).FullPath } catch { }; if ($x -ieq $hostDb) { return $true } } }
    }
    $false
}

$app = $null; $ownPid = 0
try {
    $app = New-Object -ComObject Access.Application
    $app.Visible = $false
    $app.AutomationSecurity = 1
    $hwnd = [long]$app.hWndAccessApp()
    $null = [DispatchCollectProbe.W]::GetWindowThreadProcessId([IntPtr]$hwnd, [ref]$ownPid)
    $app.NewCurrentDatabase($hostDb)
    $app.LoadFromText(5, 'modHost', $bas)
    $app.VBE.ActiveVBProject = $app.VBE.VBProjects.Item(1)
    $app.DoCmd.RunCommand(126)
    $v = 42; $null = $app.Run('SetCanary', [ref]$v)

    # --- a value ------------------------------------------------------------
    $job = Dispatch 'MCP_TempFunction = GetCanary()'
    Check 'dispatch: the paths are returned' ([bool]$job.worker_path -and [bool]$job.job_file -and [bool]$job.status_path) ($job | ConvertTo-Json -Compress)
    $c = Wait-State $job @('done', 'died')
    $res = $c.result
    Check 'value: done' ($c.state -eq 'done') ($c | ConvertTo-Json -Compress -Depth 6)
    Check 'value: the host''s live state' ($res.result -eq '42') "$($res.result)"
    Check 'value: ran in the companion' ($res.executedIn -eq 'companion') "$($res.executedIn)"
    Check 'value: RunVBA''s fields' (($null -ne $res.routingReason) -and ($null -ne $res.hostStateReset)) ($res | ConvertTo-Json -Compress)
    Check 'value: the job''s fields' (($res.job_id -eq $job.job_id) -and ($res.job_type -eq 'run_vba')) ($res | ConvertTo-Json -Compress)

    # --- a wedge, answered by default ----------------------------------------
    $job = Dispatch "MsgBox ""probe wedge""`r`nMCP_TempFunction = ""after the dialog"""
    $c = Wait-State $job @('wedged', 'done', 'died')
    Check 'wedge: reported while blocked' ($c.state -eq 'wedged') ($c | ConvertTo-Json -Compress -Depth 6)
    Check 'wedge: the dialog''s message' ($c.dialog.message -eq 'probe wedge') "$($c.dialog.message)"
    Check 'wedge: a fingerprint to answer with' ([bool]$c.dialog.fingerprint) ''
    $a = Answer $job $c.dialog.fingerprint
    Check 'wedge: the answer acted' ($a.outcome -eq 'acted') ($a | ConvertTo-Json -Compress)
    $c = Wait-State $job @('done', 'died')
    Check 'wedge: then done with its value' (($c.state -eq 'done') -and ($c.result.result -eq 'after the dialog')) ($c | ConvertTo-Json -Compress -Depth 6)

    # --- Yes/No, answered with a named control -------------------------------
    $job = Dispatch 'MCP_TempFunction = MsgBox("Proceed?", vbYesNo)'
    $c = Wait-State $job @('wedged', 'done', 'died')
    Check 'yes/no: reported while blocked' ($c.state -eq 'wedged') ($c | ConvertTo-Json -Compress -Depth 6)
    $stale = Answer $job ($c.dialog.fingerprint -replace '\|\d+\|', '|1|') 7
    Check 'stale fingerprint: refused' ($stale.outcome -eq 'refused') ($stale | ConvertTo-Json -Compress)
    Check 'stale fingerprint: still wedged' ((Collect $job).state -eq 'wedged') ''
    $a = Answer $job $c.dialog.fingerprint 7
    Check 'yes/no: No (7) pressed' ($a.outcome -eq 'acted') ($a | ConvertTo-Json -Compress)
    $c = Wait-State $job @('done', 'died')
    Check 'yes/no: the value shows No' ($c.result.result -eq '7') ($c | ConvertTo-Json -Compress -Depth 6)

    # --- a long payload: running, answered without Access --------------------
    # Proved by the job STILL running once --collect has answered -- not by a stopwatch,
    # which would time the worker's own start (6-15 s on this machine).
    $job = Dispatch "Dim s As Single`r`ns = Timer`r`nDo While Timer - s < 40`r`nLoop`r`nMCP_TempFunction = ""done"""
    $c = Wait-State $job @('running', 'done', 'died')
    $c2 = Collect $job
    $stillRunning = -not (Test-Path "$($job.job_file).done")
    Check 'busy: running, not wedged' ($c2.state -eq 'running') ($c2 | ConvertTo-Json -Compress)
    Check 'busy: collect answered while the payload still ran' $stillRunning ''

    $c = Wait-State $job @('done', 'died')
    Check 'busy: then done' ($c.result.result -eq 'done') ($c | ConvertTo-Json -Compress -Depth 6)

    Check 'the host reference is gone after the jobs' (-not (Host-Referenced)) ''
} catch {
    "ABORT -- $($_.Exception.Message) at line $($_.InvocationInfo.ScriptLineNumber)"; $script:Failures++
} finally {
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    if ($app) { try { $app.CloseCurrentDatabase(); $app.Quit(2) } catch { }; try { [Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null } catch { } }
    $app = $null; [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    Start-Sleep 3
    if ($ownPid -and (Get-Process -Id $ownPid -ErrorAction SilentlyContinue)) { "      stopping the probe's own Access (pid $ownPid)"; Stop-Process -Id $ownPid -Force -ErrorAction SilentlyContinue }
}

""
if ($script:Failures) { "$($script:Failures) check(s) FAILED"; exit 1 } else { 'all checks passed'; exit 0 }

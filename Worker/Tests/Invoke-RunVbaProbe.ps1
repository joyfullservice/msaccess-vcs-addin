<#
    Invoke-RunVbaProbe.ps1

    The worker's whole chain against a live Access instance, on the SCRATCH
    COMPANION: find the companion's module, write a payload into it, invoke it
    by the companion's path, and read back what came back.

    WHAT IS BEING TESTED
    --------------------
    The unit suites prove each piece is self-consistent against doubles; they
    cannot prove the pieces agree with Access. This runs, through the worker's
    --runprobe switch:

        ScratchModule  -> finds the companion's project by its file, and its module
        PayloadWriter  -> writes the companion's wrapper into MCP_TempFunction
        ScratchInvoker -> the canary (VcsScratchPing), then MCP_TempFunction and
                          VcsScratchError, by the companion's path

    and, around the worker's call, does what the binding does: references the
    host from the companion before, and removes the reference after. The first
    payload reads the host's live state through that reference, so a value
    coming back proves the binding as well as the worker.

    IT OWNS ITS ACCESS, AND A COPY OF THE COMPANION
    ------------------------------------------------
    A hidden Access instance started here, with a fixture host as its current
    database, and a COPY of the installed companion in the checkout's scratch
    folder -- writing into the installed one could reach its file. Only this
    probe's own instance is ever stopped.

    USAGE
    -----
        powershell -File Invoke-RunVbaProbe.ps1

    Requires the worker build and an installed companion. Exit 0 when every
    check passes, 1 otherwise, 2 when the setup could not be made.
#>
[CmdletBinding()]
param(
    [string] $CompanionSource = (Join-Path $env:APPDATA 'MSAccessVCS\MSAccessVCSScratch.accda'),
    [string] $WorkerPath
)

$ErrorActionPreference = 'Stop'
$script:Failures = 0
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
if (-not $WorkerPath) { $WorkerPath = Join-Path $scriptDir '..\Build\MSAccessVCSWorker_win64.exe' }
$checkout = (Resolve-Path (Join-Path $scriptDir '..\..')).Path

function Check([string] $Name, [bool] $Passed, [string] $Detail) {
    if (-not $Passed) { $script:Failures++ }
    "{0}  {1}{2}" -f $(if ($Passed) { 'PASS' } else { 'FAIL' }), $Name, $(if ($Detail -and -not $Passed) { " -- $Detail" } else { '' })
}

Add-Type -Namespace RunVbaProbe -Name W -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint p);'

$dir = Join-Path $checkout 'scratch\run-vba-probe'
if (Test-Path $dir) { Remove-Item $dir -Recurse -Force }
New-Item -ItemType Directory $dir | Out-Null
if (-not (Test-Path $CompanionSource)) { "ABORT -- no installed companion at $CompanionSource"; exit 2 }
$companion = Join-Path $dir 'MSAccessVCSScratch.accda'
Copy-Item $CompanionSource $companion
$companionRun = Join-Path $dir 'MSAccessVCSScratch'
$hostDb = Join-Path $dir 'ProbeHost.accdb'
$bas = Join-Path $dir 'modHost.bas'
[IO.File]::WriteAllText($bas, (@('Attribute VB_Name = "modHost"', 'Option Compare Database', 'Option Explicit', '',
    'Private m_lngCanary As Long', '',
    'Public Sub SetCanary(ByVal lngValue As Long)', '    m_lngCanary = lngValue', 'End Sub', '',
    'Public Function GetCanary() As Long', '    GetCanary = m_lngCanary', 'End Function') -join "`r`n") + "`r`n", [Text.Encoding]::ASCII)

"== Invoke-RunVbaProbe  $(Get-Date -Format s)"
"worker    : $WorkerPath  $((Get-Item $WorkerPath).LastWriteTime)"
"companion : copy of $CompanionSource"

function Find-Project($app, [string] $file) {
    $v = $app.VBE.VBProjects
    for ($i = 1; $i -le $v.Count; $i++) { $p = $v.Item($i); try { if ($p.FileName -ieq $file) { return $p } } catch { } }
    $null
}
function Has-HostReference($app) {
    $cp = Find-Project $app $companion
    if (-not $cp) { return $false }
    $refs = $cp.References
    for ($i = 1; $i -le $refs.Count; $i++) { $p = ''; try { $p = $refs.Item($i).FullPath } catch { }; if ($p -ieq $hostDb) { return $true } }
    $false
}
function Invoke-Worker($hwnd, [string] $code) {
    # The code goes through a FILE: VBA source has double quotes, which a
    # command line strips.
    $codeFile = Join-Path $dir ("payload-" + [Guid]::NewGuid().ToString('N') + ".vba")
    [IO.File]::WriteAllText($codeFile, $code, (New-Object System.Text.UTF8Encoding $false))
    try { ((& $WorkerPath --runprobe $hwnd --companion "`"$companion`"" --codefile "`"$codeFile`"" 2>&1) | Out-String).Trim() }
    finally { Remove-Item $codeFile -ErrorAction SilentlyContinue }
}
function Field([string] $json, [string] $name) {
    if ($json -match ('"' + $name + '"\s*:\s*("(?:[^"\\]|\\.)*"|[^,}\]]+)')) { $v = $Matches[1].Trim(); if ($v.StartsWith('"')) { $v.Substring(1, $v.Length - 2) } else { $v } } else { '<absent>' }
}

$app = $null; $ownPid = 0
try {
    $app = New-Object -ComObject Access.Application
    $app.Visible = $false
    $hwnd = [long]$app.hWndAccessApp()
    $null = [RunVbaProbe.W]::GetWindowThreadProcessId([IntPtr]$hwnd, [ref]$ownPid)
    $app.NewCurrentDatabase($hostDb)
    $app.LoadFromText(5, 'modHost', $bas)
    $app.VBE.ActiveVBProject = (Find-Project $app $hostDb)
    $app.DoCmd.RunCommand(126)
    $v = 42; $null = $app.Run('SetCanary', [ref]$v)
    $ping = "$($app.Run("$companionRun.VcsScratchPing"))"
    if ($ping -ne 'pong') { "ABORT -- the companion copy did not load: $ping"; exit 2 }

    # Bound, as the binding binds: the companion references the host.
    $null = (Find-Project $app $companion).References.AddFromFile($hostDb)
    Check 'bound: the companion references the host' (Has-HostReference $app) ''

    $marker = 'probe-' + [Guid]::NewGuid().ToString('N').Substring(0, 8)
    $r1 = Invoke-Worker $hwnd "MCP_TempFunction = GetCanary() & ""|$marker"""
    "      worker: $r1"
    Check 'run: the call succeeded' ((Field $r1 'success') -eq 'true') $r1
    Check 'run: the host''s live state came back through the reference' ((Field $r1 'value') -eq "42|$marker") (Field $r1 'value')
    Check 'run: no payload error' ((Field $r1 'err_num') -eq '0') (Field $r1 'err_num')
    Check 'run: something was returned' ((Field $r1 'returned_nothing') -eq 'false') (Field $r1 'returned_nothing')

    $r2 = Invoke-Worker $hwnd ("Dim a As Long`r`nDim b As Long`r`nb = 0`r`na = 1 / b`r`nMCP_TempFunction = a")
    "      worker: $r2"
    Check 'runtime error: reported as data' ((Field $r2 'err_num') -eq '11') (Field $r2 'err_num')
    Check 'runtime error: on the submitted line' ((Field $r2 'err_line') -eq '4') (Field $r2 'err_line')

    $r3 = Invoke-Worker $hwnd "Dim x As Long`r`nx = 1"
    "      worker: $r3"
    Check 'nothing assigned: returned_nothing' ((Field $r3 'returned_nothing') -eq 'true') (Field $r3 'returned_nothing')

    # Unbound, as the binding unbinds: blank the payload, then drop the reference.
    $cm = (Find-Project $app $companion).VBComponents.Item('modVcsScratch').CodeModule
    $b0 = $cm.ProcBodyLine('MCP_TempFunction', 0); $end = $cm.ProcStartLine('MCP_TempFunction', 0) + $cm.ProcCountLines('MCP_TempFunction', 0) - 1
    while ($end -gt $b0 -and $cm.Lines($end, 1).Trim().Length -eq 0) { $end-- }
    $cm.DeleteLines($b0, $end - $b0 + 1); $cm.InsertLines($b0, "Public Function MCP_TempFunction() As Variant`r`n    MCP_TempFunction = Empty`r`nEnd Function"); $cm = $null
    $refs = (Find-Project $app $companion).References
    for ($i = $refs.Count; $i -ge 1; $i--) { $x = $refs.Item($i); $p = ''; try { $p = $x.FullPath } catch { }; if ($p -ieq $hostDb) { $refs.Remove($x) } }
    $refs = $null; $x = $null
    Check 'unbound: the reference is gone' (-not (Has-HostReference $app)) ''
    Check 'the host''s state is untouched' ("$($app.Run('GetCanary'))" -eq '42') ''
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

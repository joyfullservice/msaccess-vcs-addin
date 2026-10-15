<#
    Invoke-CompileGateProbe.ps1

    Live check of the in-process observer around the scratch companion's COMPILE
    GATE (JobWait.ArmCompileGate), against a real Access instance.

    WHY A PROBE AND NOT A UNIT TEST
    -------------------------------
    The library's suites prove WHICH dialogs the observer may close, as a pure
    function. Whether it actually closes the compiler's dialog from its own thread
    while the VBA thread sits inside the VBE's Compile command -- and what that
    leaves behind -- needs a real dialog in a real Access.

    WHAT IT CHECKS
    --------------
    One hidden Access instance owned by this script. VBA inside that instance arms
    the observer and runs the VBE's Compile command (control 578) on a copy of the
    shipped companion -- arming has to happen in process: once Access is blocked on
    a dialog, nothing from outside can start an observer in it.

      1  gate, payload that does not compile: the observer closes the dialog
         (dismiss_outcome "dismissed", context "gate", the compiler's text), the
         Compile command returns, the companion is still uncompiled (Enabled True)
         and in design mode -- not break mode
      2  gate, clean payload: no dialog, Enabled False, the payload then answers
      3  gate, clean payload on a host with an unrelated module that does not
         compile: passes the same way -- the gate compiles only what the payload
         uses
      4  gate, payload naming a function in that broken host module: the dialog is
         raised in the HOST's module, the observer closes it, design mode
      5  RUNNING: the payload calling that function is invoked with the observer
         armed for a payload, auto-dismiss ON. The same dialog appears; it must be
         reported (compile_error) and DECLINED (declined_unsafe), left open

    The parent watches the instance's dialogs. It waits PARENT_DELAY_MS before
    touching one -- far longer than the observer needs -- and records whether the
    dialog was already gone (the observer closed it) or still open (it did not).
    Only then does it clear it with the worker (--dismissprobe, --modeprobe,
    --clearbreak), so a failing case cannot hang the run.

    USAGE
    -----
        powershell -File Invoke-CompileGateProbe.ps1

    Requires MSAccessVCSLib registered from its install folder, and the worker
    build in Worker\Build. Fixtures go to scratch\compile-gate-probe in the
    checkout, which must be a trusted location. Exit code 0 when every check
    passes, 1 otherwise.
#>
[CmdletBinding()]
param(
    [switch] $Child,
    [string] $Dir,
    [string] $ResultFile,
    [string] $Worker,
    [int]    $TimeoutSeconds = 600
)

$ErrorActionPreference = 'Stop'
$PARENT_DELAY_MS = 6000

Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
public static class CgpWin {
    delegate bool EnumProc(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc cb, IntPtr l);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll")] public static extern bool IsWindow(IntPtr h);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetClassNameW(IntPtr h, StringBuilder s, int n);
    public static uint PidOf(IntPtr h) { uint p; GetWindowThreadProcessId(h, out p); return p; }
    static string Cls(IntPtr h) { var c = new StringBuilder(256); GetClassNameW(h, c, 256); return c.ToString(); }
    public static long[] Dialogs(uint pid) {
        var list = new List<long>();
        EnumWindows((h, l) => { uint p; GetWindowThreadProcessId(h, out p); if (p == pid && IsWindowVisible(h) && Cls(h) == "#32770") list.Add(h.ToInt64()); return true; }, IntPtr.Zero);
        return list.ToArray();
    }
}
'@

# ============================== CHILD ==========================================
if ($Child) {
    $AC_MODULE = 5
    $r = [ordered]@{ cases = [ordered]@{} }
    $hostC = Join-Path $Dir 'GateHost.accdb'
    $hostL = Join-Path $Dir 'GateHostLegacy.accdb'
    $compPath = Join-Path $Dir 'MSAccessVCSScratch.accda'
    $compRun  = Join-Path $Dir 'MSAccessVCSScratch'
    $handleFile = Join-Path $Dir 'observer.handle'
    $dialogFile = "$ResultFile.dialogs"
    $script:dialogsSeen = 0

    function Save-Result { try { ($r | ConvertTo-Json -Depth 8) | Set-Content -Path $ResultFile -Encoding UTF8 } catch { } }
    function Save-Ansi([string]$path, [string[]]$lines) { [IO.File]::WriteAllText($path, (($lines -join "`r`n") + "`r`n"), [Text.Encoding]::ASCII) }
    function Take-Dialogs {
        Start-Sleep -Milliseconds 300
        $until = (Get-Date).AddSeconds(60)
        while ((Test-Path "$ResultFile.busy") -and (Get-Date) -lt $until) { Start-Sleep -Milliseconds 100 }
        if (-not (Test-Path $dialogFile)) { return ,@() }
        $lines = @(Get-Content $dialogFile); $new = @()
        if ($lines.Count -gt $script:dialogsSeen) { $new = @($lines[$script:dialogsSeen..($lines.Count - 1)] | ForEach-Object { $_ | ConvertFrom-Json }) }
        $script:dialogsSeen = $lines.Count
        ,$new
    }
    function Find-Project([string]$file) {
        $vbps = $app.VBE.VBProjects
        for ($i = 1; $i -le $vbps.Count; $i++) { $p = $vbps.Item($i); try { if ($p.FileName -ieq $file) { return $p } } catch { } }
        $null
    }
    function Run-Host([string]$proc, [string]$arg) {
        try { "$($app.Run($proc, [ref]$arg))" } catch { "RAISED: $($_.Exception.Message) (0x$($_.Exception.HResult.ToString('X8')))" }
    }
    function Write-Payload([string[]]$body) {
        $cm = (Find-Project $compPath).VBComponents.Item('modVcsScratch').CodeModule
        $b0 = $cm.ProcBodyLine('MCP_TempFunction', 0)
        $end = $cm.ProcStartLine('MCP_TempFunction', 0) + $cm.ProcCountLines('MCP_TempFunction', 0) - 1
        while ($end -gt $b0 -and $cm.Lines($end, 1).Trim().Length -eq 0) { $end-- }
        $cm.DeleteLines($b0, $end - $b0 + 1)
        $text = @('Public Function MCP_TempFunction() As Variant', '    On Error GoTo Fail') +
                @($body | ForEach-Object { "    $_" }) +
                @('    Exit Function', 'Fail:', '    MCP_TempFunction = "ERR " & Err.Number & ": " & Err.Description', 'End Function')
        $cm.InsertLines($b0, ($text -join "`r`n"))
    }
    function Invoke-Payload {
        try { [ordered]@{ ok = $true; value = "$($app.Run("$compRun.MCP_TempFunction"))" } }
        catch { [ordered]@{ ok = $false; error = $_.Exception.Message.Split([char]10)[0] } }
    }
    function Use-Host([string]$hostFile) {
        $refs = (Find-Project $compPath).References
        for ($i = $refs.Count; $i -ge 1; $i--) { $x = $refs.Item($i); $p = ''; try { $p = $x.FullPath } catch { }; if (-not $x.BuiltIn -and $p -match '\.accdb$') { $refs.Remove($x) } }
        $null = (Find-Project $compPath).References.AddFromFile($hostFile)
        $refs = $null; $x = $null
    }
    function Parse([string]$json) { try { $json | ConvertFrom-Json } catch { [pscustomobject]@{ parseError = $json } } }
    function Case([string]$name, [scriptblock]$body) {
        $res = [ordered]@{}
        try { & $body $res } catch { $res.harnessError = "$($_.Exception.Message) at line $($_.InvocationInfo.ScriptLineNumber)" }
        $res.dialogs = Take-Dialogs
        $r.cases[$name] = $res; Save-Result
    }

    $hostModule = @(
        'Attribute VB_Name = "modHost"', 'Option Compare Database', 'Option Explicit', '',
        'Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long', '',
        'Private m_canary As Long', '',
        'Public Sub SetCanary(ByVal v As Long)', '    m_canary = v', 'End Sub', '',
        'Public Function GetCanary() As Long', '    GetCanary = m_canary', 'End Function', '',
        'Private Function ProjectByFile(ByVal f As String) As Object',
        '    Dim p As Object, n As String',
        '    For Each p In Application.VBE.VBProjects',
        '        n = ""',
        '        On Error Resume Next',
        '        n = p.FileName',
        '        On Error GoTo 0',
        '        If StrComp(n, f, vbTextCompare) = 0 Then Set ProjectByFile = p',
        '    Next p',
        'End Function', '',
        '''  The gate as the add-in will run it: arm for the gate, compile the companion IN',
        '''  PROCESS, read its answer, disarm, report. From running VBA, Execute only POSTS the',
        '''  compile; the one DoEvents after it runs the whole compile, dialog included.',
        'Public Function GateProbe(ByVal compFile As String) As String',
        '    Dim jw As Object, h As LongPtr, cp As Object, ctl As Object',
        '    Dim blnBefore As Boolean, blnAfter As Boolean, sngStart As Single, lngMs As Long, blnJoined As Boolean, strCaption As String',
        '    Set cp = ProjectByFile(compFile)',
        '    Set jw = CreateObject("MSAccessVCSLib.JobWait")',
        '    h = jw.ArmCompileGate(GetCurrentProcessId(), Application.hWndAccessApp)',
        '    Set Application.VBE.ActiveVBProject = cp',
        '    Set ctl = Application.VBE.CommandBars.FindControl(1, 578)',
        '    strCaption = ctl.Caption',
        '    blnBefore = ctl.Enabled',
        '    sngStart = Timer',
        '    ctl.Execute',
        '    DoEvents',
        '    lngMs = CLng((Timer - sngStart) * 1000)',
        '    blnJoined = jw.DisarmObserver(h, 5000)',
        '    Set Application.VBE.ActiveVBProject = cp',
        '    blnAfter = Application.VBE.CommandBars.FindControl(1, 578).Enabled',
        '    GateProbe = "{""armed"":" & LCase$(CStr(h <> 0)) & ",""caption"":""" & strCaption & """,""enabledBefore"":" & LCase$(CStr(blnBefore)) & _',
        '        ",""enabledAfter"":" & LCase$(CStr(blnAfter)) & ",""executeMs"":" & lngMs & ",""companionMode"":" & cp.Mode & _',
        '        ",""joined"":" & LCase$(CStr(blnJoined)) & ",""report"":" & jw.ObserverReportJson() & "}"',
        'End Function', '',
        '''  RunVBA''s observed path: armed for a PAYLOAD, auto-dismiss on. The handle goes to a',
        '''  file so a later call -- after the break the running case causes -- can read it.',
        'Public Function ArmPayloadObserver(ByVal handleFile As String) As String',
        '    Dim jw As Object, h As LongPtr, ff As Integer',
        '    Set jw = CreateObject("MSAccessVCSLib.JobWait")',
        '    h = jw.ArmObserver(GetCurrentProcessId(), Application.hWndAccessApp, True)',
        '    ff = FreeFile: Open handleFile For Output As #ff: Print #ff, CStr(h): Close #ff',
        '    ArmPayloadObserver = CStr(h)',
        'End Function', '',
        'Public Function DisarmAndReport(ByVal handleFile As String) As String',
        '    Dim jw As Object, s As String, ff As Integer, ok As Boolean',
        '    ff = FreeFile: Open handleFile For Input As #ff: Line Input #ff, s: Close #ff',
        '    Set jw = CreateObject("MSAccessVCSLib.JobWait")',
        '    ok = jw.DisarmObserver(CLngPtr(s), 5000)',
        '    DisarmAndReport = "{""joined"":" & LCase$(CStr(ok)) & ",""report"":" & jw.ObserverReportJson() & "}"',
        'End Function')
    $brokenModule = @(
        'Attribute VB_Name = "modBroken"', 'Option Compare Database', 'Option Explicit', '',
        'Public Function Broken() As Long', '    Broken = NoSuchFunctionAnywhere()', 'End Function')

    $app = New-Object -ComObject Access.Application
    try {
        $hwnd = [long]$app.hWndAccessApp()
        $r.pid = [int][CgpWin]::PidOf([IntPtr]$hwnd)
        Set-Content -Path "$ResultFile.hwnd" -Value $hwnd
        Set-Content -Path "$ResultFile.pid" -Value $r.pid
        $app.Visible = $false

        Save-Ansi (Join-Path $Dir 'modHost.bas') $hostModule
        Save-Ansi (Join-Path $Dir 'modBroken.bas') $brokenModule
        $app.NewCurrentDatabase($hostL)
        $app.LoadFromText($AC_MODULE, 'modHost', (Join-Path $Dir 'modHost.bas'))
        $app.LoadFromText($AC_MODULE, 'modBroken', (Join-Path $Dir 'modBroken.bas'))
        $app.CloseCurrentDatabase()
        $app.NewCurrentDatabase($hostC)
        $app.LoadFromText($AC_MODULE, 'modHost', (Join-Path $Dir 'modHost.bas'))
        $app.VBE.ActiveVBProject = (Find-Project $hostC)
        try { $app.DoCmd.RunCommand(126) } catch { }

        $v = 42; $null = $app.Run('SetCanary', [ref]$v)
        try { $r.ping = "$($app.Run("$compRun.VcsScratchPing"))" } catch { $r.ping = "RAISED: $($_.Exception.Message)" }
        if ($r.ping -ne 'pong') { throw "companion did not load: $($r.ping)" }
        Use-Host $hostC
        $null = Take-Dialogs; Save-Result

        Case 'gate_bad_payload' { param($o)
            Write-Payload @('MCP_TempFunction = NoSuchNameInHost()')
            $o.gate = Parse (Run-Host 'GateProbe' $compPath)
            $o.modeAfterReturn = (Find-Project $compPath).Mode }
        Case 'gate_clean_payload' { param($o)
            Write-Payload @('MCP_TempFunction = GetCanary()')
            $o.gate = Parse (Run-Host 'GateProbe' $compPath)
            $o.modeAfterReturn = (Find-Project $compPath).Mode
            $o.invoke = Invoke-Payload }

        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
        $app.CloseCurrentDatabase(); Start-Sleep -Milliseconds 800
        $app.OpenCurrentDatabase($hostL)
        $v = 42; $null = $app.Run('SetCanary', [ref]$v)
        if (-not (Find-Project $compPath)) { $null = $app.Run("$compRun.VcsScratchPing") }
        Use-Host $hostL
        $null = Take-Dialogs; Save-Result

        Case 'gate_clean_payload_legacy_host' { param($o)
            Write-Payload @('MCP_TempFunction = GetCanary()')
            $o.gate = Parse (Run-Host 'GateProbe' $compPath)
            $o.modeAfterReturn = (Find-Project $compPath).Mode
            $o.invoke = Invoke-Payload }
        Case 'gate_payload_naming_broken_host_code' { param($o)
            Write-Payload @('MCP_TempFunction = Broken()')
            $o.gate = Parse (Run-Host 'GateProbe' $compPath)
            $o.modeAfterReturn = (Find-Project $compPath).Mode }
        Case 'running_compile_error' { param($o)
            Write-Payload @('MCP_TempFunction = Broken()')
            $o.arm = Run-Host 'ArmPayloadObserver' $handleFile
            $o.invoke = Invoke-Payload
            $o.observer = Parse (Run-Host 'DisarmAndReport' $handleFile) }

        $refs = (Find-Project $compPath).References
        for ($i = $refs.Count; $i -ge 1; $i--) { $x = $refs.Item($i); $p = ''; try { $p = $x.FullPath } catch { }; if ($p -ieq $hostL) { $refs.Remove($x) } }
        $refs = $null; $x = $null
        [GC]::Collect(); [GC]::WaitForPendingFinalizers(); [GC]::Collect(); [GC]::WaitForPendingFinalizers()
        try { $app.CloseCurrentDatabase() } catch { }
        Save-Result
        $app.Quit(2)
    } catch {
        $r.error = "$($_.Exception.Message) at line $($_.InvocationInfo.ScriptLineNumber)"
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
        try { $app.Quit(2) } catch { }
    } finally {
        try { [Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null } catch { }
        $app = $null; [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
    Save-Result
    exit 0
}

# ============================== PARENT =========================================
$scriptPath = $MyInvocation.MyCommand.Path
$checkout = (Resolve-Path (Join-Path $PSScriptRoot '..\..')).Path
if (-not $Worker) { $Worker = Join-Path $checkout 'Worker\Build\MSAccessVCSWorker_win64.exe' }
$dir = Join-Path $checkout 'scratch\compile-gate-probe'
if (Test-Path $dir) { Remove-Item -Path $dir -Recurse -Force }
New-Item -ItemType Directory -Path $dir | Out-Null
Copy-Item (Join-Path $checkout 'Companion\MSAccessVCSScratch.accda') (Join-Path $dir 'MSAccessVCSScratch.accda')

$clsid = (Get-ItemProperty 'Registry::HKEY_CLASSES_ROOT\MSAccessVCSLib.JobWait\CLSID').'(default)'
$lib = (Get-ItemProperty "Registry::HKEY_CLASSES_ROOT\CLSID\$clsid\InprocServer32").'(default)'
"== Invoke-CompileGateProbe  $(Get-Date -Format s)"
"library : $lib  $((Get-Item $lib).LastWriteTime)"
"worker  : $Worker"

$rf = Join-Path $dir 'result.json'
$childProc = Start-Process powershell -ArgumentList @('-NoProfile','-ExecutionPolicy','Bypass','-File',"`"$scriptPath`"",'-Child','-Dir',"`"$dir`"",'-ResultFile',"`"$rf`"") -PassThru -WindowStyle Hidden

function Invoke-Worker([string[]]$wargs) { try { ((& $Worker @wargs 2>&1) | Out-String).Trim() } catch { "WORKER RAISED: $($_.Exception.Message)" } }

$proc = $null; $accPid = 0; $accHwnd = 0; $handled = @{}
$deadline = (Get-Date).AddSeconds($TimeoutSeconds)
while (-not $childProc.HasExited -and (Get-Date) -lt $deadline) {
    if (-not $proc -and (Test-Path "$rf.pid") -and (Test-Path "$rf.hwnd")) {
        $accPid = [int](Get-Content "$rf.pid" -Raw); $accHwnd = [long](Get-Content "$rf.hwnd" -Raw)
        $proc = Get-Process -Id $accPid; $null = $proc.Handle
    }
    if ($accPid) {
        foreach ($dh in [CgpWin]::Dialogs([uint32]$accPid)) {
            if ($handled.ContainsKey($dh)) { continue }
            $handled[$dh] = $true
            Set-Content -Path "$rf.busy" -Value $dh
            $ev = [ordered]@{ seen = (Get-Date -Format 'HH:mm:ss.fff') }
            # Give the in-process observer every chance first, then look.
            $until = (Get-Date).AddMilliseconds($PARENT_DELAY_MS)
            while ((Get-Date) -lt $until -and [CgpWin]::IsWindow([IntPtr]$dh)) { Start-Sleep -Milliseconds 100 }
            $ev.closedBeforeParent = -not [CgpWin]::IsWindow([IntPtr]$dh)
            if (-not $ev.closedBeforeParent) { $ev.parentDismiss = Invoke-Worker @('--dismissprobe', "$accPid") }
            Start-Sleep -Milliseconds 1000
            $ev.modeAfter = Invoke-Worker @('--modeprobe', "$accHwnd")
            if ($ev.modeAfter -match '"needs_recovery"\s*:\s*true') { $ev.clearBreak = Invoke-Worker @('--clearbreak', "$accHwnd") }
            $ev.done = (Get-Date -Format 'HH:mm:ss.fff')
            Add-Content -Path "$rf.dialogs" -Value ($ev | ConvertTo-Json -Compress)
            Remove-Item -Path "$rf.busy" -Force -ErrorAction SilentlyContinue
        }
    }
    Start-Sleep -Milliseconds 100
}
if (-not $childProc.HasExited) {
    "CHILD DID NOT FINISH within $TimeoutSeconds s -- ending the probe's own Access (pid $accPid)"
    try { Stop-Process -Id $childProc.Id -Force } catch { }
    if ($accPid) { try { Stop-Process -Id $accPid -Force } catch { } }
} elseif ($proc -and -not $proc.WaitForExit(60000)) {
    "the probe's Access outlived Quit -- stopping it"; try { Stop-Process -Id $accPid -Force } catch { }
}

# ------------------------------ verdicts ---------------------------------------
$res = if (Test-Path $rf) { Get-Content $rf -Raw | ConvertFrom-Json } else { $null }
$fails = 0
function Check([string]$name, [bool]$ok, [string]$detail) {
    if ($ok) { "  PASS  $name" } else { $script:fails++; "  FAIL  $name -- $detail" }
}
if (-not $res -or $res.error) { "  FAIL  harness -- $(if ($res) { $res.error } else { 'no result file' })"; exit 1 }
$c = $res.cases

"case 1: gate, payload that does not compile"
$g = $c.gate_bad_payload.gate; $d = @($c.gate_bad_payload.dialogs)
Check 'gate armed' ($g.armed -eq $true) "armed=$($g.armed)"
Check 'observer closed the dialog' ($g.report.dismiss_outcome -eq 'dismissed') "dismiss_outcome=$($g.report.dismiss_outcome)"
# The observer may close it before the parent even sees it -- no sighting at all is the fastest pass.
Check 'closed before the parent looked' ($g.report.dismissed_count -eq 1 -and ($d.Count -eq 0 -or ($d.Count -eq 1 -and $d[0].closedBeforeParent -eq $true))) "count=$($g.report.dismissed_count) dialogs=$($d | ConvertTo-Json -Compress)"
Check 'report context is gate' ($g.report.context -eq 'gate') "context=$($g.report.context)"
Check 'kind compile_error' ($g.report.dialog_kind -eq 'compile_error') "kind=$($g.report.dialog_kind)"
Check 'compiler text reported' ("$($g.report.dialog_text)" -match 'Sub or Function not defined') "text=$($g.report.dialog_text)"
Check 'Compile returned well before the parent would act' ($g.executeMs -lt $PARENT_DELAY_MS) "executeMs=$($g.executeMs)"
Check 'companion still uncompiled (Enabled True)' ($g.enabledAfter -eq $true) "enabledAfter=$($g.enabledAfter)"
Check 'design mode, not break' ($c.gate_bad_payload.modeAfterReturn -eq 2) "mode=$($c.gate_bad_payload.modeAfterReturn)"
Check 'observer joined' ($g.joined -eq $true) "joined=$($g.joined)"

"case 2: gate, clean payload"
$g = $c.gate_clean_payload.gate
Check 'no dialog' ((@($c.gate_clean_payload.dialogs).Count -eq 0) -and ($g.report.wedged -eq $false)) "wedged=$($g.report.wedged)"
Check 'compiled (Enabled False)' ($g.enabledAfter -eq $false) "enabledAfter=$($g.enabledAfter)"
Check 'payload answers' ($c.gate_clean_payload.invoke.value -eq '42') "invoke=$($c.gate_clean_payload.invoke | ConvertTo-Json -Compress)"

"case 3: gate, clean payload, host with an unrelated broken module"
$g = $c.gate_clean_payload_legacy_host.gate
Check 'no dialog' ((@($c.gate_clean_payload_legacy_host.dialogs).Count -eq 0) -and ($g.report.wedged -eq $false)) "wedged=$($g.report.wedged)"
Check 'compiled (Enabled False)' ($g.enabledAfter -eq $false) "enabledAfter=$($g.enabledAfter)"
Check 'payload answers' ($c.gate_clean_payload_legacy_host.invoke.value -eq '42') "invoke=$($c.gate_clean_payload_legacy_host.invoke | ConvertTo-Json -Compress)"

"case 4: gate, payload naming broken host code"
$g = $c.gate_payload_naming_broken_host_code.gate; $d = @($c.gate_payload_naming_broken_host_code.dialogs)
Check 'observer closed the dialog' ($g.report.dismiss_outcome -eq 'dismissed' -and $g.report.dismissed_count -eq 1 -and ($d.Count -eq 0 -or ($d.Count -eq 1 -and $d[0].closedBeforeParent -eq $true))) "outcome=$($g.report.dismiss_outcome) dialogs=$($d | ConvertTo-Json -Compress)"
Check 'design mode, not break' ($c.gate_payload_naming_broken_host_code.modeAfterReturn -eq 2 -and ($d.Count -eq 0 -or "$($d[0].modeAfter)" -notmatch '"needs_recovery"\s*:\s*true')) "mode=$($c.gate_payload_naming_broken_host_code.modeAfterReturn) modeAfter=$($d[0].modeAfter)"
Check 'companion still uncompiled (Enabled True)' ($g.enabledAfter -eq $true) "enabledAfter=$($g.enabledAfter)"

"case 5: compile error while RUNNING, payload observer with auto-dismiss on"
$o = $c.running_compile_error.observer; $d = @($c.running_compile_error.dialogs)
Check 'observer saw it' ($o.report.wedged -eq $true) "wedged=$($o.report.wedged)"
Check 'kind compile_error' ($o.report.dialog_kind -eq 'compile_error') "kind=$($o.report.dialog_kind)"
Check 'context is payload' ($o.report.context -eq 'payload') "context=$($o.report.context)"
Check 'declined, not dismissed' ($o.report.dismiss_outcome -eq 'declined_unsafe' -and $o.report.dismissed_count -eq 0) "outcome=$($o.report.dismiss_outcome) count=$($o.report.dismissed_count)"
Check 'left open for the parent' ($d.Count -eq 1 -and $d[0].closedBeforeParent -eq $false) "dialogs=$($d | ConvertTo-Json -Compress)"

""
"result JSON: $rf"
if ($fails) { "$fails check(s) FAILED"; exit 1 } else { "all checks passed"; exit 0 }

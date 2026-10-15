<#
.SYNOPSIS
    Integration probe for the install / uninstall progress dialog: its steps,
    Cancel, the Restore / Keep ending, and the reopen after install.

.DESCRIPTION
    The unit suite (InstallFlowTests) judges the DECISIONS -- which steps, when a
    restore is offered, which files an uninstall removes. It cannot judge the
    dialog, a real install, or a restore, because each needs a window, a live
    Access and the real install folder. This probe runs the worker's
    install_addin and uninstall jobs for real and drives the dialog from outside:
    it reads the dialog's labels and buttons and clicks them by posting the same
    WM_COMMAND a mouse click produces. Nothing is left for a person to answer.

    THE INSTALL SCENARIOS USE THE REAL INSTALL FOLDER, because the installer
    cannot be pointed anywhere else: it installs to the saved install folder and
    takes no destination. So they replace the installed add-in with builds of
    THIS checkout, and the last install scenario leaves this checkout's build
    installed. To tell "the previous version" from "the new one" in the restore
    scenarios, one source is a copy of the build carrying a VcsProbeMarker NTFS
    stream: the same file, told apart (see Get-Marker for why a stream).

    THE UNINSTALL SCENARIOS NEVER TOUCH THE INSTALLATION: the job removes the file
    its request names, so they target a copy in the probe's own scratch folder,
    with stand-in worker files beside it.

    No Access may be running: the install replaces a file an open Access would
    hold, and the probe would be measuring that instead.

.PARAMETER WorkerPath
    The worker to run. Defaults to the build output beside this script.

.PARAMETER AddInSource
    The built add-in to install from. Defaults to the checkout's
    "Version Control.accda".

.PARAMETER AccessPath
    MSACCESS.EXE, for the reopen scenario. Defaults to the App Paths entry.

.PARAMETER ScratchRoot
    Where the probe's folder is created. Defaults to the checkout's scratch
    folder (gitignored) -- never %TEMP%, which Access does not trust.

.PARAMETER Scenarios
    Which scenarios to run, by number. Defaults to all of them, in order; the
    restore scenarios depend on what the earlier ones installed.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\Invoke-InstallDialogProbe.ps1

.NOTES
    Exit codes: 0 all assertions passed, 1 an assertion failed, 2 preconditions
    not met (worker or add-in missing, Access running, compiled install).
#>
[CmdletBinding()]
param(
    [string]   $WorkerPath,
    [string]   $AddInSource,
    [string]   $AccessPath,
    [string]   $ScratchRoot,
    [int[]]    $Scenarios = @(1, 2, 3, 4, 5, 6, 10, 11, 7, 8, 9),
    [int]      $JobTimeoutSeconds = 240
)

$ErrorActionPreference = 'Stop'
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
if (-not $WorkerPath)  { $WorkerPath  = Join-Path $scriptDir '..\Build\MSAccessVCSWorker_win64.exe' }
if (-not $AddInSource) { $AddInSource = Join-Path $scriptDir '..\..\Version Control.accda' }
if (-not $ScratchRoot) { $ScratchRoot = Join-Path $scriptDir '..\..\scratch' }
if (-not $AccessPath) {
    $AccessPath = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\MSACCESS.EXE' -ErrorAction SilentlyContinue).'(default)'
}

$script:failed = 0
function Write-Result([string]$Name, [bool]$Passed, [string]$Detail) {
    $tag = if ($Passed) { 'PASS' } else { 'FAIL' }
    if (-not $Passed) { $script:failed++ }
    Write-Host ("{0}  {1}{2}" -f $tag, $Name, $(if ($Detail) { " -- $Detail" } else { '' }))
}

Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
public static class DialogDriver {
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern IntPtr FindWindowW(string cls, string title);
    [DllImport("user32.dll")] public static extern IntPtr GetDlgItem(IntPtr h, int id);
    [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] public static extern bool IsWindowEnabled(IntPtr h);
    [DllImport("user32.dll")] public static extern int GetWindowLongW(IntPtr h, int idx);
    [DllImport("user32.dll")] public static extern bool PostMessageW(IntPtr h, uint msg, IntPtr w, IntPtr l);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetWindowTextW(IntPtr h, StringBuilder sb, int n);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetClassNameW(IntPtr h, StringBuilder sb, int n);
    delegate bool EnumProc(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr p, EnumProc f, IntPtr l);
    // The dialog's statics, in creation order: heading, step label, caption.
    public static string[] StaticTexts(IntPtr dlg) {
        var list = new List<string>();
        EnumChildWindows(dlg, (h, l) => {
            var c = new StringBuilder(64); GetClassNameW(h, c, 64);
            if (string.Equals(c.ToString(), "Static", StringComparison.OrdinalIgnoreCase)) {
                var t = new StringBuilder(2048); GetWindowTextW(h, t, 2048); list.Add(t.ToString());
            }
            return true;
        }, IntPtr.Zero);
        return list.ToArray();
    }
    // Exactly what a mouse click on an owner-drawn button sends its parent.
    public static void Click(IntPtr dlg, int id) {
        PostMessageW(dlg, 0x111, (IntPtr)(id & 0xFFFF), GetDlgItem(dlg, id));
    }
    [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc f, IntPtr l);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    // Every top-level window of one process -- class, title, visible -- and, for a
    // dialog, the text of its children: what a hidden Access is showing nobody.
    public static string DumpProcessWindows(uint want) {
        var sb = new StringBuilder();
        EnumWindows((h, l) => {
            uint p; GetWindowThreadProcessId(h, out p);
            if (p == want) {
                var c = new StringBuilder(128); GetClassNameW(h, c, 128);
                var t = new StringBuilder(512); GetWindowTextW(h, t, 512);
                sb.AppendFormat("    [{0}] '{1}' visible={2}\n", c, t, IsWindowVisible(h));
                if (c.ToString() == "#32770" || c.ToString().StartsWith("Net") ) {
                    EnumChildWindows(h, (ch, cl) => {
                        var ct = new StringBuilder(1024); GetWindowTextW(ch, ct, 1024);
                        if (ct.Length > 0) sb.AppendFormat("        child: '{0}'\n", ct);
                        return true;
                    }, IntPtr.Zero);
                }
            }
            return true;
        }, IntPtr.Zero);
        return sb.ToString();
    }
    public static bool Visible(IntPtr dlg, int id) { var b = GetDlgItem(dlg, id); return b != IntPtr.Zero && IsWindowVisible(b); }
    public static bool Enabled(IntPtr dlg, int id) { var b = GetDlgItem(dlg, id); return b != IntPtr.Zero && IsWindowEnabled(b); }
}
'@

$ID_CANCEL = 1001; $ID_CLOSE = 1002; $ID_RESTORE = 1003; $ID_KEEP = 1004
$WS_EX_TOPMOST = 0x8; $WS_EX_NOACTIVATE = 0x8000000

# ---------------------------------------------------------------------------
# Preconditions.
# ---------------------------------------------------------------------------
foreach ($p in @($WorkerPath, $AddInSource)) {
    if (-not (Test-Path $p)) { Write-Result 'Prerequisite' $false "not found: $p"; exit 2 }
}
$WorkerPath = (Resolve-Path $WorkerPath).Path
$AddInSource = (Resolve-Path $AddInSource).Path
if (Get-Process MSACCESS -ErrorAction SilentlyContinue) {
    Write-Result 'NoAccessRunning' $false 'close every Microsoft Access window first'
    exit 2
}
$settings = Get-ItemProperty 'HKCU:\Software\VB and VBA Program Settings\MSAccessVCS\Install' -ErrorAction SilentlyContinue
if ($settings -and $settings.'Compile accde' -and [int]$settings.'Compile accde' -ne 0) {
    Write-Result 'NotCompiledInstall' $false 'the install is set to .accde; restore is not offered there by design'
    exit 2
}
$installFolder = if ($settings -and $settings.'Install Folder') { $settings.'Install Folder' } else { Join-Path $env:APPDATA 'MSAccessVCS' }
$installed = Join-Path $installFolder 'Version Control.accda'
$backup = Join-Path $installFolder 'backup\Version Control.accda'

$scratch = Join-Path $ScratchRoot ('probes\installdialog-' + [Guid]::NewGuid().ToString('N').Substring(0, 8))
New-Item -ItemType Directory -Path $scratch -Force | Out-Null
$scratch = (Resolve-Path $scratch).Path

# Which version a file is: the value of its VcsProbeMarker NTFS stream, '' for
# this checkout's build (no stream), $null when the file is missing.
#
# A STREAM, NOT A DATABASE PROPERTY OR A HASH. A hash fails because Access may
# write to a database merely by opening it, so the installer's copy need not be
# byte-identical to its source. A database property fails because the DAO
# engine PowerShell can create refuses this add-in's format ("requires a newer
# version"). The stream works because every copy on the install path --
# the installer's and the backup's -- is Scripting.FileSystemObject.CopyFile,
# which was measured carrying the stream across two copies, and dropping it
# when an unmarked file is copied over a marked one.
function Get-Marker([string]$path) {
    if (-not (Test-Path -LiteralPath $path)) { return $null }
    $value = Get-Content -LiteralPath $path -Stream VcsProbeMarker -ErrorAction SilentlyContinue
    if ($value) { return [string]$value }
    return ''
}

function Get-WrittenAt([string]$path) {
    if (-not (Test-Path -LiteralPath $path)) { return $null }
    return (Get-Item -LiteralPath $path).LastWriteTimeUtc
}

# A copy of the build carrying a marker stream: the same file, told apart.
function New-MarkedCopy([string]$source, [string]$folder) {
    New-Item -ItemType Directory -Path $folder -Force | Out-Null
    $target = Join-Path $folder 'Version Control.accda'
    Copy-Item -LiteralPath $source -Destination $target -Force
    Set-Content -LiteralPath $target -Stream VcsProbeMarker -Value ([Guid]::NewGuid().ToString())
    return $target
}

# ---------------------------------------------------------------------------
# Run one job and drive its dialog.
#
# $Plan: CancelAtStep (a "Step n of" prefix to click Cancel at), Choices (in
# order, for each Restore/Keep ending: 'restore' or 'keep'; every other ending
# is Closed).
# ---------------------------------------------------------------------------
function Invoke-Job([string]$name, [hashtable]$fields, [hashtable]$plan, [switch]$PreCancel) {
    $res = Join-Path $scratch "$name.result"
    $req = Join-Path $scratch "$name.request.json"
    $fields['result_file'] = $res
    ($fields | ConvertTo-Json -Compress) | Set-Content -LiteralPath $req -Encoding UTF8
    if ($PreCancel) { Set-Content -LiteralPath "$res.cancel" -Value 'cancel' -Encoding ASCII }

    $t = [pscustomobject]@{
        DialogSeen = $false; Topmost = $null; NoActivate = $null; Labels = New-Object System.Collections.ArrayList
        CancelClicked = $false; CancelEnabledAfter = $null; Endings = New-Object System.Collections.ArrayList
        TimedOut = $false; Envelope = ''; Seconds = 0; Dump = ''; ClosedWhileRestoring = $false }
    $busySince = $null

    $sw = [Diagnostics.Stopwatch]::StartNew()
    $proc = Start-Process -FilePath $WorkerPath -ArgumentList @('--job', "`"$req`"") -PassThru -WindowStyle Hidden
    $choice = 0
    $lastEnding = ''
    while (-not $proc.HasExited) {
        if ($sw.Elapsed.TotalSeconds -gt $JobTimeoutSeconds) {
            $t.TimedOut = $true
            try { $proc.Kill() } catch { }
            # And the hidden Access instances it drove, which would otherwise hold
            # files the next scenario needs. Only automation-started ones.
            Get-CimInstance Win32_Process -Filter "Name='MSACCESS.EXE'" |
                Where-Object { $_.CommandLine -match '-Embedding' } |
                ForEach-Object { try { Stop-Process -Id $_.ProcessId -Force } catch { } }
            break
        }
        # [NullString]::Value, NOT $null: PowerShell passes $null to a string
        # parameter as "", and a window titled "" matches nothing -- the first
        # live run found no dialog at all because of exactly this.
        $dlg = [DialogDriver]::FindWindowW('MSAccessVCSProgress', [NullString]::Value)
        if ($dlg -ne [IntPtr]::Zero) {
            if (-not $t.DialogSeen) {
                $t.DialogSeen = $true
                $ex = [DialogDriver]::GetWindowLongW($dlg, -20)
                $t.Topmost = (($ex -band $WS_EX_TOPMOST) -ne 0)
                $t.NoActivate = (($ex -band $WS_EX_NOACTIVATE) -ne 0)
            }
            $texts = [DialogDriver]::StaticTexts($dlg)
            $label = if ($texts.Count -gt 1) { $texts[1] } else { '' }
            $caption = if ($texts.Count -gt 2) { $texts[2] } else { '' }
            if ($label -and -not $t.Labels.Contains($label)) { [void]$t.Labels.Add($label) }

            # A RESTORE THAT RUNS LONG: record what every Access is showing. The
            # restore's Access is hidden, so a dialog it raises is seen by nobody.
            if ($caption -like 'Restoring*') {
                if (-not $busySince) { $busySince = [Diagnostics.Stopwatch]::StartNew() }
                # The taskbar's X DURING a restore: abandon it.
                if ($plan.CloseWhileRestoring -and -not $t.ClosedWhileRestoring -and $busySince.Elapsed.TotalSeconds -gt 2) {
                    [void][DialogDriver]::PostMessageW($dlg, 0x10, [IntPtr]::Zero, [IntPtr]::Zero)
                    $t.ClosedWhileRestoring = $true
                }
                if (-not $t.Dump -and $busySince.Elapsed.TotalSeconds -gt 45) {
                    $dump = New-Object System.Text.StringBuilder
                    foreach ($ap in (Get-CimInstance Win32_Process -Filter "Name='MSACCESS.EXE'")) {
                        [void]$dump.AppendLine("  MSACCESS pid $($ap.ProcessId): $($ap.CommandLine)")
                        [void]$dump.Append([DialogDriver]::DumpProcessWindows([uint32]$ap.ProcessId))
                    }
                    $t.Dump = $dump.ToString()
                }
            } else { $busySince = $null }

            if ($plan.CancelAtStep -and -not $t.CancelClicked -and $label -like "$($plan.CancelAtStep)*") {
                # CloseInsteadOfCancel: what the taskbar's X sends, which while a
                # step runs must act as Cancel.
                if ($plan.CloseInsteadOfCancel) { [void][DialogDriver]::PostMessageW($dlg, 0x10, [IntPtr]::Zero, [IntPtr]::Zero) }
                else { [DialogDriver]::Click($dlg, $ID_CANCEL) }
                $t.CancelClicked = $true
                Start-Sleep -Milliseconds 300
                $t.CancelEnabledAfter = [DialogDriver]::Enabled($dlg, $ID_CANCEL)
                # A second click must change nothing.
                [DialogDriver]::Click($dlg, $ID_CANCEL)
            }

            $closeVis = [DialogDriver]::Visible($dlg, $ID_CLOSE)
            $restoreVis = [DialogDriver]::Visible($dlg, $ID_RESTORE)
            $keepVis = [DialogDriver]::Visible($dlg, $ID_KEEP)
            if (($label -eq 'Done' -or $label -eq 'Stopped') -and ($closeVis -or $restoreVis)) {
                $key = "$label|$caption"
                if ($key -ne $lastEnding) {
                    $lastEnding = $key
                    [void]$t.Endings.Add([pscustomobject]@{ Label = $label; Caption = $caption
                        Close = $closeVis; Restore = $restoreVis; Keep = $keepVis })
                    Start-Sleep -Milliseconds 400
                    if ($plan.CloseAtEnding) {
                        # The taskbar's X at an ending: the harmless choice.
                        [void][DialogDriver]::PostMessageW($dlg, 0x10, [IntPtr]::Zero, [IntPtr]::Zero)
                    } elseif ($restoreVis) {
                        if ($plan.BeforeChoice) { & $plan.BeforeChoice }
                        $pick = if ($plan.Choices -and $choice -lt $plan.Choices.Count) { $plan.Choices[$choice] } else { 'keep' }
                        $choice++
                        if ($pick -eq 'restore') { [DialogDriver]::Click($dlg, $ID_RESTORE) } else { [DialogDriver]::Click($dlg, $ID_KEEP) }
                    } else {
                        [DialogDriver]::Click($dlg, $ID_CLOSE)
                    }
                }
            }
        }
        Start-Sleep -Milliseconds 150
    }
    $t.Seconds = [int]$sw.Elapsed.TotalSeconds
    if (Test-Path "$res.done") { $t.Envelope = (Get-Content -LiteralPath "$res.done" -Raw).Trim() }
    return $t
}

function Install-Fields([string]$source, [bool]$openAfter, [bool]$unattended) {
    return @{ job_type = 'install_addin'; payload = $source; verify_path = $installed
              open_after_install = $openAfter; unattended = $unattended; hwnd = 0; launch_pid = 0
              access_path = $AccessPath; status_file = (Join-Path $scratch 'install-status.json'); phase_started = '' }
}

function Show-Transcript($t) {
    Write-Host ("      dialog={0} topmost={1} noactivate={2} labels=[{3}] {4}s" -f $t.DialogSeen, $t.Topmost, $t.NoActivate, ($t.Labels -join ' | '), $t.Seconds)
    foreach ($e in $t.Endings) {
        Write-Host ("      ending {0}: close={1} restore={2} keep={3} :: {4}" -f $e.Label, $e.Close, $e.Restore, $e.Keep, ($e.Caption -replace '\s+', ' '))
    }
    if ($t.Envelope) { Write-Host "      envelope: $($t.Envelope)" }
    if ($t.TimedOut) { Write-Host "      TIMED OUT after $($t.Seconds)s -- the worker was ended" }
    if ($t.Dump) { Write-Host "      ACCESS WINDOWS while the restore ran long:"; Write-Host $t.Dump }
}

$markedA = New-MarkedCopy $AddInSource (Join-Path $scratch 'marked-a')
$markA = Get-Marker $markedA
Write-Result 'BuildIsUnmarked' ((Get-Marker $AddInSource) -eq '') 'this build carries no marker'
Write-Result 'MarkedCopyIsMarked' ([bool]$markA) 'the restore scenarios need two distinguishable versions'

try {
    # 1. UNATTENDED: no dialog at all; the marked copy is installed.
    if ($Scenarios -contains 1) {
        Write-Host "`n[1] unattended install (marked copy)"
        $t = Invoke-Job 's1' (Install-Fields $markedA $false $true) @{}
        Show-Transcript $t
        Write-Result 'S1_NoDialog' (-not $t.DialogSeen)
        Write-Result 'S1_Installed' ($t.Envelope -match '"installed"\s*:\s*true')
        Write-Result 'S1_InstalledIsMarked' ((Get-Marker $installed) -eq $markA)
    }

    # 2. ATTENDED: the dialog, in front and never taking focus; completes; the
    #    previous version (marked) is kept as the backup.
    if ($Scenarios -contains 2) {
        Write-Host "`n[2] attended install (this build)"
        $before = Get-Marker $installed
        $t = Invoke-Job 's2' (Install-Fields $AddInSource $false $false) @{}
        Show-Transcript $t
        Write-Result 'S2_DialogShown' $t.DialogSeen
        Write-Result 'S2_Topmost' ([bool]$t.Topmost)
        Write-Result 'S2_NotActivatable' ([bool]$t.NoActivate)
        Write-Result 'S2_EndedDoneWithClose' (($t.Endings.Count -ge 1) -and $t.Endings[0].Label -eq 'Done' -and $t.Endings[0].Close -and -not $t.Endings[0].Restore)
        Write-Result 'S2_Installed' ($t.Envelope -match '"installed"\s*:\s*true')
        Write-Result 'S2_InstalledIsThisBuild' ((Get-Marker $installed) -eq '')
        Write-Result 'S2_BackupIsThePrevious' ((Get-Marker $backup) -eq $before) $backup
    }

    # 3. CANCEL BEFORE INSTALLING (marker already there): nothing installed, no
    #    restore offered, just Close.
    if ($Scenarios -contains 3) {
        Write-Host "`n[3] cancelled before installing"
        $before = Get-WrittenAt $installed
        $t = Invoke-Job 's3' (Install-Fields $markedA $false $false) @{} -PreCancel
        Show-Transcript $t
        $e = if ($t.Endings.Count) { $t.Endings[0] } else { $null }
        Write-Result 'S3_EndedStoppedCloseOnly' ($e -and $e.Label -eq 'Stopped' -and $e.Close -and -not $e.Restore)
        Write-Result 'S3_SaysNothingInstalled' ($e -and $e.Caption -match 'nothing was installed')
        Write-Result 'S3_InstallationUnchanged' ((Get-WrittenAt $installed) -eq $before) 'the installed file was not written'
        Write-Result 'S3_EnvelopeCancelled' ($t.Envelope -match '"phase"\s*:\s*"cancelled"')
    }

    # 4. CANCEL DURING THE INSTALL, then RESTORE: the install step finishes, the
    #    ending offers Restore / Keep, and Restore puts the previous version back
    #    by running its own installer.
    if ($Scenarios -contains 4) {
        Write-Host "`n[4] cancel during install, then Restore"
        $before = Get-Marker $installed
        $t = Invoke-Job 's4' (Install-Fields $markedA $false $false) @{ CancelAtStep = 'Step 2 of'; Choices = @('restore') }
        Show-Transcript $t
        Write-Result 'S4_CancelClicked' $t.CancelClicked
        Write-Result 'S4_CancelStaysDown' ($t.CancelClicked -and $t.CancelEnabledAfter -eq $false) 'disabled after one click'
        $offer = $t.Endings | Where-Object { $_.Restore -and $_.Keep } | Select-Object -First 1
        Write-Result 'S4_RestoreOffered' ([bool]$offer)
        $last = if ($t.Endings.Count) { $t.Endings[$t.Endings.Count - 1] } else { $null }
        Write-Result 'S4_RestoreReported' ($last -and $last.Caption -match 'previous version was restored')
        Write-Result 'S4_PreviousIsBack' ((Get-Marker $installed) -eq $before) 'the installed version is the one there before'
    }

    # 5. CANCEL DURING THE INSTALL, then KEEP: the new version stays.
    if ($Scenarios -contains 5) {
        Write-Host "`n[5] cancel during install, then Keep"
        $t = Invoke-Job 's5' (Install-Fields $markedA $false $false) @{ CancelAtStep = 'Step 2 of'; Choices = @('keep') }
        Show-Transcript $t
        Write-Result 'S5_RestoreOffered' ([bool]($t.Endings | Where-Object { $_.Restore }))
        Write-Result 'S5_NewVersionKept' ((Get-Marker $installed) -eq $markA)
    }

    # 6. AN INSTALL THAT FAILS AFTER STARTING: the installed file is held open
    #    (readable, so the backup copies; not deletable, so the installer fails).
    #    Restore is offered on an ERROR too. The hold is then RELEASED -- the user
    #    closing whatever held it -- and Restore is chosen, which must bring the
    #    previous version back.
    if ($Scenarios -contains 6) {
        Write-Host "`n[6] install fails after starting, then Restore"
        $before = Get-Marker $installed
        $script:hold = [IO.File]::Open($installed, 'Open', 'Read', 'Read')
        try {
            $t = Invoke-Job 's6' (Install-Fields $AddInSource $false $false) @{
                Choices = @('restore'); BeforeChoice = { if ($script:hold) { $script:hold.Dispose(); $script:hold = $null } } }
        } finally { if ($script:hold) { $script:hold.Dispose(); $script:hold = $null } }
        Show-Transcript $t
        $e = if ($t.Endings.Count) { $t.Endings[0] } else { $null }
        Write-Result 'S6_EndedStopped' ($e -and $e.Label -eq 'Stopped')
        Write-Result 'S6_RestoreOfferedOnError' ($e -and $e.Restore -and $e.Keep)
        $last = if ($t.Endings.Count) { $t.Endings[$t.Endings.Count - 1] } else { $null }
        Write-Result 'S6_RestoreReported' ($last -and $last.Caption -match 'previous version was restored')
        Write-Result 'S6_PreviousIsBack' ((Get-Marker $installed) -eq $before)
        Write-Result 'S6_EnvelopeInstallFailed' ($t.Envelope -match '"phase"\s*:\s*"install"')
        Write-Result 'S6_FinishedInTime' (-not $t.TimedOut) "$($t.Seconds)s"
    }

    # 10. THE TASKBAR'S X: while a step runs it acts as Cancel (the window stays,
    #     Cancel goes down); at the ending it takes the harmless choice -- Keep --
    #     and only then does the job close the window and end.
    if ($Scenarios -contains 10) {
        Write-Host "`n[10] window closed from the taskbar"
        $t = Invoke-Job 's10' (Install-Fields $AddInSource $false $false) @{
            CancelAtStep = 'Step 2 of'; CloseInsteadOfCancel = $true; CloseAtEnding = $true }
        Show-Transcript $t
        Write-Result 'S10_CloseActedAsCancel' ($t.CancelClicked -and $t.CancelEnabledAfter -eq $false) 'Cancel went down'
        Write-Result 'S10_EndingStillShown' ([bool]($t.Endings | Where-Object { $_.Restore -and $_.Keep }))
        Write-Result 'S10_CloseAtEndingKept' ((Get-Marker $installed) -eq '') 'the new version stayed'
        Write-Result 'S10_JobEnded' (-not $t.TimedOut) "$($t.Seconds)s"
    }

    # 11. ABANDON A RESTORE: the taskbar's X while a restore runs ends the
    #     restore's hidden Access and says so, rather than leaving Task Manager as
    #     the only way out. The installation is then unknown; [7] reinstalls.
    if ($Scenarios -contains 11) {
        Write-Host "`n[11] restore abandoned from the taskbar"
        $t = Invoke-Job 's11' (Install-Fields $markedA $false $false) @{
            CancelAtStep = 'Step 2 of'; Choices = @('restore'); CloseWhileRestoring = $true }
        Show-Transcript $t
        Write-Result 'S11_ClosedWhileRestoring' $t.ClosedWhileRestoring
        $last = if ($t.Endings.Count) { $t.Endings[$t.Endings.Count - 1] } else { $null }
        Write-Result 'S11_ReportsAbandoned' ($last -and $last.Caption -match 'abandoned')
        Write-Result 'S11_NoHiddenAccessLeft' (-not (Get-CimInstance Win32_Process -Filter "Name='MSACCESS.EXE'" | Where-Object { $_.CommandLine -match '-Embedding' }))
        Write-Result 'S11_JobEnded' (-not $t.TimedOut) "$($t.Seconds)s"
    }

    # 7. OPEN AFTER INSTALL: the reopen step appears, Access opens the installed
    #    add-in with /cmd INSTALLED and closes itself; the job then completes.
    #    Leaves this checkout's build installed.
    if ($Scenarios -contains 7) {
        Write-Host "`n[7] install, then open the installed add-in"
        $t = Invoke-Job 's7' (Install-Fields $AddInSource $true $false) @{}
        Show-Transcript $t
        Write-Result 'S7_OpenStepShown' ([bool]($t.Labels | Where-Object { $_ -like 'Step 4 of 4' }))
        Write-Result 'S7_EndedDone' ($t.Endings.Count -ge 1 -and $t.Endings[0].Label -eq 'Done')
        Write-Result 'S7_NoAccessLeft' (-not (Get-Process MSACCESS -ErrorAction SilentlyContinue))
        Write-Result 'S7_InstalledIsThisBuild' ((Get-Marker $installed) -eq '')
    }

    # 8. UNINSTALL, on a copy in scratch: the add-in and the worker files beside
    #    it are removed, and the dialog says so.
    $uFolder = Join-Path $scratch 'uninstall'
    function New-UninstallTarget {
        New-Item -ItemType Directory -Path $uFolder -Force | Out-Null
        Copy-Item -LiteralPath $AddInSource -Destination (Join-Path $uFolder 'Version Control.accda') -Force
        foreach ($w in 'MSAccessVCSWorker_win32.exe', 'MSAccessVCSWorker_win64.exe') {
            Set-Content -LiteralPath (Join-Path $uFolder $w) -Value 'stand-in' -Encoding ASCII
        }
    }
    function Uninstall-Fields { @{ job_type = 'uninstall'; payload = (Join-Path $uFolder 'Version Control.accda'); hwnd = 0; notify = $true } }
    if ($Scenarios -contains 8) {
        Write-Host "`n[8] uninstall (scratch copy)"
        New-UninstallTarget
        $t = Invoke-Job 's8' (Uninstall-Fields) @{}
        Show-Transcript $t
        Write-Result 'S8_DialogShown' $t.DialogSeen
        Write-Result 'S8_EndedDone' ($t.Endings.Count -ge 1 -and $t.Endings[0].Label -eq 'Done' -and -not $t.Endings[0].Restore)
        Write-Result 'S8_AddInRemoved' (-not (Test-Path (Join-Path $uFolder 'Version Control.accda')))
        Write-Result 'S8_WorkersRemoved' (-not (Test-Path (Join-Path $uFolder 'MSAccessVCSWorker_win64.exe')) -and -not (Test-Path (Join-Path $uFolder 'MSAccessVCSWorker_win32.exe')))
    }

    # 9. UNINSTALL CANCELLED before anything is removed.
    if ($Scenarios -contains 9) {
        Write-Host "`n[9] uninstall cancelled"
        New-UninstallTarget
        $t = Invoke-Job 's9' (Uninstall-Fields) @{} -PreCancel
        Show-Transcript $t
        $e = if ($t.Endings.Count) { $t.Endings[0] } else { $null }
        Write-Result 'S9_EndedStopped' ($e -and $e.Label -eq 'Stopped' -and $e.Close)
        Write-Result 'S9_SaysNothingRemoved' ($e -and $e.Caption -match 'nothing was removed')
        Write-Result 'S9_NothingRemoved' ((Test-Path (Join-Path $uFolder 'Version Control.accda')) -and (Test-Path (Join-Path $uFolder 'MSAccessVCSWorker_win64.exe')))
    }
}
catch {
    Write-Result 'ProbeCompleted' $false $_.Exception.Message
}
finally {
    Get-Process MSACCESS -ErrorAction SilentlyContinue | ForEach-Object { try { $_.Kill() } catch { } }
    Write-Host ''
    $finalMark = Get-Marker $installed
    Write-Host ("installed now: {0} ({1})" -f $installed, $(if ($finalMark -eq '') { 'this checkout''s build' } elseif ($finalMark) { 'the MARKED copy -- reinstall this build' } else { 'missing or unreadable' }))
    Remove-Item -LiteralPath $scratch -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host ''
if ($script:failed -eq 0) { Write-Host 'All assertions passed.'; exit 0 }
Write-Host ("$script:failed assertion(s) failed.")
exit 1

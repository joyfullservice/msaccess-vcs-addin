<#
    Invoke-SaveVbaProjectProbe.ps1

    The save-VBA-project job against a live Access instance: dirty a module, run
    the job, and prove the change was actually written to the database.

    WHY A PROBE AND NOT A UNIT TEST
    --------------------------------
    The worker's own suite asserts whether and where to save -- the request
    checks, the project-matching rule, the envelope shape. None of that can show
    that a save HAPPENS, because that needs a live Access session holding a
    genuinely dirty project, and asserting it against a double would only prove
    the double agrees with whatever it was told.

    WHY THE JOB'S OWN VERDICT IS NOT THE EVIDENCE
    ----------------------------------------------
    The job reports "saved" by reading the project's Saved property after running
    the VBE Save command. But the reason this job exists at all is that the same
    command REPORTS SUCCESS AND SAVES NOTHING when run from inside the VBA stack
    being saved. A probe that trusted an in-process reading would be repeating the
    mistake the design is built around. So the evidence here is what survives the
    Access process ending: the module's source is hashed, Access is closed
    completely, the database is reopened, and the source is hashed again.

    THE NEGATIVE CONTROL IS NOT OPTIONAL
    -------------------------------------
    Before asserting that a saved edit persists, this dirties a module and
    reopens WITHOUT saving, proving the edit is lost. Without that, "the hash
    changed after saving" is equally consistent with "the hash changes on any
    reopen", and the probe would pass while measuring nothing.

    WHAT IT DOES NOT ASSERT, AND WHY
    ---------------------------------
    MSysObjects.DateUpdate for the module. Measured: it does NOT move when the
    VBA project is saved -- it stayed unchanged across a save that provably
    persisted. The VBA project is stored as a unit under MSysAccessStorage, and
    MSysObjects' row for a module records something else. It is read and printed
    for information only, so that nobody adds it later as an assertion and gets a
    false negative on a save that worked.

    IT CREATES ITS OWN FIXTURE AND DELETES IT
    ------------------------------------------
    A new empty database with one module added, in a folder of its own under
    the checkout's scratch folder (-ScratchRoot). Never the temp folder: Access
    does not trust it, whatever Trusted Locations say. No file belonging to
    anyone else is opened, dirtied or saved, and the folder is removed in a
    finally block. A probe that modified a real database would be a liability
    rather than a test.

    EXIT CODES
    ----------
      0  every assertion passed
      1  an assertion failed
      2  preconditions unmet -- the worker or Access is unavailable, or the
         fixture could not be built. Distinct from 1 on purpose: "it did not run"
         and "it ran and the job is broken" call for different responses.
#>
[CmdletBinding()]
param(
    [string] $WorkerPath,
    [string] $ScratchRoot,
    [int]    $SettleMs = 1200
)

$ErrorActionPreference = 'Stop'

# Resolved here rather than in the param block: $PSScriptRoot is not reliably
# populated while parameter defaults are bound under "powershell -File <path>",
# and Join-Path then fails before the first line of the body runs.
if (-not $WorkerPath) {
    $scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
    $WorkerPath = Join-Path $scriptDir '..\Build\MSAccessVCSWorker_win64.exe'
}

$script:failed = 0

function Write-Result {
    param([string] $Name, [bool] $Passed, [string] $Detail)
    $tag = if ($Passed) { 'PASS' } else { 'FAIL' }
    if (-not $Passed) { $script:failed++ }
    Write-Host ("{0}  {1}{2}" -f $tag, $Name, $(if ($Detail) { " -- $Detail" } else { '' }))
}

function Stop-AccessPid([int]$accPid) {
    if ($accPid -le 0) { return }
    $deadline = (Get-Date).AddSeconds(20)
    while ((Get-Process -Id $accPid -ErrorAction SilentlyContinue) -and (Get-Date) -lt $deadline) {
        Start-Sleep -Milliseconds 200
    }
    Get-Process -Id $accPid -ErrorAction SilentlyContinue | ForEach-Object {
        try { Stop-Process -Id $_.Id -Force } catch { }
    }
}

function Get-AccessPid($accessApp) {
    $sig = '[DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr h, out int pid);'
    $t = Add-Type -MemberDefinition $sig -Name ('P' + [Guid]::NewGuid().ToString('N').Substring(0,8)) `
                  -Namespace SaveProbe -PassThru
    $thePid = 0
    [void]$t::GetWindowThreadProcessId([IntPtr]$accessApp.hWndAccessApp(), [ref]$thePid)
    return $thePid
}

function Get-ModuleHash([string]$text) {
    $sha = [Security.Cryptography.SHA256]::Create()
    return [BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($text))).Replace('-','')
}

if (-not (Test-Path $WorkerPath)) {
    Write-Result 'WorkerPresent' $false "not found: $WorkerPath"
    exit 2
}
$WorkerPath = (Resolve-Path $WorkerPath).Path

# The checkout's scratch folder (gitignored), never the temp folder.
if (-not $ScratchRoot) {
    $ScratchRoot = Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) '..\..\scratch'
}
$scratch = Join-Path $ScratchRoot ('probes\savevbaprobe-' + [Guid]::NewGuid().ToString('N').Substring(0,8))
New-Item -ItemType Directory -Path $scratch -Force | Out-Null
$scratch = (Resolve-Path $scratch).Path
$target     = Join-Path $scratch 'SaveProbeTarget.accdb'
$moduleName = 'modSaveProbe'

# Reads the three pieces of evidence from a FRESHLY OPENED database. Opening from
# scratch each time is the point: nothing can be answered from a cache belonging
# to the session that made the change.
function Get-Snapshot {
    $acc = $null
    $accPid = 0
    try {
        $acc = New-Object -ComObject Access.Application
        $acc.Visible = $false
        $acc.OpenCurrentDatabase($target)
        $accPid = Get-AccessPid $acc

        $proj = $null
        foreach ($p in $acc.VBE.VBProjects) {
            try { if ($p.FileName -and ($p.FileName -like "*SaveProbeTarget.accdb")) { $proj = $p; break } } catch { }
        }
        if (-not $proj) { throw "the fixture's VBA project could not be reached" }

        $cm = $proj.VBComponents($moduleName).CodeModule
        $text = if ($cm.CountOfLines -gt 0) { $cm.Lines(1, $cm.CountOfLines) } else { '' }

        $vbaUpdated = $null
        $modUpdated = $null
        try {
            $db = $acc.CurrentDb()
            $rs = $db.OpenRecordset("SELECT TOP 1 DateUpdate FROM MSysAccessStorage WHERE Name = '_VBA_PROJECT' ORDER BY DateUpdate DESC")
            if (-not $rs.EOF) { $vbaUpdated = $rs.Fields('DateUpdate').Value }
            $rs.Close()
            # -32761 is the module type. The commonly cited 5 returns nothing.
            $rs2 = $db.OpenRecordset("SELECT DateUpdate FROM MSysObjects WHERE Name = '$moduleName' AND Type = -32761")
            if (-not $rs2.EOF) { $modUpdated = $rs2.Fields('DateUpdate').Value }
            $rs2.Close()
        } catch { }

        return [pscustomobject]@{
            Lines      = $cm.CountOfLines
            Hash       = Get-ModuleHash $text
            VbaUpdated = $vbaUpdated
            ModUpdated = $modUpdated
        }
    }
    finally {
        if ($acc) { try { $acc.Quit(2) } catch { } }
        Stop-AccessPid $accPid
        Start-Sleep -Milliseconds $SettleMs
    }
}

# Dirties the module, optionally runs the save job, and always quits with
# acSaveNo -- letting Access save on the way out would make every run pass.
function Invoke-Cycle([bool]$save, [string]$marker) {
    $acc = $null
    $accPid = 0
    $envelope = ''
    try {
        $acc = New-Object -ComObject Access.Application
        $acc.Visible = $false
        $acc.OpenCurrentDatabase($target)
        $accPid = Get-AccessPid $acc
        $hwnd = $acc.hWndAccessApp()

        $proj = $null
        foreach ($p in $acc.VBE.VBProjects) {
            try { if ($p.FileName -and ($p.FileName -like "*SaveProbeTarget.accdb")) { $proj = $p; break } } catch { }
        }
        if (-not $proj) { throw "the fixture's VBA project could not be reached" }

        $proj.VBComponents($moduleName).CodeModule.InsertLines(1, "' $marker")
        if ($proj.Saved) { throw "the project did not read as dirty after an edit" }

        if ($save) {
            $resultFile = Join-Path $scratch ('r' + [Guid]::NewGuid().ToString('N').Substring(0,6) + '.result')
            New-Item -ItemType File -Path $resultFile -Force | Out-Null
            $req = Join-Path $scratch ([Guid]::NewGuid().ToString('N').Substring(0,8) + '.json')
            # .Replace(), not -replace: the latter is regex, where a backslash is
            # special on both sides and a path comes out double-escaped.
            $json = '{"job_type":"save_vba_project","hwnd":' + $hwnd +
                    ',"payload":"' + $target.Replace('\', '\\') + '"' +
                    ',"result_file":"' + $resultFile.Replace('\', '\\') + '"}'
            Set-Content -LiteralPath $req -Value $json -Encoding UTF8
            & $WorkerPath --job $req | Out-Null
            # The worker publishes its answer to <result>.done; the reserved result
            # file itself stays empty, and reading it returns nothing.
            $text = $null
            if (Test-Path "$resultFile.done") { $text = Get-Content -LiteralPath "$resultFile.done" -Raw }
            if ($text) { $envelope = $text.Trim() }
            Start-Sleep -Milliseconds 800
        }
        return $envelope
    }
    finally {
        if ($acc) { try { $acc.Quit(2) } catch { } }
        Stop-AccessPid $accPid
        Start-Sleep -Milliseconds $SettleMs
    }
}

try {
    # --- build the fixture -------------------------------------------------
    $acc = $null
    $accPid = 0
    try {
        $acc = New-Object -ComObject Access.Application
        $acc.Visible = $false
        # 10 = acNewDatabaseFormatAccess2007
        $acc.NewCurrentDatabase($target, 10)
        $accPid = Get-AccessPid $acc
        $proj = $acc.VBE.ActiveVBProject
        $cmp = $proj.VBComponents.Add(1)   # 1 = vbext_ct_StdModule
        $cmp.Name = $moduleName
        $cmp.CodeModule.AddFromString("Option Explicit" + [Environment]::NewLine + "' save probe fixture")

        # DoCmd.Save with the object TYPE AND NAME -- acModule is 5.
        #
        # Not the VBE Save command. Measured while building this: executing that
        # from in-process reports nothing useful, leaves Saved False, and the
        # module is simply absent when the database is reopened. Which is exactly
        # the behaviour the job under test exists to work around -- so the fixture
        # must not depend on it, or the probe would need the thing it is testing
        # in order to set itself up.
        $acc.DoCmd.Save(5, $moduleName)
    }
    catch {
        Write-Result 'FixtureBuilt' $false $_.Exception.Message.Split([Environment]::NewLine)[0]
        exit 2
    }
    finally {
        if ($acc) { try { $acc.Quit(1) } catch { } }   # acSaveYes: the fixture must persist
        Stop-AccessPid $accPid
        Start-Sleep -Milliseconds $SettleMs
    }
    Write-Result 'FixtureBuilt' (Test-Path $target) $target
    if (-not (Test-Path $target)) { exit 2 }

    $base = Get-Snapshot
    Write-Host ("      baseline: $($base.Lines) lines, hash $($base.Hash.Substring(0,16))")

    # --- negative control: an UNSAVED edit must not survive -----------------
    [void](Invoke-Cycle $false 'negative-control')
    $neg = Get-Snapshot
    Write-Result 'UnsavedEditIsLost' ($neg.Hash -eq $base.Hash) `
        "hash after reopen without saving: $($neg.Hash.Substring(0,16))"

    # --- the job ------------------------------------------------------------
    $envelope = Invoke-Cycle $true 'saved-edit'
    Write-Host ("      envelope: $envelope")
    Write-Result 'JobReportedSaved' ($envelope -match '"saved":true') $envelope

    $post = Get-Snapshot
    Write-Result 'SavedEditSurvivesReopen' ($post.Hash -ne $neg.Hash) `
        "hash after reopen: $($post.Hash.Substring(0,16))"
    Write-Result 'ModuleGrewByTheEdit' ($post.Lines -gt $neg.Lines) `
        "$($neg.Lines) -> $($post.Lines) lines"

    if ($null -ne $post.VbaUpdated -and $null -ne $neg.VbaUpdated) {
        Write-Result 'VbaProjectTimestampMoved' ($post.VbaUpdated -gt $neg.VbaUpdated) `
            "$($neg.VbaUpdated) -> $($post.VbaUpdated)"
    }

    # Printed, never asserted. See the header: this does not move on a VBA save.
    Write-Host ("      (MSysObjects.DateUpdate, informational: $($neg.ModUpdated) -> $($post.ModUpdated))")

    Write-Host ''
    if ($script:failed -eq 0) {
        Write-Host 'All assertions passed.'
        exit 0
    }
    Write-Host ("{0} assertion(s) failed." -f $script:failed)
    exit 1
}
finally {
    Remove-Item -LiteralPath $scratch -Recurse -Force -ErrorAction SilentlyContinue
}

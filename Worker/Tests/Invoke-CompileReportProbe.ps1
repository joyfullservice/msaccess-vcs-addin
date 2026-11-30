<#
    Invoke-CompileReportProbe.ps1

    The add-in rebuild against source that does not compile: the job must say
    what the compiler said and where, and leave the build instance open.

    WHY A PROBE AND NOT A UNIT TEST
    --------------------------------
    The worker's suite asserts how a compile error is put into words and into the
    envelope. Whether the job can READ one -- run the VBE's Compile command in a
    real build instance, find the compiler's dialog, and read the code pane --
    and whether that instance outlives the job, needs a real rebuild.

    WHAT IT DOES
    ------------
    Copies the add-in's source into scratch\, appends one procedure that uses an
    undefined name under Option Explicit to a standard module, and runs the
    worker's build_and_install job on the copy, unattended, with no caller to
    close (hwnd and launch_pid 0). The build compiles nothing installable, so the
    job stops at its compile gate: nothing is installed.

    Asserts: the job reports phase "compile", not installed; its compile_error
    names "Variable not defined", the module and the line written, and quotes the
    line; the reason says the same; and the build instance is still running after
    the job has ended. Then it presses the compiler dialog's OK through the
    worker, ends that instance with COM Quit (stopping only that process if Quit
    does not end it), and deletes the scratch copy.

    PowerShell only launches the worker and observes: the worker is what drives
    Access.

    Exit codes: 0 all assertions passed, 1 an assertion failed, 2 preconditions
    unmet (it did not run).
#>
param(
    [string]$WorkerPath = (Join-Path $PSScriptRoot '..\Build\MSAccessVCSWorker_win64.exe'),
    [string]$SourcePath = (Join-Path $PSScriptRoot '..\..\Version Control.accda.src'),
    [string]$InstalledAddIn = (Join-Path $env:APPDATA 'MSAccessVCS\Version Control.accda'),
    [int]$TimeoutSeconds = 300
)
$ErrorActionPreference = 'Stop'
$failures = New-Object System.Collections.Generic.List[string]
function Check([string]$name, [bool]$ok, [string]$detail = '') {
    if ($ok) { Write-Host "  PASS $name" } else { Write-Host "  FAIL $name $detail"; $failures.Add($name) }
}

$WorkerPath = [IO.Path]::GetFullPath($WorkerPath)
$SourcePath = [IO.Path]::GetFullPath($SourcePath)
foreach ($p in $WorkerPath, $SourcePath, $InstalledAddIn) {
    if (-not (Test-Path $p)) { Write-Host "PRECONDITION: not found: $p"; exit 2 }
}

$root = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot ('..\..\scratch\compile-report-' + (Get-Date -Format 'yyyyMMdd_HHmmss'))))
$copy = Join-Path $root 'Version Control.accda.src'
$built = Join-Path $root 'Version Control.accda'
$null = New-Item -ItemType Directory -Force $root
& robocopy $SourcePath $copy /E /XD logs test-results /XF vcs-index.idx /NFL /NDL /NJH /NJS /NP | Out-Null
# The job rebuilds INTO the .accda beside its source, so one has to be there: a copy of this checkout's.
$repoAddIn = Join-Path (Split-Path $SourcePath -Parent) 'Version Control.accda'
if (-not (Test-Path $repoAddIn)) { Write-Host "PRECONDITION: not found: $repoAddIn"; exit 2 }
Copy-Item $repoAddIn $built
# The build imports the repository's template command bar from Template\ beside the add-in.
$template = Join-Path (Split-Path $SourcePath -Parent) 'Template'
if (-not (Test-Path $template)) { Write-Host "PRECONDITION: not found: $template"; exit 2 }
Copy-Item $template (Join-Path $root 'Template') -Recurse

# ONE COMPILE ERROR, IN A STANDARD MODULE, ON A LINE WE KNOW.
$module = Get-ChildItem -Path (Join-Path $copy 'modules') -Recurse -Filter 'modFunctions.bas' | Select-Object -First 1
if (-not $module) { Write-Host 'PRECONDITION: modFunctions.bas not found in the copy'; exit 2 }
$bytes = [IO.File]::ReadAllBytes($module.FullName)
$text = [Text.Encoding]::UTF8.GetString($bytes, 3, $bytes.Length - 3)
$badLine = '    ProbeCompileReport = UndefinedProbeName + 1'
$text = $text.TrimEnd("`r", "`n") + "`r`n`r`n`r`nPublic Function ProbeCompileReport() As Long`r`n" + $badLine + "`r`nEnd Function`r`n"
[IO.File]::WriteAllBytes($module.FullName, [byte[]](0xEF, 0xBB, 0xBF) + [Text.Encoding]::UTF8.GetBytes($text))
# As the VBE numbers it: the exported file's Attribute lines are not part of the code module.
$fileLines = $text -split "`r`n"
$expectedLine = [array]::IndexOf($fileLines, $badLine) + 1 - @($fileLines | Where-Object { $_ -like 'Attribute *' }).Count
Write-Host "injected into $($module.Name), line $expectedLine"

$resultFile = Join-Path $root 'job.result'
$statusFile = Join-Path $root 'rebuild-status.json'
$request = Join-Path $root 'request.json'
$lib = $InstalledAddIn.Substring(0, $InstalledAddIn.Length - '.accda'.Length)
@{
    job_type = 'build_and_install'; result_file = $resultFile; hwnd = 0; launch_pid = 0
    source_path = $copy; installed_lib = $lib; verify_path = $InstalledAddIn
    access_path = ''; unattended = $true; status_file = $statusFile; phase_started = ''
} | ConvertTo-Json | Set-Content -Path $request -Encoding UTF8

$before = @(Get-Process MSACCESS -ErrorAction SilentlyContinue | ForEach-Object Id)
Write-Host "running the job (a visible Access opens and builds; about a minute)..."
$proc = Start-Process -FilePath $WorkerPath -ArgumentList @('--job', "`"$request`"") -PassThru -WindowStyle Hidden
if (-not $proc.WaitForExit($TimeoutSeconds * 1000)) { Write-Host 'FAIL the job did not finish in time'; exit 1 }

$envelope = $null
$done = Get-ChildItem $root -Filter 'job.result*' | Where-Object Length -gt 0 | Select-Object -First 1
if ($done) { $envelope = Get-Content $done.FullName -Raw -Encoding UTF8 | ConvertFrom-Json }
Check 'Job_PublishedAResult' ($null -ne $envelope) "(no result file in $root)"
$buildPid = @(Get-Process MSACCESS -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id } | ForEach-Object Id) | Select-Object -First 1

if ($envelope) {
    Write-Host ("  envelope: " + ($envelope | ConvertTo-Json -Compress -Depth 5))
    Check 'Phase_IsCompile' ($envelope.phase -eq 'compile') $envelope.phase
    Check 'NotInstalled' ($envelope.installed -eq $false)
    $ce = $envelope.compile_error
    Check 'CompileError_Present' ($null -ne $ce)
    if ($ce) {
        Check 'CompileError_Message' ($ce.message -like '*Variable not defined*') $ce.message
        Check 'CompileError_Module' ($ce.module -eq 'modFunctions') $ce.module
        Check 'CompileError_Line' ($ce.line -eq $expectedLine) "$($ce.line) vs $expectedLine"
        Check 'CompileError_Text' ($ce.text -like '*UndefinedProbeName*') $ce.text
    }
    Check 'Reason_NamesTheError' ($envelope.reason -like '*Variable not defined*modFunctions*line*') $envelope.reason
}

# THE INSTANCE OUTLIVES THE JOB -- BECAUSE IT WAS HANDED TO THE USER, NOT BECAUSE A DIALOG HOLDS IT.
# An open modal dialog keeps any instance alive, so the compiler's dialog is closed first (OK, pressed by
# the worker), and only then is the instance looked for. Without UserControl it would be gone by now.
$dismissed = 0
for ($i = 0; $i -lt 5 -and $buildPid -and (Get-Process -Id $buildPid -ErrorAction SilentlyContinue); $i++) {
    $r = & $WorkerPath --dismissprobe $buildPid | Out-String
    if ($r -notmatch '"closed":true') { break }
    $dismissed++
}
Write-Host "  dialogs closed on the build instance: $dismissed"
Start-Sleep -Seconds 5
Check 'BuildInstance_StillRunning' ($buildPid -and (Get-Process -Id $buildPid -ErrorAction SilentlyContinue)) "pid $buildPid"

# CLEAN UP: the build instance is this probe's own, holding only the scratch copy -- stop that process.
# (Not COM Quit through the file: binding a moniker to a file nobody has open STARTS an Access to open it.)
if ($buildPid -and (Get-Process -Id $buildPid -ErrorAction SilentlyContinue)) {
    Stop-Process -Id $buildPid
    Write-Host "  (stopped build instance $buildPid)"
}
Remove-Item -Recurse -Force $root -ErrorAction SilentlyContinue

if ($failures.Count -gt 0) { Write-Host "FAILED: $($failures -join ', ')"; exit 1 }
Write-Host 'PASSED'
exit 0

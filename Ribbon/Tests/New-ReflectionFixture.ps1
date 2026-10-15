<#
    New-ReflectionFixture.ps1

    Builds the fixture database the reflection probe runs against, ONCE.

    WHY A FIXTURE RATHER THAN A FRESH SCRATCH DATABASE
    --------------------------------------------------
    Two problems, both of which confounded the probe rather than failing it
    cleanly, and both of which this removes:

    1. TRUST. A database under %TEMP% opens in disabled mode -- VBA never
       initialises, so Application.Run fails and the project's type library is
       not there to be read. The reflection layer then appears to be broken
       when nothing has actually been asked of it yet. %TEMP% cannot be made a
       trusted location in this project; the fixture therefore lives in the
       checkout (Fixtures\ beside this script), which must be a trusted
       location -- as it already is for developing the add-in.

    2. THE SAVE DIALOG. Adding a module to a project at probe time leaves it
       dirty, and the next compile or close raises a modal "save changes?"
       prompt. In a hidden instance that dialog is invisible and simply hangs;
       in a visible one it waits for a human. Either way the probe is measuring
       the dialog, not the code. Baking the module into the fixture means the
       probe never modifies the project at all -- it only reads and invokes.

    The fixture is created once and reused. Delete it to force a rebuild.

    WHAT IS IN IT
    -------------
    One standard module, modReflectTarget, carrying a Public procedure and a
    PRIVATE one. The Private procedure is the entire point of the exercise:
    Application.Run cannot reach it, and the reflection layer exists to.
#>
[CmdletBinding()]
param(
    # Defaults NEXT TO THIS SCRIPT, inside the repository -- not to an absolute
    # path and not to %TEMP%.
    #
    #   Not absolute, because a path that happens to be trusted on one machine
    #   is not a test anyone else can run.
    #
    #   Not %TEMP%, because that folder must never be a Trusted Location: it is
    #   writable by every process on the machine, so trusting it would let any
    #   dropped file run with full trust.
    #
    # The repository working copy is somewhere the contributor already trusts
    # enough to build from, so it is the natural home -- but trust is VERIFIED
    # below rather than assumed.
    # Resolved in the body, not here: $PSScriptRoot is not populated while
    # parameter defaults are being bound, so a Join-Path here fails with an
    # empty-string error that looks like a missing argument.
    [string] $FixturePath,
    [switch] $Force
)

$ErrorActionPreference = 'Stop'

if (-not $FixturePath) {
    $FixturePath = Join-Path $PSScriptRoot 'Fixtures\ReflectionFixture.accdb'
}

. (Join-Path $PSScriptRoot 'TrustedLocation.ps1')

$dir = Split-Path -Parent $FixturePath
if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }

# Checked BEFORE building. A fixture created in an untrusted folder is built
# successfully and then fails every test that uses it, in ways that point
# everywhere except at trust.
if (-not (Assert-PathIsTrusted -Path $dir -Purpose 'the reflection fixture')) {
    exit 2
}

if ((Test-Path $FixturePath) -and -not $Force) {
    "fixture already present: $FixturePath"
    "  (pass -Force to rebuild)"
    exit 0
}

if (Test-Path $FixturePath) {
    Remove-Item $FixturePath -Force
    foreach ($ext in 'laccdb') {
        $side = [IO.Path]::ChangeExtension($FixturePath, $ext)
        if (Test-Path $side) { Remove-Item $side -Force }
    }
}

# NO Option STATEMENTS HERE. THEY ARE ALREADY IN THE NEW MODULE.
#
# VBComponents.Add pre-seeds a standard module with its own declaration
# section -- typically "Option Compare Database" and "Option Explicit" -- and
# AddFromString APPENDS to that rather than replacing it. Including them here
# too produces:
#
#     Option Compare Database
#     Option Explicit
#     Option Compare Database      <- duplicate
#     Option Explicit              <- duplicate
#
# which is the compile error "Duplicate Option statement". A project that does
# not compile runs NO VBA at all: Application.Run fails on a plainly-present
# Public procedure, and the project's type library is not there to be read --
# so the reflection layer crashed reading pointers out of a project that had
# never come up. That presented as four different failures across several
# probe runs, none of which were in the code under test.
#
# The declaration section belongs to the module. Only procedures go here.
$targetSource = @"
' The Public one is the control: it proves the module compiles and is callable,
' so a Private failure is about VISIBILITY rather than about broken VBA.
Public Function PublicTarget() As String
    PublicTarget = "PUBLIC-OK"
End Function

' The whole reason the reflection layer exists. Application.Run resolves names
' through IDispatch::GetIDsOfNames, which cannot see a Private member at all.
Private Function PrivateTarget() As String
    PrivateTarget = "PRIVATE-OK"
End Function

' Takes arguments, for the marshalling matrix. Echoes what it actually received
' rather than merely reporting success -- a call that "worked" while silently
' swapping or truncating its arguments is the failure mode that matters here.
Public Function EchoArgs(ParamArray parts() As Variant) As String
    Dim out As String
    Dim i As Long
    out = "n=" & CStr(UBound(parts) - LBound(parts) + 1)
    For i = LBound(parts) To UBound(parts)
        out = out & "|" & TypeName(parts(i)) & ":" & SafeText(parts(i))
    Next
    EchoArgs = out
End Function

Private Function SafeText(ByVal v As Variant) As String
    On Error Resume Next
    If IsNull(v) Then
        SafeText = "<null>"
    ElseIf IsEmpty(v) Then
        SafeText = "<empty>"
    ElseIf IsArray(v) Then
        SafeText = "<array " & CStr(UBound(v) - LBound(v) + 1) & ">"
    ElseIf IsObject(v) Then
        SafeText = "<object>"
    Else
        SafeText = CStr(v)
    End If
End Function

' Mutates a ByRef argument, so write-back can be observed rather than assumed.
Public Function MutateArg(ByRef value As Variant) As String
    Dim before As String
    On Error Resume Next
    before = CStr(value)
    value = "MUTATED"
    MutateArg = "was=" & before
End Function
"@

# ---------------------------------------------------------------------------
# THE DRIVER. Calls the reflection layer FROM VBA, and is baked into the
# fixture so the probe never has to modify the project.
#
# WHY THE PROBE CANNOT DRIVE THE REFLECTION LAYER DIRECTLY.
# Execute() takes a live VBE object. Passing one from PowerShell goes through
# .NET's COM interop adapter, and that adapter faults in combase.dll -- the
# same adapter whose {NEWIMPLICITCONSTRUCTOR} defect already forced
# GetTypeFromCLSID instead of New-Object elsewhere in this probe. The crash is
# in the HARNESS: Access survives it, and VBA calls the identical code without
# incident.
#
# So the probe asks VBA to make the call and reads back a string. That is also
# the honest shape of the test: VBA is the shipping surface (payloads reach
# this through a public helper in the add-in's VBA project), and a test that
# reaches the code some other way is testing a path no user has.
#
# Every function here returns a STRING. Nothing with a lifetime crosses back
# out to the caller -- see rule 1 in VbaReflection.twin.
# ---------------------------------------------------------------------------
$driverSource = @"
Private Const PROGID As String = "MSAccessVCSLib.VbaReflection"

' One reflection call, reported as the JSON envelope the layer produces.
Public Function TryReflect(ByVal procName As String) As String
    On Error GoTo Failed

    Dim refl As Object
    Set refl = CreateObject(PROGID)

    TryReflect = refl.Execute(Application.VBE, CurrentDb.Name, "modReflectTarget", procName)
    Exit Function

Failed:
    TryReflect = "RAISED: " & CStr(Err.Number) & " " & Err.Description
End Function

' The assertion the whole layer exists for: a Private procedure, which
' Application.Run cannot reach.
Public Function TryPrivate() As String
    TryPrivate = TryReflect("PrivateTarget")
End Function

' The control. If this fails the mechanism is broken rather than the
' visibility rule being demonstrated.
Public Function TryPublic() As String
    TryPublic = TryReflect("PublicTarget")
End Function

' Proves Application.Run genuinely cannot see the Private one, in this same
' session and against this same module, so the comparison is like-for-like.
' A success line on its own proves nothing without this beside it.
Public Function TryRunPrivate() As String
    On Error GoTo Failed
    TryRunPrivate = "REACHED: " & CStr(Application.Run("PrivateTarget"))
    Exit Function
Failed:
    TryRunPrivate = "BLOCKED: " & CStr(Err.Number) & " " & Err.Description
End Function

' A differently-cased name MUST resolve to the same procedure. VBA identifiers
' are case-insensitive and so is the match, even though it happens against the
' type library rather than through COM's own name resolution. This one is also
' Private, so it proves both properties in a single call.
Public Function TryWrongCase() As String
    TryWrongCase = TryReflect("privatetarget")
End Function

' A missing procedure is an ordinary answer, not a crash and not a 2517.
Public Function TryMissing() As String
    TryMissing = TryReflect("NoSuchProcedure")
End Function

' ---------------------------------------------------------------------------
' LIFETIME. These exist to be run before closing Access, because the thing
' they test is only decided at teardown.
'
' A leaked reference and an over-released one BOTH return the correct answer
' at the call site. COM reconciles its counts when the process exits, so that
' is where the question is actually settled -- see Watch-AccessShutdown.ps1.
' ---------------------------------------------------------------------------

' Repeats the full acquire/resolve/invoke/release cycle. One call can leak a
' single reference and still look perfect; N calls leak N, which is what makes
' an imbalance observable.
Public Function StressReflect(Optional ByVal times As Long = 25) As String
    Dim i As Long
    Dim okCount As Long
    Dim failCount As Long
    Dim firstFail As String

    For i = 1 To times
        Dim r As String
        r = TryReflect("PrivateTarget")
        If InStr(r, """success"":true") > 0 Then
            okCount = okCount + 1
        Else
            failCount = failCount + 1
            If Len(firstFail) = 0 Then firstFail = r
        End If
    Next

    StressReflect = "ran=" & CStr(times) & " ok=" & CStr(okCount) & " failed=" & CStr(failCount)
    If Len(firstFail) > 0 Then StressReflect = StressReflect & " first_failure=" & firstFail
End Function

' Cycles the FAILURE paths too. A release that only runs when nothing goes
' wrong is not a release -- and the miss path is the demanding one, since it
' walks the entire function list fetching and releasing a descriptor per entry
' before failing to match.
Public Function StressReflectMixed(Optional ByVal times As Long = 15) As String
    Dim i As Long

    For i = 1 To times
        TryReflect "PrivateTarget"
        TryReflect "NoSuchProcedure"

        On Error Resume Next
        Dim refl As Object
        Set refl = CreateObject(PROGID)
        refl.Execute Application.VBE, CurrentDb.Name, "modNoSuchModule", "Whatever"
        Err.Clear
        On Error GoTo 0
    Next

    StressReflectMixed = "completed " & CStr(times) & " mixed cycles (hit, miss, bad-module)"
End Function
"@

"building fixture: $FixturePath"

$app = New-Object -ComObject Access.Application
try {
    $app.Visible = $false
    $app.NewCurrentDatabase($FixturePath)
    Start-Sleep -Milliseconds 800

    $proj = $app.VBE.VBProjects.Item(1)
    $comp = $proj.VBComponents.Add(1)      # 1 = vbext_ct_StdModule
    $comp.Name = 'modReflectTarget'
    $comp.CodeModule.AddFromString($targetSource)

    $driver = $proj.VBComponents.Add(1)
    $driver.Name = 'modReflectProbe'
    $driver.CodeModule.AddFromString($driverSource)

    # Saved HERE, once, while a human is not waiting on it. These are the
    # writes that used to happen at probe time and raise the modal prompt.
    $app.DoCmd.Save(5, 'modReflectTarget')   # 5 = acModule
    $app.DoCmd.Save(5, 'modReflectProbe')
    Start-Sleep -Milliseconds 400

    "  module added: modReflectTarget ($($comp.CodeModule.CountOfLines) lines)"
    "  module added: modReflectProbe ($($driver.CodeModule.CountOfLines) lines)"

    # ---------------------------------------------------------------------
    # PROVE THE FIXTURE COMPILES AND RUNS, HERE, BEFORE ANYTHING DEPENDS ON IT.
    #
    # A fixture that does not compile is indistinguishable from a broken
    # product: Application.Run fails, the type library is absent, and the
    # reflection layer crashes reading a project that never initialised. That
    # is exactly what a duplicated Option statement caused, and it was
    # diagnosed only by opening the database by hand.
    #
    # One call to the Public procedure settles it. If VBA is not running, this
    # is where it is found -- in the tool that produced the fixture, naming the
    # fixture -- rather than three layers away in a probe measuring something
    # else entirely.
    # ---------------------------------------------------------------------
    # Checked on BOTH modules. A duplicate in either one fails the whole
    # project to compile, and the symptom is identical wherever it came from.
    foreach ($m in @($comp, $driver)) {
        $declLines = $m.CodeModule.CountOfDeclarationLines
        $decl = if ($declLines -gt 0) { $m.CodeModule.Lines(1, $declLines) } else { '' }
        $optCompare = ([regex]::Matches($decl, '(?im)^\s*Option\s+Compare\b')).Count
        $optExplicit = ([regex]::Matches($decl, '(?im)^\s*Option\s+Explicit\b')).Count
        "  $($m.Name): declaration $declLines line(s), Option Compare x$optCompare, Option Explicit x$optExplicit"

        if ($optCompare -gt 1 -or $optExplicit -gt 1) {
            throw ("$($m.Name) has DUPLICATE Option statements -- the project will not compile. " +
                   "VBComponents.Add already seeds the declaration section; do not repeat it in the source string.")
        }
    }

    $smoke = $null
    try { $smoke = $app.Run('PublicTarget') }
    catch {
        throw ("the fixture does not run VBA: $($_.Exception.Message)`n" +
               "       The module compiled to nothing usable. Open $FixturePath and compile it by hand to see the error.")
    }

    if ($smoke -ne 'PUBLIC-OK') {
        throw "PublicTarget returned '$smoke', expected 'PUBLIC-OK'"
    }
    "  verified: Application.Run('PublicTarget') = $smoke"

    $app.CloseCurrentDatabase()
    $app.Quit(2)
}
finally {
    try { [Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null } catch { }
    Start-Sleep -Milliseconds 600
}

if (Test-Path $FixturePath) {
    "fixture ready: $FixturePath ($((Get-Item $FixturePath).Length) bytes)"
} else {
    "FAILED: fixture was not created"
    exit 1
}

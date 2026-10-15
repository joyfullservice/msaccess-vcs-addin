VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsTestRunVbaContract"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Module    : clsTestRunVbaContract
' Author    : bclothier
' Date      : 9/15/2026
' Purpose   : Asserts the shape of the JSON result RunVBA returns.
'           :
'           : WHY THIS LIVES HERE, IN VBA, RATHER THAN ONLY IN AN EXTERNAL SUITE.
'           : The result is built here and callers depend on it here. An external
'           : harness in another language can verify the same contract, but this
'           : project must not need one in order to know its own output is correct -
'           : that would make a local guarantee depend on a remote test run.
'           :
'           : So the contract is asserted twice, deliberately, by two harnesses that
'           : share no code. If they ever disagree, one of them is wrong and the
'           : disagreement is the signal.
'           :
'           : WHAT A FAILURE HERE MEANS: a caller reading the documented fields will
'           : get something other than what was documented. Every assertion below
'           : names a field a caller reads and a reason it matters, rather than
'           : restating the implementation.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
'@Folder("Tests.Infrastructure")
'@Tag("unit")


' Payload that cannot compile: a Dim of a type that does not exist. Chosen over a
' syntax error because a syntax error can be rejected earlier, by a different path,
' and this test is about the COMPILE branch specifically.
Private Const PAYLOAD_WILL_NOT_COMPILE As String = _
    "Dim x As NoSuchTypeExistsAnywhere" & vbCrLf & "MCP_TempFunction = 1"

' Compiles, then divides by zero on its fourth line.
Private Const PAYLOAD_WILL_RAISE As String = _
    "Dim a As Long" & vbCrLf & _
    "Dim b As Long" & vbCrLf & _
    "b = 0" & vbCrLf & _
    "a = 1 / b" & vbCrLf & _
    "MCP_TempFunction = a"

Private Const PAYLOAD_OK As String = "MCP_TempFunction = ""fine"""


'---------------------------------------------------------------------------------------
' Procedure : RunPayload
' Purpose   : Runs a payload and hands back the parsed result.
'           :
'           : RunVBA returns JSON as a String, so every test here parses rather than
'           : reading fields off an object. Doing it in one place keeps a parse failure
'           : from being mistaken for a missing field.
'---------------------------------------------------------------------------------------
'
Private Function RunPayload(ByVal strCode As String) As Dictionary
    Dim strResult As String
    strResult = VCS.RunVBA(strCode)
    Set RunPayload = ParseJson(strResult)
End Function


'---------------------------------------------------------------------------------------
' Procedure : Has
' Purpose   : True when the key is present. Presence, NOT truthiness.
'           :
'           : The distinction is load-bearing: a field whose correct value is False,
'           : 0 or Null must still count as present. Testing truthiness would make
'           : "reported nothing was done" indistinguishable from "did not report".
'---------------------------------------------------------------------------------------
'
Private Function Has(ByVal dResult As Dictionary, ByVal strKey As String) As Boolean
    Has = dResult.Exists(strKey)
End Function


'---------------------------------------------------------------------------------------
' Procedure : TestSuccessCarriesItsResult
' Purpose   : The happy path still returns what the payload produced.
'           :
'           : First, because if this fails nothing below is worth reading - every
'           : other test would be reporting a broken mechanism rather than a broken
'           : contract.
'---------------------------------------------------------------------------------------
'
Public Sub TestSuccessCarriesItsResult()

    Dim dResult As Dictionary
    Set dResult = RunPayload(PAYLOAD_OK)

    TestAssert dResult("success") = True, "a payload that runs reports success"
    TestAssert Nz2(dResult("result"), vbNullString) = "fine", _
        "the payload's return value comes back in `result`"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestCompileFailureNamesItsKind
' Purpose   : A compile failure must classify itself.
'           :
'           : This is the likeliest failure of all and it historically carried NO
'           : classification: a caller could see that something failed but not that
'           : it was a compile error, which is the one thing they could have acted on.
'---------------------------------------------------------------------------------------
'
Public Sub TestCompileFailureNamesItsKind()

    Dim dResult As Dictionary
    Set dResult = RunPayload(PAYLOAD_WILL_NOT_COMPILE)

    TestAssert dResult("success") = False, "code that cannot compile does not report success"
    TestAssert Has(dResult, "error_pattern"), _
        "a compile failure carries error_pattern"
    TestAssert Nz2(dResult("error_pattern"), vbNullString) = "compile_error", _
        "a compile failure is classified as compile_error"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestCompileFailureKeepsItsExistingFields
' Purpose   : compileError and generatedSource keep their meanings.
'           :
'           : Callers already read these. generatedSource in particular is the only
'           : way to see what was actually submitted after line numbers are injected,
'           : so losing it would leave a caller unable to interpret an error line.
'---------------------------------------------------------------------------------------
'
Public Sub TestCompileFailureKeepsItsExistingFields()

    Dim dResult As Dictionary
    Set dResult = RunPayload(PAYLOAD_WILL_NOT_COMPILE)

    TestAssert Len(Nz2(dResult("compileError"), vbNullString)) > 0, _
        "compileError still carries the compiler's complaint"
    TestAssert InStr(Nz2(dResult("generatedSource"), vbNullString), "Option Explicit") > 0, _
        "generatedSource still shows the wrapper that was compiled"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestCompileFailureAlsoCarriesErrorText
' Purpose   : `error` is populated on the compile path too.
'           :
'           : A caller that reads `error` uniformly across failures got nothing here,
'           : because this path populated only compileError. Both are present now:
'           : compileError keeps its meaning and `error` is added beside it.
'---------------------------------------------------------------------------------------
'
Public Sub TestCompileFailureAlsoCarriesErrorText()

    Dim dResult As Dictionary
    Set dResult = RunPayload(PAYLOAD_WILL_NOT_COMPILE)

    TestAssert Len(Nz2(dResult("error"), vbNullString)) > 0, _
        "a compile failure also populates `error`, not only compileError"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestRuntimeErrorNamesItsKindAndLine
' Purpose   : A runtime error classifies itself and says where it happened.
'           :
'           : errorLine is what turns "it failed" into "it failed HERE". RunVBA
'           : injects sequential line numbers so Erl resolves to the submitted line;
'           : the payload divides by zero on its fourth line.
'---------------------------------------------------------------------------------------
'
Public Sub TestRuntimeErrorNamesItsKindAndLine()

    Dim dResult As Dictionary
    Set dResult = RunPayload(PAYLOAD_WILL_RAISE)

    TestAssert dResult("success") = False, "code that divides by zero does not report success"
    TestAssert Nz2(dResult("error_pattern"), vbNullString) = "runtime_error", _
        "a runtime error is classified as runtime_error"
    TestAssert dResult("errorNumber") = 11, "division by zero is error 11"
    TestAssert dResult("errorLine") = 4, _
        "the failing line is reported as submitted, not as generated"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestTheTwoCommonFailuresAreDistinguishable
' Purpose   : The property that makes the taxonomy worth having.
'           :
'           : A classification nobody can branch on is decoration. Compile and
'           : runtime failures are the two a caller most needs to tell apart - one
'           : means the code is wrong, the other means it ran and something went
'           : wrong inside it, and the remedies differ.
'---------------------------------------------------------------------------------------
'
Public Sub TestTheTwoCommonFailuresAreDistinguishable()

    Dim dCompile As Dictionary
    Dim dRuntime As Dictionary

    Set dCompile = RunPayload(PAYLOAD_WILL_NOT_COMPILE)
    Set dRuntime = RunPayload(PAYLOAD_WILL_RAISE)

    TestAssert Nz2(dCompile("error_pattern"), vbNullString) <> _
               Nz2(dRuntime("error_pattern"), vbNullString), _
        "the two most common failures do not share a classification"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestEveryResultRecordsItsMode
' Purpose   : Every result says which intervention mode was in effect.
'           :
'           : Recorded on SUCCESS as well as failure. A successful call that cleared
'           : a blocking dialog on the way is exactly the case this field exists to
'           : make visible, and restricting it to failures would lose it.
'---------------------------------------------------------------------------------------
'
Public Sub TestEveryResultRecordsItsMode()

    Dim dOk As Dictionary
    Dim dBad As Dictionary

    Set dOk = RunPayload(PAYLOAD_OK)
    Set dBad = RunPayload(PAYLOAD_WILL_NOT_COMPILE)

    TestAssert Has(dOk, "interventionMode"), "a successful result records its mode"
    TestAssert Has(dBad, "interventionMode"), "a failed result records its mode"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestAQuietRunReportsThatNothingWasDone
' Purpose   : actionTaken is present and empty when nothing blocked.
'           :
'           : THE ASSERTION THAT GIVES THE FIELD ITS POINT. Without it, "a dialog
'           : appeared and was dismissed" and "no dialog appeared" look identical in
'           : the record - a call that did something and a call that did nothing
'           : would be indistinguishable afterwards.
'           :
'           : Presence is asserted separately from emptiness for the same reason:
'           : absent and empty are different claims.
'---------------------------------------------------------------------------------------
'
Public Sub TestAQuietRunReportsThatNothingWasDone()

    Dim dResult As Dictionary
    Set dResult = RunPayload(PAYLOAD_OK)

    TestAssert Has(dResult, "actionTaken"), _
        "the result records whether anything was done"
    TestAssert IsNull(dResult("actionTaken")) Or _
               Len(Nz2(dResult("actionTaken"), vbNullString)) = 0, _
        "nothing was blocking, so nothing is reported as acted upon"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestResultRecordsTheImplementationsInUse
' Purpose   : Which detector and actuator were live for this call.
'           :
'           : Without it, a result gathered under one implementation is
'           : indistinguishable from the same result under another - which makes a
'           : comparison between them meaningless, and comparing them is the whole
'           : reason the implementations are swappable.
'---------------------------------------------------------------------------------------
'
Public Sub TestResultRecordsTheImplementationsInUse()

    Dim dResult As Dictionary
    Set dResult = RunPayload(PAYLOAD_OK)

    TestAssert Has(dResult, "detectors"), "the result records the detectors in use"
    TestAssert Has(dResult, "actuators"), "the result records the actuators in use"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : RunPayloadInMode
' Purpose   : Runs a payload in a given mode and hands back the parsed result.
'           :
'           : Separate from RunPayload rather than adding an optional argument to it,
'           : so the existing tests keep calling the single-argument form -- which is
'           : itself part of the published RunVBA contract that must not change.
'---------------------------------------------------------------------------------------
'
Private Function RunPayloadInMode(ByVal strCode As String, _
    ByVal intMode As eRunVbaMode) As Dictionary

    Dim strResult As String
    Dim dOut As Dictionary

    ' A RAISE MUST NOT REACH THE TEST, and this is not defensive padding.
    '
    ' If the observed path raises, a raise here would exit the calling Test sub
    ' BEFORE its first TestAssert. A sub that records no assertions is not a
    ' failure -- and when this path did raise, nine such tests produced a clean
    ' summary and looked like a pass. A run that verified nothing must never be
    ' indistinguishable from a clean run.
    '
    ' So the raise is caught here and handed back as data. Every caller then has
    ' something to assert on, and RED shows up as a FAILED assertion rather than
    ' as a test that silently did not run.
    On Error Resume Next
    strResult = VCS.RunVBA(strCode, intMode)

    If Err.Number <> 0 Then
        Set dOut = New Dictionary
        dOut.Add "raised", True
        dOut.Add "raisedNumber", CLng(Err.Number)
        dOut.Add "raisedDescription", Err.Description
        Err.Clear
        On Error GoTo 0
        Set RunPayloadInMode = dOut
        Exit Function
    End If
    On Error GoTo 0

    Set dOut = ParseJson(strResult)
    dOut.Add "raised", False
    Set RunPayloadInMode = dOut

End Function


'---------------------------------------------------------------------------------------
' Procedure : AssertRan
' Purpose   : Every mode test's FIRST assertion, so the sub always records one.
'           :
'           : Returns True when the call came back normally and the test may go on to
'           : check the contract; False when it raised, having already recorded the
'           : failure. A test that returns early on False has still asserted, so it is
'           : reported FAILED rather than disappearing into PENDING.
'---------------------------------------------------------------------------------------
'
Private Function AssertRan(ByVal dResult As Dictionary, ByVal strWhat As String) As Boolean

    Dim blnRaised As Boolean
    blnRaised = CBool(Nz2(dResult("raised"), False))

    TestAssert Not blnRaised, strWhat & " returns a result rather than raising" & _
        IIf(blnRaised, " (raised " & Nz2(dResult("raisedNumber"), 0) & ": " & _
            Nz2(dResult("raisedDescription"), vbNullString) & ")", vbNullString)

    AssertRan = Not blnRaised

End Function


'---------------------------------------------------------------------------------------
' Procedure : TestDefaultModeIsUnchanged
' Purpose   : The default must behave exactly as it did before the mode existed.
'           :
'           : THIS IS THE MOST IMPORTANT TEST IN THE FILE. RunVBA is published API
'           : with consumers this project does not control, so a mode that altered
'           : existing behaviour would break callers silently. The one-argument call
'           : and the explicit ervmNone call must be indistinguishable in their output.
'---------------------------------------------------------------------------------------
'
Public Sub TestDefaultModeIsUnchanged()

    Dim dImplicit As Dictionary
    Dim dExplicit As Dictionary

    Set dImplicit = RunPayload(PAYLOAD_OK)
    Set dExplicit = RunPayloadInMode(PAYLOAD_OK, ervmNone)

    If Not AssertRan(dExplicit, "RunVBA with ervmNone") Then Exit Sub

    TestAssert dImplicit("success") = dExplicit("success"), _
        "omitting the mode and passing ervmNone agree on success"
    TestAssert Nz2(dImplicit("result"), vbNullString) = Nz2(dExplicit("result"), vbNullString), _
        "omitting the mode and passing ervmNone agree on the payload's result"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestUnobservedModeReportsNoObservation
' Purpose   : ervmNone must not carry observation fields at all.
'           :
'           : Absent, not present-and-empty. A caller that sees `wedged: false` has
'           : been told a dialog did not appear; a caller running unobserved was never
'           : watching and cannot honestly say either way. Emitting the field in this
'           : mode would be a claim nothing measured.
'---------------------------------------------------------------------------------------
'
Public Sub TestUnobservedModeReportsNoObservation()

    Dim dResult As Dictionary
    Set dResult = RunPayloadInMode(PAYLOAD_OK, ervmNone)
    If Not AssertRan(dResult, "RunVBA with ervmNone") Then Exit Sub

    TestAssert Not Has(dResult, "observer"), _
        "ervmNone reports no observer block, because nothing observed"
    TestAssert Not Has(dResult, "wedged"), _
        "ervmNone does not claim a dialog did or did not appear"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestObservedModeReportsNotWedgedOnACleanRun
' Purpose   : A watched run that was never blocked says so explicitly.
'           :
'           : The counterpart to the test above: here the observer WAS running, so
'           : `wedged: false` is a measurement rather than an assumption, and the
'           : caller is entitled to it.
'---------------------------------------------------------------------------------------
'
Public Sub TestObservedModeReportsNotWedgedOnACleanRun()

    Dim dResult As Dictionary
    Dim dObserver As Dictionary

    Set dResult = RunPayloadInMode(PAYLOAD_OK, ervmObserveOnly)
    If Not AssertRan(dResult, "RunVBA with ervmObserveOnly") Then Exit Sub

    TestAssert dResult("success") = True, _
        "observing does not change whether a clean payload succeeds"
    TestAssert Nz2(dResult("result"), vbNullString) = "fine", _
        "observing does not change what a clean payload returns"
    TestAssert Has(dResult, "observer"), _
        "an observed run reports an observer block"

    Set dObserver = dResult("observer")
    TestAssert dObserver("wedged") = False, _
        "a payload that never blocked is reported as not wedged"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestObservedModeStillReportsPayloadErrors
' Purpose   : Observation is additive. It must not swallow or reshape the existing
'           : error contract, which other callers already depend on.
'---------------------------------------------------------------------------------------
'
Public Sub TestObservedModeStillReportsPayloadErrors()

    Dim dResult As Dictionary
    Set dResult = RunPayloadInMode(PAYLOAD_WILL_RAISE, ervmObserveOnly)
    If Not AssertRan(dResult, "RunVBA with a raising payload, observed") Then Exit Sub

    TestAssert dResult("success") = False, _
        "a raising payload still reports failure when observed"
    TestAssert Has(dResult, "error"), _
        "a raising payload still carries its error when observed"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestDismissOutcomeIsFourWayNotBoolean
' Purpose   : The caller must be able to tell WHY nothing was dismissed.
'           :
'           : Four outcomes are distinct and a Boolean collapses them:
'           :   nothing to dismiss  - no dialog appeared
'           :   dismissed           - a press was delivered and the window closed
'           :   declined            - recognised, but not safely dismissable in
'           :                         process (a runtime error's only live button is
'           :                         End, which would end the frame that reports)
'           :   not recognised      - catalogued by nobody, so left alone
'           :
'           : This is why the mode is named ervmAttemptAutoDismiss. A caller that
'           : cannot distinguish "declined for safety" from "tried and failed" will
'           : draw the wrong conclusion about its own session.
'---------------------------------------------------------------------------------------
'
Public Sub TestDismissOutcomeIsFourWayNotBoolean()

    Dim dResult As Dictionary
    Dim dObserver As Dictionary

    Set dResult = RunPayloadInMode(PAYLOAD_OK, ervmAttemptAutoDismiss)
    If Not AssertRan(dResult, "RunVBA with ervmAttemptAutoDismiss") Then Exit Sub
    Set dObserver = dResult("observer")

    TestAssert Has(dObserver, "dismiss_outcome"), _
        "the observer names the dismissal outcome rather than implying it"
    TestAssert Nz2(dObserver("dismiss_outcome"), vbNullString) = "nothing_to_dismiss", _
        "a run with no dialog reports nothing_to_dismiss, not a bare False"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestAttemptModeDoesNotPromiseDismissal
' Purpose   : The mode is an ATTEMPT, and the result must never assert more than
'           : happened. Asserted on the field's vocabulary rather than on a live
'           : dialog, which no unit test should raise.
'---------------------------------------------------------------------------------------
'
Public Sub TestAttemptModeDoesNotPromiseDismissal()

    Dim dResult As Dictionary
    Dim dObserver As Dictionary
    Dim strOutcome As String

    Set dResult = RunPayloadInMode(PAYLOAD_OK, ervmAttemptAutoDismiss)
    If Not AssertRan(dResult, "RunVBA with ervmAttemptAutoDismiss") Then Exit Sub
    Set dObserver = dResult("observer")
    strOutcome = Nz2(dObserver("dismiss_outcome"), vbNullString)

    TestAssert strOutcome = "nothing_to_dismiss" _
        Or strOutcome = "dismissed" _
        Or strOutcome = "declined_unsafe" _
        Or strOutcome = "not_recognised" _
        Or strOutcome = "press_did_not_close", _
        "dismiss_outcome is one of the five documented values"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestObserverThreadIsAlwaysJoined
' Purpose   : A thread left running past the call is a leak, and on the error path
'           : it is a leak nobody is looking at.
'           :
'           : Asserted on the payload's FAILURE path deliberately: the happy path
'           : joining proves little, because the interesting case is the one where an
'           : early return could skip the cleanup.
'---------------------------------------------------------------------------------------
'
Public Sub TestObserverThreadIsAlwaysJoined()

    Dim dResult As Dictionary
    Dim dObserver As Dictionary

    Set dResult = RunPayloadInMode(PAYLOAD_WILL_RAISE, ervmObserveOnly)
    If Not AssertRan(dResult, "RunVBA with a raising payload, observed") Then Exit Sub
    Set dObserver = dResult("observer")

    TestAssert dObserver("thread_joined") = True, _
        "the observer thread is joined even when the payload raised"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestDialogTextCarriesTheMessageNotTheButton
' Purpose   : Regression guard for a defect the observer once had.
'           :
'           : It reported dialog_text as "OK" -- it took the first entry of
'           : control_text, and the BUTTON comes first, the message second. The field
'           : was therefore useless for the one thing it exists for: telling a caller
'           : what went wrong after the dialog is gone.
'           :
'           : Asserted here against a run with no dialog, where the honest value is
'           : empty. The live case needs a real dialog and is exercised against live
'           : Access; what this pins is that the field is not silently populated with
'           : something else.
'---------------------------------------------------------------------------------------
'
Public Sub TestDialogTextCarriesTheMessageNotTheButton()

    Dim dResult As Dictionary
    Dim dObserver As Dictionary

    Set dResult = RunPayloadInMode(PAYLOAD_OK, ervmObserveOnly)
    If Not AssertRan(dResult, "RunVBA with ervmObserveOnly") Then Exit Sub
    Set dObserver = dResult("observer")

    TestAssert Has(dObserver, "dialog_text"), _
        "dialog_text is always present in an observed run"
    TestAssert Nz2(dObserver("dialog_text"), vbNullString) = vbNullString, _
        "with no dialog, dialog_text is empty rather than carrying a stray control"
    TestAssert Nz2(dObserver("dialog_text"), vbNullString) <> "OK", _
        "dialog_text is never the button caption -- the defect this guards"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestForegroundAttemptIsReportedByRung
' Purpose   : Which rung of the foreground ladder worked is information the caller
'           : needs, and a Boolean loses it.
'           :
'           : SetForegroundWindow returns zero on refusal WITHOUT raising -- Windows
'           : restricts which process may take focus, and the documented fallback is
'           : flashing the taskbar button. "Brought to front", "flashed only" and
'           : "not attempted" are three different things for a user who has been
'           : asked to go and clear a dialog.
'---------------------------------------------------------------------------------------
'
Public Sub TestForegroundAttemptIsReportedByRung()

    Dim dResult As Dictionary
    Dim dObserver As Dictionary
    Dim strRung As String

    Set dResult = RunPayloadInMode(PAYLOAD_OK, ervmObserveOnly)
    If Not AssertRan(dResult, "RunVBA with ervmObserveOnly") Then Exit Sub
    Set dObserver = dResult("observer")

    TestAssert Has(dObserver, "foreground"), _
        "an observed run reports what it did about foreground"

    strRung = Nz2(dObserver("foreground"), vbNullString)
    TestAssert strRung = "not_attempted" _
        Or strRung = "foreground_set" _
        Or strRung = "activated_via_main_window" _
        Or strRung = "flashed" _
        Or strRung = "refused", _
        "foreground reports which rung of the ladder was reached"

End Sub

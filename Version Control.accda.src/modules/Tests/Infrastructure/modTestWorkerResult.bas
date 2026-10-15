Attribute VB_Name = "modTestWorkerResult"
'---------------------------------------------------------------------------------------
' Module    : modTestWorkerResult
' Author    : Ricardo Hernandez (Notarnet)
' Date      : 9/1/2026
' Purpose   : Unit tests for the worker's file result channel: which published
'           : envelopes count as a terminal answer, and which content leaves the
'           : caller's value untouched.
'           :
'           : The channel used to carry a single character on line 1 -- "1", "0" or
'           : "U". It now carries the worker's JSON envelope, whose "accessible" field
'           : is true, false or null. The retired tokens are tested here as EXPLICITLY
'           : REJECTED rather than simply dropped: a worker that silently reverted to
'           : the old format would otherwise look like one publishing nothing, and the
'           : caller would wait out its whole timeout for a file it could have read.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
Option Private Module
'@Folder("Tests.Infrastructure")
'@Tag("unit")


' A published envelope, built longhand. Not produced by the add-in's own
' serialiser on purpose: a fixture built by the code under test agrees with that
' code by construction and would keep agreeing after a change that broke every
' real caller.
'
' varAccessible: True, False, or Empty for the null (unknown) case.
Private Function Envelope(blnSuccess As Boolean, varAccessible As Variant, _
    Optional strReason As String) As String

    With New clsConcat
        .Add "{""id"":""check_db_accessible"",""success"":"
        .Add IIf(blnSuccess, "true", "false")
        .Add ",""error_type"":"
        .Add IIf(blnSuccess, "null", """runtime_error""")
        .Add ",""error_message"":"
        .Add IIf(blnSuccess, "null", """" & strReason & """")
        .Add ",""user_action"":null,""accessible"":"
        If IsEmpty(varAccessible) Then
            .Add "null"
        Else
            .Add IIf(CBool(varAccessible), "true", "false")
        End If
        .Add ",""reason"":"""
        .Add strReason
        .Add """}"
        Envelope = .GetStr
    End With

End Function


Public Sub TestWorkerResultAcceptsPublishedVerdicts()

    Dim cWorker As clsWorker
    Dim varResult As Variant
    Dim blnIsVerdict As Boolean

    Set cWorker = New clsWorker

    blnIsVerdict = cWorker.JobResultFromContent(Envelope(True, True), varResult)
    TestAssert blnIsVerdict, "an accessible envelope is a verdict"
    TestAssert varResult = True, "accessible true means the database can be opened"

    blnIsVerdict = cWorker.JobResultFromContent(Envelope(True, False), varResult)
    TestAssert blnIsVerdict, "an inaccessible envelope is a verdict"
    TestAssert varResult = False, "accessible false means it cannot"

    ' Null is the probe's explicit unknown: it ran and could not tell. A FINISHED
    ' job with no answer -- which is why the verdict flag is True and the value is
    ' Empty. Those two carry different information and are asserted separately.
    blnIsVerdict = cWorker.JobResultFromContent(Envelope(True, Empty), varResult)
    TestAssert blnIsVerdict, "a null verdict is still a completed job"
    TestAssert IsEmpty(varResult), "accessible null leaves the transport result Empty"

    ' A failed job is also finished, and also unknown. Collapsing it to False would
    ' hand the caller a definite answer it would act on.
    blnIsVerdict = cWorker.JobResultFromContent( _
        Envelope(False, Empty, "the database could not be opened"), varResult)
    TestAssert blnIsVerdict, "a reported failure completes the job"
    TestAssert IsEmpty(varResult), "a failure is unknown, never False"

    ' Surrounding whitespace is ordinary: the file is written by another process and
    ' may carry a trailing newline.
    blnIsVerdict = cWorker.JobResultFromContent(Envelope(True, True) & vbCrLf, varResult)
    TestAssert blnIsVerdict, "a trailing newline does not spoil the verdict"
    TestAssert varResult = True, "and the value survives it"

End Sub


' The retired single-character format must be REFUSED, not tolerated.
'
' Accepting both would mean a worker that reverted to writing tokens still looked
' healthy -- and the strict parser exists precisely to catch that. Refusing them
' costs nothing: no worker writes them any more, so the only way one arrives is a
' regression worth seeing.
Public Sub TestWorkerResultRejectsRetiredTokens()

    Dim cWorker As clsWorker
    Dim varResult As Variant

    Set cWorker = New clsWorker

    ' Seeded, and asserted unchanged at the end: a refused read must not overwrite
    ' what the caller already had.
    varResult = True

    TestAssert Not cWorker.JobResultFromContent("1", varResult), _
        "the retired 1 token is no longer a verdict"
    TestAssert Not cWorker.JobResultFromContent("0", varResult), _
        "the retired 0 token is no longer a verdict"
    TestAssert Not cWorker.JobResultFromContent("U", varResult), _
        "the retired U token is no longer a verdict"
    TestAssert Not cWorker.JobResultFromContent("1" & vbCrLf, varResult), _
        "nor with the trailing newline the worker used to write"

    TestAssert varResult = True, "a refused token leaves the caller value untouched"

End Sub

Public Sub TestWorkerResultTreatsAnythingElseAsNoAnswerYet()

    Dim cWorker As clsWorker
    Dim varResult As Variant

    Set cWorker = New clsWorker

    ' This value must survive every call below: the caller retries, and a non-answer
    ' that overwrote it would turn a slow read into a verdict nobody wrote.
    varResult = True

    TestAssert Not cWorker.JobResultFromContent("", varResult), _
        "an empty file is not an answer"
    TestAssert Not cWorker.JobResultFromContent("   ", varResult), _
        "a blank line is not an answer"
    TestAssert Not cWorker.JobResultFromContent("10", varResult), _
        "10 is not one of the tokens the worker writes"
    TestAssert Not cWorker.JobResultFromContent("true", varResult), _
        "the worker never writes words"
    TestAssert Not cWorker.JobResultFromContent("unknown", varResult), _
        "the word unknown is not the U token"
    TestAssert Not cWorker.JobResultFromContent(vbCrLf & "1", varResult), _
        "the value is read from the first line only"

    TestAssert varResult = True, "a non-answer leaves the caller value untouched"

End Sub


Public Sub TestAccessibilityFromProbeResultCollapsesUnknown()

    Dim cWorker As clsWorker

    Set cWorker = New clsWorker

    TestAssert Not cWorker.AccessibilityFromProbeResult(Empty), _
        "unknown is not accessible"
    TestAssert cWorker.AccessibilityFromProbeResult(True), _
        "True stays accessible"
    TestAssert Not cWorker.AccessibilityFromProbeResult(False), _
        "False stays inaccessible"

    ' All three build callers go through DatabaseAccessibleToOtherClients, which
    ' uses this collapse. Unknown therefore cannot reach the in-place merge path,
    ' which requires a positive result before setting m_blnVerifiedAccessible.

End Sub

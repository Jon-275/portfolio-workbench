Option Explicit

' The funding modes of the parity harness (unit K-5). Never packaged into the product workbook. Needs
' ParityCodec, ParityHarness and the engine's kernel modules (EngineMath, EngineLegal, EngineSchedule,
' EngineWalk), so it is installed only beside them.
'
' ParityFunding_Run takes its folder from the ENGINE_PARITY_DIR environment variable (headless LibreOffice).
' ParityFunding_RunIn takes it as an argument (Excel on the Mac). Both follow the rules of Parity_RunIn:
' started.txt first, every run-time error trapped, error.txt on a failure, done.txt last ("done" or "failed"),
' and no dialog (port rule 17).
'
'   legal   (built) the manifest names the mode legal and carries the digest of the probe field list,
'           which this module holds. probes.txt holds "count n", then one probe a line: the operation
'           code, the number of operands, then each operand in the exact transport. actual.txt gets
'           ledger lines "0 output probe field value": field 1 the status (0, or the error number the
'           probe's fault raised), field 2 each value under output 1 and up, only when the status is 0.
'           The operations: the host's own arithmetic, EngineMath (K-5a1), EngineLegal (K-5a2), and the
'           walk's scale, threshold and constants with K-4's root and status classes for the walk (K-5b1).
'           Python: tests/engine_funding_export.py writes the probes and its expected answers.
'   funding, table   built by unit K-5b2; base, audit, paths   built by unit K-5f. Each ends the run as
'           failed with "Parity mode <name> is not built yet".

Private Const PARITY_FUNDING_REFUSED As Long = 20707
Private Const PARITY_FUNDING_NOT_BUILT As Long = 20708
' The digest of tests/parity_fields.PROBE_FIELDS; a test holds the two equal.
Private Const PROBE_FIELDS_DIGEST As String = "f4cb3ea9df19e58a68d1f469106c269d617727558c062f726ded1d8c93d47550"
Private Const FIELD_STATUS As Long = 1
Private Const FIELD_VALUE As Long = 2
' Operation codes, as tests/engine_funding_export.OPS holds them.
Private Const OP_ADD As Long = 1
Private Const OP_SUB As Long = 2
Private Const OP_MUL As Long = 3
Private Const OP_DIV As Long = 4
Private Const OP_INT As Long = 5
Private Const OP_SQR As Long = 6
Private Const OP_LESS As Long = 7
Private Const OP_EQUAL As Long = 8
Private Const OP_MULSUB As Long = 9
Private Const OP_TWOPRODUCT As Long = 10
Private Const OP_ULP As Long = 20
Private Const OP_SUM As Long = 21
Private Const OP_ACCUMULATE As Long = 22
Private Const OP_CENTOF As Long = 30
Private Const OP_EDGEPAIR As Long = 31
Private Const OP_REFUSELARGE As Long = 32
Private Const OP_SUMSIGN As Long = 33
Private Const OP_LEGAL As Long = 40
Private Const OP_EXHAUSTION As Long = 41
Private Const OP_CONSTANTS As Long = 42
Private Const OP_FIRSTROOT As Long = 50
Private Const OP_YEARSCALE As Long = 51
Private Const OP_THRESHOLD As Long = 52
Private Const OP_STATUSCLASS As Long = 53
Private Const OP_WALKCONSTANTS As Long = 54
Private Const OP_WALKCONSTANT As Long = 55
' The queries of op legal, as tests/engine_funding_export.QUERIES holds them.
Private Const QUERY_NEXT As Long = 1
Private Const QUERY_BELOW As Long = 2
Private Const QUERY_NEXT_ABOVE As Long = 3
Private Const QUERY_AT_OR_BELOW As Long = 4
Private Const QUERY_FIRST_ABOVE As Long = 5
' The constants EngineLegal_Constant numbers, 1 to this.
Private Const LEGAL_CONSTANTS As Long = 7
' The constants EngineWalk_Constant numbers, 1 to this.
Private Const WALK_CONSTANTS As Long = 3

' The probe being answered, for the failure message.
Private mProbe As Long
' The values of the probe being answered, 1 to mFilled, and the size of mOutputs, held in its own variable (in
' LibreOffice an array whose own UBound sizes it loses what is written to it; ParityCodec_ReadLines).
Private mOutputs() As Double
Private mFilled As Long
Private mRoom As Long

' Stop with the harness's own error number and a plain reason.
' Rule: a probe file that is not the one Python writes ends the run as failed, named.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub Refuse(ByVal reason As String)
    Err.Raise PARITY_FUNDING_REFUSED, "ParityFunding", reason
End Sub

' The mode the manifest names; mode legal must carry the probe list's digest, and a probe manifest must count its
' probes (count_probes), which is returned in probes.
' Rule: a manifest written for another field list is refused, never read.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function ReadManifest(ByVal folderName As String, ByRef probes As Long) As String
    Dim lines() As String
    Dim total As Long
    Dim k As Long
    Dim found As String
    Dim carried As String
    probes = -1
    total = ParityCodec_ReadLines(folderName & "/manifest.txt", lines)
    For k = 1 To total
        If Left(lines(k), 5) = "mode " Then found = Mid(lines(k), 6)
        If Left(lines(k), 14) = "fields_digest " Then carried = Mid(lines(k), 15)
        If Left(lines(k), 13) = "count_probes " Then probes = ParityCodec_Whole(Mid(lines(k), 14))
    Next k
    If found = "legal" Then
        If carried <> PROBE_FIELDS_DIGEST Then Refuse "manifest.txt was written for another probe field list."
        If probes < 0 Then Refuse "manifest.txt does not count the probes."
    End If
    ReadManifest = found
End Function

' 1 for True and 0 for False, as Python's expected answers write a comparison.
' Rule: a comparison's answer is written as a number of its own, never as VBA's -1.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function ProbeFlag(ByVal held As Boolean) As Double
    If held Then
        ProbeFlag = 1
    Else
        ProbeFlag = 0
    End If
End Function

' One more output of the probe being answered.
' Rule: a probe's values are written in the order Python writes its expected values.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub Emit(ByVal amount As Double)
    mFilled = mFilled + 1
    If mFilled > mRoom Then
        mRoom = 2 * mRoom
        ReDim Preserve mOutputs(1 To mRoom)
    End If
    mOutputs(mFilled) = amount
End Sub

' Op legal: reset a legal set to operands 1 (M) and 2 (C), add the points that follow operand 3 (their count) in
' order, write the listed points (count, then each), then answer each (kind, draw) pair that follows: found, value.
' Rule: the legal set is built and asked as the walk builds and asks it, by the engine's own procedures.
' Source: record:exact-cents-in-vba
Private Sub AnswerLegal(ByRef operands() As Double, ByVal count As Long)
    Dim adds As Long
    Dim k As Long
    Dim kind As Long
    Dim found As Boolean
    Dim value As Double
    EngineLegal_Reset operands(1), operands(2)
    adds = CLng(operands(3))
    For k = 4 To 3 + adds
        EngineLegal_Add operands(k)
    Next k
    Emit CDbl(EngineLegal_PointCount())
    For k = 1 To EngineLegal_PointCount()
        Emit EngineLegal_Point(k)
    Next k
    For k = 4 + adds To count - 1 Step 2
        kind = CLng(operands(k))
        found = True
        If kind = QUERY_NEXT Then
            value = EngineLegal_Next(operands(k + 1), found)
        ElseIf kind = QUERY_BELOW Then
            value = EngineLegal_Below(operands(k + 1), found)
        ElseIf kind = QUERY_NEXT_ABOVE Then
            value = EngineLegal_NextAbove(operands(k + 1), found)
        ElseIf kind = QUERY_AT_OR_BELOW Then
            value = EngineLegal_AtOrBelow(operands(k + 1), found)
        ElseIf kind = QUERY_FIRST_ABOVE Then
            value = CDbl(EngineLegal_FirstAbove(operands(k + 1)))
        Else
            Refuse "Not a legal-set query: " & CStr(kind)
        End If
        Emit ProbeFlag(found)
        Emit value
    Next k
End Sub

' Op exhaustion: operands M, broker_low, broker_high, traditional, traditional_high, C, roth, then the Roth access
' layers; writes the count of exhaustion points, then each.
' Rule: the exhaustion points take the allocation facts as arguments, with no quote (design section 8, K-5a2).
' Source: record:exact-cents-in-vba
Private Sub AnswerExhaustion(ByRef operands() As Double, ByVal count As Long)
    Dim limits() As Double
    Dim points() As Double
    Dim total As Long
    Dim k As Long
    ReDim limits(1 To count)
    For k = 8 To count
        limits(k - 7) = operands(k)
    Next k
    total = EngineLegal_Exhaustion(operands(1), operands(2), operands(3), operands(4), operands(5), operands(6), _
                                   operands(7), limits, count - 7, points)
    Emit CDbl(total)
    For k = 1 To total
        Emit points(k)
    Next k
End Sub

' Answer one probe into mOutputs; returns its status: 0, or the error number an engine procedure raised, which is
' compared with Python's like any value. A refusal of the harness itself ends the run.
' Rule: every operation is the host's own or one engine procedure, with no arithmetic of the harness around it.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function AnswerOp(ByVal op As Long, ByRef operands() As Double, ByVal count As Long) As Long
    Dim code As Long
    Dim reason As String
    Dim found As Boolean
    Dim signedZero As Boolean
    Dim p As Double
    Dim e As Double
    Dim k As Long
    On Error GoTo Trapped
    If op = OP_ULP Then
        Emit EngineMath_Ulp(operands(1))
    ElseIf op = OP_ADD Then
        Emit operands(1) + operands(2)
    ElseIf op = OP_SUB Then
        Emit operands(1) - operands(2)
    ElseIf op = OP_MUL Then
        Emit operands(1) * operands(2)
    ElseIf op = OP_DIV Then
        Emit operands(1) / operands(2)
    ElseIf op = OP_INT Then
        Emit Int(operands(1))
    ElseIf op = OP_SQR Then
        Emit Sqr(operands(1))
    ElseIf op = OP_LESS Then
        Emit ProbeFlag(operands(1) < operands(2))
    ElseIf op = OP_EQUAL Then
        Emit ProbeFlag(operands(1) = operands(2))
    ElseIf op = OP_MULSUB Then
        Emit operands(1) * operands(2) - operands(3)
    ElseIf op = OP_TWOPRODUCT Then
        EngineLegal_TwoProduct operands(1), operands(2), p, e
        Emit e
    ElseIf op = OP_SUM Then
        Emit EngineMath_Sum(operands, 1, count)
    ElseIf op = OP_ACCUMULATE Then
        EngineMath_Accumulate operands, 1, count, mOutputs
        mFilled = count
        mRoom = count
    ElseIf op = OP_CENTOF Then
        p = EngineLegal_CentOf(operands(1), operands(2), operands(3), operands(4), found)
        Emit ProbeFlag(found)
        Emit p
    ElseIf op = OP_EDGEPAIR Then
        EngineLegal_EdgePair operands(1), operands(2) <> 0, operands(4), operands(3) <> 0, p, e
        Emit p
        Emit e
    ElseIf op = OP_REFUSELARGE Then
        Emit ProbeFlag(EngineLegal_RefuseLarge(operands(1)))
    ElseIf op = OP_SUMSIGN Then
        Emit CDbl(EngineLegal_SumSign(operands(1), operands(2), operands(3), operands(4)))
    ElseIf op = OP_LEGAL Then
        AnswerLegal operands, count
    ElseIf op = OP_EXHAUSTION Then
        AnswerExhaustion operands, count
    ElseIf op = OP_CONSTANTS Then
        EngineLegal_SetConstants operands(1)
        For k = 1 To LEGAL_CONSTANTS
            Emit EngineLegal_Constant(k)
        Next k
    ElseIf op = OP_FIRSTROOT Then
        ' Operand 5 is the quote's status before the call; the status after it is the fourth value.
        EngineSchedule_Reset 1
        EngineSchedule_Refuse CLng(operands(5))
        p = EngineSchedule_FirstRootAfter(operands(1), operands(2), operands(3), operands(4), found, signedZero)
        Emit ProbeFlag(found)
        Emit p
        Emit ProbeFlag(signedZero)
        Emit CDbl(EngineSchedule_Status())
    ElseIf op = OP_YEARSCALE Then
        Emit EngineWalk_YearScale(operands(1), operands(2), operands(3))
    ElseIf op = OP_THRESHOLD Then
        Emit EngineWalk_RepriceThreshold(operands(1), operands(2))
    ElseIf op = OP_STATUSCLASS Then
        Emit CDbl(EngineSchedule_StatusClass(CLng(operands(1))))
    ElseIf op = OP_WALKCONSTANTS Then
        For k = 1 To WALK_CONSTANTS
            Emit EngineWalk_Constant(k)
        Next k
    ElseIf op = OP_WALKCONSTANT Then
        Emit EngineWalk_Constant(CLng(operands(1)))
    Else
        Refuse "Not a probe operation: " & CStr(op)
    End If
    AnswerOp = 0
    Exit Function
Trapped:
    code = Err.Number
    reason = Err.Description
    Resume Caught
Caught:
    On Error GoTo 0
    If code = PARITY_FUNDING_REFUSED Or code = PARITY_FUNDING_NOT_BUILT Then Err.Raise code, "ParityFunding", reason
    AnswerOp = code
End Function

' Answer one probe into the open file: its status, then each value when the status is 0.
' Rule: a fault is an answer of the probe, compared with Python's, never a pass.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub AnswerProbe(ByVal f As Integer, ByVal op As Long, ByRef operands() As Double, ByVal count As Long)
    Dim status As Long
    Dim k As Long
    mRoom = 8
    ReDim mOutputs(1 To mRoom)
    mFilled = 0
    status = AnswerOp(op, operands, count)
    Print #f, ParityCodec_LedgerLine(0, 0, mProbe, FIELD_STATUS, CDbl(status))
    If status <> 0 Then Exit Sub
    For k = 1 To mFilled
        Print #f, ParityCodec_LedgerLine(0, k, mProbe, FIELD_VALUE, mOutputs(k))
    Next k
End Sub

' Mode legal: answer every probe of probes.txt into actual.txt; returns how many were answered.
' Rule: the probes Python wrote are answered in order, each with its own operands, and their count is the manifest's.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function RunLegal(ByVal folderName As String, ByVal expected As Long) As Long
    Dim lines() As String
    Dim tokens() As String
    Dim operands() As Double
    Dim total As Long
    Dim count As Long
    Dim k As Long
    Dim n As Long
    Dim f As Integer
    total = ParityCodec_ReadLines(folderName & "/probes.txt", lines)
    If total < 1 Then Refuse "probes.txt is empty."
    If lines(1) <> "count " & CStr(expected) Or total <> expected + 1 Then
        Refuse "probes.txt does not hold the probes the manifest counts."
    End If
    f = FreeFile
    Open folderName & "/actual.txt" For Output As #f
    For n = 1 To expected
        mProbe = n
        tokens = Split(lines(n + 1), " ")
        If UBound(tokens) < 1 Then Refuse "Not a probe: " & lines(n + 1)
        count = ParityCodec_Whole(tokens(1))
        If UBound(tokens) <> 1 + 4 * count Then Refuse "A probe's operands are not its count: " & lines(n + 1)
        If count > 0 Then
            ReDim operands(1 To count)
            For k = 1 To count
                operands(k) = ParityCodec_FromTokens(tokens, 2 + 4 * (k - 1))
            Next k
        Else
            ReDim operands(1 To 1)
        End If
        AnswerProbe f, ParityCodec_Whole(tokens(0)), operands, count
    Next n
    Close #f
    RunLegal = expected
End Function

' Run the mode the manifest names in the given folder. Always leaves done.txt; error.txt names a failure.
' Rule: every harness entry point traps its errors, writes a result file and a done-file, and shows no dialog.
' Source: record:vba-port-rules
Public Sub ParityFunding_RunIn(ByVal folderName As String)
    Dim message As String
    Dim modeName As String
    Dim probes As Long
    Dim answered As Long
    On Error GoTo Failed
    mProbe = 0
    Parity_WriteText folderName & "/started.txt", "started"
    modeName = ReadManifest(folderName, probes)
    If modeName = "funding" Or modeName = "table" Then
        Err.Raise PARITY_FUNDING_NOT_BUILT, "ParityFunding", "Parity mode " & modeName & " is not built yet (unit K-5b2)."
    ElseIf modeName = "base" Or modeName = "audit" Or modeName = "paths" Then
        Err.Raise PARITY_FUNDING_NOT_BUILT, "ParityFunding", "Parity mode " & modeName & " is not built yet (unit K-5f)."
    ElseIf modeName <> "legal" Then
        Refuse "ParityFunding_Run runs the modes legal, funding, table, base, audit and paths, not " & modeName & "."
    End If
    ParityCodec_Begin folderName
    answered = RunLegal(folderName, probes)
    ParityCodec_End
    Parity_WriteText folderName & "/answered.txt", CStr(answered)
    Parity_WriteText folderName & "/done.txt", "done"
    Exit Sub
Failed:
    message = "Error " & CStr(Err.Number) & ": " & Err.Description & " (probe " & CStr(mProbe) & ")"
    Resume Cleanup
Cleanup:
    On Error Resume Next
    Reset
    ParityCodec_End
    Parity_WriteText folderName & "/error.txt", message
    Parity_WriteText folderName & "/done.txt", "failed"
End Sub

' Headless entry point: the folder comes from the environment.
' Rule: the CI harness reads its folder from ENGINE_PARITY_DIR.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Public Sub ParityFunding_Run()
    ParityFunding_RunIn Environ("ENGINE_PARITY_DIR")
End Sub

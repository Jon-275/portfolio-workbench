Option Explicit

' The funding modes of the parity harness (unit K-5). Never packaged into the product workbook. Needs
' ParityCodec, ParityHarness and the engine's kernel modules (EngineMath), so it is installed only beside them.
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
'           An operation not built yet ends the run as failed, naming the unit that builds it.
'           Python: tests/engine_funding_export.py writes the probes and its expected answers.
'   funding, table   built by unit K-5b; base, audit, paths   built by unit K-5f. Each ends the run as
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
' Veltkamp's split factor, 2^27 + 1, for the product error term of the host probe.
Private Const SPLIT_FACTOR As Double = 134217729

' The probe being answered, for the failure message.
Private mProbe As Long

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

' The exact error of the double product a * b (Ogita, Rump and Oishi 2005, Algorithm 3.3, with Veltkamp's split):
' the host probe of design 4.7 for Lemma A, which a fused multiply-add or an extended register would change.
' Rule: each host property the exact cents rest on is probed directly, before any cent probe.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function ProductError(ByVal a As Double, ByVal b As Double) As Double
    Dim x As Double
    Dim c As Double
    Dim a1 As Double
    Dim a2 As Double
    Dim b1 As Double
    Dim b2 As Double
    x = a * b
    c = SPLIT_FACTOR * a
    a1 = c - (c - a)
    a2 = a - a1
    c = SPLIT_FACTOR * b
    b1 = c - (c - b)
    b2 = b - b1
    ProductError = a2 * b2 - (((x - a1 * b1) - a2 * b1) - a1 * b2)
End Function

' EngineMath_Ulp of x, or the error number its fault raised in status (UlpDomain), so a domain probe is answered.
' Rule: a fault is an answer of the probe, compared with Python's, never a pass.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function TryUlp(ByVal x As Double, ByRef status As Long) As Double
    On Error GoTo Trapped
    status = 0
    TryUlp = EngineMath_Ulp(x)
    Exit Function
Trapped:
    status = Err.Number
    TryUlp = 0
    Resume TryDone
TryDone:
End Function

' Answer one probe into the open file: its status, then each value.
' Rule: every operation is the host's own or one engine procedure, with no arithmetic of the harness around it.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub AnswerProbe(ByVal f As Integer, ByVal op As Long, ByRef operands() As Double, ByVal count As Long)
    Dim status As Long
    Dim value As Double
    Dim totals() As Double
    Dim k As Long
    status = 0
    If op = OP_ULP Then
        value = TryUlp(operands(1), status)
    ElseIf op = OP_ADD Then
        value = operands(1) + operands(2)
    ElseIf op = OP_SUB Then
        value = operands(1) - operands(2)
    ElseIf op = OP_MUL Then
        value = operands(1) * operands(2)
    ElseIf op = OP_DIV Then
        value = operands(1) / operands(2)
    ElseIf op = OP_INT Then
        value = Int(operands(1))
    ElseIf op = OP_SQR Then
        value = Sqr(operands(1))
    ElseIf op = OP_LESS Then
        value = ProbeFlag(operands(1) < operands(2))
    ElseIf op = OP_EQUAL Then
        value = ProbeFlag(operands(1) = operands(2))
    ElseIf op = OP_MULSUB Then
        value = operands(1) * operands(2) - operands(3)
    ElseIf op = OP_TWOPRODUCT Then
        value = ProductError(operands(1), operands(2))
    ElseIf op = OP_SUM Then
        value = EngineMath_Sum(operands, 1, count)
    ElseIf op = OP_ACCUMULATE Then
        EngineMath_Accumulate operands, 1, count, totals
        Print #f, ParityCodec_LedgerLine(0, 0, mProbe, FIELD_STATUS, 0)
        For k = 1 To count
            Print #f, ParityCodec_LedgerLine(0, k, mProbe, FIELD_VALUE, totals(k))
        Next k
        Exit Sub
    ElseIf op = OP_CENTOF Or op = OP_EDGEPAIR Or op = OP_REFUSELARGE Then
        Err.Raise PARITY_FUNDING_NOT_BUILT, "ParityFunding", "Legal probe op " & CStr(op) & " is not built yet (unit K-5a2)."
    Else
        Refuse "Not a probe operation: " & CStr(op)
    End If
    Print #f, ParityCodec_LedgerLine(0, 0, mProbe, FIELD_STATUS, CDbl(status))
    If status = 0 Then Print #f, ParityCodec_LedgerLine(0, 1, mProbe, FIELD_VALUE, value)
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
        Err.Raise PARITY_FUNDING_NOT_BUILT, "ParityFunding", "Parity mode " & modeName & " is not built yet (unit K-5b)."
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

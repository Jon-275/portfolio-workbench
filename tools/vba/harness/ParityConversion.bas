Attribute VB_Name = "ParityConversion"
Option Explicit

Private Const CV_SCHEMA As String = "b709f11a591068a3d1ceb67354df8b429660c0803d0224318f34e5a303e44e9d"
Private mExample As Long
Private mComparable As Long
Private mMatrix As Boolean

' Stop the run when a fixture file or an answer of the engine is wrong.
' Rule: an entry point traps the error and writes it to a result file.
' Source: record:vba-port-rules
Private Sub Refuse(ByVal reason As String)
    Err.Raise 20701, "ParityConversion", reason
End Sub

' Compare significant digits, exponent, both rounding rules and all requested amounts.
' Rule: both engines answer the same values and every answer must be equal.
' Source: record:parity-contract
Private Sub DecimalProbe(ByVal folderName As String, ByVal f As Integer, ByVal counted As Long)
    Dim v() As Double
    Dim k As Long
    Dim power As Long
    Dim largest As Double
    Dim spacing As Double
    Dim requests() As Double
    Dim x As Double
    If ParityCodec_ReadValues(folderName & "/probe.txt", v) <> counted Then Refuse "Wrong probe count."
    For mExample = 1 To counted
        x = v(mExample)
        Print #f, ParityCodec_LedgerLine(mExample, 0, 1, 1, EngineDecimal_Digits15(x, power))
        Print #f, ParityCodec_LedgerLine(mExample, 0, 2, 1, power)
        Print #f, ParityCodec_LedgerLine(mExample, 0, 3, 1, EngineDecimal_Cents15(x, False) / 100)
        Print #f, ParityCodec_LedgerLine(mExample, 0, 4, 1, EngineDecimal_Cents15(x, True) / 100)
        EngineConversion_Grid x, 1000000000000#, largest, spacing, requests
        For k = 0 To UBound(requests)
            Print #f, ParityCodec_LedgerLine(mExample, 0, 5 + k, 1, requests(k))
        Next k
    Next mExample
End Sub

' Refuse when the comparison of the plan's own conversion differs from the posted year.
' The active request must reproduce the one-pass transaction when its allowance agrees.
' Rule: the comparison keeps its requested policy, so it must give the plan's own year again.
' Source: record:conversion-passes
Private Sub CheckActive(ByRef active() As Double, ByRef question() As Double, ByRef cvRows() As Double)
    Dim j As Long
    Dim allowed As Double
    If active(CV_WORKING) = 0 And active(CV_SEPP) = 0 Then allowed = 1
    If active(CV_PASSES) <> 1 Or allowed <> question(QF_CONVERSION_ALLOWED) Then Exit Sub
    If cvRows(53, 2) <> active(CV_CONVERTED) Or cvRows(53, 17) <> active(CV_TAX) Or _
            cvRows(53, 11) <> active(CV_CREDIT) Or cvRows(53, 18) <> PyMax(0, -active(CV_MARGIN)) Then
        Refuse "Active transaction changed."
    End If
    For j = 0 To 2
        If cvRows(53, 8 + j) <> active(CV_DRAW + j) Then Refuse "Active draw changed."
    Next j
    mComparable = mComparable + 1
End Sub

' Price the comparison's rows again and write them.
' A second pass from last to first, without the two columns derived in forward order.
' Rule: the order of the requests changes no amount, so every compared field stays equal.
' Source: record:parity-contract
Private Sub Replay(ByVal f As Integer, ByVal groupCode As Long, ByRef question() As Double, ByRef active() As Double, _
        ByRef cvRows() As Double, ByRef flags() As Boolean, ByRef stats() As Double)
    Dim r As Long
    Dim j As Long
    Dim request As Double
    For r = 53 To 1 Step -1
        If flags(r, 1) Then
            request = cvRows(r, 1)
            EngineConversion_SolveOne question, active, request, r, cvRows, flags, stats
            For j = 1 To 22
                If flags(r, j) Then Print #f, ParityCodec_LedgerLine(mExample, groupCode, r, j, cvRows(r, j))
            Next j
        End If
    Next r
End Sub

' Export the entire typed result, every presence bit by membership and a fresh copy of the opening.
' Rule: every compared field is written and must be equal bit for bit.
' Source: record:parity-contract
Private Sub Example(ByVal f As Integer, ByVal folderName As String, ByRef v() As Double, ByVal p As Long)
    Dim question() As Double
    Dim active() As Double
    Dim held() As Double
    Dim savedOpening As String
    Dim cvRows() As Double
    Dim flags() As Boolean
    Dim stats() As Double
    Dim request As Double
    Dim r As Long
    Dim j As Long
    Dim k As Long
    mExample = mExample + 1
    request = v(p + 3)
    If mMatrix Then
        If v(p + 7) <> 1 Then Refuse "Missing matrix replay."
        If v(p + 6) <> 0 And v(p + 6) <> 1 Then Refuse "Invalid request source."
    End If
    If v(p + 6) = 1 Then
        k = EnginePlan_Count(PyMax(EnginePlan_Number(8) + 1, EnginePlan_Number(10)) - EnginePlan_Number(8))
        If mMatrix And v(p + 1) <> 0 Then k = EnginePlan_Count(v(p + 1) - EnginePlan_Number(8))
        EngineKernel_ConversionOpening k, question, active
        request = question(QF_REQUESTED_CONVERSION)
        question(QF_REQUESTED_CONVERSION) = -1
        active(CV_CONVERTED) = -1
    End If
    EngineConversion_Run EnginePlan_Count(v(p)), v(p + 1), EnginePlan_Count(v(p + 2)), request, _
            EnginePlan_Count(v(p + 4)), v(p + 5), cvRows, flags, stats
    For r = 1 To 55
        For j = 1 To 22
            If flags(r, j) Then Print #f, ParityCodec_LedgerLine(mExample, 0, r, j, cvRows(r, j))
        Next j
        If r <= 53 And flags(r, 1) Then
            For j = 1 To 5
                Print #f, ParityCodec_LedgerLine(mExample, 2, r, j, stats(r, j))
            Next j
        End If
    Next r
    If Not flags(54, 1) Then Exit Sub
    k = EnginePlan_Count(cvRows(54, 1)) - 5
    EngineKernel_ConversionOpening k, question, active
    For j = 1 To UBound(active)
        Print #f, ParityCodec_LedgerLine(mExample, 1, j, 1, active(j))
    Next j
    For j = 1 To UBound(question)
        Print #f, ParityCodec_LedgerLine(mExample, 1, j + CV_ACTIVE_TOTAL, 1, question(j))
    Next j
    If v(p + 6) = 1 Then CheckActive active, question, cvRows
    If v(p + 7) = 1 Then
        Replay f, 3, question, active, cvRows, flags, stats
        savedOpening = folderName & "/opening.txt"
        If mMatrix Then savedOpening = folderName & "/opening" & CStr(mExample) & ".txt"
        If ParityCodec_ReadValues(savedOpening, held) <> CV_ACTIVE_TOTAL + UBound(question) Then
            Refuse "Wrong isolated opening size."
        End If
        For j = 1 To UBound(active)
            active(j) = held(j)
        Next j
        For j = 1 To UBound(question)
            question(j) = held(j + CV_ACTIVE_TOTAL)
        Next j
        Replay f, 4, question, active, cvRows, flags, stats
    End If
End Sub

' Check that no opening of an earlier plan can still be read.
' A changed input or a supplied path must retire every previously captured year.
' Rule: a result never stands for inputs that have changed since.
' Source: record:run-states-and-invariants
Private Sub ExpectRetired()
    Dim question() As Double
    Dim active() As Double
    Dim failure As Long
    On Error Resume Next
    EngineKernel_ConversionOpening 1, question, active
    failure = Err.Number
    On Error GoTo 0
    If failure <> ENGINE_ERROR Then Refuse "Expected an expired opening."
End Sub

' Load the actual household blocks and build one complete base path for all its requests.
' Rule: both engines start from the same input blocks.
' Source: record:parity-contract
Private Sub Household(ByVal f As Integer, ByVal folderName As String, ByVal first As Boolean)
    Dim rates() As Double
    Dim v() As Double
    Dim n As Long
    Dim p As Long
    Dim years As Long
    ParityFunding_LoadRecord folderName
    ExpectRetired
    years = EngineFacts_YearTotal()
    ReDim rates(0 To years, 1 To 4)
    If EngineKernel_Project(years, False, rates) <> 0 Then Refuse "Base did not complete."
    n = ParityCodec_ReadValues(folderName & "/requests.txt", v)
    If n < 17 Or n <> 1 + 8 * v(1) Then Refuse "Wrong request count."
    For p = 2 To n Step 8
        Example f, folderName, v, p
    Next p
    If first Then
        If EngineKernel_Project(years, True, rates) <> 0 Then Refuse "Supplied path did not complete."
        ExpectRetired
        If EngineKernel_Project(years, False, rates) <> 0 Then Refuse "Base did not recover."
    End If
    EngineInputs_PutNumber 1, 1, 1, 0
    ExpectRetired
End Sub

' Run one household of the full matrix.
' Preserve the canonical example numbers from the full matrix, including both shorter
' Kansas and longer Oregon plans. Run every selector for one household together.
' Rule: the examples keep their numbers, so each value is compared with its own expected one.
' Source: record:parity-contract
Private Sub MatrixSlice(ByVal f As Integer, ByVal folderName As String, ByVal ordinal As Long)
    Dim i As Long
    Dim last As Long
    Dim comparable As Long
    If ordinal < 1 Or ordinal > 13 Then Refuse "Bad matrix household."
    mMatrix = True
    For i = 1 To ordinal
        mExample = last
        Select Case i
            Case 8, 9
                last = last + 12
            Case 10, 11
                last = last + 24
            Case Else
                last = last + 18
        End Select
    Next i
    If ordinal < 8 Or ordinal > 11 Then comparable = 1
    Household f, folderName & "/" & CStr(ordinal), ordinal = 1
    If mExample <> last Then Refuse "Wrong household request count."
    If mComparable <> comparable Then Refuse "Wrong household active population."
End Sub

' Run the conversion mode in the folder that the environment names.
' Trap every error. A partial ledger is never a receipt.
' Rule: an entry point traps its errors, writes a result file and a done file, and shows no dialog.
' Source: record:vba-port-rules
Public Sub ParityConversion_Run()
    Dim folderName As String
    Dim lines() As String
    Dim counted As Long
    Dim i As Long
    Dim f As Integer
    Dim message As String
    On Error GoTo Failed
    folderName = Environ("ENGINE_PARITY_DIR")
    mExample = 0
    mComparable = 0
    mMatrix = False
    Parity_WriteText folderName & "/started.txt", "started"
    If ParityCodec_ReadLines(folderName & "/manifest.txt", lines) <> 4 Then Refuse "Wrong manifest size."
    If lines(2) <> CV_SCHEMA Or Len(lines(4)) <> 40 Then Refuse "Wrong conversion schema or source."
    counted = ParityCodec_Whole(lines(3))
    If counted < 1 Then Refuse "Empty block."
    ParityCodec_Begin folderName
    f = FreeFile
    Open folderName & "/actual.txt" For Output As #f
    If lines(1) = "decimal" Then
        DecimalProbe folderName, f, counted
    ElseIf lines(1) = "matrix" Then
        If counted <> 13 Then Refuse "Missing matrix households."
        mMatrix = True
        For i = 1 To counted
            Household f, folderName & "/" & CStr(i), i = 1
        Next i
        If mExample <> 234 Then Refuse "Wrong matrix request count."
        If mComparable <> 9 Then Refuse "Wrong matrix active population."
    ElseIf lines(1) = "matrix-slice" Then
        MatrixSlice f, folderName, counted
    ElseIf lines(1) = "conversion" Then
        If counted <> 52 Then Refuse "Missing households."
        For i = 1 To counted
            Household f, folderName & "/" & CStr(i), i = 1
        Next i
        If mComparable <> 48 Then Refuse "Wrong comparable population."
    Else
        Refuse "Missing conversion mode."
    End If
    Close #f
    ParityCodec_End
    Parity_WriteText folderName & "/done.txt", "done"
    Exit Sub
Failed:
    message = "Error " & CStr(Err.Number) & ": " & Err.Description & " (example " & CStr(mExample) & ")"
    Resume Cleanup
Cleanup:
    On Error Resume Next
    Reset
    EngineKernel_Invalidate
    EngineStatePolicy_Select SP_NONE
    ParityCodec_End
    If Len(folderName) > 0 Then Kill folderName & "/actual.txt"
    Parity_WriteText folderName & "/error.txt", message
    Parity_WriteText folderName & "/done.txt", "failed"
End Sub

Attribute VB_Name = "ParityFunds"
Option Explicit

' The fund mode of the parity harness. Never packaged into the product workbook.
'
'   funds      cells.txt holds the five ranges EngineFunds_Resolve takes, then each case as its edits of those
'              ranges and its two mix numbers. actual.txt gets, for each case, the refusal, or the rows of the Mix
'              block with every number in the exact transport. Python: tests/fund_parity.py.

Private Const PARITY_FUNDS_REFUSED As Long = 20711
Private Const RANGE_TOTAL As Long = 5
Private mItem As Long

' Stop with the harness's own error number and a plain reason.
' Rule: a fixture file that is not the one Python writes ends the run as failed, named.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub Refuse(ByVal reason As String)
    Err.Raise PARITY_FUNDS_REFUSED, "ParityFunds", reason
End Sub

' One cell value from its token: b, e for an error, l 0|1, t <quoted text> or n and four integers.
' Rule: a number arrives in the exact transport, and no other cell becomes a number.
' Source: record:parity-contract
Private Function CellOf(ByVal token As String) As Variant
    Dim tokens() As String
    tokens = Split(token, " ")
    If token = "b" Then
        CellOf = Empty
    ElseIf token = "e" Then
        CellOf = CVErr(2042)
    ElseIf token = "l 1" Then
        CellOf = True
    ElseIf token = "l 0" Then
        CellOf = False
    ElseIf Left(token, 2) = "t " Then
        CellOf = ParityCodec_Unquote(Mid(token, 3))
    ElseIf Left(token, 2) = "n " And UBound(tokens) = 4 Then
        CellOf = ParityCodec_FromTokens(tokens, 1)
    Else
        Refuse "Not a cell token: " & token
    End If
End Function

' A new array with the cells of the lines after a range's header; at moves past them.
' Rule: LibreOffice shares an array that is assigned, so each range is built in an array of its own.
' Source: record:parity-contract
Private Function ReadRange(ByRef lines() As String, ByRef at As Long) As Variant
    Dim words() As String
    Dim block() As Variant
    Dim r As Long
    Dim c As Long
    words = Split(lines(at), " ")
    If words(0) <> "range" Then Refuse "Expected a range."
    ReDim block(1 To ParityCodec_Whole(words(1)), 1 To ParityCodec_Whole(words(2)))
    at = at + 1
    For r = 1 To UBound(block, 1)
        For c = 1 To UBound(block, 2)
            block(r, c) = CellOf(lines(at))
            at = at + 1
        Next c
    Next r
    ReadRange = block
End Function

' Write the answer of one case: the refusal in quotes, or the size and each cell of the block.
' Rule: every compared value is written and must be equal bit for bit.
' Source: record:parity-contract
Private Sub WriteCase(ByVal f As Integer, ByRef held As Variant, ByVal size As Long, ByVal reason As String)
    Dim r As Long
    Dim c As Long
    If size = 0 Then
        Print #f, "case " & CStr(mItem) & " refused " & ParityCodec_Quote(reason)
        Exit Sub
    End If
    Print #f, "case " & CStr(mItem) & " assets " & CStr(size)
    For r = 1 To UBound(held, 1)
        For c = 1 To UBound(held, 2)
            If VarType(held(r, c)) = vbString Then
                Print #f, "t " & ParityCodec_Quote(held(r, c))
            ElseIf VarType(held(r, c)) = vbDouble Then
                Print #f, "n " & ParityCodec_Encode(held(r, c))
            Else
                Refuse "A cell of the block holds no number and no text."
            End If
        Next c
    Next r
End Sub

' Resolve one case; a refusal of the engine is an answer, not a failure of the run.
' Rule: a refusal's text is compared as the person reads it.
' Source: record:parity-contract
Private Function Resolve(ByRef ranges As Variant, ByVal working As Double, ByVal retirement As Double, _
                         ByRef held As Variant, ByRef reason As String) As Long
    On Error GoTo Rejected
    Resolve = EngineFunds_Resolve(ranges(1), ranges(2), ranges(3), ranges(4), ranges(5), working, retirement, held)
    Exit Function
Rejected:
    If Err.Number <> ENGINE_ERROR Then
        reason = "Error " & CStr(Err.Number) & ": " & Err.Description
    Else
        reason = Err.Description
    End If
    Resume Leave
Leave:
    Resolve = 0
End Function

' Put a new value in one cell of a range, named by the words of an edit; returns the value it held.
' Rule: the caller puts each value back, so no case sees the edits of another.
' Source: record:parity-contract
Private Function Swap(ByRef block As Variant, ByRef words() As String, ByVal value As Variant) As Variant
    Dim r As Long
    Dim c As Long
    r = ParityCodec_Whole(words(1))
    c = ParityCodec_Whole(words(2))
    Swap = block(r, c)
    block(r, c) = value
End Function

' Read the ranges, then answer each case on them.
' Rule: no case sees the edits of another.
' Source: record:parity-contract
Private Sub RunCases(ByVal folderName As String)
    Dim lines() As String
    Dim total As Long
    Dim k As Long
    Dim i As Long
    Dim size As Long
    Dim edits As Long
    Dim words() As String
    Dim ranges(1 To 5) As Variant
    Dim before() As Variant
    Dim held As Variant
    Dim reason As String
    Dim working As Double
    Dim retirement As Double
    Dim f As Integer
    total = ParityCodec_ReadLines(folderName & "/cells.txt", lines)
    k = 1
    For i = 1 To RANGE_TOTAL
        ranges(i) = ReadRange(lines, k)
    Next i
    f = FreeFile
    Open folderName & "/actual.txt" For Output As #f
    Do While k <= total
        words = Split(lines(k), " ")
        If words(0) <> "case" Then Refuse "Expected a case."
        mItem = ParityCodec_Whole(words(1))
        edits = ParityCodec_Whole(words(2))
        working = CellOf(lines(k + 1))
        retirement = CellOf(lines(k + 2))
        k = k + 3
        ReDim before(1 To edits + 1)
        For i = 1 To edits
            words = Split(lines(k + 2 * (i - 1)), " ")
            before(i) = Swap(ranges(ParityCodec_Whole(words(0))), words, CellOf(lines(k + 2 * i - 1)))
        Next i
        reason = ""
        size = Resolve(ranges, working, retirement, held, reason)
        For i = edits To 1 Step -1
            words = Split(lines(k + 2 * (i - 1)), " ")
            Swap ranges(ParityCodec_Whole(words(0))), words, before(i)
        Next i
        k = k + 2 * edits
        WriteCase f, held, size, reason
    Loop
    Close #f
End Sub

' Run the fund mode in the folder that the environment names. Always leaves done.txt; error.txt names a failure.
' Rule: an entry point traps its errors, writes a result file and a done file, and shows no dialog.
' Source: record:vba-port-rules
Public Sub ParityFunds_Run()
    Dim folderName As String
    Dim message As String
    On Error GoTo Failed
    folderName = Environ("ENGINE_PARITY_DIR")
    mItem = 0
    Parity_WriteText folderName & "/started.txt", "started"
    ParityCodec_Begin folderName
    RunCases folderName
    ParityCodec_End
    Parity_WriteText folderName & "/done.txt", "done"
    Exit Sub
Failed:
    message = "Error " & CStr(Err.Number) & " at case " & CStr(mItem) & ": " & Err.Description
    Resume Cleanup
Cleanup:
    On Error Resume Next
    Reset
    ParityCodec_End
    Parity_WriteText folderName & "/error.txt", message
    Parity_WriteText folderName & "/done.txt", "failed"
End Sub

Attribute VB_Name = "EngineCompare"
Option Explicit

' The product comparison reads the three independent settings without touching
' the loaded plan. It yields an in-memory block for the Writer, never a write.

' Stop with the engine's error number and a plain reason.
' A failed comparison does not revoke a successful base calculation.
' Rule: a stopped comparison changes no result of the plan and no cell.
' Source: record:run-states-and-invariants
Private Sub Refuse(ByVal reason As String)
    Err.Raise ENGINE_ERROR, "EngineCompare", reason
End Sub

' The range of a name, refused unless the name points straight at its expected place.
' Require literal workbook names. An alias may move when the prior context is cleared.
' Rule: a name must be a direct reference, because a formula can move it once a stored row is empty.
' Source: record:host-and-recovery-invariants
Private Function DirectArea(ByVal areaLabel As String, ByVal sheetLabel As String, ByVal expected As String) As Range
    Dim area As Range
    Dim expression As String
    Set area = EngineSheetRead_Area(areaLabel)
    If Not EngineSheetRead_Owns(area, sheetLabel) Or area.Address <> expected Then
        Refuse "Unexpected comparison range " & areaLabel
    End If
    expression = ThisWorkbook.Names(areaLabel).RefersTo
    If StrComp(expression, "=" & sheetLabel & "!" & expected, vbBinaryCompare) <> 0 And _
            StrComp(expression, "='" & sheetLabel & "'!" & expected, vbBinaryCompare) <> 0 Then
        Refuse "The comparison needs a direct reference for " & areaLabel
    End If
    Set DirectArea = area
End Function

' The row that holds the stored context of the comparison.
' Only the Writer supplies the stored range name. Never accept a range on the base row.
' Rule: the stored context names must be direct and in the place the workbook gives them.
' Source: record:host-and-recovery-invariants, record:product-base-transaction
Public Function EngineCompare_Stored(ByVal areaLabel As String) As Range
    Set EngineCompare_Stored = DirectArea(areaLabel, "Engine_State", "$B$105:$J$105")
End Function

' The range that the comparison is written to.
' One destination includes the visible grid, a blank separator, the custom price and two hidden rows.
' Rule: the engine writes the comparison as values only, on Conversion Detail.
' Source: record:layers
Public Function EngineCompare_Destination() As Range
    Set EngineCompare_Destination = DirectArea("Engine_Out_Conversion_Detail", "Conversion Detail", "$A$5:$V$59")
End Function

' Check the current typed value against the actual segment, including the number represented by TEXT.
' Rule: an entry and its segment of the live context must be of the same kind and value.
' Source: record:the-context-marks-each-kind-of-cell
Private Sub ReadSetting(ByVal held As Variant, ByVal segment As Variant, ByVal place As String, _
                    ByRef kind As Long, ByRef value As Double)
    Dim body As String
    Dim bad As String
    bad = "Check Income_Targeting!" & place
    If IsError(held) Or VarType(segment) <> vbString Then Refuse bad
    If Len(segment) < 3 Or Len(segment) > 8000 Then Refuse bad
    If Mid$(segment, 1, 1) <> "v" And Mid$(segment, 1, 1) <> "f" Then Refuse bad
    If Mid$(segment, Len(segment), 1) <> "|" Then Refuse bad
    body = Mid$(segment, 2, Len(segment) - 2)
    Select Case VarType(held)
        Case vbEmpty
            kind = ENGINE_CELL_BLANK
            If body <> "b" Then Refuse bad
        Case vbDouble
            kind = ENGINE_CELL_NUMBER
            value = held
            If Mid$(body, 1, 1) <> "n" Then Refuse bad
            If CDbl(Format$(value, "0.00000000000000E+00")) <> value Then Refuse bad
            If CDbl(Mid$(body, 2)) <> value Then Refuse bad
        Case vbBoolean
            kind = ENGINE_CELL_FLAG
            If held Then
                If body <> "l1" Then Refuse bad
            Else
                If body <> "l0" Then Refuse bad
            End If
        Case vbString
            kind = ENGINE_CELL_TEXT
            If StrComp(body, "t" & CStr(Len(held)) & ":" & held, vbBinaryCompare) <> 0 Then Refuse bad
        Case Else
            Refuse bad
    End Select
End Sub

' Read the settings of the comparison and their live context.
' Rule: an error input refuses only the comparison. Blank, logical and text retain their own kinds.
' Source: record:the-year-opening-in-vba
Public Function EngineCompare_Read(ByRef kinds() As Long, ByRef values() As Double) As Variant
    Dim area As Range
    Dim held As Variant
    Dim parts As Variant
    Dim context As Variant
    Dim status As Variant
    Dim live As Variant
    Dim j As Long
    Erase kinds
    Erase values
    Set area = DirectArea("Engine_ConversionLiveContext", "Engine_State", "$B$104:$J$104")
    context = area.Value2
    parts = ThisWorkbook.Worksheets("Engine_State").Range("B103:D103").Value2
    held = ThisWorkbook.Worksheets("Income_Targeting").Range("B5:B36").Value2
    ReDim kinds(1 To 3)
    ReDim values(1 To 3)
    ReadSetting held(1, 1), parts(1, 1), "B5", kinds(1), values(1)
    ReadSetting held(17, 1), parts(1, 2), "B21", kinds(2), values(2)
    ReadSetting held(32, 1), parts(1, 3), "B36", kinds(3), values(3)
    EngineSheetRead_RequireChunks context
    If StrComp(context(1, 9), parts(1, 1) & parts(1, 2) & parts(1, 3), vbBinaryCompare) <> 0 Then
        Refuse "The comparison settings changed. Calculate again."
    End If
    Set area = DirectArea("Engine_ConversionStatus", "Engine_State", "$B$101")
    status = EngineSheetRead_Status(ENGINE_RUN_COMPARE)
    If VarType(status) <> vbString Then Refuse "Check the comparison status."
    If status <> "none" And status <> "stale" And status <> "current" Then Refuse "Invalid comparison inputs."
    If EngineSheetRead_Status(ENGINE_RUN_BASE) <> "current" Then Refuse "A comparison needs a current plan."
    live = EngineSheetRead_LiveContext()
    If Not IsArray(live) Then Refuse "Missing base chunks."
    If UBound(live, 2) <> 8 Then Refuse "Wrong base context width."
    For j = 1 To 8
        If StrComp(context(1, j), live(1, j), vbBinaryCompare) <> 0 Then Refuse "The base plan changed."
    Next j
    EngineCompare_Read = context
End Function

' Refuse when the plan or the comparison changed during the run.
' After the last yield to Excel, require both snapshots to still describe the inputs just priced.
' Rule: an input that changes while the run computes stops it before the write.
' Source: record:the-run-state-cases
Public Sub EngineCompare_RequireCurrent(ByVal context As Variant, ByVal baseContext As Variant)
    Dim kinds() As Long
    Dim values() As Double
    Dim held As Variant
    held = EngineCompare_Read(kinds, values)
    If Not EngineSheetRead_Matches(held, context) Or Not EngineSheetRead_Matches(EngineSheetRead_LiveContext(), baseContext) Then
        Refuse "The plan or comparison changed. Calculate again."
    End If
End Sub

' The text for the status of one row.
' Translate only the four registered row statuses. An unexpected code stops before publication.
' Rule: an unknown code is refused before anything is written.
' Source: record:written-rows-close-the-display-boundary
Private Function RowStatus(ByVal value As Double) As String
    Select Case value
        Case CV_FUNDED
            RowStatus = "Funded"
        Case CV_SHORTFALL
            RowStatus = "Cash shortfall"
        Case CV_REDUCED
            RowStatus = "Request not fully funded"
        Case CV_REVIEW
            RowStatus = "Check funding calculation"
        Case Else
            Refuse "Unknown conversion result."
    End Select
End Function

' Run the comparison and build its cells.
' Rule: each absent amount is a true blank. Only the completed block is handed to the Writer.
' Source: record:the-year-opening-in-vba
Public Function EngineCompare_Block(ByRef kinds() As Long, ByRef values() As Double, ByRef ledgers() As Variant) As String
    Dim question() As Double
    Dim active() As Double
    Dim requests() As Double
    Dim gridCount As Long
    Dim cvRows() As Double
    Dim flags() As Boolean
    Dim stats() As Double
    Dim block() As Variant
    Dim r As Long
    Dim c As Long
    Dim zeros As Long
    Dim zeroPlaces As String
    Dim place As String
    ledgers(8) = Empty
    gridCount = EngineConversion_Prepare(kinds(1), values(1), kinds(2), values(2), kinds(3), values(3), _
            question, active, requests, cvRows, flags, stats)
    For r = 1 To gridCount
        EngineConversion_PriceRow r, question, active, requests, cvRows, flags, stats
        EngineRunner_CompareCheckpoint r
        EngineConversion_RequireOpening question, active, cvRows
    Next r
    EngineConversion_Finish requests, active, cvRows, flags
    ReDim block(1 To 55, 1 To 22)
    For r = 1 To 55
        For c = 1 To 22
            If flags(r, c) Then
                If r = 52 Or (r = 54 And c > 8) Or (r = 55 And c > 18) Then Refuse "Unexpected comparison cell."
                If r <= 53 And c = 3 Then
                    block(r, c) = RowStatus(cvRows(r, c))
                Else
                    place = "Conversion Detail!" & Chr$(64 + c) & CStr(r + 4)
                    block(r, c) = EngineWriter_Number(cvRows(r, c), place, zeros, zeroPlaces)
                End If
            End If
        Next c
    Next r
    If zeros > 0 Then EngineCompare_Block = CStr(zeros) & " negative zeros written as zero at " & zeroPlaces & "."
    ledgers(8) = block
End Function

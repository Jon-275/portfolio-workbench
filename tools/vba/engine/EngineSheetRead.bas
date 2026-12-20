Attribute VB_Name = "EngineSheetRead"
Option Explicit

' The sheet reader. Excel only: this is the one module that reads the workbook.
'
' Each input block is read with one Range.Value2 and copied cell by cell into the typed
' store of EngineInputs, so the kernel never holds a Variant (port rules 2 and 15). The
' live context is one text cell that the workbook's own formulas build; nothing here
' turns a number into text (port rule 16). This module assigns no cell.

' Stop with the engine's error number and a plain reason.
Private Sub Refuse(ByVal reason As String)
    Err.Raise ENGINE_ERROR, "EngineSheetRead", reason
End Sub

' The one continuous area a workbook name refers to. A missing name is refused.
Public Function EngineSheetRead_Area(ByVal areaLabel As String) As Range
    Dim found As Range
    On Error GoTo Missing
    Set found = ThisWorkbook.Names(areaLabel).RefersToRange
    On Error GoTo 0
    If InStr(found.Address, ",") > 0 Then Refuse "The engine name " & areaLabel & " must refer to one continuous area."
    Set EngineSheetRead_Area = found
    Exit Function
Missing:
    Resume Refused
Refused:
    On Error GoTo 0
    Refuse "A required engine name is missing: " & areaLabel & ". Use the current workbook release."
End Function

' The text one named cell holds. A blank, a number or a calculation error is refused.
Public Function EngineSheetRead_Text(ByVal areaLabel As String) As String
    Dim held As Variant
    held = EngineSheetRead_Area(areaLabel).Value2
    If IsArray(held) Then Refuse "The engine name " & areaLabel & " must refer to one cell."
    If IsError(held) Then Refuse "The cell " & areaLabel & " holds a calculation error."
    If VarType(held) <> vbString Then Refuse "The cell " & areaLabel & " holds no text."
    EngineSheetRead_Text = held
End Function

' The live context: one text for every driving input and the engine version.
Public Function EngineSheetRead_LiveContext() As String
    Dim context As String
    context = EngineSheetRead_Text("Engine_LiveContext")
    If Len(context) = 0 Then Refuse "The live context is empty."
    EngineSheetRead_LiveContext = context
End Function

' The status the workbook's formula shows for the base result or the market batch.
Public Function EngineSheetRead_Status(ByVal runKind As Long) As String
    If runKind = ENGINE_RUN_BASE Then
        EngineSheetRead_Status = EngineSheetRead_Text("Engine_BaseStatus")
    Else
        EngineSheetRead_Status = EngineSheetRead_Text("Engine_MarketStatus")
    End If
End Function

' The label of one input block. Its range is named Engine_In_<label>.
Private Function BlockTitle(ByVal blockIndex As Long) As String
    Select Case blockIndex
        Case ENGINE_BLOCK_PLAN
            BlockTitle = "Plan"
        Case ENGINE_BLOCK_MARKET
            BlockTitle = "Market"
        Case ENGINE_BLOCK_VIEW
            BlockTitle = "View"
        Case ENGINE_BLOCK_SAMPLES
            BlockTitle = "Samples"
        Case Else
            Refuse "No such input block."
    End Select
End Function

' Copy one cell into the typed store as the type the cell holds.
Private Sub LoadCell(ByVal blockIndex As Long, ByVal r As Long, ByVal c As Long, ByVal held As Variant)
    If IsError(held) Then Refuse "An input cell holds a calculation error."
    Select Case VarType(held)
        Case vbEmpty
            ' A blank cell stays blank.
        Case vbDouble
            EngineInputs_PutNumber blockIndex, r, c, held
        Case vbString
            EngineInputs_PutText blockIndex, r, c, held
        Case vbBoolean
            EngineInputs_PutFlag blockIndex, r, c, held
        Case Else
            Refuse "An input cell holds a value that is not a number, a text or a logical value."
    End Select
End Sub

' Read one block with one Range.Value2 and copy it into the typed store.
Private Sub LoadBlock(ByVal blockLabel As String)
    Dim held As Variant
    Dim blockIndex As Long
    Dim rowTotal As Long
    Dim columnTotal As Long
    Dim r As Long
    Dim c As Long
    held = EngineSheetRead_Area("Engine_In_" & blockLabel).Value2
    If Not IsArray(held) Then
        blockIndex = EngineInputs_AddBlock(blockLabel, 1, 1)
        LoadCell blockIndex, 1, 1, held
        Exit Sub
    End If
    rowTotal = UBound(held, 1)
    columnTotal = UBound(held, 2)
    blockIndex = EngineInputs_AddBlock(blockLabel, rowTotal, columnTotal)
    For r = 1 To rowTotal
        For c = 1 To columnTotal
            LoadCell blockIndex, r, c, held(r, c)
        Next c
    Next r
End Sub

' Load every input block into the typed store and return the live context they belong to.
' The workbook's version cell must equal this engine's version.
Public Function EngineSheetRead_Load() As String
    Dim blockIndex As Long
    If StrComp(EngineSheetRead_Text("Engine_Version"), ENGINE_VERSION, vbBinaryCompare) <> 0 Then
        Refuse "The workbook's engine version does not match its macros. Use the workbook and macros from the same release."
    End If
    EngineInputs_Clear
    For blockIndex = 1 To ENGINE_BLOCK_TOTAL
        LoadBlock BlockTitle(blockIndex)
    Next blockIndex
    EngineSheetRead_Load = EngineSheetRead_LiveContext()
End Function

' Only a missing entry and an empty string count as blank. Zero is an entered value.
Private Function ExpenseBlank(ByVal entry As Variant) As Boolean
    ExpenseBlank = IsEmpty(entry)
    If VarType(entry) = vbString Then ExpenseBlank = (Len(entry) = 0)
End Function

' Keep the years sorted while adding each amount exactly once in entry order.
Private Sub AddExpense(ByRef yearsIn() As Double, ByRef totals() As Double, ByRef used As Long, _
                       ByVal calendarYear As Double, ByVal amount As Double)
    Dim i As Long
    Dim j As Long
    i = 1
    Do While i <= used
        If yearsIn(i) = calendarYear Then
            totals(i) = totals(i) + amount
            Exit Sub
        End If
        If yearsIn(i) > calendarYear Then Exit Do
        i = i + 1
    Loop
    For j = used To i Step -1
        yearsIn(j + 1) = yearsIn(j)
        totals(j + 1) = totals(j)
    Next j
    yearsIn(i) = calendarYear
    totals(i) = 0# + amount
    used = used + 1
End Sub

' Rule: reject invalid expenses before adding any rows to the typed store.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.scenario:_one_offs
Private Sub LoadExpenses(ByRef valuesIn As Variant)
    Dim yearsIn(1 To 8) As Double
    Dim totals(1 To 8) As Double
    Dim used As Long
    Dim b As Long
    Dim i As Long
    Dim rowLabel As String
    Dim amount As Double
    Dim calendarYear As Double
    If UBound(valuesIn, 1) <> 9 Or UBound(valuesIn, 2) <> 2 Then Refuse "Expected Inputs!B75:C83."
    If Not ExpenseBlank(valuesIn(9, 1)) Then Refuse "Move Inputs!B83 to rows 75 through 82."
    If Not ExpenseBlank(valuesIn(9, 2)) Then Refuse "Move Inputs!C83 to rows 75 through 82."
    For i = 1 To 8
        rowLabel = CStr(74 + i)
        amount = 0#
        If Not ExpenseBlank(valuesIn(i, 2)) Then
            If VarType(valuesIn(i, 2)) <> vbDouble Then Refuse "Enter a number at Inputs!C" & rowLabel
            amount = valuesIn(i, 2)
            If amount < 0# Then Refuse "Enter a nonnegative amount at Inputs!C" & rowLabel
            If amount > 1000000000000# Then Refuse "InputAboveCap: Inputs!C" & rowLabel
        End If
        If Not ExpenseBlank(valuesIn(i, 1)) Or amount <> 0# Then
            If VarType(valuesIn(i, 1)) <> vbDouble Then Refuse "Enter a year at Inputs!B" & rowLabel
            calendarYear = valuesIn(i, 1)
            If calendarYear < 1900# Or calendarYear > 9999# Or Fix(calendarYear) <> calendarYear Then
                Refuse "Enter a whole year from 1900 through 9999 at Inputs!B" & rowLabel
            End If
            AddExpense yearsIn(), totals(), used, calendarYear, amount
        End If
    Next i
    If used = 0 Then
        b = EngineInputs_AddBlock("OneOffs", 1, 2)
        Exit Sub
    End If
    b = EngineInputs_AddBlock("OneOffs", used, 2)
    For i = 1 To used
        EngineInputs_PutNumber b, i, 1, yearsIn(i)
        EngineInputs_PutNumber b, i, 2, totals(i)
    Next i
End Sub
' End of expense array reader.

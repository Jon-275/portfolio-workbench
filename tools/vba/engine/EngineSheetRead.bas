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

' The context is one cell in a fixture or a row of nonempty text chunks in a product.
Public Function EngineSheetRead_LiveContext() As Variant
    Dim area As Range
    Dim held As Variant
    Set area = EngineSheetRead_Area("Engine_LiveContext")
    held = area.Value2
    If IsArray(held) Then EngineSheetRead_ValidateContext area, 13
    EngineSheetRead_RequireChunks held
    EngineSheetRead_LiveContext = held
End Function

' Require the declared number of adjacent cells, on this workbook's own state sheet.
Public Sub EngineSheetRead_ValidateContext(ByVal area As Range, ByVal r As Long)
    Dim width As Variant
    Dim expected As String
    width = EngineSheetRead_Area("Engine_ChunkCount").Value2
    If VarType(width) <> vbDouble Then Refuse "Missing context size."
    If width < 2 Or width > 9 Or Fix(width) <> width Then Refuse "Invalid context size."
    If Not (area.Worksheet Is ThisWorkbook.Worksheets("Engine_State")) Then Refuse "Invalid context sheet."
    expected = "$B$" & CStr(r) & ":$" & Chr$(65 + CLng(width)) & "$" & CStr(r)
    If area.Address <> expected Then Refuse "Expected the context in " & expected
End Sub

' Every live chunk must be complete before any result is written.
Public Sub EngineSheetRead_RequireChunks(ByVal held As Variant)
    Dim c As Long
    Dim chunk As String
    If Not IsArray(held) Then
        If VarType(held) <> vbString Then Refuse "The live context is missing."
        If Len(held) = 0 Then Refuse "The live context is empty."
        Exit Sub
    End If
    If UBound(held, 1) <> 1 Or UBound(held, 2) < 2 Then Refuse "Expected one row of context chunks."
    For c = 1 To UBound(held, 2)
        If VarType(held(1, c)) <> vbString Then Refuse "Check context chunk " & CStr(c)
        chunk = held(1, c)
        If Len(chunk) = 0 Or Len(chunk) > 8000 Then Refuse "Invalid length of context chunk " & CStr(c)
        If Mid$(chunk, Len(chunk), 1) <> "|" Then Refuse "Incomplete context chunk " & CStr(c)
        If c = 1 Then
            If InStr(1, chunk, "engine-context-v2|", vbBinaryCompare) <> 1 Then Refuse "Invalid context version."
        Else
            If Mid$(chunk, 1, 1) <> "v" And Mid$(chunk, 1, 1) <> "f" Then Refuse "Invalid context marker."
        End If
    Next c
End Sub

' Blank prior cells can be restored. A change of type, position or boundary is a change of context.
Public Function EngineSheetRead_Matches(ByVal held As Variant, ByVal expected As Variant) As Boolean
    Dim c As Long
    If IsArray(held) <> IsArray(expected) Then Exit Function
    If Not IsArray(held) Then
        If IsEmpty(held) And IsEmpty(expected) Then EngineSheetRead_Matches = True
        If VarType(held) = vbString And VarType(expected) = vbString Then
            EngineSheetRead_Matches = (StrComp(held, expected, vbBinaryCompare) = 0)
        End If
        Exit Function
    End If
    If UBound(held, 1) <> 1 Or UBound(expected, 1) <> 1 Then Exit Function
    If UBound(held, 2) <> UBound(expected, 2) Then Exit Function
    For c = 1 To UBound(held, 2)
        If VarType(held(1, c)) <> VarType(expected(1, c)) Then Exit Function
        If Not IsEmpty(held(1, c)) Then
            If VarType(held(1, c)) <> vbString Then Exit Function
            If StrComp(held(1, c), expected(1, c), vbBinaryCompare) <> 0 Then Exit Function
        End If
    Next c
    EngineSheetRead_Matches = True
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
            Refuse "Unsupported type " & CStr(VarType(held)) & " at input row " & CStr(r)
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
Public Function EngineSheetRead_Load() As Variant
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

' Generated by engine_context.reader_mapping. Keep the membership exact.
Private Function PlanEntry(ByVal r As Long) As Boolean
    Select Case r
        Case 4, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 25, 26, 27, 28
            PlanEntry = True
        Case 29, 30, 31, 32, 33, 34, 35, 36, 37, 38, 39, 40, 41, 42, 43
            PlanEntry = True
        Case 44, 45, 46, 47, 48, 49, 50, 51, 52, 53, 54, 55, 56, 57, 58
            PlanEntry = True
        Case 59, 60, 61, 62, 67, 68, 69, 72, 86, 87, 88, 89, 90, 91, 92
            PlanEntry = True
        Case 93, 94, 95, 96, 97, 98, 101, 102, 103, 104, 105, 106, 107, 108, 109
            PlanEntry = True
        Case 110, 111, 112, 113, 114, 115, 116, 117, 118, 119, 120, 121, 122, 123, 124
            PlanEntry = True
        Case 126, 127, 128, 130, 131, 132, 137, 138, 139, 140, 141
            PlanEntry = True
    End Select
End Function

' Keep unused spouse values out of the calculation.
Private Sub ApplySingleDefaults(ByRef held As Variant)
    held(9, 1) = 0#
    held(11, 1) = 1#
    held(54, 1) = 999#
    held(55, 1) = 0#
    held(56, 1) = 1#
    held(57, 1) = 1#
    held(90, 1) = 1#
    held(91, 1) = 1#
    held(92, 1) = 0#
    held(94, 1) = 0#
    held(96, 1) = 126#
    held(103, 1) = 0#
    held(105, 1) = 126#
    held(107, 1) = 0#
    held(109, 1) = 0#
    held(111, 1) = 0#
    held(113, 1) = 0#
    held(115, 1) = 0#
    held(117, 1) = 0#
    held(118, 1) = 0#
    held(120, 1) = 0#
    held(126, 1) = 1#
End Sub

' Check each link before using its resolved year or amount.
Private Function ExpenseLink(ByVal r As Long, ByVal c As Long) As String
    Select Case 2 * r + c
        Case 3
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$B$121),"""",'Plan Inputs'!$B$121)"
        Case 4
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$C$121),"""",'Plan Inputs'!$C$121)"
        Case 5
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$B$122),"""",'Plan Inputs'!$B$122)"
        Case 6
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$C$122),"""",'Plan Inputs'!$C$122)"
        Case 7
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$B$123),"""",'Plan Inputs'!$B$123)"
        Case 8
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$C$123),"""",'Plan Inputs'!$C$123)"
        Case 9
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$B$124),"""",'Plan Inputs'!$B$124)"
        Case 10
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$C$124),"""",'Plan Inputs'!$C$124)"
        Case 11
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$B$125),"""",'Plan Inputs'!$B$125)"
        Case 12
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$C$125),"""",'Plan Inputs'!$C$125)"
        Case 13
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$B$126),"""",'Plan Inputs'!$B$126)"
        Case 14
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$C$126),"""",'Plan Inputs'!$C$126)"
        Case 15
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$B$127),"""",'Plan Inputs'!$B$127)"
        Case 16
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$C$127),"""",'Plan Inputs'!$C$127)"
        Case 17
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$B$128),"""",'Plan Inputs'!$B$128)"
        Case 18
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$C$128),"""",'Plan Inputs'!$C$128)"
    End Select
End Function

' Locate the editable source independently of the resolved input block.
Private Function ExpenseSource() As Range
    Set ExpenseSource = ThisWorkbook.Worksheets("Plan Inputs").Range("B121:C128")
End Function

' All five ranges must refer to this workbook's own input cells.
Private Sub ReadBaseAreas(ByRef jurisdiction As String)
    ReadBaseArea "Plan", "Inputs", "$B$1:$B$141", jurisdiction
    ReadBaseArea "Law", "Tax_Tables", "$A$1:$H$265", jurisdiction
    ReadBaseArea "Mix", "Engine_State", "$B$23:$F$40", jurisdiction
    ReadBaseArea "OneOffs", "Inputs", "$B$75:$C$83", jurisdiction
    ReadBaseArea "Rules", "Engine_State", "$B$17:$B$20", jurisdiction
End Sub

' Rule: only a return used in the base horizon enters the active plan.
' Source: record:the-year-opening-in-vba
' Python: irmaa_history:covered_beneficiaries
Private Function ReturnUsed(ByRef held As Variant, ByVal position As Long) As Boolean
    Dim age As Double
    age = held(8, 1) + position
    If held(101, 1) <> 1# Or age < held(10, 1) Or age > held(53, 1) Then Exit Function
    If held(104, 1) < 126# And age >= held(104, 1) Then
        ReturnUsed = True
        Exit Function
    End If
    If held(137, 1) = "Single" Or age > held(54, 1) Then Exit Function
    ReturnUsed = (held(105, 1) < 126# And held(9, 1) + position >= held(105, 1))
End Function

' Rule: keep the resolved survivor amount. Default only an unentered medical rate.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.plan_inputs:_entered
Private Sub ReadPlanEntries(ByRef held As Variant, ByRef jurisdiction As String)
    Dim b As Long
    Dim r As Long
    Dim k As Long
    Dim place As String
    If VarType(held(137, 1)) = vbString Then
        If held(137, 1) = "Single" Then ApplySingleDefaults held
    End If
    For r = 1 To PLAN_ROW_TOTAL
        If PlanEntry(r) Or r = 136 Then
            place = "Inputs!B" & CStr(r)
            If IsError(held(r, 1)) Then Refuse "Calculation error at " & place
            Select Case r
                Case 7, 136, 137
                    If VarType(held(r, 1)) <> vbString Then Refuse "Expected text at " & place
                    If Len(Trim$(held(r, 1))) = 0 Then Refuse "Missing text at " & place
                Case 122, 123, 138 To 141
                    If ExpenseBlank(held(r, 1)) Then held(r, 1) = Empty
                Case Else
                    If ExpenseBlank(held(r, 1)) Then
                        If r = 132 Then held(r, 1) = held(14, 1)
                        If r = 72 Then held(r, 1) = 0#
                        If r >= 102 And r <= 124 Then
                            If held(101, 1) = 0# Then held(r, 1) = 0#
                        End If
                    End If
                    If VarType(held(r, 1)) <> vbDouble Then Refuse "Expected a number at " & place
            End Select
        End If
    Next r
    jurisdiction = held(136, 1)
    If held(137, 1) <> "Single" And held(137, 1) <> "Joint" Then Refuse "Check the profile at Inputs!B137."
    For k = 1 To 2
        If ReturnUsed(held, k) Then
            If VarType(held(121 + k, 1)) <> vbDouble Then Refuse "Check Inputs!B" & CStr(121 + k)
            If VarType(held(137 + k, 1)) <> vbString Then Refuse "Check Inputs!B" & CStr(137 + k)
            If VarType(held(139 + k, 1)) <> vbDouble Then Refuse "Check Inputs!B" & CStr(139 + k)
        Else
            held(121 + k, 1) = -1#
            held(137 + k, 1) = Empty
            held(139 + k, 1) = Empty
        End If
    Next k
    b = EngineInputs_AddBlock("Plan", PLAN_ROW_TOTAL, 1)
    For r = 1 To PLAN_ROW_TOTAL
        If PlanEntry(r) Then
            If Not IsEmpty(held(r, 1)) Then LoadCell b, r, 1, held(r, 1)
        End If
    Next r
End Sub

' Match the numeric literals of the tax tables. Do not import a formula's cached number.
Private Sub ReadLiterals(ByRef held As Variant, ByRef expressions As Variant)
    Dim b As Long
    Dim r As Long
    Dim c As Long
    Dim place As String
    b = EngineInputs_AddBlock("Law", LAW_ROW_TOTAL, LAW_COLUMN_TOTAL)
    For r = 1 To LAW_ROW_TOTAL
        For c = 1 To LAW_COLUMN_TOTAL
            place = "Tax_Tables!" & Chr$(64 + c) & CStr(r)
            If IsError(held(r, c)) Then Refuse "Calculation error at " & place
            If FormulaEntry(expressions(r, c)) Then GoTo NextLawCell
            If VarType(held(r, c)) = vbBoolean Then Refuse "Expected a law literal at " & place
            If VarType(held(r, c)) = vbDouble Then
                LoadCell b, r, c, held(r, c)
            End If
NextLawCell:
        Next c
    Next r
End Sub

' Range.Formula can represent numeric constants as strings too.
Private Function FormulaEntry(ByVal content As Variant) As Boolean
    If VarType(content) = vbString Then FormulaEntry = (InStr(1, content, "=") = 1)
End Function

' Entry cells are literals. The protected mirrors must match their source even on a blank row.
Private Sub ValidateExpenseLinks(ByRef held As Variant, ByRef expressions As Variant, _
                                 ByRef literalValues As Variant, ByRef literalExpressions As Variant)
    Dim r As Long
    Dim c As Long
    Dim place As String
    For c = 1 To 2
        For r = 1 To 8
            place = "Inputs!" & Chr$(65 + c) & CStr(74 + r)
            If FormulaEntry(literalExpressions(r, c)) Then Refuse "Enter a literal for " & place
            If IsError(literalValues(r, c)) Or IsError(held(r, c)) Then Refuse "Calculation error at " & place
            If VarType(expressions(r, c)) <> vbString Then Refuse "Missing link at " & place
            If expressions(r, c) <> ExpenseLink(r, c) Then Refuse "Changed link at " & place
            If ExpenseBlank(literalValues(r, c)) Then
                If Not ExpenseBlank(held(r, c)) Then Refuse "Recalculate " & place
            Else
                If VarType(literalValues(r, c)) <> VarType(held(r, c)) Then Refuse "Recalculate " & place
                If literalValues(r, c) <> held(r, c) Then Refuse "Recalculate " & place
            End If
        Next r
        If FormulaEntry(expressions(9, c)) Then Refuse "Remove the formula at Inputs!" & Chr$(65 + c) & "83"
    Next c
End Sub

' Gather one area only after checking its workbook, sheet and full address.
Private Sub ReadBaseArea(ByVal blockLabel As String, ByVal sheetLabel As String, _
                         ByVal expected As String, ByRef jurisdiction As String)
    Dim area As Range
    Dim held As Variant
    Dim expressions As Variant
    Dim literalValues As Variant
    Dim literalExpressions As Variant
    Dim b As Long
    Dim r As Long
    Dim c As Long
    Dim place As String
    Set area = EngineSheetRead_Area("Engine_In_" & blockLabel)
    If Not (area.Worksheet.Parent Is ThisWorkbook) Then Refuse "Foreign input block " & blockLabel
    If Not (area.Worksheet Is ThisWorkbook.Worksheets(sheetLabel)) Or area.Address <> expected Then Refuse "Expected " & sheetLabel & "!" & expected
    held = area.Value2
    Select Case blockLabel
        Case "Plan"
            ReadPlanEntries held, jurisdiction
        Case "Law"
            expressions = area.Formula
            ReadLiterals held, expressions
        Case "OneOffs"
            expressions = area.Formula
            literalValues = ExpenseSource().Value2
            literalExpressions = ExpenseSource().Formula
            ValidateExpenseLinks held, expressions, literalValues, literalExpressions
            LoadExpenses held
        Case "Mix", "Rules"
            b = EngineInputs_AddBlock(blockLabel, UBound(held, 1), UBound(held, 2))
            For r = 1 To UBound(held, 1)
                For c = 1 To UBound(held, 2)
                    place = sheetLabel & "!" & area.Cells(r, c).Address
                    If IsError(held(r, c)) Then Refuse "Calculation error at " & place
                    If blockLabel = "Rules" Then
                        If VarType(held(r, c)) <> vbBoolean Then Refuse "Expected a logical value at " & place
                    ElseIf r = 1 Then
                        If VarType(held(r, c)) <> vbString Then Refuse "Expected an asset name at " & place
                    Else
                        If VarType(held(r, c)) <> vbDouble Then Refuse "Expected a number at " & place
                    End If
                    LoadCell b, r, c, held(r, c)
                Next c
            Next r
        Case Else
            Refuse "Unexpected input block " & blockLabel
    End Select
End Sub

' Return the selected jurisdiction only after a complete load of all five typed blocks.
Public Function EngineSheetRead_BaseInputs() As String
    Dim jurisdiction As String
    Dim reason As String
    EnginePlan_Reset
    EngineInputs_Clear
    On Error GoTo Rejected
    ReadBaseAreas jurisdiction
    EnginePlan_LoadBase
    EngineSheetRead_BaseInputs = jurisdiction
    Exit Function
Rejected:
    reason = Err.Description
    Resume Discard
Discard:
    On Error GoTo 0
    EnginePlan_Reset
    EngineInputs_Clear
    Refuse reason
End Function

Attribute VB_Name = "EngineSheetRead"
Option Explicit

' The sheet reader. Excel only: this is the one module that reads the workbook.
'
' Each input block is read with one Range.Value2 and copied cell by cell into the typed
' store of EngineInputs, so the kernel never holds a Variant (port rules 2 and 15). The
' live context is one text cell that the workbook's own formulas build; nothing here
' turns a number into text (port rule 16). This module assigns no cell.

' What a last birth year of the start ages on Tax_Tables must be, after the name of its cell.
Private Const NOT_A_LAST_YEAR As String = " needs a whole year that is not before the first birth year of its row."

' Stop with the engine's error number and a plain reason.
' Rule: a read that is refused stops the run before anything is written.
' Source: record:run-states-and-invariants
Private Sub Refuse(ByVal reason As String)
    Err.Raise ENGINE_ERROR, "EngineSheetRead", reason
End Sub

' The one continuous area a workbook name refers to. A missing name is refused.
' Rule: each input block is one named range, read once.
' Source: record:the-engine-skeleton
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
' Rule: a cell read as a kind it does not hold is an error.
' Source: record:the-engine-skeleton
Public Function EngineSheetRead_Text(ByVal areaLabel As String) As String
    Dim held As Variant
    held = EngineSheetRead_Area(areaLabel).Value2
    If IsArray(held) Then Refuse "The engine name " & areaLabel & " must refer to one cell."
    If IsError(held) Then Refuse "The cell " & areaLabel & " holds a calculation error."
    If VarType(held) <> vbString Then Refuse "The cell " & areaLabel & " holds no text."
    EngineSheetRead_Text = held
End Function

' Read the live context and check its form.
' The context is one cell in a fixture or a row of nonempty text chunks in a product.
' Rule: the engine reads the context that the workbook's formula built, and builds none itself.
' Source: record:the-context-marks-each-kind-of-cell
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
' Rule: both context rows are on this Engine_State, begin in column B and have the declared count.
' Source: record:written-rows-close-the-display-boundary
Public Sub EngineSheetRead_ValidateContext(ByVal area As Range, ByVal r As Long)
    Dim width As Variant
    Dim expected As String
    width = EngineSheetRead_Area("Engine_ChunkCount").Value2
    If VarType(width) <> vbDouble Then Refuse "Missing context size."
    If width < 2 Or width > 9 Or Fix(width) <> width Then Refuse "Invalid context size."
    If Not EngineSheetRead_Owns(area, "Engine_State") Then Refuse "Invalid context sheet."
    expected = "$B$" & CStr(r) & ":$" & Chr$(65 + CLng(width)) & "$" & CStr(r)
    If area.Address <> expected Then Refuse "Expected the context in " & expected
End Sub

' Refuse a live context with a missing, empty or incomplete chunk.
' Every live chunk must be complete before any result is written.
' Rule: a missing, nontext, empty or overlong chunk is refused before writing.
' Source: record:written-rows-close-the-display-boundary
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
        If Len(chunk) = 0 Or Len(chunk) > 32767 Then Refuse "Invalid length of context chunk " & CStr(c)
        If Mid$(chunk, Len(chunk), 1) <> "|" Then Refuse "Incomplete context chunk " & CStr(c)
        If c = 1 Then
            If InStr(1, chunk, "engine-context-v2|", vbBinaryCompare) <> 1 Then Refuse "Invalid context version."
        Else
            If Mid$(chunk, 1, 1) <> "v" And Mid$(chunk, 1, 1) <> "f" Then Refuse "Invalid context marker."
        End If
    Next c
End Sub

' Whether two contexts are the same.
' Blank prior cells can be restored. A change of type, position or boundary is a change of context.
' Rule: the chunks are compared in binary mode, each at its own place.
' Source: record:written-rows-close-the-display-boundary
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
' Rule: the workbook's own status formula says whether a result is current.
' Source: record:run-states-and-invariants
Public Function EngineSheetRead_Status(ByVal runKind As Long) As String
    Dim area As Range
    Select Case runKind
        Case ENGINE_RUN_BASE
            EngineSheetRead_Status = EngineSheetRead_Text("Engine_BaseStatus")
        Case ENGINE_RUN_MARKET
            EngineSheetRead_Status = EngineSheetRead_Text("Engine_MarketStatus")
        Case ENGINE_RUN_COMPARE
            Set area = EngineSheetRead_DirectArea("Engine_ConversionStatus", "Engine_State", "$B$101")
            If Not FormulaEntry(area.Formula) Then Refuse "Missing comparison status formula."
            If VarType(area.Value2) <> vbString Then Refuse "Invalid comparison status."
            EngineSheetRead_Status = area.Value2
        Case Else
            Refuse "Unknown result status."
    End Select
End Function

' The label of one input block. Its range is named Engine_In_<label>.
' Rule: the blocks have one name and one order in every module.
' Source: record:written-rows-close-the-display-boundary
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
' Rule: the type that Range.Value2 returns gives the kind; a calculation error is refused.
' Source: record:the-context-marks-each-kind-of-cell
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
' Rule: a block is read with one Range.Value2.
' Source: record:vba-port-rules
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
' Rule: the context is read with the inputs, so the result can be stored with the context it came from.
' Source: record:the-context-marks-each-kind-of-cell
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

' Whether an expense entry is blank.
' Only a missing entry and an empty string count as blank. Zero is an entered value.
' Rule: a missing expense is told apart from an entered 0.
' Source: record:written-rows-close-the-display-boundary
Private Function ExpenseBlank(ByVal entry As Variant) As Boolean
    ExpenseBlank = IsEmpty(entry)
    If VarType(entry) = vbString Then ExpenseBlank = (Len(entry) = 0)
End Function

' Keep the years sorted while adding each amount exactly once in entry order.
' Rule: rows 75 to 82 add up in entry order within a year, and the years are kept in rising order.
' Source: record:written-rows-close-the-display-boundary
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

' Read the one-time expenses and store one total for each year.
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
' Whether the reader takes one row of the Plan block.
' Rule: only the generated Plan rows are read, and no other row can change a result.
' Source: record:written-rows-close-the-display-boundary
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
        Case 126, 127, 128, 130, 131, 132, 137, 138, 139, 140, 141, 143, 144, 145, 146
            PlanEntry = True
        Case 147, 148, 149, 150, 151, 152, 153
            PlanEntry = True
    End Select
End Function

' The rows a person may leave blank (input_order.OPTIONAL_BLANKS).
' Rule: these rows may be blank, and a blank there is never read as 0.
' Source: record:inputs-that-v180-adds
Private Function PlanBlank(ByVal r As Long) As Boolean
    Select Case r
        Case 67, 122, 123, 138, 139, 140, 141, 143, 148, 149, 150, 151, 152, 153
            PlanBlank = True
    End Select
End Function

' Keep unused spouse values out of the calculation.
' Rule: a Single plan has fixed values in the spouse rows and does not use what is typed there.
' Source: record:inputs-that-v180-adds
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
    held(146, 1) = 0#
    held(147, 1) = 67#
    held(149, 1) = Empty
    held(151, 1) = Empty
    held(153, 1) = Empty
End Sub

' The formula that one expense cell of Inputs must hold.
' Check each link before using its resolved year or amount.
' Rule: each generated link to Plan Inputs is checked against the built workbook.
' Source: record:written-rows-close-the-display-boundary
Private Function ExpenseLink(ByVal r As Long, ByVal c As Long) As String
    Select Case 2 * r + c
        Case 3
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$B$132),"""",'Plan Inputs'!$B$132)"
        Case 4
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$C$132),"""",'Plan Inputs'!$C$132)"
        Case 5
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$B$133),"""",'Plan Inputs'!$B$133)"
        Case 6
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$C$133),"""",'Plan Inputs'!$C$133)"
        Case 7
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$B$134),"""",'Plan Inputs'!$B$134)"
        Case 8
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$C$134),"""",'Plan Inputs'!$C$134)"
        Case 9
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$B$135),"""",'Plan Inputs'!$B$135)"
        Case 10
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$C$135),"""",'Plan Inputs'!$C$135)"
        Case 11
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$B$136),"""",'Plan Inputs'!$B$136)"
        Case 12
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$C$136),"""",'Plan Inputs'!$C$136)"
        Case 13
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$B$137),"""",'Plan Inputs'!$B$137)"
        Case 14
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$C$137),"""",'Plan Inputs'!$C$137)"
        Case 15
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$B$138),"""",'Plan Inputs'!$B$138)"
        Case 16
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$C$138),"""",'Plan Inputs'!$C$138)"
        Case 17
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$B$139),"""",'Plan Inputs'!$B$139)"
        Case 18
            ExpenseLink = "=IF(ISBLANK('Plan Inputs'!$C$139),"""",'Plan Inputs'!$C$139)"
    End Select
End Function

' The cell where a person enters the start age of required withdrawals for the selected scenario.
' Rule: the refusal names the cell on Plan Inputs that the person can change.
' Source: record:inputs-that-v180-adds
Private Function StartAgePlace(ByVal scenario As Double) As String
    StartAgePlace = "Plan Inputs!" & Mid$("DEF", CLng(scenario), 1) & "92"
End Function

' The cell where a person enters the Social Security claim age for the selected scenario.
' Rule: the refusal names the cell on Plan Inputs that the person can change.
' Source: record:inputs-that-v180-adds
Private Function ClaimAgePlace(ByVal scenario As Double) As String
    ClaimAgePlace = "Plan Inputs!" & Mid$("DEF", CLng(scenario), 1) & "22"
End Function

' What is wrong with a past return, by scenario, return and the number ReturnGap gives.
' Rule: a past return that is needed and missing is never estimated; the text says what to enter.
' Source: doc:docs/model-methods.md#medicare-income-surcharges
Private Function ReturnRefusal(ByVal scenario As Double, ByVal position As Long, ByVal gap As Long) As String
    Dim reason As String
    Select Case 4 * position + gap
        Case 5
            reason = "47: Enter MFJ (married filing jointly) or Single for the return before the opening year on Plan Inputs row 47."
        Case 6
            reason = "47: Two covered people need joint return information for the return before the opening year on Plan Inputs row 47."
        Case 7
            reason = "49: Enter Medicare income for the return before the opening year on Plan Inputs row 49."
        Case 8
            reason = "48: Enter the matching tax year for the return before the opening year on Plan Inputs row 48."
        Case 9
            reason = "50: Enter MFJ (married filing jointly) or Single for the opening-year return on Plan Inputs row 50."
        Case 10
            reason = "50: Two covered people need joint return information for the opening-year return on Plan Inputs row 50."
        Case 11
            reason = "52: Enter Medicare income for the opening-year return on Plan Inputs row 52."
        Case 12
            reason = "51: Enter the matching tax year for the opening-year return on Plan Inputs row 51."
    End Select
    ReturnRefusal = "Plan Inputs!" & Mid$("DEF", CLng(scenario), 1) & reason
End Function

' Locate the editable source independently of the resolved input block.
' Rule: the expenses are read where the person types them, and a formula there is refused.
' Source: record:written-rows-close-the-display-boundary
Private Function ExpenseSource() As Range
    Set ExpenseSource = ThisWorkbook.Worksheets("Plan Inputs").Range("B132:C139")
End Function

' Read the six input blocks of the plan.
' Each range must refer to this workbook's own input cells. The mix is made from the funds a person chose.
' Rule: the six blocks are read in the registry's order.
' Source: record:written-rows-close-the-display-boundary
Private Sub ReadBaseAreas(ByRef jurisdiction As String)
    ReadBaseArea "Plan", "Inputs", "$B$1:$B$153", jurisdiction
    ReadBaseArea "Law", "Tax_Tables", "$A$1:$H$265", jurisdiction
    ReadMix
    ReadBaseArea "OneOffs", "Inputs", "$B$75:$C$83", jurisdiction
    ReadBaseArea "Rules", "Engine_State", "$B$17:$B$20", jurisdiction
    ReadBaseArea "Sources", "Tax_Tables", "$A$410:$H$538", jurisdiction
End Sub

' Load each figure of the law sources (law_sources.FIGURES). Any other cell of the area stays blank.
' Rule: a law figure is a number or a blank, and anything else stops the calculation.
' Source: record:law-figures-of-the-source-blocks
Private Sub LoadSources(ByRef held As Variant)
    Dim b As Long
    b = EngineInputs_AddBlock("Sources", SOURCE_ROW_TOTAL, SOURCE_COLUMN_TOTAL)
    LoadFigures b, held, "B413 C413 B414 C414 B415 C415 B416 C416 B417 C417 B418 C418 B419 C419 B420 C420 B421 B422 B423 B424"
    LoadFigures b, held, "B441 C441 B442 C442 B443 C443 B444 C444 B445 C445 B446 C446 B447 C447 B448 C448 B449 C449 B450 C450"
    LoadFigures b, held, "B451 C451 B452 C452 B453 C453 B454 C454 B455 C455 B456 C456 B457 C457 B458 C458 B459 C459 B460 C460"
    LoadFigures b, held, "B461 B462 B463 B464 B465 B476 B477 B478 B479 B480 B481 B482 B483 B484 B485 B486 B487 B488 B498 B499"
    LoadFigures b, held, "B507 B508 B509 B510 B511 B512 C521 D521 B522 C522 D522 B523 C523 D523 B524 D524 B525 B535"
End Sub

' How many people need a past return for one of the first two plan years.
' Rule: the number of people with Medicare in plan year 1 or 2, whose surcharge tests a past return. With yearly healthcare
' budgets that is everyone alive of 65 or more in a retired year.
' Source: record:the-year-opening-in-vba
' Python: irmaa_history:covered_beneficiaries
Private Function ReturnUsed(ByRef held As Variant, ByVal position As Long, ByVal endAge As Double) As Long
    Dim age As Double
    Dim firstStart As Double
    Dim secondStart As Double
    age = held(8, 1) + position
    If age < held(10, 1) Or age > endAge Then Exit Function
    firstStart = 65
    secondStart = 65
    If held(101, 1) = 1# Then
        firstStart = held(104, 1)
        secondStart = held(105, 1)
    End If
    If firstStart < 126# And age >= firstStart Then ReturnUsed = 1
    If held(137, 1) = "Single" Or age > held(54, 1) Then Exit Function
    If secondStart < 126# And held(9, 1) + position >= secondStart Then ReturnUsed = ReturnUsed + 1
End Function

' The number of what is missing or wrong in a past return, or 0.
' Rule: a past return in use has a filing status, a joint one for two people, an income of 0 or more and its own year. The
' result is the first that is missing or wrong: 1 status, 2 joint, 3 income, 4 year, and 0 for none.
' Source: table:medicare_surcharge
' Python: irmaa_history:record_error
Private Function ReturnGap(ByRef held As Variant, ByVal position As Long, ByVal people As Long) As Long
    Dim filed As String
    If people = 0 Then Exit Function
    ReturnGap = 1
    If VarType(held(137 + position, 1)) <> vbString Then Exit Function
    filed = held(137 + position, 1)
    If StrComp(filed, "MFJ", vbBinaryCompare) <> 0 Then
        If StrComp(filed, "Single", vbBinaryCompare) <> 0 Then Exit Function
        ReturnGap = 2
        If people = 2 Then Exit Function
    End If
    ReturnGap = 3
    If VarType(held(121 + position, 1)) <> vbDouble Then Exit Function
    If held(121 + position, 1) < 0 Then Exit Function
    ReturnGap = 4
    If VarType(held(139 + position, 1)) <> vbDouble Then Exit Function
    If held(139 + position, 1) <> held(130, 1) + (position - 2) Then Exit Function
    ReturnGap = 0
End Function

' Refuse a rate or an income reference that the reports cannot divide by.
' Rule: the opening always needs the FI target. The selected retirement years alone use the reference ratio.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.plan_inputs:_entered
Private Sub CheckReportDivisors(ByVal rate As Double, ByVal referenceAmount As Double, ByVal openingAge As Double, _
                               ByVal retirementAge As Double, ByVal lastAge As Double)
    If rate <= 0 Then Refuse "Enter a positive safe withdrawal rate on Plan Inputs row 62 (Inputs!B41)."
    If referenceAmount < 0 Or (lastAge > openingAge And lastAge >= retirementAge And referenceAmount = 0) Then
        Refuse "Check the legacy Marketplace income reference on Plan Inputs row 119 (Inputs!B62)."
    End If
End Sub

' Refuse an entered start age that is out of range.
' Rule: an entered start age of required withdrawals is a whole number from 72 to 120.
' Source: table:rmd_start_age
' Python: risk_engine.scenario:check_start_age
Private Sub CheckStartAge(ByVal entry As Variant, ByVal place As String)
    Dim valid As Boolean
    If VarType(entry) = vbDouble Then
        If Fix(entry) = entry Then valid = (entry >= 72 And entry <= 120)
    End If
    If Not valid Then Refuse place & ": enter a whole age from 72 to 120, or leave it blank for the age the law sets."
End Sub

' Refuse an entered claim age that is out of range.
' Rule: a Social Security claim age is a whole number from 62 to 70.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.scenario:check_claim_age
Private Sub CheckClaimAge(ByVal entry As Variant, ByVal place As String)
    Dim valid As Boolean
    If VarType(entry) = vbDouble Then
        If Fix(entry) = entry Then valid = (entry >= 62 And entry <= 70)
    End If
    If Not valid Then
        Refuse place & ": enter a whole Social Security claim age from 62 to 70. If you have claimed, enter your age then. " & _
               "If you claimed after 70, or are over 70 and have not claimed, enter 70. With no benefit, enter 0 for it and any of these ages."
    End If
End Sub

' Check the plan's entries and put them into the typed store.
' Rule: keep the survivor's share as entered. Default only an unentered medical rate.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.plan_inputs:_entered
Private Sub ReadPlanEntries(ByRef held As Variant, ByRef jurisdiction As String)
    Dim b As Long
    Dim r As Long
    Dim k As Long
    Dim place As String
    Const HISTORY_END_AGE As Long = 105
    Dim historyAge As Double
    Dim gap As Long
    If VarType(held(137, 1)) = vbString Then
        If held(137, 1) = "Single" Then ApplySingleDefaults held
    End If
    For r = 1 To PLAN_ROW_TOTAL
        If PlanEntry(r) Or r = 136 Then
            place = "Inputs!B" & CStr(r)
            If IsError(held(r, 1)) Then Refuse "Calculation error at " & place
            If PlanBlank(r) And ExpenseBlank(held(r, 1)) Then
                held(r, 1) = Empty
            ElseIf r = 67 Then
                CheckStartAge held(r, 1), StartAgePlace(held(4, 1))
            ElseIf r = 45 Then
                CheckClaimAge held(r, 1), ClaimAgePlace(held(4, 1))
            Else
                Select Case r
                    Case 7, 136, 137
                        If VarType(held(r, 1)) <> vbString Then Refuse "Expected text at " & place
                        If Len(Trim$(held(r, 1))) = 0 Then Refuse "Missing text at " & place
                    Case 122, 123, 138 To 141
                        ' The dated returns are checked below, where the plan uses them.
                    Case Else
                        If ExpenseBlank(held(r, 1)) Then
                            If r = 132 Then held(r, 1) = held(14, 1)
                            If r = 72 Then held(r, 1) = 0#
                            ' The plan status refuses a blank HSA owner while the account holds money. Without money it is 1.
                            If r = 121 Then held(r, 1) = 1#
                            If r >= 102 And r <= 120 Then
                                If held(101, 1) = 0# Then held(r, 1) = 0#
                            End If
                        End If
                        If VarType(held(r, 1)) <> vbDouble Then Refuse "Expected a number at " & place
                End Select
            End If
        End If
    Next r
    CheckReportDivisors held(41, 1), held(62, 1), held(8, 1), held(10, 1), held(53, 1)
    If held(25, 1) = 0# And held(51, 1) > 0# Then Refuse "Check taxable basis at Inputs!B25/B51."
    jurisdiction = held(136, 1)
    If held(137, 1) <> "Single" And held(137, 1) <> "Joint" Then Refuse "Check the profile at Inputs!B137."
    ' Keep the dated returns that longer market paths will use. A missing extra record
    ' cannot block the shorter base. MarketIdentity separately requires AL6 through Engine_State!AL3.
    historyAge = held(53, 1)
    If historyAge < HISTORY_END_AGE Then
        historyAge = HISTORY_END_AGE
        For k = 1 To 2
            If ReturnGap(held, k, ReturnUsed(held, k, historyAge)) > 0 Then
                historyAge = held(53, 1)
                Exit For
            End If
        Next k
    End If
    For k = 1 To 2
        If ReturnUsed(held, k, historyAge) > 0 Then
            gap = ReturnGap(held, k, ReturnUsed(held, k, historyAge))
            If gap > 0 Then Refuse ReturnRefusal(held(4, 1), k, gap)
        Else
            held(121 + k, 1) = CDbl(-1)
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

' Load the numbers of the tax tables into the Law block.
' Match the numeric literals of the tax tables. Do not import a formula's cached number.
' Rule: a number in Tax_Tables is law only when it is typed there, not when a formula gives it.
' Source: record:written-rows-close-the-display-boundary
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
            If r >= 99 And r <= 131 And (c = 2 Or (c = 8 And r <= 113)) Then CheckPositive held(r, c), place
            If VarType(held(r, c)) = vbBoolean Then Refuse "Expected a law literal at " & place
            If VarType(held(r, c)) = vbDouble Then
                LoadCell b, r, c, held(r, c)
            End If
NextLawCell:
        Next c
    Next r
End Sub

' Whether the content of a cell is a formula.
' Range.Formula can represent numeric constants as strings too.
' Rule: an entry must be a value, so a formula in its place is refused.
' Source: record:written-rows-close-the-display-boundary
Private Function FormulaEntry(ByVal content As Variant) As Boolean
    If VarType(content) = vbString Then FormulaEntry = (InStr(1, content, "=") = 1)
End Function

' Check the expense entries and the cells of Inputs that repeat them.
' Entry cells are literals. The protected mirrors must match their source even on a blank row.
' Rule: each generated link must be intact, and its editable source must hold no formula.
' Source: record:written-rows-close-the-display-boundary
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

' The funds and the two chosen mixes of the plan, as the rows of the Mix block.
' Each cell is read as it is. The text for the person comes from EngineFunds_Resolve.
' Rule: the plan's assets come from the cells a person fills and the listed figures alone, checked in one order.
' Source: record:written-rows-close-the-display-boundary
' Python: risk_engine.scenario:fund_assets
Private Function MixRows() As Variant
    Dim assets As Worksheet
    Dim listed As Worksheet
    Dim chosen As Variant
    Dim tickers As Variant
    Dim mixes As Variant
    Dim starters As Variant
    Dim funds As Variant
    Dim table As Variant
    Dim held As Variant
    Dim numbers(1 To 2) As Double
    Dim k As Long
    chosen = ThisWorkbook.Worksheets("Inputs").Range("B15:B16").Value2
    For k = 1 To 2
        ' The error check names the entry that causes an error here.
        If IsError(chosen(k, 1)) Then CheckInputErrors
        If VarType(chosen(k, 1)) = vbDouble Then numbers(k) = chosen(k, 1)
    Next k
    Set assets = ThisWorkbook.Worksheets("Asset_Allocation")
    Set listed = ThisWorkbook.Worksheets("Fund_List")
    tickers = assets.Range("A6:A15").Value2
    mixes = assets.Range("B24:E69").Value2
    starters = assets.Range("A78:F82").Value2
    funds = listed.Range("A5:Q47").Value2
    table = listed.Range("AE4:BN39").Value2
    k = EngineFunds_Resolve(tickers, mixes, starters, funds, table, numbers(1), numbers(2), held)
    MixRows = held
End Function

' Load the Mix block: the names, the figures of each fund, the correlations and the shares of both mixes.
' Rule: a fund's name is a text and every figure a number, as the resolver gives them.
' Source: record:written-rows-close-the-display-boundary
Private Sub ReadMix()
    Dim held As Variant
    Dim b As Long
    Dim r As Long
    Dim c As Long
    held = MixRows()
    b = EngineInputs_AddBlock("Mix", UBound(held, 1), UBound(held, 2))
    For r = 1 To UBound(held, 1)
        For c = 1 To UBound(held, 2)
            LoadCell b, r, c, held(r, c)
        Next c
    Next r
End Sub

' Load some figures of the law source blocks into block b. CheckEntries has refused a formula before.
' Rule: a law figure is a number or a blank, and anything else stops the calculation.
' Source: record:law-figures-of-the-source-blocks
Private Sub LoadFigures(ByVal b As Long, ByRef held As Variant, ByVal places As String)
    Dim addresses() As String
    Dim i As Long
    Dim r As Long
    Dim c As Long
    addresses = Split(places, " ")
    For i = 0 To UBound(addresses)
        r = CLng(Mid$(addresses(i), 2)) - SOURCE_FIRST_ROW + 1
        c = Asc(Mid$(addresses(i), 1, 1)) - 64
        If Not ExpenseBlank(held(r, c)) Then
            If VarType(held(r, c)) <> vbDouble Then Refuse "Expected a number at Tax_Tables!" & addresses(i)
            LoadCell b, r, c, held(r, c)
        End If
    Next i
End Sub

' Refuse a law figure that is not a number above 0.
' Rule: a life-expectancy divisor, a contribution limit and the step of one are numbers above 0.
' Source: table:uniform_lifetime, table:contribution_limits
' Python: risk_engine.facts:_positive
Private Sub CheckPositive(ByVal value As Variant, ByVal place As String)
    If VarType(value) <> vbDouble Then Refuse place & " needs a number."
    If value <= 0 Then Refuse place & " needs a number above 0."
End Sub

' Name the cell of a Medicare surcharge figure no plan can use. The kernel checks the same figures without a cell's name.
' Rule: the five floors are above 0 and rise, an amount is 0 or more, and a minimum floor and the rounding are above 0.
' Source: table:medicare_surcharge
' Python: risk_engine.facts:surcharge_law
Private Sub CheckSurchargeFigures(ByRef held As Variant)
    Dim addresses() As String
    Dim i As Long
    Dim r As Long
    Dim place As String
    Dim value As Variant
    addresses = Split("C441 C442 C443 C444 C445 C451 C452 C453 C454 C455 C456 C457 C458 C459 C460 B461 B462 B463 B464 B465", " ")
    For i = 0 To UBound(addresses)
        place = "Tax_Tables!" & addresses(i)
        r = CLng(Mid$(addresses(i), 2)) - SOURCE_FIRST_ROW + 1
        value = held(r, Asc(Mid$(addresses(i), 1, 1)) - 64)
        If VarType(value) <> vbDouble Then Refuse place & " needs a number."
        If i >= 1 And i <= 4 Then
            If value <= held(r - 1, 3) Then Refuse place & " needs a number above Tax_Tables!" & addresses(i - 1) & "."
        ElseIf i >= 5 And i <= 14 Then
            If value < 0 Then Refuse place & " needs a number of 0 or more."
        ElseIf value <= 0 Then
            Refuse place & " needs a number above 0."
        End If
    Next i
End Sub

' Name the cell of a start-age figure no plan can use. The kernel checks the same figures without a cell's name.
' Rule: every bound, start age and status is there, and an age is a whole number from 72 to 120. A range of birth years
' starts the year after the one above it ends, and ends in a whole year.
' Source: table:rmd_start_age, table:uniform_lifetime
' Python: risk_engine.facts:rmd_start
Private Sub CheckStartFigures(ByRef held As Variant)
    Dim addresses() As String
    Dim i As Long
    Dim r As Long
    Dim place As String
    Dim value As Variant
    addresses = Split("C521 D521 B522 C522 D522 B523 C523 D523 B524 D524 B525", " ")
    For i = 0 To UBound(addresses)
        place = "Tax_Tables!" & addresses(i)
        r = CLng(Mid$(addresses(i), 2)) - SOURCE_FIRST_ROW + 1
        value = held(r, Asc(Mid$(addresses(i), 1, 1)) - 64)
        If VarType(value) <> vbDouble Then Refuse place & " needs a number."
        If Mid$(addresses(i), 1, 1) = "D" Then
            If Fix(value) <> value Or value < 72 Or value > 120 Then Refuse place & " needs a whole age from 72 to 120."
        ElseIf addresses(i) = "B525" Then
            If value <> 0 And value <> 1 Then Refuse place & " needs 0 for law or 1 for provisional."
        ElseIf Mid$(addresses(i), 1, 1) = "B" Then
            If value <> held(r - 1, 3) + 1 Then Refuse place & " needs the year after Tax_Tables!C" & CStr(r + SOURCE_FIRST_ROW - 2) & "."
        Else
            If Fix(value) <> value Then Refuse place & NOT_A_LAST_YEAR
            If addresses(i) <> "C521" Then
                If value < held(r, 2) Then Refuse place & NOT_A_LAST_YEAR
            End If
        End If
    Next i
    CheckPositive held(535 - SOURCE_FIRST_ROW + 1, 2), "Tax_Tables!B535"
End Sub

' Name the cell of a figure of the deduction for people aged 65 or over that no plan can use.
' Rule: the amount, the rate and the two starts are above 0, and the law's last tax year is not before its first.
' Source: table:senior_deduction
' Python: risk_engine.facts:senior_law
Private Sub CheckSenior(ByRef held As Variant)
    Dim r As Long
    Dim place As String
    For r = 507 To 512
        place = "Tax_Tables!B" & CStr(r)
        If r <= 510 Then
            CheckPositive held(r - SOURCE_FIRST_ROW + 1, 2), place
        Else
            If VarType(held(r - SOURCE_FIRST_ROW + 1, 2)) <> vbDouble Then Refuse place & " needs a number."
            If Fix(held(r - SOURCE_FIRST_ROW + 1, 2)) <> held(r - SOURCE_FIRST_ROW + 1, 2) Then Refuse place & " needs a whole year."
        End If
    Next r
    If held(512 - SOURCE_FIRST_ROW + 1, 2) < held(511 - SOURCE_FIRST_ROW + 1, 2) Then
        Refuse "Tax_Tables!B512 needs a year that is not before Tax_Tables!B511."
    End If
End Sub

' Gather one area only after checking its workbook, sheet and full address.
' Rule: a block that changed its sheet, address or shape is refused.
' Source: record:written-rows-close-the-display-boundary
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
    If Not EngineSheetRead_Owns(area, sheetLabel) Or area.Address <> expected Then Refuse "Expected " & sheetLabel & "!" & expected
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
        Case "Sources"
            LoadSources held
            CheckStartFigures held
            CheckPositive held(413 - SOURCE_FIRST_ROW + 1, 3), "Tax_Tables!C413"
            CheckPositive held(414 - SOURCE_FIRST_ROW + 1, 3), "Tax_Tables!C414"
            CheckPositive held(415 - SOURCE_FIRST_ROW + 1, 3), "Tax_Tables!C415"
            CheckPositive held(416 - SOURCE_FIRST_ROW + 1, 3), "Tax_Tables!C416"
            CheckPositive held(417 - SOURCE_FIRST_ROW + 1, 3), "Tax_Tables!C417"
            CheckPositive held(418 - SOURCE_FIRST_ROW + 1, 3), "Tax_Tables!C418"
            CheckPositive held(419 - SOURCE_FIRST_ROW + 1, 3), "Tax_Tables!C419"
            CheckPositive held(420 - SOURCE_FIRST_ROW + 1, 3), "Tax_Tables!C420"
            CheckPositive held(421 - SOURCE_FIRST_ROW + 1, 2), "Tax_Tables!B421"
            CheckPositive held(422 - SOURCE_FIRST_ROW + 1, 2), "Tax_Tables!B422"
            CheckPositive held(423 - SOURCE_FIRST_ROW + 1, 2), "Tax_Tables!B423"
            CheckPositive held(424 - SOURCE_FIRST_ROW + 1, 2), "Tax_Tables!B424"
            CheckSurchargeFigures held
            CheckPositive held(498 - SOURCE_FIRST_ROW + 1, 2), "Tax_Tables!B498"
            CheckPositive held(499 - SOURCE_FIRST_ROW + 1, 2), "Tax_Tables!B499"
            CheckSenior held
        Case "Rules"
            b = EngineInputs_AddBlock(blockLabel, UBound(held, 1), UBound(held, 2))
            For r = 1 To UBound(held, 1)
                For c = 1 To UBound(held, 2)
                    place = sheetLabel & "!" & area.Cells(r, c).Address
                    If IsError(held(r, c)) Then Refuse "Calculation error at " & place
                    If VarType(held(r, c)) <> vbBoolean Then Refuse "Expected a logical value at " & place
                    LoadCell b, r, c, held(r, c)
                Next c
            Next r
        Case Else
            Refuse "Unexpected input block " & blockLabel
    End Select
End Sub

' Return the selected jurisdiction only after a complete load of all six typed blocks.
' Rule: a failed read drops the old plan and the blocks read so far, and gives no new plan.
' Source: record:written-rows-close-the-display-boundary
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

' Refuse the state tax catalog when one of its cells does not hold the expected value.
' Reject formula replacements and type changes, even when the displayed value is unchanged.
' Rule: every marker of the state catalog is a typed value that equals the one compiled in.
' Source: record:written-rows-close-the-display-boundary
Private Sub RequireMarker(ByVal addressText As String, ByVal expected As Variant)
    Dim area As Range
    Dim held As Variant
    Dim message As String
    message = "Check the state tax catalog at Tax_Tables!" & addressText
    Set area = ThisWorkbook.Worksheets("Tax_Tables").Range(addressText)
    held = area.Value2
    If IsError(held) Then Refuse message
    If FormulaEntry(area.Formula) Then Refuse message
    If VarType(held) <> VarType(expected) Then Refuse message
    If held <> expected Then Refuse message
End Sub

' Compute the decimal from exact integer arguments in both supported hosts.
' Rule: a constant that is not exact is built once from variables, never written as a decimal.
' Source: record:vba-port-rules
Private Function PolicyRatio(ByVal top As Double, ByVal bottom As Double) As Double
    PolicyRatio = top / bottom
End Function

' Generated by tests/base_policy_source.py.
' Check the state catalog and return the code of the household's policy.
' Rule: a run accepts only the six-state catalog, with every marker and version unchanged.
' Source: record:written-rows-close-the-display-boundary
Private Function CatalogPolicy(ByVal jurisdiction As String) As Long
    Dim version As String
    Dim code As Long
    RequireMarker "B267", "ca-individual-v2"
    RequireMarker "A270", "State tax policy catalog"
    RequireMarker "B270", "state-policy-catalog-table-v1"
    RequireMarker "A271", "State tax policy count"
    RequireMarker "B271", 6#
    RequireMarker "A272", "State tax policy states"
    RequireMarker "B272", "CA,FL,TX,KS,OR,MO"
    RequireMarker "B282", "CA"
    RequireMarker "C282", "FL"
    RequireMarker "D282", "TX"
    RequireMarker "E282", "KS"
    RequireMarker "F282", "OR"
    RequireMarker "G282", "MO"
    RequireMarker "B283", "ca-individual-v2"
    RequireMarker "C283", "fl-individual-v1"
    RequireMarker "D283", "tx-individual-v1"
    RequireMarker "E283", "ks-individual-v1"
    RequireMarker "F283", "or-individual-v1"
    RequireMarker "G283", "mo-individual-v1"
    If jurisdiction = "CA" Then version = "ca-individual-v2"
    If jurisdiction = "FL" Then version = "fl-individual-v1"
    If jurisdiction = "TX" Then version = "tx-individual-v1"
    If jurisdiction = "KS" Then version = "ks-individual-v1"
    If jurisdiction = "OR" Then version = "or-individual-v1"
    If jurisdiction = "MO" Then version = "mo-individual-v1"
    code = EngineStatePolicy_Resolve(jurisdiction, version)
    If Not EngineStatePolicy_Admitted(code) Then Refuse "Unsupported workbook policy."
    CatalogPolicy = code
End Function

' Set the state law figures and the constants of the calculation.
' Every emitted value is checked against the test transport.
' Rule: all 90 policy values are set before the facts are built.
' Source: record:written-rows-close-the-display-boundary
Private Sub ProjectionConstants(ByRef law() As Double, ByRef settings() As Double)
    Dim k As Long
    law(1) = PolicyRatio(517#, 500#)  ' ca_threshold_growth
    law(2) = 2026#  ' ca_income_year
    law(3) = 2027#  ' ca_sdi_year
    law(4) = 3605#  ' ks_single_deduction
    law(5) = 850#  ' ks_single_age_addition
    law(6) = 9160#  ' ks_single_exemption
    law(7) = 23000#  ' ks_single_band
    law(8) = 8240#  ' ks_joint_deduction
    law(9) = 700#  ' ks_joint_age_addition
    law(10) = 18320#  ' ks_joint_exemption
    law(11) = 46000#  ' ks_joint_band
    law(12) = PolicyRatio(13#, 250#)  ' ks_lower_rate
    law(13) = PolicyRatio(279#, 5000#)  ' ks_upper_rate
    law(14) = 2026#  ' ks_first_year
    law(15) = 2027#  ' ks_confirmed_last
    law(16) = 9999#  ' ks_last_year
    law(17) = 65#  ' ks_age
    law(18) = 2026#  ' or_first_year
    law(19) = 2900#  ' or_single_deduction
    law(20) = 5800#  ' or_joint_deduction
    law(21) = 260#  ' or_exemption_credit
    law(22) = 8750#  ' or_cap_step_1
    law(23) = 7000#  ' or_cap_step_2
    law(24) = 5250#  ' or_cap_step_3
    law(25) = 3500#  ' or_cap_step_4
    law(26) = 1750#  ' or_cap_step_5
    law(27) = 0#  ' or_cap_step_6
    law(28) = 125000#  ' or_cap_tier_1
    law(29) = 130000#  ' or_cap_tier_2
    law(30) = 135000#  ' or_cap_tier_3
    law(31) = 140000#  ' or_cap_tier_4
    law(32) = 145000#  ' or_cap_tier_5
    law(33) = 1200#  ' or_single_age_addition
    law(34) = 1000#  ' or_joint_age_addition
    law(35) = 100000#  ' or_exemption_limit
    law(36) = PolicyRatio(19#, 400#)  ' or_lower_rate
    law(37) = PolicyRatio(1#, 50#)  ' or_step_1
    law(38) = PolicyRatio(1#, 50#)  ' or_step_2
    law(39) = PolicyRatio(23#, 2000#)  ' or_step_3
    law(40) = 65#  ' or_age
    law(41) = 4550#  ' or_single_floor_1
    law(42) = 11400#  ' or_single_floor_2
    law(43) = 125000#  ' or_single_top
    law(44) = 5#  ' or_deduction_multiple
    law(45) = 50#  ' or_bracket_multiple
    law(46) = PolicyRatio(1#, 1000000000#)  ' or_index_guard
    law(47) = PolicyRatio(19#, 400#)  ' or_chart_rate_1
    law(48) = PolicyRatio(27#, 400#)  ' or_chart_rate_2
    law(49) = PolicyRatio(7#, 80#)  ' or_chart_rate_3
    law(50) = PolicyRatio(99#, 1000#)  ' or_chart_rate_4
    law(51) = 1#  ' or_chart_rounded
    law(52) = 2027#  ' mo_first_year
    law(53) = 25000#  ' mo_tier_bound_1
    law(54) = 50000#  ' mo_tier_bound_2
    law(55) = 100000#  ' mo_tier_bound_3
    law(56) = 125000#  ' mo_tier_bound_4
    law(57) = PolicyRatio(7#, 20#)  ' mo_tier_rate_1
    law(58) = PolicyRatio(1#, 4#)  ' mo_tier_rate_2
    law(59) = PolicyRatio(3#, 20#)  ' mo_tier_rate_3
    law(60) = PolicyRatio(1#, 20#)  ' mo_tier_rate_4
    law(61) = 0#  ' mo_tier_rate_5
    law(62) = 1391#  ' mo_bound_1
    law(63) = 2782#  ' mo_bound_2
    law(64) = 4173#  ' mo_bound_3
    law(65) = 5564#  ' mo_bound_4
    law(66) = 6955#  ' mo_bound_5
    law(67) = 8346#  ' mo_bound_6
    law(68) = 9737#  ' mo_bound_7
    law(69) = 0#  ' mo_base_1
    law(70) = 0#  ' mo_base_2
    law(71) = 28#  ' mo_base_3
    law(72) = 63#  ' mo_base_4
    law(73) = 104#  ' mo_base_5
    law(74) = 153#  ' mo_base_6
    law(75) = 209#  ' mo_base_7
    law(76) = 271#  ' mo_base_8
    law(77) = 0#  ' mo_rate_1
    law(78) = PolicyRatio(1#, 50#)  ' mo_rate_2
    law(79) = PolicyRatio(1#, 40#)  ' mo_rate_3
    law(80) = PolicyRatio(3#, 100#)  ' mo_rate_4
    law(81) = PolicyRatio(7#, 200#)  ' mo_rate_5
    law(82) = PolicyRatio(1#, 25#)  ' mo_rate_6
    law(83) = PolicyRatio(9#, 200#)  ' mo_rate_7
    law(84) = PolicyRatio(47#, 1000#)  ' mo_rate_8
    law(85) = 6000#  ' mo_pension_cap
    law(86) = 25000#  ' mo_pension_single_limit
    law(87) = 32000#  ' mo_pension_combined_limit
    law(88) = 5000#  ' mo_deduction_cap_single
    law(89) = 10000#  ' mo_deduction_cap_joint
    law(90) = PolicyRatio(1#, 1000000000000#)  ' isclose_relative
    settings(1) = PolicyRatio(1#, 1000000000#)
    settings(2) = 1
    For k = 1 To 900
        settings(2) = settings(2) * CDbl(2)
    Next k
    settings(3) = PolicyRatio(1#, 1000000#)
    settings(4) = PolicyRatio(1#, 1000000#)
    settings(5) = PolicyRatio(1#, 10000000#)
    settings(6) = PolicyRatio(1#, 1000000#)
    settings(7) = 8#
    settings(8) = PolicyRatio(-1#, 1000000000#)
End Sub
' End of generated product setup.

' Check the exact binary value read from each literal, never the precision of a derived range.
' Rule: each entry must come back unchanged through 15 digits, or it is refused with its address.
' Source: record:precision-at-calculate
Private Sub CheckEntries(ByRef held As Variant, ByRef expressions As Variant, ByVal sheetLabel As String, ByVal places As String)
    Dim addresses() As String
    Dim i As Long
    Dim r As Long
    Dim c As Long
    Dim value As Variant
    Dim place As String
    addresses = Split(places, " ")
    For i = 0 To UBound(addresses)
        place = sheetLabel & "!" & addresses(i)
        r = CLng(Mid$(addresses(i), 2))
        c = Asc(Mid$(addresses(i), 1, 1)) - 64
        value = held(r, c)
        If IsError(value) Then Refuse "Check the input at " & place
        If FormulaEntry(expressions(r, c)) Then Refuse "Remove the formula at " & place
        If VarType(value) = vbDouble Then
            If CDbl(Format$(value, "0.00000000000000E+00")) <> value Then
                Refuse "Enter at most 15 significant digits at " & place
            End If
        End If
    Next i
End Sub

' Stop when the workbook reports an error in an input or an amount above the cap.
' Formula diagnostics preserve block and input addresses even when Value2 returns a number for an error.
' Rule: an entry above the cap, or a calculation error, is refused with its address.
' Source: record:inputs-that-v180-adds, record:owner-decisions
Private Sub CheckInputErrors()
    Dim issues As Variant
    Dim r As Long
    Dim message As String
    issues = EngineSheetRead_Area("Engine_InputErrors").Value2
    If Not IsArray(issues) Then Refuse "Missing input checks."
    For r = 1 To UBound(issues, 1)
        If VarType(issues(r, 1)) <> vbString Then Refuse "Check the input diagnostics."
        message = issues(r, 1)
        If Len(message) > 0 Then
            If Mid$(message, 1, 14) = "InputAboveCap:" Then Refuse message
            Refuse "Calculation error at " & message
        End If
    Next r
End Sub

' Generated by tests/entry_precision.py.
' Check the digits of every cell where a person enters a value.
' Rule: every entry the plan reads is checked at each calculation, and no calculated amount is.
' Source: record:precision-at-calculate
Private Sub CheckEntryPrecision()
    Dim held As Variant
    Dim expressions As Variant
    held = ThisWorkbook.Worksheets("Plan Inputs").Range("A1:F139").Value2
    expressions = ThisWorkbook.Worksheets("Plan Inputs").Range("A1:F139").Formula
    CheckEntries held, expressions, "Plan Inputs", "B4 F11 E11 D11 F12 B8 E12 D12 F14 E14 D14 F16 E16 D16 F19 E19 D19 F20 E20 D20"
    CheckEntries held, expressions, "Plan Inputs", "F58 E58 D58 F59 E59 D59 F56 E56 D56 F57 E57 D57 F28 E28 D28 F29 E29 D29 F30 E30"
    CheckEntries held, expressions, "Plan Inputs", "D30 F75 E75 D75 F76 E76 D76 F77 E77 D77 F31 E31 D31 F32 E32 D32 F33 E33 D33 F34"
    CheckEntries held, expressions, "Plan Inputs", "E34 D34 F35 E35 D35 F41 E41 D41 F42 E42 D42 F70 E70 D70 F71 E71 D71 F72 E72 D72"
    CheckEntries held, expressions, "Plan Inputs", "F62 E62 D62 F43 E43 D43 F44 E44 D44 F21 E21 D21 F22 E22 D22 F68 E68 D68 F89 E89"
    CheckEntries held, expressions, "Plan Inputs", "D89 F88 E88 D88 F90 E90 D90 F91 E91 D91 F78 E78 D78 F64 E64 D64 F17 E17 D17 F122"
    CheckEntries held, expressions, "Plan Inputs", "E122 D122 F10 E10 D10 D123 E123 F123 F124 E124 D124 F125 E125 D125 F126 E126 D126 F127 E127 D127"
    CheckEntries held, expressions, "Plan Inputs", "F128 E128 D128 F95 E95 D95 F119 E119 D119 F92 E92 D92 F93 E93 D93 F94 E94 D94 F120 E120"
    CheckEntries held, expressions, "Plan Inputs", "D120 F65 E65 D65 F66 E66 D66 F67 E67 D67 F69 E69 D69 F80 E80 D80 F81 E81 D81 F82"
    CheckEntries held, expressions, "Plan Inputs", "E82 D82 F83 E83 D83 F84 E84 D84 F85 E85 D85 F86 E86 D86 F79 E79 D79 F87 E87 D87"
    CheckEntries held, expressions, "Plan Inputs", "F99 E99 D99 F100 E100 D100 F101 E101 D101 F102 E102 D102 F103 E103 D103 F104 E104 D104 F105 E105"
    CheckEntries held, expressions, "Plan Inputs", "D105 F106 E106 D106 F107 E107 D107 F108 E108 D108 F109 E109 D109 F110 E110 D110 F111 E111 D111 F112"
    CheckEntries held, expressions, "Plan Inputs", "E112 D112 F113 E113 D113 F114 E114 D114 F115 E115 D115 F116 E116 D116 F117 E117 D117 F118 E118 D118"
    CheckEntries held, expressions, "Plan Inputs", "F36 E36 D36 F49 E49 D49 F52 E52 D52 F129 E129 D129 F73 E73 D73 F96 E96 D96 F9 E9"
    CheckEntries held, expressions, "Plan Inputs", "D9 F97 E97 D97 B60 B61 F47 E47 D47 F50 E50 D50 F48 E48 D48 F51 E51 D51 F37 E37"
    CheckEntries held, expressions, "Plan Inputs", "D37 F45 E45 D45 F46 E46 D46 F23 E23 D23 F24 E24 D24 F25 E25 D25 F26 E26 D26 F13"
    CheckEntries held, expressions, "Plan Inputs", "E13 D13 F15 E15 D15 F38 E38 D38 F39 E39 D39 B132 C132 B133 C133 B134 C134 B135 C135 B136"
    CheckEntries held, expressions, "Plan Inputs", "C136 B137 C137 B138 C138 B139 C139"
    held = ThisWorkbook.Worksheets("Tax_Tables").Range("A1:H535").Value2
    expressions = ThisWorkbook.Worksheets("Tax_Tables").Range("A1:H535").Formula
    CheckEntries held, expressions, "Tax_Tables", "A6 B6 C6 E6 A7 B7 C7 E7 A8 B8 C8 E8 A9 B9 C9 E9 A10 B10 C10 E10"
    CheckEntries held, expressions, "Tax_Tables", "A11 B11 C11 E11 A12 B12 C12 E12 A17 B17 C17 E17 A18 B18 C18 E18 A19 B19 C19 E19"
    CheckEntries held, expressions, "Tax_Tables", "B23 B24 B25 B26 A30 B30 C30 E30 A31 B31 C31 E31 A32 B32 C32 E32 A33 B33 C33 E33"
    CheckEntries held, expressions, "Tax_Tables", "A34 B34 C34 E34 A35 B35 C35 E35 A36 B36 C36 E36 A37 B37 C37 E37 A38 B38 C38 E38"
    CheckEntries held, expressions, "Tax_Tables", "B42 B43 B44 B45 B46 B50 B51 B52 B53 B54 B57 B58 B59 B60 B61 B62 B63 B64 B74 B75"
    CheckEntries held, expressions, "Tax_Tables", "B76 B80 B81 B82 B83 B84 B85 A99 B99 G99 H99 A100 B100 G100 H100 A101 B101 G101 H101 A102"
    CheckEntries held, expressions, "Tax_Tables", "B102 G102 H102 A103 B103 G103 H103 A104 B104 G104 H104 A105 B105 G105 H105 A106 B106 G106 H106 A107"
    CheckEntries held, expressions, "Tax_Tables", "B107 G107 H107 A108 B108 G108 H108 A109 B109 G109 H109 A110 B110 G110 H110 A111 B111 G111 H111 A112"
    CheckEntries held, expressions, "Tax_Tables", "B112 G112 H112 A113 B113 G113 H113 A114 B114 A115 B115 A116 B116 A117 B117 A118 B118 A119 B119 A120"
    CheckEntries held, expressions, "Tax_Tables", "B120 A121 B121 A122 B122 A123 B123 A124 B124 A125 B125 A126 B126 A127 B127 A128 B128 A129 B129 A130"
    CheckEntries held, expressions, "Tax_Tables", "B130 A131 B131 B135 B136 B137 B138 A144 B144 C144 E144 A145 B145 C145 E145 A146 B146 C146 E146 A147"
    CheckEntries held, expressions, "Tax_Tables", "B147 C147 E147 A148 B148 C148 E148 A149 B149 C149 E149 A150 B150 C150 E150 A154 B154 C154 E154 A155"
    CheckEntries held, expressions, "Tax_Tables", "B155 C155 E155 A156 B156 C156 E156 A160 B160 C160 E160 A161 B161 C161 E161 A162 B162 C162 E162 A163"
    CheckEntries held, expressions, "Tax_Tables", "B163 C163 E163 A164 B164 C164 E164 A165 B165 C165 E165 A166 B166 C166 E166 A167 B167 C167 E167 A168"
    CheckEntries held, expressions, "Tax_Tables", "B168 C168 E168 B171 B172 B173 B174 B175 B176 B177 B178 B179 B190 B191 B192 B193 B194 B195 A204 B204"
    CheckEntries held, expressions, "Tax_Tables", "C204 D204 A205 B205 C205 D205 A206 B206 C206 D206 A207 B207 C207 D207 A208 B208 C208 D208 A209 B209"
    CheckEntries held, expressions, "Tax_Tables", "C209 D209 A214 B214 C214 A215 B215 C215 B219 A221 B221 C221 D221 A222 B222 C222 D222 A223 B223 C223"
    CheckEntries held, expressions, "Tax_Tables", "D223 A224 B224 C224 D224 A225 B225 C225 D225 A226 B226 C226 D226 B231 B232 B233 B234 B235 B236 B237"
    CheckEntries held, expressions, "Tax_Tables", "B238 B239 B240 B241 B242 B243 B244 B251 B254 B255 B256 B257 B258 B259 B260 B261 B262 B263 B413 C413"
    CheckEntries held, expressions, "Tax_Tables", "B414 C414 B415 C415 B416 C416 B417 C417 B418 C418 B419 C419 B420 C420 B421 B422 B423 B424 B441 C441"
    CheckEntries held, expressions, "Tax_Tables", "B442 C442 B443 C443 B444 C444 B445 C445 B446 C446 B447 C447 B448 C448 B449 C449 B450 C450 B451 C451"
    CheckEntries held, expressions, "Tax_Tables", "B452 C452 B453 C453 B454 C454 B455 C455 B456 C456 B457 C457 B458 C458 B459 C459 B460 C460 B461 B462"
    CheckEntries held, expressions, "Tax_Tables", "B463 B464 B465 B476 B477 B478 B479 B480 B481 B482 B483 B484 B485 B486 B487 B488 B498 B499 B507 B508"
    CheckEntries held, expressions, "Tax_Tables", "B509 B510 B511 B512 C521 D521 B522 C522 D522 B523 C523 D523 B524 D524 B525 B535"
    held = ThisWorkbook.Worksheets("Asset_Allocation").Range("A1:E69").Value2
    expressions = ThisWorkbook.Worksheets("Asset_Allocation").Range("A1:E69").Formula
    CheckEntries held, expressions, "Asset_Allocation", "A6 A7 A8 A9 A10 A11 A12 A13 A14 A15 B24 C24 D24 E24 B25 C25 D25 E25 B26 C26"
    CheckEntries held, expressions, "Asset_Allocation", "D26 E26 B27 C27 D27 E27 B28 C28 D28 E28 B29 C29 D29 E29 B30 C30 D30 E30 B31 C31"
    CheckEntries held, expressions, "Asset_Allocation", "D31 E31 B32 C32 D32 E32 B33 C33 D33 E33 B42 C42 D42 E42 B43 C43 D43 E43 B44 C44"
    CheckEntries held, expressions, "Asset_Allocation", "D44 E44 B45 C45 D45 E45 B46 C46 D46 E46 B47 C47 D47 E47 B48 C48 D48 E48 B49 C49"
    CheckEntries held, expressions, "Asset_Allocation", "D49 E49 B50 C50 D50 E50 B51 C51 D51 E51 B60 C60 D60 E60 B61 C61 D61 E61 B62 C62"
    CheckEntries held, expressions, "Asset_Allocation", "D62 E62 B63 C63 D63 E63 B64 C64 D64 E64 B65 C65 D65 E65 B66 C66 D66 E66 B67 C67"
    CheckEntries held, expressions, "Asset_Allocation", "D67 E67 B68 C68 D68 E68 B69 C69 D69 E69"
    held = ThisWorkbook.Worksheets("Fund_List").Range("A1:Q47").Value2
    expressions = ThisWorkbook.Worksheets("Fund_List").Range("A1:Q47").Formula
    CheckEntries held, expressions, "Fund_List", "I5 J5 K5 L5 Q5 I6 J6 K6 L6 Q6 I7 J7 K7 L7 Q7 I8 J8 K8 L8 Q8"
    CheckEntries held, expressions, "Fund_List", "I9 J9 K9 L9 Q9 I10 J10 K10 L10 Q10 I11 J11 K11 L11 Q11 I12 J12 K12 L12 Q12"
    CheckEntries held, expressions, "Fund_List", "I13 J13 K13 L13 Q13 I14 J14 K14 L14 Q14 I15 J15 K15 L15 Q15 I16 J16 K16 L16 Q16"
    CheckEntries held, expressions, "Fund_List", "I17 J17 K17 L17 Q17 I18 J18 K18 L18 Q18 I19 J19 K19 L19 Q19 I20 J20 K20 L20 Q20"
    CheckEntries held, expressions, "Fund_List", "I21 J21 K21 L21 Q21 I22 J22 K22 L22 Q22 I23 J23 K23 L23 Q23 I24 J24 K24 L24 Q24"
    CheckEntries held, expressions, "Fund_List", "I25 J25 K25 L25 Q25 I26 J26 K26 L26 Q26 I27 J27 K27 L27 Q27 I28 J28 K28 L28 Q28"
    CheckEntries held, expressions, "Fund_List", "I29 J29 K29 L29 Q29 I30 J30 K30 L30 Q30 I31 J31 K31 L31 Q31 I32 J32 K32 L32 Q32"
    CheckEntries held, expressions, "Fund_List", "I33 J33 K33 L33 Q33 I34 J34 K34 L34 Q34 I35 J35 K35 L35 Q35 I36 J36 K36 L36 Q36"
    CheckEntries held, expressions, "Fund_List", "I37 J37 K37 L37 Q37 I38 J38 K38 L38 Q38 I39 J39 K39 L39 Q39 A40 D40 E40 F40 G40"
    CheckEntries held, expressions, "Fund_List", "H40 M40 N40 O40 P40 A41 D41 E41 F41 G41 H41 M41 N41 O41 P41 A42 D42 E42 F42 G42"
    CheckEntries held, expressions, "Fund_List", "H42 M42 N42 O42 P42 A43 D43 E43 F43 G43 H43 M43 N43 O43 P43 A44 D44 E44 F44 G44"
    CheckEntries held, expressions, "Fund_List", "H44 M44 N44 O44 P44 A45 D45 E45 F45 G45 H45 M45 N45 O45 P45 A46 D46 E46 F46 G46"
    CheckEntries held, expressions, "Fund_List", "H46 M46 N46 O46 P46 A47 D47 E47 F47 G47 H47 M47 N47 O47 P47"
End Sub
' End of generated entry precision mask.

' Price one freshly loaded workbook. A failure retires all data from the preceding run.
' Rule: a failure at any stage retires the old projection.
' Source: record:written-rows-close-the-display-boundary
Public Function EngineSheetRead_PrepareBase() As Long
    Dim law(1 To 90) As Double
    Dim settings(1 To 8) As Double
    Dim jurisdiction As String
    Dim code As Long
    Dim ready As Variant
    Dim held As Variant
    Dim reason As String
    EnginePlan_Reset
    EngineInputs_Clear
    On Error GoTo Rejected
    If EngineSheetRead_Text("Engine_Version") <> ENGINE_VERSION Then Refuse "Check the workbook version."
    ' Name the first problem of the funds and mixes in the words the sheet shows, before the general checks.
    held = MixRows()
    CheckInputErrors
    CheckEntryPrecision
    ready = EngineSheetRead_Area("Engine_InputsReady").Value2
    If VarType(ready) <> vbDouble Then Refuse "Check the active plan inputs."
    If ready = 0 Then
        ready = ThisWorkbook.Worksheets("Inputs").Range("B71").Value2
        If VarType(ready) = vbString Then
            Select Case ready
                Case "Enter a positive safe withdrawal rate on Plan Inputs row 62.", _
                     "Enter a positive legacy Marketplace income reference on Plan Inputs row 119 for retirement.", _
                     "Enter a whole age from 72 to 120 on Plan Inputs row 92, or leave it blank.", _
                     "Enter a whole Social Security claim age from 62 to 70 on Plan Inputs row 22. If you have claimed, enter your age then. " & _
                     "If you claimed after 70, or are over 70 and have not claimed, enter 70. With no benefit, enter 0 for it and any of these ages."
                    Refuse ready
            End Select
        End If
        ' The check of the past returns names the row and what to enter. B71 shows it after every check before it.
        If VarType(ready) = vbString Then
            If ready <> "OK" And ready = ThisWorkbook.Worksheets("Inputs").Range("B142").Value2 Then Refuse ready & "."
        End If
        ' The status of the rows with a check of their own names the row and what to enter.
        ready = ThisWorkbook.Worksheets("Inputs").Range("B154").Value2
        If VarType(ready) = vbString Then
            If ready <> "OK" Then Refuse ready
        End If
        Refuse "Check the active plan inputs."
    End If
    If ready < 1 Or ready > 126 Or Fix(ready) <> ready Then Refuse "Check the active plan inputs."
    jurisdiction = EngineSheetRead_BaseInputs()
    code = CatalogPolicy(jurisdiction)
    ProjectionConstants law(), settings()
    EngineStatePolicy_SetLaw law, 90
    EngineLegal_SetConstants settings(1)
    EngineYear_SetConstants settings, 2
    EngineStatePolicy_Select code
    EngineFacts_Build False
    If ready <> EngineFacts_YearTotal() + 1 Then Refuse "The number of plan rows changed."
    EnginePolicy_Build
    EngineStatePolicy_Build
    EngineSheetRead_PrepareBase = EngineFacts_YearTotal()
    Exit Function
Rejected:
    reason = Err.Description
    If EngineFacts_IndexFailureYear() > 0 Then reason = reason & " Year " & CStr(EngineFacts_IndexFailureYear()) & "."
    Resume Discard
Discard:
    On Error GoTo 0
    EnginePlan_Reset
    EngineInputs_Clear
    Refuse reason
End Function

' Whether this workbook is the test fixture. A damaged product is refused.
' The small runner fixture has its own entry sheet and a scalar live context at B2.
' Never switch a damaged product to the fixture run on a missing name or a scalar alone.
' Rule: only the test fixture has its live context at Engine_State!B2 and its plan on Engine_Inputs.
' Source: record:product-base-transaction
Public Function EngineSheetRead_IsFixture() As Boolean
    Dim area As Range
    Set area = EngineSheetRead_Area("Engine_LiveContext")
    If Not EngineSheetRead_Owns(area, "Engine_State") Then Refuse "Invalid engine state."
    If area.Address = "$B$2" Then
        Set area = EngineSheetRead_Area("Engine_In_" & BlockTitle(ENGINE_BLOCK_PLAN))
        If Not EngineSheetRead_Owns(area, "Engine_Inputs") Then Refuse "Invalid fixture plan."
        EngineSheetRead_IsFixture = True
    Else
        EngineSheetRead_ValidateContext area, 13
    End If
End Function

' Whether a range is on the named sheet of this workbook.
' Calc may wrap the same sheet twice. Use the exact workbook path and worksheet name.
' Rule: a range belongs to a workbook by its full path, and to a sheet by its index.
' Source: record:product-base-transaction
Public Function EngineSheetRead_Owns(ByVal area As Range, ByVal sheetLabel As String) As Boolean
    Dim sourcePath As String
    sourcePath = ThisWorkbook.FullName
    If Len(sourcePath) = 0 Then Exit Function
    If StrComp(area.Worksheet.Parent.FullName, sourcePath, vbBinaryCompare) <> 0 Then Exit Function
    EngineSheetRead_Owns = (area.Worksheet.index = ThisWorkbook.Worksheets(sheetLabel).index)
End Function

' Whether this is the only open workbook.
' A calculation of the whole application is safe only when it contains this one workbook.
' Recheck after any yield. Never infer ownership from the active sheet.
' Rule: a run is meant for this workbook alone, with the others closed.
' Source: doc:docs/getting-started.md#optional-market-risk
Public Function EngineSheetRead_Alone() As Boolean
    Dim memberBook As Workbook
    Dim seenBooks As Long
    For Each memberBook In Workbooks
        If StrComp(memberBook.FullName, ThisWorkbook.FullName, vbBinaryCompare) <> 0 Then Exit Function
        seenBooks = seenBooks + 1
    Next memberBook
    EngineSheetRead_Alone = (seenBooks = 1)
End Function

' Calculate one sheet, or only check that it can calculate.
' Fail closed on a missing or disabled sheet. Do not select it or change the calculation flag.
' Rule: a written result must show the expected status, so the sheets are calculated first.
' Source: record:product-base-transaction
Private Sub RefreshSheet(ByVal sheetLabel As String, Optional ByVal refresh As Boolean = True)
    With ThisWorkbook.Worksheets(sheetLabel)
        If Not .EnableCalculation Then Refuse "Calculation is disabled on " & sheetLabel & "."
        If refresh Then .Calculate
    End With
End Sub

' Calculate the report sheets, or only check that they can calculate.
' Resolve indicators before their consumers. The plan and conversion summaries read detail back.
' The two sheets that keep a market run repeat the message of Risk Results, so they are calculated after it.
' Rule: the named destinations are checked again after calculation.
' Source: record:product-base-transaction
Private Sub RefreshReports(ByVal refresh As Boolean)
    EngineViewRead_Refresh False
    RefreshSheet "Projection", refresh
    RefreshSheet "Cash_Flow", refresh
    RefreshSheet "Roth_Access", refresh
    RefreshSheet "Healthcare", refresh
    RefreshSheet "Checks", refresh
    RefreshSheet "Year_Policy", refresh
    RefreshSheet "Funding_Detail", refresh
    RefreshSheet "Plan Inputs", refresh
    RefreshSheet "Planning Metrics", refresh
    RefreshSheet "Inputs", refresh
    RefreshSheet "Risk_Settings", refresh
    RefreshSheet "Risk_Trials", refresh
    RefreshSheet "Funding_Path_Data", False
    RefreshSheet "Risk_Data", refresh
    RefreshSheet "Risk_Settings", refresh
    RefreshSheet "Report_Data", refresh
    RefreshSheet "Summary", refresh
    RefreshSheet "Annual Detail", refresh
    RefreshSheet "Risk Results", refresh
    RefreshSheet "Risk_Trials", refresh
    RefreshSheet "Funding_Path_Data", refresh
    RefreshSheet "Income_Targeting", refresh
    RefreshSheet "Conversion Detail", refresh
    RefreshSheet "Conversion Detail", refresh
    RefreshSheet "Income_Targeting", refresh
End Sub

' Calculate the whole workbook when it is the only one open; otherwise the sheets that a run reads, and the
' reports when asked.
' The shared session keeps its calculation mode and pending edits in other workbooks.
' This order covers the allocation and tax paths back to the validation cells on Inputs.
' Rule: a written result must show the expected status, so the sheets are calculated first.
' Source: record:product-base-transaction
Public Sub EngineSheetRead_Refresh(ByVal product As Boolean, ByVal reports As Boolean)
    If EngineSheetRead_Alone() Then
        If product Then
            RefreshSheet "Inputs", False
            RefreshSheet "Fund_List", False
            RefreshSheet "Asset_Allocation", False
            RefreshSheet "Tax_Tables", False
            RefreshReports False
        Else
            RefreshSheet "Engine_Inputs", False
        End If
        RefreshSheet "Engine_State", False
        Application.Calculate
        Exit Sub
    End If
    If Not product Then
        RefreshSheet "Engine_Inputs"
        RefreshSheet "Engine_State"
        Exit Sub
    End If
    RefreshSheet "Inputs"
    RefreshSheet "Fund_List"
    RefreshSheet "Asset_Allocation"
    RefreshSheet "Tax_Tables"
    RefreshSheet "Inputs"
    RefreshSheet "Engine_State"
    RefreshReports reports
End Sub

' Generated by engine_market_layout.reader_mapping. The Writer alone owns the stored key.
' The range of one market output or control, bound to its exact place.
' Rule: each output must stand in the place the workbook gives it, before any cell is written.
' Source: record:product-base-transaction
Public Function EngineSheetRead_MarketArea(ByVal areaLabel As String) As Range
    Select Case areaLabel
        Case "Engine_Out_MarketTrials"
            Set EngineSheetRead_MarketArea = EngineSheetRead_DirectArea(areaLabel, "Risk_Trials", "$B$8:$JZ$2040")
        Case "Engine_Out_MarketIDs"
            Set EngineSheetRead_MarketArea = EngineSheetRead_DirectArea(areaLabel, "Risk_Trials", "$A$8:$A$2040")
        Case "Engine_Out_MarketHeader"
            Set EngineSheetRead_MarketArea = EngineSheetRead_DirectArea(areaLabel, "Risk_Data", "$Z$6:$Z$7")
        Case "Engine_Out_MarketDetails"
            Set EngineSheetRead_MarketArea = EngineSheetRead_DirectArea(areaLabel, "Risk_Data", "$Z$9:$Z$14")
        Case "Engine_Out_MarketPaths"
            Set EngineSheetRead_MarketArea = EngineSheetRead_DirectArea(areaLabel, "Funding_Path_Data", "$B$8:$GBH$10")
        Case "Engine_Out_MarketPathIDs"
            Set EngineSheetRead_MarketArea = EngineSheetRead_DirectArea(areaLabel, "Funding_Path_Data", "$A$8:$A$10")
        Case "Engine_LiveMarketContext"
            Set EngineSheetRead_MarketArea = EngineSheetRead_DirectArea(areaLabel, "Engine_State", "$BB$3")
        Case "Engine_MarketStatus"
            Set EngineSheetRead_MarketArea = EngineSheetRead_DirectArea(areaLabel, "Risk_Data", "$Z$1")
        Case "Engine_MarketReady"
            Set EngineSheetRead_MarketArea = EngineSheetRead_DirectArea(areaLabel, "Engine_State", "$AL$3")
        Case Else
            Refuse "Unknown market area."
    End Select
End Function

' Reject a missing or moved output area before the first path.
' Rule: an output that is missing or moved is refused before any cell is written.
' Source: record:product-base-transaction
Private Sub CheckMarketTargets()
    Dim area As Range
    Set area = EngineSheetRead_MarketArea("Engine_Out_MarketTrials")
    Set area = EngineSheetRead_MarketArea("Engine_Out_MarketIDs")
    Set area = EngineSheetRead_MarketArea("Engine_Out_MarketHeader")
    Set area = EngineSheetRead_MarketArea("Engine_Out_MarketDetails")
    Set area = EngineSheetRead_MarketArea("Engine_Out_MarketPaths")
    Set area = EngineSheetRead_MarketArea("Engine_Out_MarketPathIDs")
End Sub

' Row numbers in typed Market block order.
' Rule: the settings go into the typed store in the order of the Market block.
' Source: record:the-engine-skeleton
Private Function MarketRows() As Variant
    MarketRows = Array(5, 6, 7, 8, 9, 29, 30, 31, 32, 33, 34, 35, 36, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26)
End Function

' The range of a name, refused unless the name points straight at its expected place.
' A name must identify this rectangle directly even when an alias currently resolves to it.
' Rule: a name must be a direct reference, because a formula can move it during the write.
' Source: record:host-and-recovery-invariants, record:product-base-transaction
Public Function EngineSheetRead_DirectArea(ByVal areaLabel As String, ByVal sheetLabel As String, _
                                          ByVal expected As String) As Range
    Dim area As Range
    Dim expression As String
    Set area = EngineSheetRead_Area(areaLabel)
    If Not EngineSheetRead_Owns(area, sheetLabel) Or area.Address <> expected Then Refuse "Misplaced " & areaLabel
    expression = ThisWorkbook.Names(areaLabel).RefersTo
    If StrComp(expression, "=" & sheetLabel & "!" & expected, vbBinaryCompare) <> 0 And _
            StrComp(expression, "='" & sheetLabel & "'!" & expected, vbBinaryCompare) <> 0 Then
        Refuse "Expected a direct reference for " & areaLabel
    End If
    Set EngineSheetRead_DirectArea = area
End Function

' Calculate every sheet that a market run reads.
' A market read needs current status and rank formulas even before the first write.
' Rule: a batch can be current only while the plan is current, so both are calculated first.
' Source: record:run-states-and-invariants
Public Sub EngineSheetRead_RefreshMarket()
    EngineSheetRead_Refresh True, True
End Sub

' Read the exact live assumption text. AL3 checks both dated returns through the longest stress.
' Rule: a batch belongs to one plan that is current, with the same context.
' Source: record:run-states-and-invariants
Private Function MarketIdentity(ByRef failedCheck As Boolean) As String
    Dim area As Range
    Dim keyText As String
    Dim checks As Range
    Dim markers As Variant
    Dim expressions As Variant
    Dim orderedRows As Variant
    Dim k As Long
    Dim inputAddress As String
    CheckMarketTargets
    Set area = ThisWorkbook.Worksheets("Risk_Data").Range("Z2")
    If VarType(area.Value2) <> vbString Then Refuse "Check the market schema."
    If area.Value2 <> "retirement-risk-native-v6" Then Refuse "Check the market schema."
    Set area = EngineSheetRead_DirectArea("Engine_BaseStatus", "Engine_State", "$B$2")
    If VarType(area.Value2) <> vbString Then Refuse "Calculate the plan before the market results."
    If Not FormulaEntry(area.Formula) Or area.Value2 <> "current" Then Refuse "Calculate the plan before the market results."
    Set area = EngineSheetRead_MarketArea("Engine_MarketStatus")
    If Not FormulaEntry(area.Formula) Then Refuse "Missing market status formula."
    Set area = EngineSheetRead_MarketArea("Engine_MarketReady")
    If Not FormulaEntry(area.Formula) Then Refuse "Check the market assumptions."
    ' Check all 26 entries even if an optional input does not affect readiness.
    ' Calc can return a number for a cell error. The sheet names the affected cell.
    Set checks = ThisWorkbook.Worksheets("Risk_Data").Range("Z15:Z40")
    markers = checks.Value2
    expressions = checks.Formula
    ' Defer a false flag until the typed reader has had a chance to name the input.
    ' A damaged formula can also arrive as zero in Calc.
    failedCheck = False
    orderedRows = MarketRows()
    For k = 1 To UBound(orderedRows) + 1
        If Not FormulaEntry(expressions(k, 1)) Then Refuse "Missing market input check."
        If IsError(markers(k, 1)) Then Refuse "Check the market input diagnostics."
        If VarType(markers(k, 1)) = vbString Then
            inputAddress = "B" & CStr(orderedRows(k - 1))
            If StrComp(markers(k, 1), inputAddress, vbBinaryCompare) <> 0 Then Refuse "Check the market input diagnostics."
            Refuse "Calculation error at Risk_Settings!" & inputAddress
        ElseIf VarType(markers(k, 1)) = vbDouble Then
            If markers(k, 1) <> 0 And markers(k, 1) <> 1 Then Refuse "Check the market input diagnostics."
            If markers(k, 1) = 0 Then failedCheck = True
        ElseIf VarType(markers(k, 1)) = vbBoolean Then
            If Not markers(k, 1) Then failedCheck = True
        Else
            Refuse "Check the market input diagnostics."
        End If
    Next k
    If VarType(area.Value2) <> vbString Then Refuse "Check the market assumptions."
    If area.Value2 <> "OK" Then Refuse "Check the market assumptions."
    Set area = EngineSheetRead_MarketArea("Engine_LiveMarketContext")
    If Not FormulaEntry(area.Formula) Then Refuse "Missing market assumption formula."
    If VarType(area.Value2) <> vbString Then Refuse "Check the market assumption record."
    keyText = area.Value2
    If Len(keyText) <= 15 Or Len(keyText) > 32767 Or Mid$(keyText, 1, 15) <> "native-risk-v6|" Then
        Refuse "The market assumption record has the wrong form."
    End If
    MarketIdentity = keyText
End Function

' Read the literal settings once in typed block order. The inflation switch is stored as zero or one.
' Rule: a formula or a text in an entry cell is refused.
' Source: record:inputs-that-v180-adds
Private Sub ReadMarketValues(ByRef valuesIn() As Double)
    Dim area As Range
    Dim held As Variant
    Dim expressions As Variant
    Dim rowMap As Variant
    Dim k As Long
    Dim r As Long
    Dim x As Double
    Set area = ThisWorkbook.Worksheets("Risk_Settings").Range("B1:B36")
    held = area.Value2
    expressions = area.Formula
    rowMap = MarketRows()
    ReDim valuesIn(1 To UBound(rowMap) + 1)
    For k = 1 To UBound(valuesIn)
        r = rowMap(k - 1)
        If VarType(held(r, 1)) <> vbDouble Or FormulaEntry(expressions(r, 1)) Then
            Refuse "Enter a number at Risk_Settings!B" & CStr(r)
        End If
        x = held(r, 1)
        If CDbl(Format$(x, "0.00000000000000E+00")) <> x Then Refuse "Check precision at Risk_Settings!B" & CStr(r)
        valuesIn(k) = x
    Next k
    x = valuesIn(MARKET_ROW_PAIRS)
    If x <> Fix(x) Or x < 1 Or x > 1000 Then Refuse "Enter 1 to 1,000 paired paths."
    x = valuesIn(MARKET_ROW_SEED)
    If x <> Fix(x) Or x < 0 Or x > 4294967295# Then Refuse "Enter a whole 32-bit random seed."
    x = valuesIn(MARKET_ROW_VARY_INFLATION)
    If x <> 0 And x <> 1 Then Refuse "Enter 0 or 1 for inflation variation."
    For k = MARKET_ROW_STRESS_RETURNS To UBound(valuesIn)
        If valuesIn(k) < -1 Then Refuse "Check the stress returns."
        If k > MARKET_ROW_STRESS_RETURNS Then
            If valuesIn(k) <= valuesIn(k - 1) Then Refuse "Enter strictly increasing stress returns."
        End If
    Next k
End Sub

' Load the plan and the market settings for a market run.
' Prepare the six validated plan blocks first. The seventh contains real market inputs only.
' Rule: a failure at any stage retires the old plan and its projection.
' Source: record:written-rows-close-the-display-boundary
Public Function EngineSheetRead_PrepareMarket(ByRef baseKey As Variant, ByRef marketKey As String, _
        ByRef pairs As Long, ByRef seed As Double, ByRef marketValues() As Double) As Long
    Dim years As Long
    Dim b As Long
    Dim k As Long
    Dim reason As String
    Dim failedCheck As Boolean
    On Error GoTo Rejected
    EnginePlan_Reset
    EngineInputs_Clear
    EngineSheetRead_RefreshMarket
    marketKey = MarketIdentity(failedCheck)
    years = EngineSheetRead_PrepareBase()
    baseKey = EngineSheetRead_LiveContext()
    If Not IsArray(baseKey) Then Refuse "Expected the complete plan context."
    ReadMarketValues marketValues
    If failedCheck Then Refuse "Check the market input diagnostics."
    pairs = CLng(marketValues(MARKET_ROW_PAIRS))
    seed = marketValues(MARKET_ROW_SEED)
    b = EngineInputs_AddBlock("Market", UBound(marketValues), 1)
    If b <> BLOCK_MARKET Then Refuse "Missing market inputs."
    For k = 1 To UBound(marketValues)
        If k = MARKET_ROW_VARY_INFLATION Then
            EngineInputs_PutFlag b, k, 1, (marketValues(k) = 1)
        Else
            EngineInputs_PutNumber b, k, 1, marketValues(k)
        End If
    Next k
    EnginePlan_LoadMarket
    EngineSheetRead_PrepareMarket = years
    Exit Function
Rejected:
    reason = Err.Description
    Resume Discard
Discard:
    On Error GoTo 0
    baseKey = Empty
    marketKey = ""
    pairs = 0
    seed = 0
    Erase marketValues
    EnginePlan_Reset
    EngineInputs_Clear
    Refuse reason
End Function

' Revalidate the frozen keys and every literal without invalidating an in-memory batch.
' Rule: the assumptions must still match before the saved results are replaced.
' Source: doc:docs/macro-runner.md#how-excel-verifies-a-run
Public Sub EngineSheetRead_CheckMarket(ByRef baseKey As Variant, ByVal marketKey As String, _
        ByVal pairs As Long, ByVal seed As Double, ByRef marketValues() As Double)
    Dim failedCheck As Boolean
    Dim currentValues() As Double
    Dim k As Long
    EngineSheetRead_RefreshMarket
    CheckInputErrors
    CheckEntryPrecision
    If StrComp(MarketIdentity(failedCheck), marketKey, vbBinaryCompare) <> 0 Then Refuse "The market assumptions changed."
    If Not IsArray(baseKey) Then Refuse "Expected the complete plan context."
    If Not EngineSheetRead_Matches(EngineSheetRead_LiveContext(), baseKey) Then Refuse "The plan changed."
    ReadMarketValues currentValues
    If failedCheck Then Refuse "Check the market input diagnostics."
    If LBound(marketValues) <> 1 Or UBound(marketValues) <> UBound(currentValues) Then Refuse "Check the market inputs."
    If currentValues(MARKET_ROW_PAIRS) <> pairs Or currentValues(MARKET_ROW_SEED) <> seed Then Refuse "The batch changed."
    For k = 1 To UBound(currentValues)
        If currentValues(k) <> marketValues(k) Then Refuse "A market input changed."
    Next k
End Sub

' The date and time that a batch is stored with.
' Use one serial number for all records and the completion header, in this workbook's date system.
' Rule: the outcomes of a batch are staged under one run identity, and this is its time.
' Source: doc:docs/development/model-contracts.md#market-paths-execution-and-publication
Public Function EngineSheetRead_MarketStamp() As Double
    EngineSheetRead_MarketStamp = CDbl(Now)
    If ThisWorkbook.Date1904 Then EngineSheetRead_MarketStamp = EngineSheetRead_MarketStamp - 1462
End Function

' Whether the state sheet can calculate.
' Some hosts make a worksheet's flag mirror the application mode. Never change the flag directly.
' Rule: the status is a formula, so a sheet that does not calculate cannot say what is current.
' Source: record:run-states-and-invariants
Public Function EngineSheetRead_StateEnabled() As Boolean
    EngineSheetRead_StateEnabled = ThisWorkbook.Worksheets("Engine_State").EnableCalculation
End Function

' Put a message in terms of what a person sees: the cell of Plan Inputs they typed in, and what that page asks for.
' Rule: this never raises. If any part of it fails, the text comes back as it was given.
' Source: record:what-the-dialog-says
Public Function EngineSheetRead_ForPerson(ByVal message As String) As String
    Const GENERAL As String = "Check the active plan inputs."
    Const UNNAMED As String = "error at Inputs!"
    Dim said As String
    Dim named As String
    Dim asks As String
    Dim at As Long
    EngineSheetRead_ForPerson = message
    On Error GoTo AsGiven
    named = OnPlanInputs(message)
    said = NoScenario(named)
    If said <> named Then
        EngineSheetRead_ForPerson = said
        Exit Function
    End If
    at = InStr(said, GENERAL)
    If at > 0 Then
        at = at + Len(GENERAL)
        said = Mid$(said, 1, at - 1) & PageAsks() & Mid$(said, at)
    ElseIf InStr(said, UNNAMED) > 0 Then
        asks = PageAsks()
        If Len(asks) > 0 And Mid$(said, Len(said), 1) <> "." Then said = said & "."
        said = said & asks
    End If
    EngineSheetRead_ForPerson = said
AsGiven:
End Function

' Name each entry of the hidden Inputs sheet by its cell on Plan Inputs.
' Rule: a pair, a range, a row number and a cell without a link stay as they are. Where the text says which visible cells feed
' the hidden one, only those stay.
' Source: record:what-the-dialog-says
Private Function OnPlanInputs(ByVal said As String) As String
    Dim words() As String
    Dim word As String
    Dim lead As String
    Dim last As Long
    Dim found As String
    Dim before As String
    Dim fed As Boolean
    Dim i As Long
    words = Split(said, " ")
    For i = 0 To UBound(words)
        word = words(i)
        lead = ""
        before = ""
        fed = False
        If i > 0 Then before = words(i - 1)
        If i + 3 <= UBound(words) Then fed = (words(i + 1) = "fed" And words(i + 2) = "by")
        If Mid$(word, 1, 1) = "(" Then
            lead = "("
            word = Mid$(word, 2)
        End If
        If Mid$(word, 1, 7) = "Inputs!" And before <> "Plan" And before <> "(Plan" Then
            If fed Then
                words(i) = vbNullChar
                words(i + 1) = vbNullChar
                words(i + 2) = vbNullChar
                words(i + 3) = lead & words(i + 3)
            Else
                found = PlanInputsCell(Mid$(word, 8), last)
                If Len(found) > 0 Then words(i) = lead & "Plan Inputs!" & found & Mid$(word, 8 + last)
            End If
        End If
    Next i
    OnPlanInputs = Replace(Join(words, " "), vbNullChar & " ", "")
End Function

' Follow the cell at the start of a text to its cell on Plan Inputs. The last place of the cell in the text comes back too.
' Rule: a selected value, in column B without a link, is followed in the column of the scenario in use.
' Source: record:what-the-dialog-says
Private Function PlanInputsCell(ByVal text As String, ByRef last As Long) As String
    Dim scenario As Long
    Dim place As String
    place = CellPlace(text, last)
    If Len(place) = 0 Then Exit Function
    PlanInputsCell = LinkedCell(place)
    If Len(PlanInputsCell) > 0 Or Mid$(place, 1, 1) <> "B" Then Exit Function
    scenario = ScenarioInUse()
    If scenario = 0 Then Exit Function
    PlanInputsCell = LinkedCell(Mid$("DEF", scenario, 1) & Mid$(place, 2))
End Function

' Read the scenario in use from Plan Inputs!B4.
' Rule: only 1, 2 and 3 are scenarios. A blank, a text and any other number give 0.
' Source: record:what-the-dialog-says
Private Function ScenarioInUse() As Long
    Dim scenario As Variant
    scenario = ThisWorkbook.Worksheets("Plan Inputs").Range("B4").Value2
    If VarType(scenario) <> vbDouble Then Exit Function
    If scenario = 1 Or scenario = 2 Or scenario = 3 Then ScenarioInUse = CLng(scenario)
End Function

' Read the single cell at the start of a text, without its dollar signs. The last place of the cell in the text comes back too.
' Rule: a pair, a range and a cell outside columns A to F give no cell.
' Source: record:what-the-dialog-says
Private Function CellPlace(ByVal text As String, ByRef last As Long) As String
    Dim place As String
    Dim i As Long
    last = Len(text)
    Do While last > 0
        If Mid$(text, last, 1) Like "#" Then Exit Do
        last = last - 1
    Loop
    For i = 1 To last
        If Mid$(text, i, 1) <> "$" Then place = place & Mid$(text, i, 1)
    Next i
    If place Like "[A-F]#" Or place Like "[A-F]##" Or place Like "[A-F]###" Then CellPlace = place
End Function

' Say that no scenario is chosen, in place of the sentence about a selected value that has no visible cell.
' Rule: only while Plan Inputs!B4 is not 1, 2 or 3, and only for a cell of column B whose scenario columns link to Plan Inputs.
' The words before the sentence and after it stay.
' Source: record:what-the-dialog-says
Private Function NoScenario(ByVal said As String) As String
    Const CHOOSE As String = "Choose scenario 1, 2 or 3 in Scenario to view or edit (Plan Inputs!B4)."
    Dim words() As String
    Dim word As String
    Dim place As String
    Dim before As String
    Dim letter As String
    Dim told As String
    Dim first As Long
    Dim final As Long
    Dim last As Long
    Dim i As Long
    NoScenario = said
    If ScenarioInUse() <> 0 Then Exit Function
    words = Split(said, " ")
    first = -1
    For i = 0 To UBound(words)
        word = words(i)
        before = ""
        If i > 0 Then before = words(i - 1)
        If Mid$(word, 1, 1) = "(" Then word = Mid$(word, 2)
        If Mid$(word, 1, 7) = "Inputs!" And before <> "Plan" And before <> "(Plan" Then
            place = CellPlace(Mid$(word, 8), last)
            If Mid$(place, 1, 1) = "B" Then
                If Len(LinkedCell(place)) = 0 And Len(LinkedCell("D" & Mid$(place, 2))) > 0 Then
                    first = i
                    Exit For
                End If
            End If
        End If
    Next i
    If first < 0 Then Exit Function
    ' The sentence ends at the cell, at the word "formula" after it, or at the full stop of the words that go on in small letters.
    final = first
    If Not EndsSentence(words(final)) And final < UBound(words) Then
        If words(final + 1) = "formula" Or words(final + 1) = "formula." Then final = final + 1
    End If
    If Not EndsSentence(words(final)) And final < UBound(words) Then
        letter = Mid$(words(final + 1), 1, 1)
        If letter = LCase$(letter) And letter <> UCase$(letter) Then
            Do
                final = final + 1
                If EndsSentence(words(final)) Then Exit Do
            Loop While final < UBound(words)
        End If
    End If
    Do While first > 0
        If EndsSentence(words(first - 1)) Then Exit Do
        first = first - 1
    Loop
    For i = 0 To first - 1
        told = told & words(i) & " "
    Next i
    told = told & CHOOSE
    For i = final + 1 To UBound(words)
        told = told & " " & words(i)
    Next i
    NoScenario = told
End Function

' Say whether a word ends its sentence.
' Rule: a sentence ends at a full stop.
' Source: record:what-the-dialog-says
Private Function EndsSentence(ByVal word As String) As Boolean
    If Len(word) > 0 Then EndsSentence = (Mid$(word, Len(word), 1) = ".")
End Function

' Read the cell of Plan Inputs that a cell of Inputs links to.
' Rule: a link passes a blank on as a blank. Any other formula gives no cell.
' Source: record:what-the-dialog-says
Private Function LinkedCell(ByVal place As String) As String
    Const LINK_START As String = "=IF(ISBLANK('Plan Inputs'!$"
    Dim expression As String
    Dim last As Long
    expression = ThisWorkbook.Worksheets("Inputs").Range(place).Formula
    If Mid$(expression, 1, Len(LINK_START)) <> LINK_START Then Exit Function
    expression = Mid$(expression, Len(LINK_START) + 1)
    last = InStr(expression, ")")
    If last = 0 Then Exit Function
    LinkedCell = Replace(Mid$(expression, 1, last - 1), "$", "")
End Function

' Quote what Plan Inputs asks for at its top.
' Rule: only a plan with no years is quoted. A page that says it is ready adds nothing.
' Source: record:what-the-dialog-says
Private Function PageAsks() As String
    Dim planRows As Variant
    Dim asks As Variant
    planRows = ThisWorkbook.Worksheets("Inputs").Range("B70").Value2
    asks = ThisWorkbook.Worksheets("Plan Inputs").Range("A3").Value2
    If VarType(planRows) <> vbDouble Or VarType(asks) <> vbString Then Exit Function
    If planRows <> 0 Or Len(asks) = 0 Then Exit Function
    PageAsks = " Plan Inputs says: " & asks
    If Mid$(asks, Len(asks), 1) <> "." Then PageAsks = PageAsks & "."
End Function

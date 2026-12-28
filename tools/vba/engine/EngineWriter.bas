Attribute VB_Name = "EngineWriter"
Option Explicit

' The Writer. Excel only. It is the only code that assigns a cell, and the only code that
' names the stored-context ranges.
'
' Excel has no transaction, so a write can fail between two sheets. The rule:
'   1. EngineWriter_Open keeps the prior values of every range a run may write, and the
'      prior stored context. It changes nothing.
'   2. EngineWriter_Commit clears the stored context first. From then on the result
'      cannot show as current.
'   3. It writes the ledgers, one assignment per range.
'   4. It writes the new context last, and checks for the expected current or review state.
'   5. If any step from 2 to 4 fails, it restores the prior values and then the prior
'      context, and reads them back: the results count as restored only when every cell
'      holds what it held. A cell that was blank is cleared, because a host may ignore
'      an empty value in an assignment. If the restore fails, the context is cleared
'      again, and the message says so; a clear that fails is reported as such.
' A product path view commits its own mixed-type key on the same sheet. The legacy
' fixture has no view context and retains its original failure message.
'
' Each sheet it writes is unprotected for the write and protected again on every exit,
' with the settings it had. The write is short and yields to nobody, so the sheets are
' not protected in between. When the detailed settings of a sheet cannot be read, the
' sheet is protected again without them and the run's message says how many sheets that
' was: never silently. LibreOffice (in CI) has no Protection object, so every run there
' carries that note; in Excel it means the read failed.

Private Type ReportDouble
    amount As Double
End Type
Private Type ReportWords
    lowPart As Long
    highPart As Long
End Type

Private Const SHEET_LIMIT As Long = 12
' How a failed write was left: the prior values and context are back, or the stored
' context is empty, or even the clear failed.
Private Const PRIOR_RESTORED As Long = 1
Private Const PRIOR_CLEARED As Long = 2
Private Const PRIOR_LEFT As Long = 3

Private mAreas(1 To 11) As Object
Private mStored As Object
Private mProduct As Boolean
Private mMarket As Boolean
Private mCompare As Boolean
Private mBaseWrite As Boolean
Private mView As Boolean
Private mPriorState As Variant
Private mOpen As Boolean
Private mRunKind As Long
Private mFirst As Long
Private mLast As Long
Private mPrior(1 To 11) As Variant
Private mRowTotal(1 To 11) As Long
Private mColumnTotal(1 To 11) As Long
Private mPriorContext As Variant
Private mPrepared(1 To 12) As Boolean
Private mShown As Worksheet
Private mDetailed(1 To 12) As Boolean
Private mGuard(1 To 12, 0 To 14) As Boolean
Private mSelection(1 To 12) As Long

' Stop with the engine's error number and a plain reason.
' Rule: a refused write leaves the prior results in place, or the result marked as not current.
' Source: record:run-states-and-invariants, record:the-write-is-not-atomic
Private Sub Refuse(ByVal reason As String)
    Err.Raise ENGINE_ERROR, "EngineWriter", reason
End Sub

' The name of one ledger's result range.
' Rule: each run writes only the result ranges of its own kind.
' Source: record:the-run-state-cases
Private Function LedgerLabel(ByVal ledgerIndex As Long) As String
    If mMarket Then
        LedgerLabel = MarketLabel(ledgerIndex)
        Exit Function
    End If
    Select Case ledgerIndex
        Case 1
            LedgerLabel = "Engine_Out_Projection"
        Case 2
            LedgerLabel = "Engine_Out_Cash_Flow"
        Case 3
            LedgerLabel = "Engine_Out_Healthcare"
        Case 4
            LedgerLabel = "Engine_Out_Roth_Access"
        Case 5
            LedgerLabel = "Engine_Out_Checks"
        Case 6
            LedgerLabel = "Engine_Out_Year_Policy"
        Case 7
            LedgerLabel = "Engine_Out_Funding_Detail"
        Case 8
            LedgerLabel = "Engine_Out_Conversion_Detail"
        Case 9
            LedgerLabel = "Engine_Out_Risk_Data"
        Case 10
            LedgerLabel = "Engine_Out_Funding_Path_Data"
        Case 11
            LedgerLabel = "Engine_Out_Path_Ledger"
        Case Else
            Refuse "No such ledger."
    End Select
End Function

' The result range of one ledger.
' Rule: the same range is used from the first write to the last check of a transaction.
' Source: record:product-base-transaction
Private Function LedgerArea(ByVal ledgerIndex As Long) As Range
    Set LedgerArea = mAreas(ledgerIndex)
End Function

' Whether the open write has a stored context.
' Only a fixture path view has no stored context.
' Rule: the context is cleared first and written last, so the write must know if there is one.
' Source: record:the-write-is-not-atomic
Private Function HasContext() As Boolean
    HasContext = (mRunKind = ENGINE_RUN_BASE Or mRunKind = ENGINE_RUN_MARKET Or mCompare Or mView)
End Function

' The stored context of the open write. Only this module names the committed keys.
' Rule: only this module names a stored context, so nothing else can mark a result current.
' Source: record:the-engine-skeleton
Private Function NamedContext() As Range
    If mRunKind = ENGINE_RUN_BASE Then
        If mProduct Then RequireDirectContext
        Set NamedContext = EngineSheetRead_Area("Engine_BaseContext")
    ElseIf mCompare Then
        Set NamedContext = EngineCompare_Stored("Engine_ConversionContext")
    ElseIf mView Then
        Set NamedContext = EngineSheetRead_DirectArea("Engine_ViewContext", "Path_Ledger", "$K$3:$N$3")
    ElseIf mMarket Then
        Set NamedContext = EngineSheetRead_DirectArea("Engine_MarketContext", "Risk_Data", "$Z$8")
    Else
        Set NamedContext = EngineSheetRead_Area("Engine_MarketContext")
    End If
End Function

' Refuse the stored context's name unless it points straight at its cells.
' A formula alias can target the live row as soon as the stored row becomes empty.
' Rule: a formula that moves the name when the row is cleared could make a failed write look current.
' Source: record:host-and-recovery-invariants
Private Sub RequireDirectContext()
    Dim expression As String
    Dim addressText As String
    Dim area As Range
    Set area = EngineSheetRead_Area("Engine_BaseContext")
    EngineSheetRead_ValidateContext area, 14
    addressText = area.Address
    expression = ThisWorkbook.Names("Engine_BaseContext").RefersTo
    If StrComp(expression, "=Engine_State!" & addressText, vbBinaryCompare) = 0 Then Exit Sub
    If StrComp(expression, "='Engine_State'!" & addressText, vbBinaryCompare) = 0 Then Exit Sub
    Refuse "The stored context must be a direct reference."
End Sub

' The range of the stored context, as found when the write was opened.
' Use the same destination even when a defined name moves with an earlier assignment.
' Rule: the same range is used from the first write to the last check of a transaction.
' Source: record:product-base-transaction
Private Function ContextArea() As Range
    Set ContextArea = mStored
End Function

' Refuse when an output or the stored context of the open write has moved.
' Test the current name against the snapshot without replacing the saved output range.
' Rule: the named ranges are checked again before publishing and after calculation.
' Source: record:product-base-transaction
Private Sub RequireDestinations()
    Dim k As Long
    Dim area As Range
    Dim expected As String
    Dim sheetLabel As String
    Dim offset As Long
    Dim width As Long
    If Not mProduct Then Exit Sub
    If mCompare Then
        If Not EngineSheetRead_Owns(ContextArea(), "Engine_State") Then Refuse "The comparison context moved."
        If Not EngineSheetRead_Owns(LedgerArea(8), "Conversion Detail") Then Refuse "The comparison moved."
        If NamedContext().Address <> mStored.Address Then Refuse "The comparison context changed."
        If EngineCompare_Destination().Address <> LedgerArea(8).Address Then Refuse "The comparison destination changed."
        Exit Sub
    End If
    If mView Then
        If Not EngineSheetRead_Owns(ContextArea(), "Path_Ledger") Then Refuse "The path identity changed sheets."
        If NamedContext().Address <> mStored.Address Then Refuse "The path identity moved."
        If Not EngineSheetRead_Owns(LedgerArea(mFirst), "Path_Ledger") Then Refuse "The path changed sheets."
        Set area = EngineViewRead_Area(LedgerLabel(mFirst))
        If area.Address <> LedgerArea(mFirst).Address Then Refuse "The path moved."
        Exit Sub
    End If
    If mMarket Then
        If Not EngineSheetRead_Owns(ContextArea(), "Risk_Data") Then Refuse "The stored market context changed sheets."
        If NamedContext().Address <> mStored.Address Then Refuse "The stored market context moved."
        For k = mFirst To mLast
            If Not EngineSheetRead_Owns(LedgerArea(k), MarketSheet(k)) Then Refuse "A market range changed sheets."
            Set area = EngineSheetRead_MarketArea(LedgerLabel(k))
            If area.Address <> LedgerArea(k).Address Then Refuse "A market range moved."
        Next k
        Exit Sub
    End If
    RequireStateNames
    EngineSheetRead_ValidateContext NamedContext(), 14
    If NamedContext().Address <> mStored.Address Then Refuse "The stored context moved."
    For k = mFirst To mLast
        ReportArea k, sheetLabel, expected, offset, width
        Set area = EngineSheetRead_Area(LedgerLabel(k))
        If Not EngineSheetRead_Owns(area, sheetLabel) Or area.Address <> expected Then Refuse "A report moved."
    Next k
End Sub

' Empty the stored context of the open write, so its result cannot show as current.
' Rule: the stored context is cleared before anything else, so the result cannot show as current.
' Source: record:the-write-is-not-atomic
Private Sub ClearContext()
    Dim stored As Range
    If Not HasContext() Then Exit Sub
    Set stored = ContextArea()
    stored.ClearContents
End Sub

' The sheet one protection slot stands for: a ledger's sheet, or the sheet of the context.
' Rule: protection is taken off and put back for every sheet the write touches.
' Source: record:sheet-protection
Private Function SheetOf(ByVal slot As Long) As Worksheet
    If slot = SHEET_LIMIT Then
        Set SheetOf = ContextArea().Worksheet
    Else
        Set SheetOf = LedgerArea(slot).Worksheet
    End If
End Function

' Read rectangular values in one operation, preserving their types for verification and rollback.
' Rule: the prior values are kept in memory before the first cell changes.
' Source: record:the-write-is-not-atomic
Private Function ReportSnapshot(ByVal area As Range) As Variant
    ReportSnapshot = area.Value2
End Function

' Refuse a result range that holds a formula: the Writer only ever replaces values.
' Rule: a result range that holds a formula is refused before anything changes.
' Source: record:the-run-state-cases
Private Sub RequireValuesOnly(ByVal area As Range, ByVal areaLabel As String)
    Dim held As Variant
    Dim r As Long
    Dim c As Long
    Dim formulaState As Variant
    Dim message As String
    ' Inspect formula presence without converting long saved market identities to formula text.
    message = "The result area " & areaLabel & " overlaps a formula. Use the current workbook release."
    If areaLabel = "stored market context" Then message = "A formula occupies the stored context."
    formulaState = area.HasFormula
    If VarType(formulaState) <> vbBoolean Then Refuse message
    If formulaState Then Refuse message
    held = area.Value2
    If Not IsArray(held) Then
        If IsError(held) Then Refuse "Invalid stored context."
        If Mid$(held, 1, 1) = "=" Then Refuse "A formula occupies the stored context."
        Exit Sub
    End If
    For r = 1 To UBound(held, 1)
        For c = 1 To UBound(held, 2)
            If Mid$(held(r, c), 1, 1) = "=" Then
                Refuse message
            End If
        Next c
    Next r
End Sub

' Forget the open write.
' Rule: nothing of a finished write is left for the next one.
' Source: record:the-write-is-not-atomic
Public Sub EngineWriter_Close()
    Dim k As Long
    For k = 1 To ENGINE_LEDGER_TOTAL
        Set mAreas(k) = Nothing
        mPrior(k) = Empty
    Next k
    Set mStored = Nothing
    mProduct = False
    mMarket = False
    mCompare = False
    mBaseWrite = False
    mView = False
    mPriorState = Empty
    mPriorContext = Empty
    mRunKind = 0
    mOpen = False
End Sub

' Check each named state cell independently before touching the contiguous block.
' Rule: each state name must belong to this workbook and stand in its own cell.
' Source: record:product-base-transaction
Private Sub RequireStateCell(ByVal label As String, ByVal r As Long)
    Dim area As Range
    Set area = EngineSheetRead_Area(label)
    If Not EngineSheetRead_Owns(area, "Engine_State") Then Refuse "Wrong sheet for " & label
    If area.Address <> "$B$" & CStr(r) Then Refuse "Wrong location for " & label
End Sub

' Check that each named state cell stands in its own place.
' The five stored summary values share the sheet protected with the context.
' Rule: each state name must belong to this workbook and stand in its own cell.
' Source: record:product-base-transaction
Private Sub RequireStateNames()
    RequireStateCell "Engine_Version", 1
    RequireStateCell "Engine_BaseStatus", 2
    RequireStateCell "Engine_InputsReady", 4
    RequireStateCell "Engine_ChunkCount", 5
    RequireStateCell "Engine_ReviewYear", 6
    RequireStateCell "Engine_ReviewRule", 7
    RequireStateCell "Engine_YearCount", 8
    RequireStateCell "Engine_FirstAge", 9
    RequireStateCell "Engine_LastAge", 10
End Sub

' The five state cells that a base run writes.
' Metadata always belongs to the same rectangle, including during recovery.
' Rule: the write also owns Engine_State!B6:B10, and restores it on a failure.
' Source: record:product-base-transaction
Private Function StateArea() As Range
    Set StateArea = ThisWorkbook.Worksheets("Engine_State").Range("B6:B10")
End Function

' The review year and rule, the row count and the first and last age of a base result.
' Funding_Detail starts with decision one. Projection starts with opening balances.
' Rule: a normal result clears the year and rule; a review records the next decision.
' Source: record:product-base-transaction
Private Function ReportMetadata(ByRef ledgers() As Variant) As Variant
    Dim countRows As Long
    Dim projected As Variant
    Dim detail As Variant
    Dim values(1 To 5, 1 To 1) As Variant
    countRows = EngineKernel_Posted() + 1
    projected = ledgers(1)
    If countRows <= EngineFacts_YearTotal() Then
        detail = ledgers(7)
        values(1, 1) = detail(countRows, FUNDING_DETAIL_YEAR)
        values(2, 1) = detail(countRows, FUNDING_DETAIL_REVIEW_RULE)
        If VarType(values(1, 1)) <> vbDouble Then Refuse "Missing review year."
        If VarType(values(2, 1)) <> vbString Then Refuse "Missing review rule."
        If Len(values(2, 1)) = 0 Then Refuse "Empty review rule."
    End If
    values(3, 1) = CDbl(countRows)
    values(4, 1) = projected(1, PROJECTION_PRIMARY_AGE)
    values(5, 1) = projected(countRows, PROJECTION_PRIMARY_AGE)
    ReportMetadata = values
End Function

' Find the ranges one run may write and keep their prior values. Changes nothing.
' Rule: the prior values and the prior context are kept before the first cell changes.
' Source: record:the-write-is-not-atomic
Public Sub EngineWriter_Open(ByVal runKind As Long, ByVal product As Boolean)
    Dim k As Long
    Dim held As Variant
    EngineWriter_Close
    mProduct = product
    mMarket = (product And runKind = ENGINE_RUN_MARKET)
    mView = (product And runKind = ENGINE_RUN_VIEW)
    mCompare = (product And runKind = ENGINE_RUN_COMPARE)
    mBaseWrite = (product And runKind = ENGINE_RUN_BASE)
    If product And Not (mMarket Or mView Or mCompare Or mBaseWrite) Then Refuse "No product destination."
    If mBaseWrite Then
        RequireStateNames
        RequireValuesOnly StateArea(), "plan summary"
        mPriorState = StateArea().Value2
    End If
    Select Case runKind
        Case ENGINE_RUN_BASE
            mFirst = ENGINE_BASE_FIRST
            mLast = ENGINE_BASE_LAST
            If Not mProduct Then mLast = ENGINE_FIXTURE_LAST
        Case ENGINE_RUN_MARKET
            If mMarket Then
                mFirst = 1
                mLast = 6
            Else
                mFirst = ENGINE_MARKET_RESULTS
                mLast = ENGINE_MARKET_PATHS
            End If
        Case ENGINE_RUN_COMPARE
            If Not mCompare Then Refuse "No comparison in this fixture."
            mFirst = 8
            mLast = 8
        Case ENGINE_RUN_VIEW
            mFirst = ENGINE_VIEW_LEDGER
            mLast = ENGINE_VIEW_LEDGER
        Case Else
            Refuse "No such run."
    End Select
    mRunKind = runKind
    For k = mFirst To mLast
        If mCompare Then
            Set mAreas(k) = EngineCompare_Destination()
        ElseIf mView Then
            Set mAreas(k) = EngineViewRead_Area(LedgerLabel(k))
        ElseIf mMarket Then
            Set mAreas(k) = EngineSheetRead_MarketArea(LedgerLabel(k))
        Else
            Set mAreas(k) = EngineSheetRead_Area(LedgerLabel(k))
        End If
        held = ReportSnapshot(LedgerArea(k))
        If Not IsArray(held) Then Refuse "The result area " & LedgerLabel(k) & " must hold more than one cell."
        mRowTotal(k) = UBound(held, 1)
        mColumnTotal(k) = UBound(held, 2)
        mPrior(k) = held
        RequireValuesOnly LedgerArea(k), LedgerLabel(k)
    Next k
    If HasContext() Then
        Set mStored = NamedContext()
        mPriorContext = ContextArea().Value2
        If mMarket Then RequireValuesOnly ContextArea(), "stored market context"
        If mProduct And Not mMarket And Not mView And Not IsArray(mPriorContext) Then Refuse "Missing stored context row."
        If mView Then
            RequireValuesOnly ContextArea(), "stored path identity"
        ElseIf IsArray(mPriorContext) Then
            If Not mCompare Then EngineSheetRead_ValidateContext ContextArea(), 14
            RequireValuesOnly ContextArea(), "stored context"
        End If
        If Not mView Then
            If Not EngineSheetRead_Matches(mPriorContext, mPriorContext) Then Refuse "Invalid prior context."
        End If
    End If
    mOpen = True
End Sub

' The rows of one result range of the open write.
' Rule: a block that does not fit its result range is refused before the write.
' Source: record:written-rows-close-the-display-boundary
Public Function EngineWriter_RowTotal(ByVal ledgerIndex As Long) As Long
    If Not mOpen Then Refuse "No write is open."
    If ledgerIndex < mFirst Then Refuse "The ledger is not part of this run."
    If ledgerIndex > mLast Then Refuse "The ledger is not part of this run."
    EngineWriter_RowTotal = mRowTotal(ledgerIndex)
End Function

' The columns of one result range of the open write.
' Rule: a block that does not fit its result range is refused before the write.
' Source: record:written-rows-close-the-display-boundary
Public Function EngineWriter_ColumnTotal(ByVal ledgerIndex As Long) As Long
    If Not mOpen Then Refuse "No write is open."
    If ledgerIndex < mFirst Then Refuse "The ledger is not part of this run."
    If ledgerIndex > mLast Then Refuse "The ledger is not part of this run."
    EngineWriter_ColumnTotal = mColumnTotal(ledgerIndex)
End Function

' Read the detailed protection settings. False when the host has none to read.
' Rule: LibreOffice has no detailed settings to read, and the Writer says so in its note.
' Source: record:what-libreoffice-cannot-show
Private Function ReadDetail(ByVal slot As Long, ByVal target As Worksheet) As Boolean
    On Error GoTo NoDetail
    mGuard(slot, 4) = target.Protection.AllowFormattingCells
    mGuard(slot, 5) = target.Protection.AllowFormattingColumns
    mGuard(slot, 6) = target.Protection.AllowFormattingRows
    mGuard(slot, 7) = target.Protection.AllowInsertingColumns
    mGuard(slot, 8) = target.Protection.AllowInsertingRows
    mGuard(slot, 9) = target.Protection.AllowInsertingHyperlinks
    mGuard(slot, 10) = target.Protection.AllowDeletingColumns
    mGuard(slot, 11) = target.Protection.AllowDeletingRows
    mGuard(slot, 12) = target.Protection.AllowSorting
    mGuard(slot, 13) = target.Protection.AllowFiltering
    mGuard(slot, 14) = target.Protection.AllowUsingPivotTables
    ReadDetail = True
    Exit Function
NoDetail:
    Resume Undetailed
Undetailed:
    ReadDetail = False
End Function

' Protect one sheet with the settings it had.
' Rule: a sheet gets back the protection it had, on success and on failure.
' Source: record:sheet-protection
Private Sub ApplyProtection(ByVal slot As Long, ByVal target As Worksheet, ByVal macrosOnly As Boolean)
    If mDetailed(slot) Then
        target.Protect Password:="", DrawingObjects:=mGuard(slot, 0), Contents:=mGuard(slot, 1), _
            Scenarios:=mGuard(slot, 2), UserInterfaceOnly:=macrosOnly, AllowFormattingCells:=mGuard(slot, 4), _
            AllowFormattingColumns:=mGuard(slot, 5), AllowFormattingRows:=mGuard(slot, 6), _
            AllowInsertingColumns:=mGuard(slot, 7), AllowInsertingRows:=mGuard(slot, 8), _
            AllowInsertingHyperlinks:=mGuard(slot, 9), AllowDeletingColumns:=mGuard(slot, 10), _
            AllowDeletingRows:=mGuard(slot, 11), AllowSorting:=mGuard(slot, 12), _
            AllowFiltering:=mGuard(slot, 13), AllowUsingPivotTables:=mGuard(slot, 14)
    Else
        target.Protect Password:="", DrawingObjects:=mGuard(slot, 0), Contents:=mGuard(slot, 1), _
            Scenarios:=mGuard(slot, 2), UserInterfaceOnly:=macrosOnly
    End If
    target.EnableSelection = mSelection(slot)
End Sub

' Remember one sheet's protection and open it for the write.
' Rule: a sheet is unprotected only for the write, and its own protection is kept.
' Source: record:sheet-protection
Private Sub PrepareSheet(ByVal slot As Long, ByVal target As Worksheet)
    mGuard(slot, 0) = target.ProtectDrawingObjects
    mGuard(slot, 1) = target.ProtectContents
    mGuard(slot, 2) = target.ProtectScenarios
    mGuard(slot, 3) = target.ProtectionMode
    mSelection(slot) = target.EnableSelection
    mDetailed(slot) = ReadDetail(slot, target)
    If mGuard(slot, 0) Or mGuard(slot, 1) Or mGuard(slot, 2) Then
        target.Unprotect Password:=""
        mPrepared(slot) = True
    End If
End Sub

' Open every sheet of the open write: each ledger's sheet, then the sheet of the context.
' Rule: a sheet is unprotected only for the write, and its own protection is kept.
' Source: record:sheet-protection
Private Sub PrepareSheets()
    Dim k As Long
    For k = 1 To SHEET_LIMIT
        mPrepared(k) = False
    Next k
    Set mShown = ThisWorkbook.ActiveSheet
    For k = mFirst To mLast
        PrepareSheet k, SheetOf(k)
    Next k
    If HasContext() And Not mView Then PrepareSheet SHEET_LIMIT, SheetOf(SHEET_LIMIT)
End Sub

' Give every opened sheet its protection back, last opened first. Returns what failed,
' and how many sheets were protected again without their detailed settings.
' Rule: protection comes back on every exit, on success and on failure.
' Source: record:sheet-protection
Private Function RestoreSheets() As String
    Dim k As Long
    Dim lost As Long
    Dim plain As Long
    Dim target As Worksheet
    On Error Resume Next
    For k = SHEET_LIMIT To 1 Step -1
        If mPrepared(k) Then
            If Not mDetailed(k) Then plain = plain + 1
            Set target = SheetOf(k)
            ApplyProtection k, target, mGuard(k, 3)
            If Err.Number <> 0 Then
                lost = lost + 1
                Err.Clear
            End If
            mPrepared(k) = False
        End If
    Next k
    ' In Excel for Mac, a run started from its button shows each sheet that it unprotects.
    If Not mShown Is Nothing Then
        If ThisWorkbook.ActiveSheet.index <> mShown.index Then mShown.Activate
        Set mShown = Nothing
        Err.Clear
    End If
    On Error GoTo 0
    If lost > 0 Then RestoreSheets = "The protection of " & CStr(lost) & " sheets could not be restored."
    If plain > 0 Then
        If lost > 0 Then RestoreSheets = RestoreSheets & " "
        RestoreSheets = RestoreSheets & "The detailed protection settings of " & CStr(plain) & _
            " sheets could not be read, so they were protected again without them."
    End If
End Function

' True when two cell values are the same: both blank, or the same type and equal.
' Rule: a blank, a number, a text and a logical value are four kinds, never equal to each other.
' Source: record:the-context-marks-each-kind-of-cell
Private Function SameCell(ByVal held As Variant, ByVal wanted As Variant) As Boolean
    If IsError(held) Or IsError(wanted) Then
        SameCell = (IsError(held) And IsError(wanted))
    ElseIf VarType(held) <> VarType(wanted) Then
        SameCell = False
    ElseIf VarType(held) = vbString Then
        SameCell = (StrComp(held, wanted, vbBinaryCompare) = 0)
    Else
        SameCell = (held = wanted)
    End If
End Function

' Refuse unless a range holds exactly the written block.
' Include blank and text cells in readback, including the tail after a shorter plan.
' Rule: every cell is read back, also the blank ones after a shorter plan.
' Source: record:recovery-after-a-shorter-projection
Private Sub RequireBlock(ByVal area As Range, ByVal wanted As Variant)
    Dim held As Variant
    Dim r As Long
    Dim c As Long
    held = ReportSnapshot(area)
    If UBound(held, 1) <> UBound(wanted, 1) Or UBound(held, 2) <> UBound(wanted, 2) Then Refuse "Wrong report size."
    For r = 1 To UBound(held, 1)
        For c = 1 To UBound(held, 2)
            If Not SameCell(held(r, c), wanted(r, c)) Then Refuse "Readback failed in " & area.Address & " row " & CStr(r) & " column " & CStr(c)
        Next c
    Next r
End Sub

' Refuse unless every cell of one result range holds its prior value again.
' Rule: "restored" is said only when each cell holds what it held.
' Source: record:the-engine-skeleton
Private Sub RequirePrior(ByVal ledgerIndex As Long)
    Dim held As Variant
    Dim wanted As Variant
    Dim r As Long
    Dim c As Long
    held = ReportSnapshot(LedgerArea(ledgerIndex))
    wanted = mPrior(ledgerIndex)
    For r = 1 To mRowTotal(ledgerIndex)
        For c = 1 To mColumnTotal(ledgerIndex)
            If Not SameCell(held(r, c), wanted(r, c)) Then
                Refuse "The prior values of " & LedgerLabel(ledgerIndex) & " did not come back."
            End If
        Next c
    Next r
End Sub

' Put the prior values back, then the prior context, and read them back. If any of that
' fails the stored context is cleared again, so the result cannot show as current.
' Returns how the write was left.
' Rule: the prior values come back first and the context last; if that fails, the context stays empty.
' Source: record:the-write-is-not-atomic
Private Function RestorePrior(ByVal faultStage As Long) As Long
    Dim k As Long
    Dim clearedStatus As String
    On Error GoTo CouldNot
    ClearContext
    If faultStage = ENGINE_FAULT_RESTORE Then Refuse "Injected fault: the restore stopped."
    For k = mFirst To mLast
        ' Cleared first: a cell that was blank must be blank again on every host.
        LedgerArea(k).ClearContents
        LedgerArea(k).Value2 = mPrior(k)
        If mView Then RequirePrior k
    Next k
    If mBaseWrite Then
        StateArea().ClearContents
        StateArea().Value2 = mPriorState
    End If
    If HasContext() Then
        RequireDestinations
        If Not IsEmpty(mPriorContext) Then ContextArea().Value2 = mPriorContext
    End If
    If mView Then
        EngineViewRead_Refresh
    ElseIf mMarket Then
        EngineSheetRead_RefreshMarket
    Else
        EngineSheetRead_Refresh mProduct, True
    End If
    For k = mFirst To mLast
        RequirePrior k
    Next k
    RequireDestinations
    If mBaseWrite Then RequireBlock StateArea(), mPriorState
    If mView Then
        RequireBlock ContextArea(), mPriorContext
    ElseIf HasContext() Then
        If Not EngineSheetRead_Matches(ContextArea().Value2, mPriorContext) Then Refuse "The prior stored context did not come back."
    End If
    RestorePrior = PRIOR_RESTORED
    Exit Function
CouldNot:
    Resume Cleared
Cleared:
    RestorePrior = PRIOR_CLEARED
    On Error Resume Next
    ClearContext
    If Err.Number <> 0 Then
        RestorePrior = PRIOR_LEFT
        Err.Clear
    End If
    If mView Then
        EngineViewRead_Refresh
    ElseIf mMarket Then
        EngineSheetRead_RefreshMarket
    Else
        EngineSheetRead_Refresh mProduct, True
    End If
    If mView Then
        If Err.Number <> 0 Then RestorePrior = PRIOR_LEFT
        Err.Clear
        RequireViewCleared
        If Err.Number <> 0 Then RestorePrior = PRIOR_LEFT
        Err.Clear
    ElseIf mMarket Then
        RequireMarketCleared
        If Err.Number <> 0 Then RestorePrior = PRIOR_LEFT
        Err.Clear
    ElseIf mCompare Then
        RequireDestinations
        clearedStatus = EngineSheetRead_Status(ENGINE_RUN_COMPARE)
        If Err.Number <> 0 Or (clearedStatus <> "none" And clearedStatus <> "invalid") Then RestorePrior = PRIOR_LEFT
        Err.Clear
    ElseIf mProduct Then
        RequireDirectContext
        clearedStatus = EngineSheetRead_Status(mRunKind)
        If Err.Number <> 0 Or (clearedStatus <> "none" And clearedStatus <> "invalid") Then RestorePrior = PRIOR_LEFT
        Err.Clear
    End If
    On Error GoTo 0
End Function

' The message that says how a failed write was left.
' Separate the product view from the fixture's unmarked demonstration ledger.
' Rule: the message says whether the prior results came back, and warns when they did not.
' Source: record:the-engine-skeleton, record:host-and-recovery-invariants
Private Function WriteFailureText(ByVal ended As Long, ByVal stored As Boolean, ByVal viewRun As Boolean) As String
    If viewRun Then
        Select Case ended
            Case PRIOR_RESTORED
                WriteFailureText = "The path could not be written. The prior display was restored."
            Case PRIOR_CLEARED
                WriteFailureText = "The prior path could not be restored. Its key is blank. Run View path again."
            Case Else
                WriteFailureText = "The path could not be restored or marked stale. Do not use it. Run View path again."
        End Select
    ElseIf ended = PRIOR_RESTORED Then
        WriteFailureText = "The results could not be written, and the prior results were restored."
    ElseIf Not stored Then
        WriteFailureText = "The path could not be written and the prior path could not be restored. " & _
            "The path ledger may hold part of each. View the path again."
    ElseIf ended = PRIOR_CLEARED Then
        WriteFailureText = "The results could not be written and the prior results could not be restored. " & _
            "The results are marked as not current."
    Else
        WriteFailureText = "The results could not be written, the prior results could not be restored, and the " & _
            "results could not be marked as not current. Do not use them. Calculate again."
    End If
End Function

' Write the ledgers of the open write and mark them current. All or nothing: after a
' failure the prior results are back, or the result is marked not current. Returns a
' note when the results are written but a sheet's protection could not be restored, or
' was restored without its detailed settings. The run kind must be the one that was opened.
' Rule: clear the context, write the ledgers, write the context last; on a failure restore them all.
' Source: record:the-write-is-not-atomic
Public Function EngineWriter_Commit(ByVal runKind As Long, ByRef ledgers() As Variant, ByVal context As Variant, _
                                    ByVal faultStage As Long, ByVal faultCount As Long) As String
    Dim k As Long
    Dim written As Long
    Dim stops As Boolean
    Dim reason As String
    Dim ended As Long
    Dim stored As Boolean
    Dim viewRun As Boolean
    Dim note As String
    Dim began As Boolean
    Dim metadata As Variant
    Dim expected As String
    Dim marketNote As String
    Dim compareBase As Variant
    If Not mOpen Then Refuse "No write is open."
    If runKind <> mRunKind Then Refuse "The open write belongs to another run, so nothing was changed."
    If Not mView Then EngineSheetRead_RequireChunks context
    If mMarket Then
        If IsArray(context) Then Refuse "The market context must be text."
        If Not EngineSheetRead_Matches(EngineSheetRead_MarketArea("Engine_LiveMarketContext").Value2, context) Then
            Refuse "Market inputs changed before writing."
        End If
        If EngineSheetRead_Status(ENGINE_RUN_BASE) <> "current" Then Refuse "The base plan is no longer current."
    End If
    If HasContext() Then
        If IsArray(mPriorContext) <> IsArray(context) Then Refuse "Mismatched context shape."
        If IsArray(context) Then
            If UBound(mPriorContext, 2) <> UBound(context, 2) Then Refuse "Mismatched context width."
        End If
    End If
    stops = (faultStage = ENGINE_FAULT_WRITE Or faultStage = ENGINE_FAULT_RESTORE Or faultStage = ENGINE_FAULT_ABANDON)
    For k = mFirst To mLast
        If Not IsArray(ledgers(k)) Then Refuse "A result of this run is missing, so nothing was changed."
    Next k
    expected = "current"
    If mBaseWrite Then
        metadata = ReportMetadata(ledgers)
        If Not IsEmpty(metadata(1, 1)) Then expected = "review"
    End If
    If mCompare Then
        RequireDestinations
        compareBase = EngineSheetRead_LiveContext()
        EngineCompare_RequireCurrent context, compareBase
        If UBound(ledgers(8), 1) <> 55 Or UBound(ledgers(8), 2) <> 22 Then Refuse "Wrong comparison size."
    End If
    If mView Then
        RequireDestinations
        marketNote = ViewBlock(ledgers, context)
    ElseIf mMarket Then
        marketNote = EngineWriter_MarketBlocks(ledgers)
        RequireDestinations
    End If
    On Error GoTo Failed
    PrepareSheets
    began = True
    ClearContext
    For k = mFirst To mLast
        If stops And written = faultCount Then Refuse "Injected fault: the write stopped after " & CStr(written) & " sheets."
        If mProduct Then LedgerArea(k).ClearContents
        LedgerArea(k).Value2 = ledgers(k)
        If mProduct Then RequireBlock LedgerArea(k), ledgers(k)
        written = written + 1
    Next k
    If stops And written = faultCount Then Refuse "Injected fault: the write stopped after " & CStr(written) & " sheets."
    If mBaseWrite Then
        StateArea().ClearContents
        StateArea().Value2 = metadata
        RequireBlock StateArea(), metadata
        If stops And written + 1 = faultCount Then Refuse "Injected fault: the plan summary was written."
    End If
    RequireDestinations
    If HasContext() Then ContextArea().Value2 = context
    If mView Then
        EngineViewRead_Refresh
    ElseIf mMarket Then
        EngineSheetRead_RefreshMarket
    Else
        EngineSheetRead_Refresh mProduct, True
    End If
    RequireDestinations
    If HasContext() Then
        If mView Then
            RequireBlock ContextArea(), context
            RequireBlock LedgerArea(mFirst), ledgers(mFirst)
            RequireViewSelection context
        ElseIf Not EngineSheetRead_Matches(ContextArea().Value2, context) Then
            Refuse "The written context changed."
        End If
        If mProduct Then
            If mCompare Then
                EngineCompare_RequireCurrent context, compareBase
                If Not EngineWriter_BaseCurrent(compareBase) Then Refuse "The base plan changed during comparison."
                If EngineSheetRead_Status(ENGINE_RUN_BASE) <> "current" Then Refuse "The base plan is no longer current."
            ElseIf mMarket Then
                RequireCurrentMarket context
            ElseIf Not mView Then
                If Not EngineSheetRead_Matches(EngineSheetRead_LiveContext(), context) Then Refuse "The plan changed during writing."
            End If
            If stops And ((Not mBaseWrite And written + 1 = faultCount) Or (mBaseWrite And written + 2 = faultCount)) Then
                If faultStage = ENGINE_FAULT_ABANDON Then ClearContext
                Refuse "Injected fault: the context was written."
            End If
        End If
        If mView Then
            If EngineViewRead_Status() <> expected Then Refuse "The path display is not current."
        ElseIf EngineSheetRead_Status(mRunKind) <> expected Then
            Refuse "The written results did not pass the workbook's own check."
        End If
    End If
    On Error GoTo 0
    EngineWriter_Commit = RestoreSheets()
    If marketNote <> "" Then EngineWriter_Commit = Trim$(EngineWriter_Commit & " " & marketNote)
    EngineWriter_Close
    Exit Function
Failed:
    reason = Err.Description
    Resume Recover
Recover:
    On Error GoTo 0
    stored = HasContext()
    viewRun = mView
    If began And faultStage <> ENGINE_FAULT_ABANDON Then ended = RestorePrior(faultStage)
    note = RestoreSheets()
    EngineWriter_Close
    If Not began Then
        reason = "The sheets could not be opened for writing, so nothing was changed. " & reason
    ElseIf faultStage = ENGINE_FAULT_ABANDON Then
        reason = "Injected fault: nothing was put back. " & reason
    Else
        reason = WriteFailureText(ended, stored, viewRun) & " " & reason
    End If
    If Len(note) > 0 Then reason = reason & " " & note
    Refuse reason
End Function

' Generated by tests/report_tables.py.
' The text to show for a coded value in one report column.
' Rule: a code outside the column's list, or a column that holds no text, is refused.
' Source: record:written-rows-close-the-display-boundary
Private Function ReportText(ByVal position As Long, ByVal value As Double) As String
    Dim labels() As String
    Dim firstCode As Long
    Dim i As Long
    If value <> Fix(value) Then Refuse "Expected an integer report code."
    firstCode = 1
    Select Case position
        Case 5
            labels = Split("Start|Working|Bridge|Pre-Medicare|Medicare", "|")
        Case 6
            labels = Split("Single|MFJ", "|")
        Case 86
            labels = Split("Single|Joint|Survivor", "|")
        Case 92
            labels = Split("Not saving|Within limits|Above the limit|Catch-up must be Roth|Within limits (wages estimated)|Above the limit (wages estimated)|Catch-up must be Roth (wages estimated)", "|")
        Case 93
            labels = Split("Not saving|Within limits|Above the limit|Catch-up must be Roth|Within limits (wages estimated)|Above the limit (wages estimated)|Catch-up must be Roth (wages estimated)", "|")
        Case 94
            labels = Split("Not saving|Within limit|Above the limit|Within limit (coverage assumed)|Above the limit (coverage assumed)|Stopped at Medicare age|Stopped at the owner's death", "|")
        Case 105
            labels = Split("Not claimed|Paid|Reduced by earnings|Withheld in full|Ended|No benefit|Opening balances", "|")
        Case 106
            labels = Split("Not claimed|Paid|Reduced by earnings|Withheld in full|Ended|No benefit|Opening balances", "|")
        Case 109
            labels = Split("Law|Provisional|Hypothetical", "|")
        Case 111
            labels = Split("Entered return|Plan year|Not covered|Opening balances", "|")
        Case 126
            labels = Split("Funded|Unfunded|Opening balances", "|")
        Case 153
            labels = Split("OK|Review", "|")
        Case 167
            labels = Split("None|Marketplace|Other|COBRA|Medicare|Legacy budget|Working budget|Not covered|Opening balances", "|")
        Case 168
            labels = Split("None|Marketplace|Other|COBRA|Medicare|Legacy budget|Working budget|Not covered|Opening balances", "|")
        Case 183
            labels = Split("OK|Legacy budget|Missing ACA quote|Missing IRMAA MAGI|Missing Medicare cost|HSA treated as the surviving spouse's|Opening balances", "|")
        Case 189
            labels = Split("Single|MFJ", "|")
        Case 248
            labels = Split("Funded|Unfunded|Opening balances", "|")
        Case 249
            labels = Split("OK|Review", "|")
        Case 328
            labels = Split(YEAR_POLICY_STATE_KIND_CODES, "|")
            firstCode = YEAR_POLICY_STATE_KIND_CODE_BASE
        Case 434
            labels = Split(FUNDING_DETAIL_STATUS_CODES, "|")
            firstCode = FUNDING_DETAIL_STATUS_CODE_BASE
        Case 438
            labels = Split(FUNDING_DETAIL_LEGAL_KIND_CODES, "|")
            firstCode = FUNDING_DETAIL_LEGAL_KIND_CODE_BASE
        Case 445
            labels = Split(FUNDING_DETAIL_SHORTFALL_REASON_CODES, "|")
            firstCode = FUNDING_DETAIL_SHORTFALL_REASON_CODE_BASE
        Case 476
            labels = Split(FUNDING_DETAIL_REVIEW_RULE_CODES, "|")
            firstCode = FUNDING_DETAIL_REVIEW_RULE_CODE_BASE
        Case 478
            labels = Split(FUNDING_DETAIL_REVIEW_DETAIL_CODES, "|")
            firstCode = FUNDING_DETAIL_REVIEW_DETAIL_CODE_BASE
        Case Else
            Refuse "Unexpected text in a numeric report column."
    End Select
    i = CLng(value) - firstCode
    If i < 0 Or i > UBound(labels) Then Refuse "Unknown report code."
    ReportText = labels(i)
End Function

' Bind each report to the registry's exact sheet, output range and column order.
' Rule: the seven registry sheets are written in order, each to its own range.
' Source: record:written-rows-close-the-display-boundary
Private Sub ReportArea(ByVal k As Long, ByRef sheetLabel As String, ByRef expected As String, _
                       ByRef offset As Long, ByRef width As Long)
    Select Case k
        Case 1
            sheetLabel = "Projection"
            expected = "$A$5:$DJ$130"
            offset = 0
            width = 114
        Case 2
            sheetLabel = "Cash_Flow"
            expected = "$A$5:$AW$130"
            offset = 114
            width = 49
        Case 3
            sheetLabel = "Healthcare"
            expected = "$A$5:$AH$130"
            offset = 163
            width = 34
        Case 4
            sheetLabel = "Roth_Access"
            expected = "$A$5:$AP$130"
            offset = 197
            width = 42
        Case 5
            sheetLabel = "Checks"
            expected = "$A$5:$M$130"
            offset = 239
            width = 13
        Case 6
            sheetLabel = "Year_Policy"
            expected = "$A$5:$FW$130"
            offset = 252
            width = 179
        Case 7
            sheetLabel = "Funding_Detail"
            expected = "$A$5:$AU$130"
            offset = 431
            width = 47
        Case Else
            Refuse "Unknown base report."
    End Select
End Sub
' End of generated report labels.

' Check that one report range stands in its expected place.
' The report range must be owned by this workbook and retain the full projection horizon.
' Rule: each report must belong to this workbook and keep its full range.
' Source: record:product-base-transaction
Private Sub RequireReportArea(ByVal k As Long, ByRef offset As Long, ByRef width As Long, ByRef sheetLabel As String)
    Dim expected As String
    Dim area As Range
    ReportArea k, sheetLabel, expected, offset, width
    Set area = LedgerArea(k)
    If Not EngineSheetRead_Owns(area, sheetLabel) Then Refuse "Wrong report sheet for " & sheetLabel
    If area.Address <> expected Then Refuse "Expected " & sheetLabel & "!" & expected
End Sub

' The sheet and address of one report cell, as text.
' A report coordinate, without a worksheet call inside the cell loop.
' Rule: a refused value is named with its sheet and address.
' Source: record:written-rows-close-the-display-boundary
Private Function ReportPlace(ByVal sheetLabel As String, ByVal r As Long, ByVal c As Long) As String
    Dim letters As String
    If c > 26 Then letters = Chr$(64 + (c - 1) \ 26)
    ReportPlace = sheetLabel & "!" & letters & Chr$(65 + ((c - 1) Mod 26)) & CStr(r)
End Function

' Split a number into its two 32-bit halves.
' Copy exactly eight bytes in Excel. The layout check precedes every report.
' Rule: the sign and exponent are read from two fixed-size types, with no API call or file.
' Source: record:written-rows-close-the-display-boundary
Private Sub ReportBits(ByVal value As Double, ByRef words As ReportWords)
    Dim raw As ReportDouble
    raw.amount = value
    LSet words = raw
End Sub

' Return a number that a cell can hold, with a negative zero counted and changed to zero.
' Inspect both 32-bit words of the number without coercing its sign or writing a temporary file.
' Rule: a signed zero is counted and named; a value that is not finite or is subnormal is refused.
' Source: record:written-rows-close-the-display-boundary
Private Function ReportNumber(ByVal value As Double, ByVal place As String, ByRef zeros As Long, _
                              ByRef zeroPlaces As String) As Double
    Dim words As ReportWords
    Dim exponentBits As Long
    Dim fractionBits As Long
    ReportBits value, words
    exponentBits = (words.highPart And 2146435072) \ 1048576
    fractionBits = words.highPart And 1048575
    If exponentBits = 2047 Then Refuse "Nonfinite result at " & place
    If exponentBits = 0 Then
        If words.lowPart <> 0 Or fractionBits <> 0 Then Refuse "Subnormal result at " & place
        If words.highPart < 0 Then
            zeros = zeros + 1
            If zeros > 1 Then zeroPlaces = zeroPlaces & ", "
            zeroPlaces = zeroPlaces & place
        End If
        ReportNumber = 0#
    Else
        ReportNumber = value
    End If
End Function

' Build the cells of one report.
' Give each report its own array. Calc can clear an earlier result when the same local is redimensioned.
' Rule: each report owns its storage, because Calc can clear an array that is reused.
' Source: record:binary-word-control-on-the-calc-host
Private Function ReportBlock(ByVal k As Long, ByRef grid() As Double, ByRef kinds() As Long, _
                             ByRef zeros As Long, ByRef zeroPlaces As String) As Variant
    Dim block() As Variant
    Dim c As Long
    Dim r As Long
    Dim i As Long
    Dim offset As Long
    Dim width As Long
    Dim sheetLabel As String
    Dim place As String
    RequireReportArea k, offset, width, sheetLabel
    ReDim block(1 To LEDGER_LAST_ROW - LEDGER_FIRST_ROW + 1, 1 To width)
    For r = LEDGER_FIRST_ROW To LEDGER_LAST_ROW
        i = r - LEDGER_FIRST_ROW + 1
        For c = 1 To width
            Select Case kinds(r, offset + c)
                Case ENGINE_CELL_BLANK
                    ' ReDim leaves a genuinely empty Variant.
                Case ENGINE_CELL_NUMBER
                    place = ReportPlace(sheetLabel, r, c)
                    block(i, c) = ReportNumber(grid(r, offset + c), place, zeros, zeroPlaces)
                Case ENGINE_CELL_TEXT
                    block(i, c) = ReportText(offset + c, grid(r, offset + c))
                Case Else
                    Refuse "Unknown report cell type in " & sheetLabel
            End Select
        Next c
    Next r
    ReportBlock = block
End Function

' Refuse a built report that differs from the calculated ledger.
' Reject a missing, relocated or aliased cell even when its own readback would appear consistent.
' Rule: inconsistent dimensions and unknown codes are refused before the write.
' Source: record:written-rows-close-the-display-boundary
Private Sub CheckReport(ByVal k As Long, ByVal block As Variant, ByRef grid() As Double, ByRef kinds() As Long)
    Dim c As Long
    Dim r As Long
    Dim i As Long
    Dim offset As Long
    Dim width As Long
    Dim sheetLabel As String
    Dim valid As Boolean
    RequireReportArea k, offset, width, sheetLabel
    If UBound(block, 1) <> LEDGER_LAST_ROW - LEDGER_FIRST_ROW + 1 Or UBound(block, 2) <> width Then
        Refuse "The report dimensions changed."
    End If
    For r = LEDGER_FIRST_ROW To LEDGER_LAST_ROW
        i = r - LEDGER_FIRST_ROW + 1
        For c = 1 To width
            Select Case kinds(r, offset + c)
                Case ENGINE_CELL_BLANK
                    valid = IsEmpty(block(i, c))
                Case ENGINE_CELL_NUMBER
                    valid = SameCell(block(i, c), grid(r, offset + c))
                Case ENGINE_CELL_TEXT
                    valid = SameCell(block(i, c), ReportText(offset + c, grid(r, offset + c)))
                Case Else
                    valid = False
            End Select
            If Not valid Then Refuse "Report changed at " & ReportPlace(sheetLabel, r, c)
        Next c
    Next r
End Sub

' The note that names each negative zero written as zero.
' Keep the complete list in the run outcome, including cells from different sheets.
' Rule: each negative zero written as zero is named with its address in the run result.
' Source: record:host-and-recovery-invariants
Private Function ZeroNotice(ByVal zeros As Long, ByVal zeroPlaces As String) As String
    If zeros > 0 Then ZeroNotice = CStr(zeros) & " negative zeros written as zero at " & zeroPlaces & "."
End Function

' Construct all seven blocks before the writer may clear or replace any prior value.
' Rule: every cell is built in memory before any result is touched.
' Source: record:written-rows-close-the-display-boundary
Public Function EngineWriter_BaseBlocks(ByRef ledgers() As Variant) As String
    Dim grid() As Double
    Dim kinds() As Long
    Dim k As Long
    Dim zeros As Long
    Dim zeroPlaces As String
    Dim words As ReportWords
    ReportBits 1#, words
    If words.highPart <> 1072693248 Or words.lowPart <> 0 Then Refuse "Unsupported Excel number layout."
    EngineLedger_Base grid(), kinds()
    For k = 1 To ENGINE_BASE_LAST
        ledgers(k) = ReportBlock(k, grid, kinds, zeros, zeroPlaces)
    Next k
    For k = 1 To ENGINE_BASE_LAST
        CheckReport k, ledgers(k), grid, kinds
    Next k
    EngineWriter_BaseBlocks = ZeroNotice(zeros, zeroPlaces)
End Function

' The name of one market output range.
' The six market blocks use local slots. The stored identity is always separate.
' Rule: each run writes only the result ranges of its own kind.
' Source: record:the-run-state-cases
Private Function MarketLabel(ByVal slot As Long) As String
    Select Case slot
        Case 1
            MarketLabel = "Engine_Out_MarketTrials"
        Case 2
            MarketLabel = "Engine_Out_MarketIDs"
        Case 3
            MarketLabel = "Engine_Out_MarketHeader"
        Case 4
            MarketLabel = "Engine_Out_MarketDetails"
        Case 5
            MarketLabel = "Engine_Out_MarketPaths"
        Case 6
            MarketLabel = "Engine_Out_MarketPathIDs"
        Case Else
            Refuse "Unknown market destination."
    End Select
End Function

' Refuse unless the written batch shows as current.
' The final status also checks all three ranked IDs and the completeness formula.
' Rule: the batch is current only if the plan is current with the same context.
' Source: record:run-states-and-invariants
Private Sub RequireCurrentMarket(ByVal context As Variant)
    If EngineSheetRead_Status(ENGINE_RUN_BASE) <> "current" Then Refuse "The base plan changed."
    If Not EngineSheetRead_Matches(EngineSheetRead_MarketArea("Engine_LiveMarketContext").Value2, context) Then
        Refuse "Market inputs changed during writing."
    End If
    If EngineSheetRead_MarketArea("Engine_MarketStatus").Value2 <> "current" Then Refuse "The batch is incomplete."
End Sub

' Refuse unless the stored market context is empty and the batch is not current.
' A failed restoration is safe only if the actual stored cell is empty and its status is no longer current.
' Rule: if the restore fails, the context stays empty and the batch shows as not current.
' Source: record:the-write-is-not-atomic
Private Sub RequireMarketCleared()
    Dim status As String
    If Not IsEmpty(NamedContext().Value2) Then Refuse "The market context could not be cleared."
    status = EngineSheetRead_MarketArea("Engine_MarketStatus").Value2
    If status <> "none" And status <> "missing" And status <> "stale" And status <> "invalid" Then Refuse "Unconfirmed market status."
End Sub

' The sheet of one market output.
' Ownership is checked for both the saved and freshly resolved references.
' Rule: each output must belong to the sheet that the workbook gives it.
' Source: record:product-base-transaction
Private Function MarketSheet(ByVal k As Long) As String
    Select Case k
        Case 1, 2
            MarketSheet = "Risk_Trials"
        Case 3, 4
            MarketSheet = "Risk_Data"
        Case 5, 6
            MarketSheet = "Funding_Path_Data"
        Case Else
            Refuse "Unknown market sheet."
    End Select
End Function

' The address and table of one market cell, as text.
' Label exceptional numbers by their actual worksheet address, including columns past ZZ. The sheets are hidden, so words name the table.
' Rule: a refused value is named with its address and table.
' Source: record:written-rows-close-the-display-boundary
Private Function MarketPlace(ByVal k As Long, ByVal r As Long, ByVal c As Long) As String
    Dim table As String
    table = "the market trials"
    If MarketSheet(k) = "Risk_Data" Then table = "the saved market results"
    If MarketSheet(k) = "Funding_Path_Data" Then table = "the saved market paths"
    MarketPlace = LedgerArea(k).Cells(r, c).Address(False, False) & " of " & table
End Function

' Refuse when a ranked trial in the output is not the one that the batch chose.
' The context covers both the original selection and its three separately rerun funding ledgers.
' Rule: the three ranked paths are run again, and each must match its saved record.
' Source: doc:docs/macro-runner.md#how-excel-verifies-a-run
Private Sub RequireRankIDs(ByVal details As Variant, ByVal audits As Variant)
    Dim k As Long
    Dim rankID As Long
    For k = 1 To 3
        rankID = EngineMarket_RankedID(k)
        If VarType(details(k + 3, 1)) <> vbDouble Or VarType(audits(k, 1)) <> vbDouble Then Refuse "Missing market rank."
        If details(k + 3, 1) <> rankID Or audits(k, 1) <> rankID Then Refuse "Changed market rank."
    Next k
End Sub

' Check the market blocks before the write.
' Before the write validate typed rectangles and remove the sign only from actual zeros.
' Rule: every cell is checked in memory before any result is touched.
' Source: record:written-rows-close-the-display-boundary
Private Function EngineWriter_MarketBlocks(ByRef ledgers() As Variant) As String
    Dim exponentBits As Long
    Dim block As Variant
    Dim k As Long
    Dim r As Long
    Dim c As Long
    Dim zeros As Long
    Dim zeroPlaces As String
    Dim place As String
    Dim words As ReportWords
    If Not mMarket Or Not mOpen Then Refuse "No market write is open."
    ReportBits 1#, words
    If words.highPart <> 1072693248 Or words.lowPart <> 0 Then Refuse "Unsupported Excel number layout."
    For k = mFirst To mLast
        block = ledgers(k)
        If Not IsArray(block) Then Refuse "Missing market block."
        If LBound(block, 1) <> 1 Or LBound(block, 2) <> 1 Then Refuse "Invalid market block origin."
        If UBound(block, 1) <> mRowTotal(k) Or UBound(block, 2) <> mColumnTotal(k) Then Refuse "Wrong market block size."
        For r = 1 To mRowTotal(k)
            For c = 1 To mColumnTotal(k)
                Select Case VarType(block(r, c))
                    Case vbEmpty
                        ' Unused rows and unavailable values remain empty.
                    Case vbDouble
                        ReportBits block(r, c), words
                        exponentBits = (words.highPart And 2146435072) \ 1048576
                        If exponentBits = 2047 Or exponentBits = 0 Then
                            place = ""
                            If words.highPart <> 0 Or words.lowPart <> 0 Then place = MarketPlace(k, r, c)
                            block(r, c) = ReportNumber(block(r, c), place, zeros, zeroPlaces)
                        End If
                    Case vbString
                        If Len(block(r, c)) = 0 Or Mid$(block(r, c), 1, 1) = "=" Then Refuse "Invalid market label."
                    Case Else
                        Refuse "Unexpected market value at " & MarketPlace(k, r, c)
                End Select
            Next c
        Next r
        ledgers(k) = block
    Next k
    RequireRankIDs ledgers(4), ledgers(6)
    EngineWriter_MarketBlocks = ZeroNotice(zeros, zeroPlaces)
End Function

' Return a number that a cell can hold, or refuse it.
' Use the same host number checks in the independent conversion report.
' Rule: a signed zero is counted and named; a value that is not finite or is subnormal is refused.
' Source: record:written-rows-close-the-display-boundary
Public Function EngineWriter_Number(ByVal value As Double, ByVal place As String, ByRef zeros As Long, _
                                    ByRef zeroPlaces As String) As Double
    Dim words As ReportWords
    ReportBits 1#, words
    If words.highPart <> 1072693248 Or words.lowPart <> 0 Then Refuse "Unsupported Excel number layout."
    EngineWriter_Number = ReportNumber(value, place, zeros, zeroPlaces)
End Function

' Whether the stored base result is current for this context.
' A matching stored identity is required even when the formula reports a current base.
' Rule: a result is current only when its stored context equals the live one.
' Source: record:run-states-and-invariants
Public Function EngineWriter_BaseCurrent(ByVal context As Variant) As Boolean
    If EngineSheetRead_Status(ENGINE_RUN_BASE) <> "current" Then Exit Function
    RequireDirectContext
    EngineWriter_BaseCurrent = EngineSheetRead_Matches(EngineSheetRead_Area("Engine_BaseContext").Value2, context)
End Function

' Refuse unless the stored path key is empty and the path is not current.
' An interrupted write is safe only if no key cell remains and the marker confirms the display is unusable.
' Rule: if the restore fails, the key stays empty and the view shows as not current.
' Source: record:the-write-is-not-atomic
Private Sub RequireViewCleared()
    Dim held As Variant
    Dim status As String
    Dim c As Long
    RequireDestinations
    held = ContextArea().Value2
    For c = 1 To 4
        If Not IsEmpty(held(1, c)) Then Refuse "The path identity could not be cleared."
    Next c
    status = EngineViewRead_Status()
    If status <> "stale" And status <> "none" Then Refuse "Unconfirmed path status."
End Sub

' Refuse when the requested path or the batch changed during the write.
' A sheet calculation must not redirect the request or turn a changed batch into a current display.
' Rule: an input that changes while the run computes stops the write.
' Source: record:the-run-state-cases
Private Sub RequireViewSelection(ByVal context As Variant)
    Dim area As Range
    Dim held As Variant
    Dim c As Long
    RequireCurrentMarket context(1, 2)
    Set area = EngineViewRead_Area("Engine_ViewSelector")
    If Not SameCell(area.Value2, context(1, 1)) Then Refuse "The path selection changed."
    Set area = EngineSheetRead_MarketArea("Engine_Out_MarketDetails")
    held = area.Value2
    For c = 3 To 4
        If Not SameCell(held(c - 1, 1), context(1, c)) Then Refuse "The displayed market settings changed."
    Next c
    Set area = EngineSheetRead_DirectArea("Engine_MarketContext", "Risk_Data", "$Z$8")
    If Not SameCell(area.Value2, context(1, 2)) Then Refuse "The displayed market identity changed."
End Sub

' Check the rows and the key of a path view before the write.
' Validate the entire display, including the key, before any sheet is unprotected. Only signed zero is normalized.
' Rule: every cell is checked in memory before any result is touched.
' Source: record:written-rows-close-the-display-boundary
Private Function ViewBlock(ByRef ledgers() As Variant, ByRef context As Variant) As String
    Dim block As Variant
    Dim held As Variant
    Dim at As Long
    Dim metadata As Variant
    Dim original As Variant
    Dim r As Long
    Dim c As Long
    Dim words As ReportWords
    Dim zeros As Long
    Dim zeroPlaces As String
    Dim place As String
    ReportBits 1#, words
    If words.highPart <> 1072693248 Or words.lowPart <> 0 Then Refuse "Unsupported Excel number layout."
    If LBound(context, 1) <> 1 Or LBound(context, 2) <> 1 Or UBound(context, 1) <> 1 Or UBound(context, 2) <> 4 Then
        Refuse "Expected a four-cell path identity."
    End If
    For c = 1 To 4
        If c = 2 Then
            If VarType(context(1, c)) <> vbString Then Refuse "Expected the saved market identity."
        Else
            If VarType(context(1, c)) <> vbDouble Then Refuse "Expected a numeric path setting."
            place = "Path_Ledger!" & Chr$(74 + c) & "3"
            context(1, c) = ReportNumber(context(1, c), place, zeros, zeroPlaces)
        End If
    Next c
    block = ledgers(ENGINE_VIEW_LEDGER)
    If LBound(block, 1) <> 1 Or LBound(block, 2) <> 1 Or UBound(block, 1) <> 125 Or UBound(block, 2) <> 8 Then
        Refuse "Invalid path display size."
    End If
    For r = 1 To 125
        For c = 1 To 8
            If Not IsEmpty(block(r, c)) Then
                place = ReportPlace("Path_Ledger", r + 6, c)
                If VarType(block(r, c)) <> vbDouble Then Refuse "Expected an amount at " & place
                block(r, c) = ReportNumber(block(r, c), place, zeros, zeroPlaces)
            End If
        Next c
    Next r
    EngineViewRead_Load EnginePlan_Count(context(1, 3)), held, at, metadata, original
    EngineMarketRows_ValidateView held, at, metadata, original, context, block
    RequireViewSelection context
    ledgers(ENGINE_VIEW_LEDGER) = block
    ViewBlock = ZeroNotice(zeros, zeroPlaces)
End Function

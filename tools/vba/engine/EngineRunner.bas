Attribute VB_Name = "EngineRunner"
Option Explicit

' The Runner. Excel only. It owns the run states, cancellation and Excel's settings.
'
' A run reads the inputs once, computes in memory, and hands the finished ledgers to the
' Writer. Until the Writer starts, a run changes no cell: a run that fails, is cancelled
' or refuses a market batch leaves every ledger, status and stored context
' as it was. A base review commits the posted prefix. No "running" status is written to a cell; progress goes to the status bar.
' Cancel is seen only between market paths, and never once the write has begun.
'
' Buttons call CalculatePlan, CalculateMarket, CancelCalculate and ViewPath. Each request
' is claimed first: a request made while a run is in progress is refused as busy and
' leaves the running request as it is. RunEngine is the test seam: only EngineTest_Run
' may pass it a fault, and no code calls EngineTest_Run (tools/vba_lint.py checks both).

Private mRunning As Boolean
Private mCancelRequested As Boolean
Private mMarketYields As Long
Private mYieldSeconds As Double
Private mBasePhase As String
Private mComparePhase As String
Private mGridRows As Long
Private mCancelGridRow As Long
Private mComparing As Boolean
Private mCompareTick As Double
Private mRequest As Long
Private mOutcome As String
Private mMessage As String
Private mCalculation As Long
Private mModeChanged As Boolean
Private mEventsEnabled As Boolean
Private mScreenUpdating As Boolean
Private mCancelKey As Long
Private mStatusVisible As Boolean
Private mStatusText As Variant
Private mCursor As Long

' Stop with the engine's error number and a plain reason.
' Rule: a run that stops before the write begins changes no cell.
' Source: record:run-states-and-invariants
Private Sub Refuse(ByVal reason As String)
    Err.Raise ENGINE_ERROR, "EngineRunner", reason
End Sub

' Take the run for one request. While a run is in progress the request is refused as busy,
' and the request of the running calculation is left as it is.
' Rule: one run at a time: a request made while a run is in progress is refused as busy.
' Source: record:run-states-and-invariants
Private Function Claim(ByVal runKind As Long) As Boolean
    If mRunning Then
        mOutcome = ENGINE_OUTCOME_BUSY
        mMessage = "A calculation is already running. Use Cancel to stop it."
        Exit Function
    End If
    mRunning = True
    mRequest = runKind
    Claim = True
End Function

' Calculate the base plan. The Calculate button runs this.
' Rule: the base plan is calculated only on request; editing an input starts no run.
' Source: record:recalculation-trigger-decision-a11
Public Sub CalculatePlan()
    If Claim(ENGINE_RUN_BASE) Then RunEngine 0, 0, 0, 0
    Announce
End Sub

' Calculate the market batch for the current base plan.
' Rule: the batch can be current only while the base result is current with the same fingerprint.
' Source: record:run-states-and-invariants
Public Sub CalculateMarket()
    If Claim(ENGINE_RUN_MARKET) Then RunEngine 0, 0, 0, 0
    Announce
End Sub

' Show one market path of the current batch in the path ledger.
' Rule: viewing a path writes only to Path_Ledger.
' Source: record:run-states-and-invariants
Public Sub ViewPath()
    If Claim(ENGINE_RUN_VIEW) Then RunEngine 0, 0, 0, 0
    Announce
End Sub

' Ask the running calculation to stop. It stops at its next check for a cancel.
' Rule: a cancel is never seen inside a path or once the write has begun.
' Source: record:the-write-is-not-atomic
Public Sub CancelCalculate()
    If mRunning Then mCancelRequested = True
End Sub

' Test entry point: run with a fault at one stage, and show no dialog. The stage is a fault stage of
' EngineTypes, plus 100 for a market run, 200 for a path view or 300 for the comparison.
' Rule: only this procedure may pass a fault to a run, and no code calls it.
' Source: record:the-engine-skeleton
Public Sub EngineTest_Run(ByVal stage As Long, ByVal faultCount As Long)
    If stage < 0 Then Refuse "Unknown test stage."
    Select Case stage \ ENGINE_FAULT_RUN_STEP
        Case 0, 1, 2
            If Claim(ENGINE_RUN_BASE + stage \ ENGINE_FAULT_RUN_STEP) Then RunEngine stage Mod ENGINE_FAULT_RUN_STEP, faultCount, 0, 0
        Case 3
            If Claim(ENGINE_RUN_BASE) Then
                RunEngine 0, 0, stage Mod ENGINE_FAULT_RUN_STEP, faultCount
            End If
        Case Else
            Refuse "Unknown test stage."
    End Select
End Sub

' How the last run ended: the outcome, a bar, and the message for the user.
' Rule: a run keeps its message as it was raised; only the dialog puts it in words.
' Source: record:what-the-dialog-says
Public Function EngineRunner_LastOutcome() As String
    EngineRunner_LastOutcome = mOutcome & "|" & mMessage
End Function

' Tell the user how the run ended, unless it finished with nothing to report.
' Rule: only the dialog puts the message of a run in words.
' Source: record:what-the-dialog-says
Private Sub Announce()
    If Len(mMessage) > 0 Then MsgBox DialogText(mMessage), vbInformation, "PortfolioWorkbench"
End Sub

' Put a message in words for the dialog.
' Rule: the message a run keeps does not change, and a text that cannot be worked out is shown as it is.
' Source: record:what-the-dialog-says
Private Function DialogText(ByVal message As String) As String
    Dim said As String
    Dim code As String
    Dim when As String
    Dim tail As String
    Dim at As Long
    DialogText = message
    On Error GoTo AsItIs
    said = EngineSheetRead_ForPerson(message)
    at = StopCode(said, code)
    If at > 0 Then
        tail = Mid$(said, at + Len(code))
        If Mid$(said, 1, at - 1) = "Calculation stopped. " Then
            If EngineSettle_FaultYear > 0 Then when = " in " & CStr(EngineSettle_FaultYear)
            said = "The calculation stopped" & when & ": " & StopReason(code) & ". This is a fault in the workbook, not in your entries. " & _
                "No results were changed. Please report it with code " & code & "." & tail
        Else
            when = StopReason(code)
            said = Mid$(said, 1, at - 1) & UCase$(Mid$(when, 1, 1)) & Mid$(when, 2) & " (code " & code & ")" & tail
        End If
    End If
    DialogText = said
AsItIs:
End Function

' Find the first stop code of a text, such as S4 or S12f. Return its place, or 0.
' Rule: a code counts only as a word of its own, so a cell such as Tax_Tables!S4 is not one.
' Source: record:what-the-dialog-says
Private Function StopCode(ByVal said As String, ByRef code As String) As Long
    Dim words() As String
    Dim word As String
    Dim at As Long
    Dim i As Long
    words = Split(said, " ")
    at = 1
    For i = 0 To UBound(words)
        word = words(i)
        If Len(word) > 1 And Mid$(word, Len(word), 1) = "." Then word = Mid$(word, 1, Len(word) - 1)
        If word Like "S#" Or word Like "S#[a-z]" Or word Like "S##" Or word Like "S##[a-z]" Then
            code = word
            StopCode = at
            Exit Function
        End If
        at = at + Len(words(i)) + 1
    Next i
End Function

' Say in words which check of a year failed.
' Rule: each code EngineSettle raises has its own words, and any other code has the general ones.
' Source: record:what-the-dialog-says
Private Function StopReason(ByVal code As String) As String
    Select Case code
        Case "S2"
            StopReason = "the withdrawal does not match its split between accounts"
        Case "S3"
            StopReason = "the Roth withdrawal does not match its parts"
        Case "S4"
            StopReason = "the taxes paid and still owed do not add up to the taxes due"
        Case "S5"
            StopReason = "the spending paid and still owed does not add up to the spending due"
        Case "S6"
            StopReason = "the year's cash does not add up"
        Case "S7"
            StopReason = "the brokerage cost basis or gain does not add up"
        Case "S8"
            StopReason = "an account balance does not add up"
        Case "S9"
            StopReason = "a result is not a number"
        Case "S11"
            StopReason = "the shortfall does not match the year's status"
        Case "S12a", "S12b", "S12c", "S12d", "S12e", "S12f", "S12g"
            StopReason = "the required withdrawal does not agree with the rest of the year"
        Case Else
            StopReason = "a check of the calculation failed"
    End Select
End Function

' Test seam: a second request arrives while this run is in progress. It must be refused
' as busy, and this run goes on as it was requested.
' Rule: a second request must be refused as busy, and the run goes on.
' Source: record:the-engine-skeleton
Private Sub SecondRequest()
    If Claim(ENGINE_RUN_VIEW) Then Refuse "Injected fault: a second request was not refused while a run was in progress."
    If mOutcome <> ENGINE_OUTCOME_BUSY Then Refuse "Injected fault: a second request was not reported as busy."
End Sub

' Stop the run when Cancel was requested.
' Rule: a run that is cancelled before the write begins changes no cell.
' Source: record:run-states-and-invariants
Private Sub CheckCancelled()
    If mCancelRequested Then Err.Raise ENGINE_CANCELLED, "EngineRunner", "Calculation cancelled."
End Sub

' Remember the Excel settings a run changes.
' Rule: Excel's settings are saved and given back on every exit.
' Source: record:the-engine-skeleton
Private Sub SaveExcelState()
    mModeChanged = False
    mCalculation = Application.Calculation
    mEventsEnabled = Application.EnableEvents
    mScreenUpdating = Application.ScreenUpdating
    mCancelKey = Application.EnableCancelKey
    mStatusVisible = Application.DisplayStatusBar
    ' Excel for Mac also reports its default as the text "FALSE". Keep all other text as read.
    mStatusText = Application.StatusBar
    If VarType(mStatusText) = vbString Then
        If StrComp(mStatusText, "FALSE", vbTextCompare) = 0 Then mStatusText = False
    Else
        mStatusText = False
    End If
    mCursor = Application.Cursor
End Sub

' Give Excel its settings back. Returns how many could not be restored.
' Rule: Excel's settings are saved and given back on every exit.
' Source: record:the-engine-skeleton
Private Function RestoreExcelState() As Long
    Dim lost As Long
    On Error Resume Next
    If mModeChanged Then Application.Calculation = mCalculation
    If Err.Number <> 0 Then
        lost = lost + 1
        Err.Clear
    End If
    Application.Cursor = mCursor
    If Err.Number <> 0 Then
        lost = lost + 1
        Err.Clear
    End If
    Application.StatusBar = mStatusText
    If Err.Number <> 0 Then
        lost = lost + 1
        Err.Clear
    End If
    Application.DisplayStatusBar = mStatusVisible
    If Err.Number <> 0 Then
        lost = lost + 1
        Err.Clear
    End If
    Application.ScreenUpdating = mScreenUpdating
    If Err.Number <> 0 Then
        lost = lost + 1
        Err.Clear
    End If
    Application.EnableEvents = mEventsEnabled
    If Err.Number <> 0 Then
        lost = lost + 1
        Err.Clear
    End If
    Application.EnableCancelKey = mCancelKey
    If Err.Number <> 0 Then
        lost = lost + 1
        Err.Clear
    End If
    On Error GoTo 0
    RestoreExcelState = lost
End Function

' Refuse a market batch without a current base plan, and a path view without a current batch.
' Rule: a batch is current only if the base result is current with the same fingerprint.
' Source: record:run-states-and-invariants
Private Sub RequireReady()
    If mRequest = ENGINE_RUN_MARKET Then
        If EngineSheetRead_Status(ENGINE_RUN_BASE) <> "current" Then
            Refuse "Calculate the plan before the market results."
        End If
    ElseIf mRequest = ENGINE_RUN_VIEW Then
        If EngineSheetRead_Status(ENGINE_RUN_MARKET) <> "current" Then
            Refuse "Calculate the market results before viewing a path."
        End If
    End If
End Sub

' Copy a typed grid into a block the Writer can assign in one step.
' Rule: the kernel computes on arrays, and the writer writes once per sheet.
' Source: record:engine-modules
Private Function AsBlock(ByRef grid() As Double, ByVal rowTotal As Long, ByVal columnTotal As Long) As Variant
    Dim block() As Variant
    Dim r As Long
    Dim c As Long
    ReDim block(1 To rowTotal, 1 To columnTotal)
    For r = 1 To rowTotal
        For c = 1 To columnTotal
            block(r, c) = grid(r, c)
        Next c
    Next r
    AsBlock = block
End Function

' Compute every base ledger of the test fixture in memory.
' Rule: the kernel computes on arrays and does not touch the worksheet.
' Source: record:engine-modules
Private Sub ComputeFixture(ByRef ledgers() As Variant, ByVal faultStage As Long)
    Dim k As Long
    Dim grid() As Double
    If faultStage = ENGINE_FAULT_CANCEL Then CancelCalculate
    If faultStage = ENGINE_FAULT_BUSY Then SecondRequest
    DoEvents
    CheckCancelled
    If faultStage = ENGINE_FAULT_COMPUTE Then Refuse "Injected fault: the base plan stopped."
    For k = ENGINE_BASE_FIRST To ENGINE_FIXTURE_LAST
        EngineKernel_FillLedger k, 0, EngineWriter_RowTotal(k), EngineWriter_ColumnTotal(k), grid
        ledgers(k) = AsBlock(grid, EngineWriter_RowTotal(k), EngineWriter_ColumnTotal(k))
    Next k
End Sub

' Compute the market batch of the test fixture in memory, one path at a time. Returns how many paths need
' review. Every path is run and counted, so none drops out of the denominator.
' Rule: a path that needs review makes the batch incomplete, and the prior batch stays.
' Source: record:run-states-and-invariants
Private Function ComputeMarket(ByRef ledgers() As Variant, ByVal faultStage As Long, ByVal faultCount As Long) As Long
    Dim capacity As Long
    Dim pathTotal As Long
    Dim pathIndex As Long
    Dim reviewPath As Long
    Dim review As Long
    Dim shown As Long
    Dim c As Long
    Dim columnTotal As Long
    Dim summary() As Double
    Dim grid() As Double
    Dim batch() As Variant
    Dim paths() As Variant
    capacity = EngineWriter_RowTotal(ENGINE_MARKET_RESULTS)
    If EngineWriter_ColumnTotal(ENGINE_MARKET_RESULTS) <> ENGINE_PATH_FIELDS Then
        Refuse "The market result area has an unsupported layout."
    End If
    If EngineWriter_RowTotal(ENGINE_MARKET_PATHS) <> ENGINE_SHOWN_PATHS Then
        Refuse "The market path area has an unsupported layout."
    End If
    pathTotal = EngineKernel_PathTotal(capacity)
    If faultStage = ENGINE_FAULT_REVIEW Then reviewPath = faultCount
    ReDim batch(1 To capacity, 1 To ENGINE_PATH_FIELDS)
    For pathIndex = 1 To pathTotal
        If faultStage = ENGINE_FAULT_CANCEL And pathIndex = faultCount Then CancelCalculate
        If faultStage = ENGINE_FAULT_BUSY And pathIndex = faultCount Then SecondRequest
        Application.StatusBar = "Market paths: " & CStr(pathIndex) & " of " & CStr(pathTotal) & ". Use Cancel to stop."
        DoEvents
        CheckCancelled
        If faultStage = ENGINE_FAULT_COMPUTE And pathIndex = faultCount Then
            Refuse "Injected fault: market path " & CStr(pathIndex) & " stopped."
        End If
        If EngineKernel_RunPath(pathIndex, pathTotal, reviewPath, summary) = ENGINE_PATH_REVIEW Then review = review + 1
        For c = 1 To ENGINE_PATH_FIELDS
            batch(pathIndex, c) = summary(c)
        Next c
    Next pathIndex
    ' A row with no path holds no figure. An empty text clears the cell on every host.
    For pathIndex = pathTotal + 1 To capacity
        For c = 1 To ENGINE_PATH_FIELDS
            batch(pathIndex, c) = ""
        Next c
    Next pathIndex
    ledgers(ENGINE_MARKET_RESULTS) = batch
    columnTotal = EngineWriter_ColumnTotal(ENGINE_MARKET_PATHS)
    ReDim paths(1 To ENGINE_SHOWN_PATHS, 1 To columnTotal)
    For shown = 1 To ENGINE_SHOWN_PATHS
        pathIndex = 1
        If shown = 2 Then pathIndex = (pathTotal + 1) \ 2
        If shown = 3 Then pathIndex = pathTotal
        EngineKernel_FillLedger ENGINE_MARKET_PATHS, pathIndex, 1, columnTotal, grid
        For c = 1 To columnTotal
            paths(shown, c) = grid(1, c)
        Next c
    Next shown
    ledgers(ENGINE_MARKET_PATHS) = paths
    ComputeMarket = review
End Function

' Compute the one path of the test fixture that the inputs ask to view.
' Rule: viewing a path writes only to Path_Ledger.
' Source: record:run-states-and-invariants
Private Sub ComputeView(ByRef ledgers() As Variant)
    Dim pathIndex As Long
    Dim grid() As Double
    pathIndex = EngineKernel_ViewPath(EngineKernel_PathTotal(ENGINE_PATH_LIMIT))
    EngineKernel_FillLedger ENGINE_VIEW_LEDGER, pathIndex, EngineWriter_RowTotal(ENGINE_VIEW_LEDGER), _
        EngineWriter_ColumnTotal(ENGINE_VIEW_LEDGER), grid
    ledgers(ENGINE_VIEW_LEDGER) = AsBlock(grid, EngineWriter_RowTotal(ENGINE_VIEW_LEDGER), _
        EngineWriter_ColumnTotal(ENGINE_VIEW_LEDGER))
End Sub

' Run the request that Claim took. A fault stage other than zero comes only from the test
' entry point. Sets the outcome and the message, shows no dialog, and always gives the
' run back, so the next request can be claimed.
' Rule: a run that stops before the write begins changes no cell, and Excel's settings come back on every exit.
' Source: record:run-states-and-invariants, record:the-engine-skeleton
Private Sub RunEngine(ByVal faultStage As Long, ByVal faultCount As Long, ByVal faultCompare As Long, ByVal faultRows As Long)
    Dim ledgers(1 To 11) As Variant
    Dim context As Variant
    Dim note As String
    Dim review As Long
    Dim unrestored As Long
    Dim saved As Boolean
    Dim product As Boolean
    Dim years As Long
    Dim ended As Long
    Dim rates() As Double
    Dim reportNote As String
    mCancelRequested = False
    mOutcome = ENGINE_OUTCOME_FAILED
    mMessage = ""
    On Error GoTo RunFailed
    If mRequest = ENGINE_RUN_BASE Then
        mBasePhase = "not run"
        mComparePhase = "not run"
        mGridRows = 0
    End If
    If mRequest < ENGINE_RUN_BASE Then Refuse "No such run."
    If mRequest > ENGINE_RUN_VIEW Then Refuse "No such run."
    SaveExcelState
    saved = True
    Application.EnableCancelKey = xlDisabled
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    Application.DisplayStatusBar = True
    Application.Cursor = xlWait
    Application.StatusBar = "Calculating. Use Cancel to stop."
    product = Not EngineSheetRead_IsFixture()
    If product And mRequest = ENGINE_RUN_MARKET Then
        RunProductMarket faultStage, faultCount
        GoTo CleanExit
    End If
    If product And mRequest = ENGINE_RUN_VIEW Then
        RunProductView faultStage, faultCount
        GoTo CleanExit
    End If
    EngineSheetRead_Refresh product, False
    If product Then
        If mRequest <> ENGINE_RUN_BASE Then Refuse "No such product calculation."
        If faultStage = ENGINE_FAULT_CANCEL Then CancelCalculate
        If faultStage = ENGINE_FAULT_BUSY Then SecondRequest
        DoEvents
        CheckCancelled
        HoldCalculation
        EngineSheetRead_Refresh product, False
        years = EngineSheetRead_PrepareBase()
        context = EngineSheetRead_LiveContext()
        If Not IsArray(context) Then Refuse "Expected the complete plan context."
    Else
        context = EngineSheetRead_Load()
    End If
    If faultStage = ENGINE_FAULT_READ Then Refuse "Injected fault: the run stopped after reading the inputs."
    RequireReady
    EngineWriter_Open mRequest, product
    Select Case mRequest
        Case ENGINE_RUN_BASE
            If product Then
                If faultStage = ENGINE_FAULT_COMPUTE Then Refuse "Injected fault: the base plan stopped."
                ended = EngineKernel_Project(years, False, rates)
                If ended <> 0 And ended <> 1 Then Refuse "The base projection could not be completed."
                If (ended = 1) <> (EngineKernel_Posted() < years) Then Refuse "Invalid projection length."
                reportNote = EngineWriter_BaseBlocks(ledgers)
            Else
                ComputeFixture ledgers, faultStage
            End If
        Case ENGINE_RUN_MARKET
            review = ComputeMarket(ledgers, faultStage, faultCount)
        Case Else
            ComputeView ledgers
    End Select
    CheckCancelled
    If review > 0 Then
        mOutcome = ENGINE_OUTCOME_INCOMPLETE
        mMessage = CStr(review) & " market paths need review, so the batch is incomplete. " & _
            "The prior market results are unchanged."
        GoTo CleanExit
    End If
    ' The session may be in manual mode. Recalculate the live context before it is
    ' compared: an input edited while the run yielded to Excel is seen here, before any
    ' cell is written.
    EngineSheetRead_Refresh product, False
    If Not EngineSheetRead_Matches(EngineSheetRead_LiveContext(), context) Then Refuse "The inputs changed during the run. Calculate again."
    If product And ended = 0 And faultStage = ENGINE_FAULT_NONE Then
        If EngineWriter_BaseCurrent(context) Then mBasePhase = "skipped"
    End If
    If Not product Or mBasePhase <> "skipped" Then
        note = EngineWriter_Commit(mRequest, ledgers, context, faultStage, faultCount)
        If product Then mBasePhase = ENGINE_OUTCOME_DONE
    End If
    mOutcome = ENGINE_OUTCOME_DONE
    mMessage = note
    If Len(reportNote) > 0 And mBasePhase <> "skipped" Then mMessage = Trim$(reportNote & " " & mMessage)
    If ended = 1 Then
        mOutcome = ENGINE_OUTCOME_REVIEW
        mBasePhase = mOutcome
        mComparePhase = "refused"
        mMessage = Trim$("The plan needs review. See Funding_Detail for the first affected year. The comparison was not run. " & mMessage)
    ElseIf product Then
        RunComparison context, faultCompare, faultRows
    End If
    GoTo CleanExit
RunFailed:
    If Err.Number = ENGINE_CANCELLED Then
        mOutcome = ENGINE_OUTCOME_CANCELLED
        mMessage = "Calculation cancelled. The prior results are unchanged."
    Else
        mOutcome = ENGINE_OUTCOME_FAILED
        mMessage = "Calculation stopped. " & Err.Description
    End If
    If mRequest = ENGINE_RUN_BASE Then mBasePhase = mOutcome
    Resume CleanExit
CleanExit:
    On Error Resume Next
    EngineWriter_Close
    mCancelGridRow = 0
    mComparing = False
    If product And mRequest = ENGINE_RUN_MARKET Then EngineMarket_Reset
    If saved Then
        Err.Clear
        EngineSheetRead_Refresh product, True
        If product And Err.Number = 0 Then EngineViewRead_Refresh
        If Err.Number <> 0 Then
            mOutcome = ENGINE_OUTCOME_FAILED
            mMessage = mMessage & " Could not refresh the workbook. Recalculate before using the results."
            Err.Clear
        End If
        unrestored = RestoreExcelState()
        If unrestored > 0 Then
            mMessage = mMessage & " " & CStr(unrestored) & " Excel settings could not be restored."
        End If
    End If
    mRunning = False
    mCancelRequested = False
    On Error GoTo 0
End Sub

' How many times the last market run let Excel handle its events.
' Last market run only. Measure time in DoEvents separately from the calculation.
' Rule: cancel is seen only between paths, where the run yields to Excel.
' Source: record:the-write-is-not-atomic
Public Function EngineRunner_MarketYields() As Long
    EngineRunner_MarketYields = mMarketYields
End Function

' Return elapsed seconds spent pumping events, including a midnight rollover.
' Rule: the last market run yields to Excel only between paths.
' Source: record:the-write-is-not-atomic
Public Function EngineRunner_YieldSeconds() As Double
    EngineRunner_YieldSeconds = mYieldSeconds
End Function

' Show the progress of the market run and let Excel handle its events, when it is time or at the end.
' A final yield is mandatory. No event handler may interrupt the subsequent publication.
' Rule: cancel is seen only between paths, where the run yields to Excel.
' Source: record:the-write-is-not-atomic
Private Sub YieldMarket(ByRef tick As Double, ByVal posted As Long, ByVal total As Long, ByVal last As Boolean)
    Dim started As Double
    Dim elapsed As Double
    started = Timer
    If Not last And Not EngineMarketNotice_YieldDue(tick, started) Then Exit Sub
    Application.StatusBar = "Market paths and audits completed " & CStr(posted) & " of " & CStr(total) & ". Use Cancel to stop."
    DoEvents
    tick = Timer
    elapsed = tick - started
    If elapsed < 0 Then elapsed = elapsed + 86400
    mMarketYields = mMarketYields + 1
    mYieldSeconds = mYieldSeconds + elapsed
End Sub

' Run the market batch of the product workbook and write it when it is complete.
' A request owns its original settings. Publish only after the final yield and a fresh comparison.
' Rule: the earlier batch stays until the workbook accepts the complete new one.
' Source: doc:docs/macro-runner.md#how-excel-verifies-a-run, record:run-states-and-invariants
Private Sub RunProductMarket(ByVal faultStage As Long, ByVal faultCount As Long)
    Dim baseKey As Variant
    Dim marketKey As String
    Dim pairs As Long
    Dim seed As Double
    Dim frozenSettings() As Double
    Dim ledgers() As Variant
    Dim stored As String
    Dim stamp As Double
    Dim tick As Double
    Dim total As Long
    Dim nextCode As Long
    Dim stage As Long
    Dim receipt() As Long
    Dim failureNote As String
    Dim done As Long
    Dim years As Long
    mMarketYields = 0
    mYieldSeconds = 0
    years = EngineSheetRead_PrepareMarket(baseKey, marketKey, pairs, seed, frozenSettings)
    If years < 1 Or years > 125 Then Refuse "Choose a plan with at least one projected year through age 125."
    If faultStage = ENGINE_FAULT_READ Then Refuse "Injected fault after reading market inputs."
    If faultStage = ENGINE_FAULT_BUSY Then SecondRequest
    total = 2 * pairs + 33 + 3
    EngineMarket_Start 2033, True, True, marketKey
    tick = Timer
    Do
        nextCode = EngineMarket_Next()
        If nextCode = 0 Then Exit Do
        If faultStage = ENGINE_FAULT_CANCEL And (faultCount = done + 1 Or faultCount = 0) Then CancelCalculate
        If mCancelRequested Then Exit Do
        If faultStage = ENGINE_FAULT_COMPUTE And faultCount = done + 1 Then
            Refuse "Injected fault before market path " & CStr(nextCode) & "."
        End If
        stage = EngineMarket_Advance()
        done = done + 1
        If stage = MB_FAILED Or stage = MB_INCOMPLETE Then Exit Do
        If done < total Then YieldMarket tick, done, total, False
        If mCancelRequested Then Exit Do
    Loop
    If stage <> MB_FAILED And stage <> MB_INCOMPLETE Then
        If Not mCancelRequested Then YieldMarket tick, done, total, True
        If faultStage = ENGINE_FAULT_CANCEL And faultCount = total + 1 Then CancelCalculate
        If mCancelRequested Then
            EngineMarket_Cancel
            EngineMarket_Snapshot receipt, failureNote
            stage = receipt(MB_STAGE)
        End If
    End If
    If stage <> MB_COMPLETE Then
        mMessage = EngineMarketNotice_Unwritten()
        If Len(mMessage) = 0 Then Refuse "The market batch did not finish."
        mOutcome = ENGINE_OUTCOME_FAILED
        If stage = MB_CANCELLED Then mOutcome = ENGINE_OUTCOME_CANCELLED
        If stage = MB_INCOMPLETE Then mOutcome = ENGINE_OUTCOME_INCOMPLETE
        Exit Sub
    End If
    If done <> total Then Refuse "Incomplete market batch."
    CheckCancelled
    HoldCalculation
    EngineSheetRead_CheckMarket baseKey, marketKey, pairs, seed, frozenSettings
    stamp = EngineSheetRead_MarketStamp()
    EngineMarketRows_Build EngineSheetRead_Status(ENGINE_RUN_BASE), marketKey, pairs, seed, stamp, ledgers, stored
    CheckCancelled
    EngineWriter_Open ENGINE_RUN_MARKET, True
    mMessage = EngineWriter_Commit(ENGINE_RUN_MARKET, ledgers, stored, faultStage, faultCount)
    mOutcome = ENGINE_OUTCOME_DONE
End Sub

' Set Excel to manual calculation for the rest of the run, when this is the only open workbook.
' Enter manual mode only after the final yield, when no other workbook can be disturbed.
' Rule: Excel's calculation setting comes back when the run ends.
' Source: doc:docs/macro-runner.md#how-excel-verifies-a-run
Private Sub HoldCalculation()
    If EngineSheetRead_Alone() And mCalculation <> xlCalculationManual Then
        mModeChanged = True
        Application.Calculation = xlCalculationManual
        If Not EngineSheetRead_StateEnabled() Then
            Application.Calculation = mCalculation
            mModeChanged = False
        End If
    End If
End Sub

' How the base plan and the comparison of the last plan run ended, as one text.
' The most recent base claim owns two independently reportable results.
' Rule: a comparison that stops leaves the result of the plan as it is.
' Source: record:run-states-and-invariants
Public Function EngineRunner_LastPhases() As String
    EngineRunner_LastPhases = "base=" & mBasePhase & ";compare=" & mComparePhase
End Function

' Grid prices completed during the last plan calculation, separate from the custom price.
' Rule: the Runner owns the state of a run, and only a finished row counts.
' Source: record:engine-modules
Public Function EngineRunner_ComparisonRows() As Long
    EngineRunner_ComparisonRows = mGridRows
End Function

' Count one finished comparison row, let Excel handle its events when it is time, and stop on a cancel.
' A comparison has no sheet writes between rows. Any pending cancellation ends the phase.
' Rule: a comparison that is cancelled before its write changes no cell.
' Source: record:run-states-and-invariants
Public Sub EngineRunner_CompareCheckpoint(ByVal rowNumber As Long)
    If Not mComparing Or rowNumber <> mGridRows + 1 Or rowNumber > 51 Then Refuse "Unexpected comparison row."
    mGridRows = rowNumber
    If mCancelGridRow = rowNumber Then CancelCalculate
    If EngineMarketNotice_YieldDue(mCompareTick, Timer) Then
        Application.StatusBar = "Comparing conversions. Use Cancel to stop."
        DoEvents
        mCompareTick = Timer
    End If
    CheckCancelled
End Sub

' Price the conversion comparison after a base run and write it.
' Compare only against the in-memory projection just calculated from this base context.
' Rule: a comparison that stops before its write changes no cell; an input that changed stops it.
' Source: record:run-states-and-invariants, record:the-run-state-cases
Private Sub RunComparison(ByVal baseContext As Variant, ByVal faultStage As Long, ByVal faultCount As Long)
    Dim ledgers(1 To 11) As Variant
    Dim context As Variant
    Dim kinds() As Long
    Dim values() As Double
    Dim reason As String
    Dim note As String
    Dim writeNote As String
    Dim priorNote As String
    Dim reading As Boolean
    priorNote = mMessage
    On Error GoTo Failed
    EngineWriter_Close
    If mModeChanged Then
        Application.Calculation = mCalculation
        mModeChanged = False
    End If
    EngineSheetRead_Refresh True, True
    If faultStage = ENGINE_FAULT_READ Then Refuse "Injected fault while reading comparison inputs."
    reading = True
    If Not EngineWriter_BaseCurrent(baseContext) Then Refuse "Calculate the plan before comparing conversions."
    context = EngineCompare_Read(kinds, values)
    reading = False
    If faultStage = ENGINE_FAULT_COMPUTE Then Refuse "Injected fault during comparison pricing."
    If faultStage = ENGINE_FAULT_CANCEL Then mCancelGridRow = faultCount
    mComparing = True
    mCompareTick = Timer
    note = EngineCompare_Block(kinds, values, ledgers)
    mComparing = False
    DoEvents
    If faultStage = ENGINE_FAULT_CANCEL And faultCount = 0 Then CancelCalculate
    CheckCancelled
    HoldCalculation
    EngineSheetRead_Refresh True, True
    EngineCompare_RequireCurrent context, baseContext
    If Not EngineWriter_BaseCurrent(baseContext) Then Refuse "The base plan changed during comparison."
    EngineWriter_Open ENGINE_RUN_COMPARE, True
    writeNote = EngineWriter_Commit(ENGINE_RUN_COMPARE, ledgers, context, faultStage, faultCount)
    mOutcome = ENGINE_OUTCOME_DONE
    mComparePhase = mOutcome
    mMessage = Trim$(priorNote & " " & note & " " & writeNote)
    Exit Sub
Failed:
    reason = Err.Description
    mComparing = False
    If Err.Number = ENGINE_CANCELLED Then
        mOutcome = ENGINE_OUTCOME_CANCELLED
        mComparePhase = mOutcome
        reason = "Comparison cancelled."
    Else
        mOutcome = ENGINE_OUTCOME_FAILED
        mComparePhase = mOutcome
        If reading Then mComparePhase = "refused"
        reason = "Comparison stopped. " & reason
    End If
    mMessage = Trim$(priorNote & " The base plan was retained. " & reason)
End Sub

' Calculate the selected market path again and show it on the path sheet.
' Reopen the selected market record, reprice the path once and recheck every source after the last yield.
' Rule: a path is shown only when its recalculation matches the saved trial.
' Source: doc:docs/macro-runner.md#how-excel-verifies-a-run
Private Sub RunProductView(ByVal faultStage As Long, ByVal faultCount As Long)
    Dim baseKey As Variant
    Dim marketKey As String
    Dim pairs As Long
    Dim seed As Double
    Dim frozenSettings() As Double
    Dim years As Long
    Dim ledgers(1 To 11) As Variant
    Dim requested As Variant
    Dim at As Long
    Dim metadata As Variant
    Dim original As Variant
    Dim key As Variant
    If faultStage < ENGINE_FAULT_NONE Or faultStage > ENGINE_FAULT_ABANDON Then Refuse "Unknown path test stage."
    If faultStage = ENGINE_FAULT_WRITE Or faultStage = ENGINE_FAULT_RESTORE Or faultStage = ENGINE_FAULT_ABANDON Then
        If faultCount < 0 Or faultCount > 2 Then Refuse "Unknown path write boundary."
    End If
    years = EngineSheetRead_PrepareMarket(baseKey, marketKey, pairs, seed, frozenSettings)
    If years < 1 Or years > 125 Then Refuse "Choose a plan with at least one projected year through age 125."
    EngineViewRead_Load pairs, requested, at, metadata, original
    If faultStage = ENGINE_FAULT_READ Then Refuse "Injected fault after reading the selected path."
    If faultStage = ENGINE_FAULT_BUSY Then SecondRequest
    If faultStage = ENGINE_FAULT_CANCEL Then CancelCalculate
    CheckCancelled
    If faultStage = ENGINE_FAULT_COMPUTE Then Refuse "Injected fault before replaying the selected path."
    If faultStage = ENGINE_FAULT_REVIEW Then Refuse "The selected path needs review. The prior view is unchanged."
    EngineMarketRows_View requested, at, EngineSheetRead_Status(ENGINE_RUN_BASE), EngineSheetRead_Status(ENGINE_RUN_MARKET), _
                          marketKey, metadata, original, ledgers(ENGINE_VIEW_LEDGER), key
    DoEvents
    CheckCancelled
    HoldCalculation
    EngineSheetRead_CheckMarket baseKey, marketKey, pairs, seed, frozenSettings
    EngineViewRead_Check pairs, requested, at, metadata, original
    CheckCancelled
    EngineWriter_Open ENGINE_RUN_VIEW, True
    mMessage = EngineWriter_Commit(ENGINE_RUN_VIEW, ledgers, key, faultStage, faultCount)
    mOutcome = ENGINE_OUTCOME_DONE
End Sub

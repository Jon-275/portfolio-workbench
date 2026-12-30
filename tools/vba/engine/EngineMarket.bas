Attribute VB_Name = "EngineMarket"
Option Explicit

' The stage gates computation only. A separate freshness check is required before a workbook write.
Public Const MB_IDLE As Long = 0
Public Const MB_PATHS As Long = 1
Public Const MB_RANKING As Long = 2
Public Const MB_AUDITS As Long = 3
Public Const MB_COMPLETE As Long = 4
Public Const MB_INCOMPLETE As Long = 5
Public Const MB_FAILED As Long = 6
Public Const MB_CANCELLED As Long = 7
Public Const MB_INVALID As Long = 8
Public Const MB_REFUSED As Long = 2
Public Const MB_FAULT As Long = 3

' Indexes of a copied diagnostic record. Stop information never overwrites the first review.
Public Const MB_STAGE As Long = 1
Public Const MB_PAIRS As Long = 2
Public Const MB_TOTAL As Long = 3
Public Const MB_VISITED As Long = 4
Public Const MB_AUDITED As Long = 5
Public Const MB_LAST As Long = 6
Public Const MB_REVIEWS As Long = 7
Public Const MB_FIRST_CODE As Long = 8
Public Const MB_FIRST_YEAR As Long = 9
Public Const MB_RULE As Long = 10
Public Const MB_PIECE As Long = 11
Public Const MB_CONVERT As Long = 12
Public Const MB_DETAIL As Long = 13
Public Const MB_STOP As Long = 14
Public Const MB_STOP_CODE As Long = 15
Public Const MB_STOP_YEAR As Long = 16
Public Const MB_REASON As Long = 17
Public Const MB_STOP_CANCEL As Long = 4

Private mBatch(1 To MB_REASON) As Long
Private mRanked(1 To 3) As Long
Private mAuditedCode(1 To 3) As Long
Private mFailureText As String
Private mSettings() As Double
Private mRunContext As String
Private mGuard(1 To 3) As Double
Private mRecords() As Double
Private mFlags() As Boolean
Private mAudits() As Double
Private mLength As Long
Private mExecuting As Boolean
Private mPaired As Boolean
Private mAllowReuse As Boolean
Private mPending As Long
Private mPlanned() As Double
Private mRates() As Double

' Refuse a number of path pairs that a batch cannot hold.
' Rule: check the pair count before any arithmetic on the caller's count or index.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub CheckPairs(ByVal pairs As Long)
    If pairs < 1 Or pairs > PATH_PAIRS_LIMIT Then Err.Raise ENGINE_ERROR, "EngineMarket", "Invalid pair count."
End Sub

' The code of the path that a batch runs at one place in its order.
' Rule: execute a fixed trial and its flexible leg together, then all three groups of stress cases.
' Source: record:how-the-vba-engine-is-checked-decision-a9
' Python: native_bootstrap:build_captures
Public Function EngineMarket_Code(ByVal pairs As Long, ByVal ordinal As Long) As Long
    Dim offset As Long
    Dim two As Long
    CheckPairs pairs
    two = 2
    If ordinal < 1 Or ordinal > pairs + pairs + PATH_RETURN_STRESSES + PATH_RETURN_STRESSES + PATH_FIXED_STRESSES Then
        Err.Raise ENGINE_ERROR, "EngineMarket", "Path outside the batch."
    End If
    offset = ordinal - pairs - pairs - 1
    If offset < 0 Then
        EngineMarket_Code = (ordinal + 1) \ two
        If ordinal Mod two = 0 Then EngineMarket_Code = EngineMarket_Code + PATH_FLEXIBLE
    ElseIf offset < PATH_RETURN_STRESSES Then
        EngineMarket_Code = PATH_RETURN_STRESS + offset
    ElseIf offset < PATH_RETURN_STRESSES + PATH_RETURN_STRESSES Then
        EngineMarket_Code = PATH_FLEXIBLE_STRESS + offset - PATH_RETURN_STRESSES
    Else
        EngineMarket_Code = PATH_FIXED_STRESS + offset - PATH_RETURN_STRESSES - PATH_RETURN_STRESSES
    End If
End Function

' The row in which the batch stores one path.
' Rule: write separate fixed and flexible groups. Only codes in this batch have a stored position.
' Source: record:how-the-vba-engine-is-checked-decision-a9
' Python: risk_engine.market:path_specs
Public Function EngineMarket_Position(ByVal pairs As Long, ByVal code As Long) As Long
    CheckPairs pairs
    If code >= 1 And code <= pairs Then
        EngineMarket_Position = code
    ElseIf code > PATH_FLEXIBLE And code <= PATH_FLEXIBLE + pairs Then
        EngineMarket_Position = pairs + code - PATH_FLEXIBLE
    ElseIf code >= PATH_RETURN_STRESS And code < PATH_RETURN_STRESS + PATH_RETURN_STRESSES Then
        EngineMarket_Position = pairs + pairs + 1 + code - PATH_RETURN_STRESS
    ElseIf code >= PATH_FLEXIBLE_STRESS And code < PATH_FLEXIBLE_STRESS + PATH_RETURN_STRESSES Then
        EngineMarket_Position = pairs + pairs + PATH_RETURN_STRESSES + 1 + code - PATH_FLEXIBLE_STRESS
    ElseIf code >= PATH_FIXED_STRESS And code < PATH_FIXED_STRESS + PATH_FIXED_STRESSES Then
        EngineMarket_Position = pairs + pairs + PATH_RETURN_STRESSES + PATH_RETURN_STRESSES + 1 + code - PATH_FIXED_STRESS
    Else
        Err.Raise ENGINE_ERROR, "EngineMarket", "Code outside the batch."
    End If
End Function

' Drop the fixed path that was waiting for its flexible one.
' Rule: the fixed tape is valid for at most one more advance. The opening vector belongs to one batch.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub RetirePair()
    If mPending <> 0 Then EngineFacts_Reset
    mPending = 0
    Erase mRates
    If mBatch(MB_STAGE) <> MB_PATHS Then
        Erase mPlanned
    End If
End Sub

' Drop the batch and everything kept for it.
' Rule: starting or abandoning a run retires all previously selected codes and diagnostics.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Public Sub EngineMarket_Reset()
    Dim j As Long
    For j = 1 To MB_REASON
        mBatch(j) = 0
    Next j
    For j = 1 To 3
        mRanked(j) = 0
        mAuditedCode(j) = 0
    Next j
    RetirePair
    mPaired = False
    mAllowReuse = False
    mFailureText = ""
    mRunContext = ""
    Erase mRecords
    Erase mFlags
    Erase mAudits
    Erase mSettings
    mLength = 0
End Sub

' Mark the batch as unusable and stop with a reason.
' Rule: a caller protocol error makes a previously completed run unusable too.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub InvalidBatch(ByVal reason As String)
    mBatch(MB_STAGE) = MB_INVALID
    RetirePair
    Err.Raise ENGINE_ERROR, "EngineMarket", reason
End Sub

' Start an empty batch of a given size.
' Rule: reserve all fixed, flexible and stress rows or reject the run before its first path.
' Source: record:how-the-vba-engine-is-checked-decision-a9
' Python: native_bootstrap:build_captures
Private Sub EngineMarket_Begin(ByVal pairs As Long, ByVal capacity As Long)
    Dim total As Long
    EngineMarket_Reset
    mBatch(MB_STAGE) = MB_INVALID
    CheckPairs pairs
    total = pairs + pairs + PATH_RETURN_STRESSES + PATH_RETURN_STRESSES + PATH_FIXED_STRESSES
    If total > capacity Then InvalidBatch "The batch does not fit the result area."
    mBatch(MB_PAIRS) = pairs
    mBatch(MB_TOTAL) = total
    mBatch(MB_STAGE) = MB_PATHS
End Sub

' The code of the path to run or to check next, or 0.
' Rule: a positive code is a request for one execution or one independent audit. Zero requires a stage check.
' Source: record:how-the-vba-engine-is-checked-decision-a9
' Python: native_bootstrap:build_captures
Public Function EngineMarket_Next() As Long
    If mBatch(MB_STAGE) = MB_PATHS Then
        EngineMarket_Next = EngineMarket_Code(mBatch(MB_PAIRS), mBatch(MB_VISITED) + 1)
    ElseIf mBatch(MB_STAGE) = MB_AUDITS Then
        EngineMarket_Next = mRanked(mBatch(MB_AUDITED) + 1)
    End If
End Function

' Take the three ranked trials that are run again.
' Rule: the three fixed IDs are supplied only after the last clean stress. Repeat selections are executed again.
' Source: record:how-the-vba-engine-is-checked-decision-a9
' Python: risk_engine.report:_representative_trials
Private Sub EngineMarket_Ranks(ByRef codes() As Long)
    Dim j As Long
    If mBatch(MB_STAGE) <> MB_RANKING Then InvalidBatch "Not ready for ranks."
    mBatch(MB_STAGE) = MB_INVALID
    If LBound(codes) <> 1 Or UBound(codes) <> 3 Then InvalidBatch "Three ranked IDs required."
    For j = 1 To 3
        If codes(j) < 1 Or codes(j) > mBatch(MB_PAIRS) Then InvalidBatch "Inactive ranked trial."
        mRanked(j) = codes(j)
    Next j
    mBatch(MB_STAGE) = MB_AUDITS
End Sub

' Read one whole number of a review, checked against its range.
' Rule: verify a whole diagnostic before conversion, even for subsequent reviews.
' Source: record:the-walk-in-vba
Private Function ReviewNumber(ByVal value As Double, ByVal lowest As Long, ByVal highest As Long) As Long
    If Not (value >= lowest And value <= highest) Then InvalidBatch "Invalid review value."
    If value <> Int(value) Then InvalidBatch "Fractional review value."
    ReviewNumber = CLng(value)
End Function

' Keep the first path that needs review, and count the others.
' Rule: record exactly one first review. Every later review contributes to the count.
' Source: record:the-walk-in-vba
Private Sub NoteReview(ByVal code As Long, ByVal calendarYear As Long, ByVal whyCode As Long, ByRef review() As Double)
    Dim ruleCode As Long
    Dim piece As Long
    Dim conversion As Long
    Dim detail As Long
    If LBound(review) <> 1 Or UBound(review) <> FUNDING_DETAIL_REVIEW_DETAIL Then InvalidBatch "Incomplete review."
    If calendarYear < 1 Or review(FUNDING_DETAIL_YEAR) <> calendarYear Or review(FUNDING_DETAIL_STATUS) <> 3 Then
        InvalidBatch "Review year or status changed."
    End If
    ruleCode = ReviewNumber(review(FUNDING_DETAIL_REVIEW_RULE), 1, 4)
    If whyCode <> ruleCode Then InvalidBatch "Review reason changed."
    piece = ReviewNumber(review(FUNDING_DETAIL_REVIEW_PIECE), 0, 2147483647)
    conversion = ReviewNumber(review(FUNDING_DETAIL_CONVERSION_PASS), 0, 1)
    detail = ReviewNumber(review(FUNDING_DETAIL_REVIEW_DETAIL), 1, 9)
    If (ruleCode = 1 And detail > 4) Or (ruleCode = 2 And detail <> 7) Or _
        (ruleCode = 3 And (detail < 5 Or detail > 6)) Or (ruleCode = 4 And detail < 8) Then
        InvalidBatch "Review rule and detail do not match."
    End If
    If mBatch(MB_REVIEWS) = 0 Then
        mBatch(MB_FIRST_CODE) = code
        mBatch(MB_FIRST_YEAR) = calendarYear
        mBatch(MB_RULE) = ruleCode
        mBatch(MB_PIECE) = piece
        mBatch(MB_CONVERT) = conversion
        mBatch(MB_DETAIL) = detail
    End If
    mBatch(MB_REVIEWS) = mBatch(MB_REVIEWS) + 1
End Sub

' Record how the path just run ended, and move the batch on.
' Rule: record paths in execution order. A review allows counting further reviews but precludes publication.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub EngineMarket_Accept(ByVal code As Long, ByVal ended As Long, ByVal calendarYear As Long, _
        ByVal whyCode As Long, ByRef review() As Double, ByVal note As String, _
        ByVal preflight As Boolean)
    Dim stage As Long
    Dim stopKind As Long
    stage = mBatch(MB_STAGE)
    If preflight Then
        If Not mPaired Or code <> 0 Or stage <> MB_PATHS Or mBatch(MB_VISITED) <> 0 Or ended = ENGINE_PATH_POSTED Then
            InvalidBatch "Unexpected baseline result."
        End If
    ElseIf code < 1 Or code <> EngineMarket_Next() Then
        InvalidBatch "Unexpected path result."
    End If
    mBatch(MB_STAGE) = MB_INVALID
    If calendarYear < 0 Then InvalidBatch "Invalid outcome year."
    Select Case ended
        Case ENGINE_PATH_POSTED
            If calendarYear <> 0 Or whyCode <> 0 Or note <> "" Then InvalidBatch "Unexpected posting diagnostic."
        Case ENGINE_PATH_REVIEW
            NoteReview code, calendarYear, whyCode, review
        Case MB_REFUSED
            If calendarYear = 0 Or whyCode < 17 Or whyCode > 19 Then InvalidBatch "Unknown path refusal."
            stopKind = MB_REFUSED
            If whyCode = 19 Then stopKind = MB_FAULT
        Case MB_FAULT
            If whyCode = 0 And note = "" Then InvalidBatch "Missing fault diagnostic."
            stopKind = MB_FAULT
        Case Else
            InvalidBatch "Unknown path status."
    End Select
    mBatch(MB_LAST) = code
    If preflight Then
        stage = MB_INCOMPLETE
    ElseIf stage = MB_PATHS Then
        mBatch(MB_VISITED) = mBatch(MB_VISITED) + 1
    Else
        mBatch(MB_AUDITED) = mBatch(MB_AUDITED) + 1
    End If
    If stopKind <> 0 Then
        mBatch(MB_STOP) = stopKind
        mBatch(MB_STOP_CODE) = code
        mBatch(MB_STOP_YEAR) = calendarYear
        mBatch(MB_REASON) = whyCode
        mFailureText = note
        stage = MB_FAILED
        If mBatch(MB_REVIEWS) > 0 Then stage = MB_INCOMPLETE
    ElseIf stage = MB_PATHS Then
        If mBatch(MB_VISITED) = mBatch(MB_TOTAL) Then
            stage = MB_RANKING
            If mBatch(MB_REVIEWS) > 0 Then stage = MB_INCOMPLETE
        End If
    ElseIf ended = ENGINE_PATH_REVIEW Then
        stage = MB_INCOMPLETE
    ElseIf mBatch(MB_AUDITED) = 3 Then
        stage = MB_COMPLETE
    End If
    mBatch(MB_STAGE) = stage
End Sub

' Stop the batch at the user's request.
' Rule: cancellation can still prevent publication after the last audit. Keep any earlier review.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Public Sub EngineMarket_Cancel()
    Select Case mBatch(MB_STAGE)
        Case MB_PATHS, MB_RANKING, MB_AUDITS, MB_COMPLETE
            mBatch(MB_STOP) = MB_STOP_CANCEL
            mBatch(MB_STOP_CODE) = mBatch(MB_LAST)
            mBatch(MB_STAGE) = MB_CANCELLED
            RetirePair
            If mBatch(MB_REVIEWS) > 0 Then mBatch(MB_STAGE) = MB_INCOMPLETE
    End Select
End Sub

' Hand over a copy of the batch's progress and its last failure text.
' Rule: expose a copy only. A consumer cannot change the next code, erase a stop or enable a write.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Public Sub EngineMarket_Snapshot(ByRef report() As Long, ByRef note As String)
    Dim j As Long
    ReDim report(1 To MB_REASON)
    For j = 1 To MB_REASON
        report(j) = mBatch(j)
    Next j
    note = mFailureText
End Sub

' Gather the settings, the asset mix and the returns that every path needs.
' Rule: read the one typed household, never a second portfolio or a supplied price path.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Public Sub EngineMarket_Settings(ByRef vec() As Double)
    Dim n As Long
    Dim place As Long
    Dim k As Long
    Dim j As Long
    If EngineInputs_ColumnTotal(BLOCK_MARKET) <> 1 Or _
            EngineInputs_RowTotal(BLOCK_MARKET) <> MARKET_FIXED_ROWS + PATH_RETURN_STRESSES Then
        Err.Raise ENGINE_ERROR, "EngineMarket", "Wrong market block size."
    End If
    n = EnginePlan_AssetTotal()
    place = PS_STRESS_COUNT + PATH_RETURN_STRESSES + 1
    ReDim vec(1 To place + CDbl(n) * (11 + n) + 8)
    vec(PS_PAIRS) = EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_PAIRS, 1)
    vec(PS_SEED) = EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_SEED, 1)
    vec(PS_VOLATILITY) = EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_VOLATILITY, 1)
    vec(PS_BASIS) = EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_RETURN_BASIS, 1)
    If EngineInputs_Flag(BLOCK_MARKET, MARKET_ROW_VARY_INFLATION, 1) Then vec(PS_VARY) = 1
    vec(PS_DEVIATION) = EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_INFLATION_SD, 1)
    vec(PS_PERSISTENCE) = EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_PERSISTENCE, 1)
    vec(PS_LOWER) = EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_INFLATION_LOWER, 1)
    vec(PS_UPPER) = EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_INFLATION_UPPER, 1)
    vec(PS_INFLATION) = EnginePlan_Number(14)
    vec(PS_RETIREMENT) = EnginePlan_Number(10)
    vec(PS_OPENING) = EnginePlan_Number(8)
    vec(PS_LAST) = EnginePlan_Number(53)
    vec(PS_SHOCK_YEARS) = EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_STRESS_YEARS, 1)
    vec(PS_STRESS_COUNT) = PATH_RETURN_STRESSES
    For k = 1 To PATH_RETURN_STRESSES
        vec(PS_STRESS_COUNT + k) = EngineInputs_Number(BLOCK_MARKET, MARKET_FIXED_ROWS + k, 1)
    Next k
    vec(place) = n
    For k = MIX_ROW_MEANS To MIX_FIXED_ROWS + n
        If k <> MIX_ROW_ORDINARY_YIELDS And k <> MIX_ROW_QUALIFIED_YIELDS Then
            For j = 1 To n
                place = place + 1
                vec(place) = EnginePlan_Mix(k, j)
            Next j
        End If
        If k = MIX_ROW_VOLATILITIES Then
            For j = 1 To n
                place = place + 1
                vec(place) = EnginePlan_EarlyLoss(j)
            Next j
        End If
    Next k
    For j = ASSUME_RETURNS_WORKING_TAXABLE To ASSUME_RETURNS_RETIRED_HSA
        place = place + 1
        vec(place) = EngineFacts_Assume(j)
    Next j
    If place <> UBound(vec) Then Err.Raise ENGINE_ERROR, "EngineMarket", "Wrong setting width."
End Sub

' Drop the batch when an input changes.
' Rule: a plan or jurisdiction change retires even a finished batch. Rebuilding computed law cells is internal.
' Source: record:the-year-opening-in-vba
Public Sub EngineMarket_InputsChanged(Optional ByVal computedLaw As Boolean = False)
    If computedLaw And mExecuting Then Exit Sub
    If mBatch(MB_STAGE) <> MB_IDLE Then EngineMarket_Reset
End Sub

' Set up a batch from the loaded plan and its market settings.
' Rule: freeze the one validated market vector and reserve only the active summaries and three ranked ledgers.
' Source: record:how-the-vba-engine-is-checked-decision-a9
' Python: native_bootstrap:build_captures
Public Sub EngineMarket_Start(ByVal capacity As Long, ByVal paired As Boolean, _
                              ByVal allowReuse As Boolean, ByVal runContext As String)
    Dim vec() As Double
    Dim j As Long
    Dim total As Long
    Dim failure As Long
    Dim reason As String
    EngineMarket_Reset
    On Error GoTo Failed
    EngineFacts_Build False
    EngineMarket_Settings vec
    EnginePaths_Setup vec, UBound(vec)
    EngineMarket_Begin EnginePlan_Count(vec(PS_PAIRS)), capacity
    For j = 1 To 3
        mGuard(j) = EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_GUARDRAIL_1 + j - 1, 1)
        If Not (mGuard(j) >= 0 And mGuard(j) <= 1) Then InvalidBatch "Invalid guardrail."
    Next j
    ReDim mSettings(1 To UBound(vec))
    For j = 1 To UBound(vec)
        mSettings(j) = vec(j)
    Next j
    total = mBatch(MB_TOTAL)
    mLength = EnginePlan_Count(vec(PS_LAST) - vec(PS_OPENING))
    If mLength < 1 Or mLength > 125 Then InvalidBatch "Wrong market horizon."
    ReDim mRecords(1 To total, 1 To 285)
    ReDim mFlags(1 To total, 1 To 285)
    ReDim mAudits(1 To 3, 0 To mLength, 1 To 38)
    EnginePaths_Reset
    mRunContext = runContext
    mPaired = paired
    mAllowReuse = allowReuse
    If paired Then PreflightPlan
    EngineFacts_Reset
    Exit Sub
Failed:
    failure = Err.Number
    reason = Err.Description
    On Error GoTo 0
    mExecuting = False
    EngineMarket_Reset
    EngineFacts_Reset
    EnginePaths_Reset
    Err.Raise failure, "EngineMarket", reason
End Sub

' Refuse a batch that is not complete or not made from these inputs.
' Rule: only a complete batch with its original assumption record, pair count and seed can supply write blocks.
' Source: record:how-the-vba-engine-is-checked-decision-a9
' Python: native_bootstrap:build_captures
Public Function EngineMarket_RequireCurrent(ByVal liveContext As String, ByVal pairs As Long, ByVal seed As Double) As Long
    If mBatch(MB_STAGE) <> MB_COMPLETE Or mBatch(MB_VISITED) <> mBatch(MB_TOTAL) Or mBatch(MB_AUDITED) <> 3 Then
        Err.Raise ENGINE_ERROR, "EngineMarket", "The market batch is incomplete."
    End If
    If Len(liveContext) = 0 Or Len(liveContext) > 32767 Or StrComp(liveContext, mRunContext, 0) <> 0 Then
        Err.Raise ENGINE_ERROR, "EngineMarket", "Market assumptions changed."
    End If
    If pairs <> mBatch(MB_PAIRS) Or pairs <> mSettings(PS_PAIRS) Or seed <> mSettings(PS_SEED) Then
        Err.Raise ENGINE_ERROR, "EngineMarket", "Market run settings changed."
    End If
    EngineMarket_RequireCurrent = mLength
End Function

' Copy one stored trial of the batch.
' Rule: only an uninterrupted run can read any output. Padded years stay absent from the trial mask.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub CopyRecord(ByVal at As Long, ByRef fields() As Double, ByRef present() As Boolean)
    Dim j As Long
    ReDim fields(1 To 285)
    ReDim present(1 To 285)
    For j = 1 To 285
        fields(j) = mRecords(at, j)
        present(j) = mFlags(at, j)
    Next j
End Sub

' Record a path that ended before its last year.
' Rule: preserve the incomplete year's diagnostics before retiring its facts and prices.
' Source: record:the-year-opening-in-vba
Private Sub RecordStop(ByVal code As Long, ByVal ended As Long, ByVal activePeriod As Long, ByVal preflight As Boolean)
    Dim review() As Double
    Dim whyCode As Long
    Dim badYear As Long
    Dim j As Long
    Dim value As Double
    whyCode = EngineFunding_Code()
    badYear = EngineFacts_Year(activePeriod, FACT_YEAR)
    If ended = ENGINE_PATH_REVIEW Then
        ReDim review(1 To FUNDING_DETAIL_REVIEW_DETAIL)
        For j = 1 To FUNDING_DETAIL_REVIEW_DETAIL
            If EngineKernel_Detail(activePeriod, j, value) Then review(j) = value
        Next j
    End If
    EngineMarket_Accept code, ended, badYear, whyCode, review, "", preflight
End Sub

' Run the plan at entered prices before the first path.
' Rule: a failed baseline stops before the first draw, with zero visits and its original diagnostic.
' Source: record:how-the-vba-engine-is-checked-decision-a9
' Python: native_bootstrap:planned_openings
Private Sub PreflightPlan()
    Dim activePeriod As Long
    Dim badYear As Long
    Dim ended As Long
    Dim failure As Long
    Dim reason As String
    Dim review() As Double
    mExecuting = True
    On Error GoTo Failed
    ended = EngineKernel_Planned(mPlanned, activePeriod)
    GoTo Diagnosed
Failed:
    failure = Err.Number
    reason = Err.Description
    Resume Diagnosed
Diagnosed:
    On Error GoTo 0
    mExecuting = False
    If failure <> 0 Then
        If activePeriod > 0 And EngineFacts_Ready() Then badYear = EngineFacts_Year(activePeriod, FACT_YEAR)
        EngineMarket_Accept 0, MB_FAULT, badYear, failure, review, reason, True
    ElseIf ended <> ENGINE_PATH_POSTED Then
        RecordStop 0, ended, activePeriod, True
    End If
    If mBatch(MB_STAGE) <> MB_PATHS Then RetirePair
End Sub

' Take the fixed result for the flexible path when no cut would apply.
' Rule: a reviewed fixed leg has no record to copy. An uncertain cut requires a new flexible projection.
' Source: record:the-year-opening-in-vba
Private Function ReuseFixed(ByVal code As Long, ByRef fields() As Double, ByRef present() As Boolean) As Boolean
    If mPending < 1 Or mPending > mBatch(MB_PAIRS) Or code <> mPending + PATH_FLEXIBLE Then InvalidBatch "Wrong fixed leg."
    If Not EngineFacts_Ready() Or Not EngineStatePolicy_Ready() Then InvalidBatch "Missing fixed prices."
    If EngineFacts_YearTotal() <> mLength Then InvalidBatch "Wrong fixed horizon."
    If Not mAllowReuse Or Not mFlags(mPending, 3) Then Exit Function
    CopyRecord mPending, fields, present
    If Not present(1) Or fields(1) <> mPending Or fields(3) <> 1 Then InvalidBatch "Wrong fixed result."
    If Not EngineKernel_NoPairCuts(fields, mPlanned, mGuard(1), mGuard(2), mGuard(3)) Then Exit Function
    fields(1) = code
    ReuseFixed = True
End Function

' Run one path and keep its record.
' Rule: one accepted record or one diagnostic per advance, including a flexible leg that makes no cuts.
' Source: record:how-the-vba-engine-is-checked-decision-a9
' Python: native_bootstrap:build_captures
Private Sub RecordPath(ByVal code As Long, ByRef activePeriod As Long, ByRef badYear As Long)
    Dim fields() As Double
    Dim present() As Boolean
    Dim review() As Double
    Dim ended As Long
    Dim reused As Boolean
    Dim at As Long
    Dim j As Long
    If mPaired Then
        If mPending <> 0 Then reused = ReuseFixed(code, fields, present)
        If Not reused Then ended = EngineKernel_BatchLeg(code, mPending, mSettings, mPlanned, mRates, mGuard, activePeriod)
    Else
        ended = EngineKernel_Scenario(code, mSettings, mGuard(1), mGuard(2), mGuard(3), activePeriod)
    End If
    If ended = ENGINE_PATH_POSTED Then
        If Not reused Then EngineKernel_Trial fields, present, badYear
        If Not present(1) Or fields(1) <> code Or Not present(3) Or fields(3) <> 1 Then InvalidBatch "Wrong trial."
        at = EngineMarket_Position(mBatch(MB_PAIRS), code)
        For j = 1 To 285
            mRecords(at, j) = fields(j)
            mFlags(at, j) = present(j)
        Next j
        EngineMarket_Accept code, ended, badYear, 0, review, "", False
    Else
        RecordStop code, ended, activePeriod, False
    End If
    If mPaired And code <= mBatch(MB_PAIRS) And mBatch(MB_STAGE) = MB_PATHS Then mPending = code
End Sub

' Run one ranked trial again and keep its ledger.
' Rule: every selected position is freshly audited against its own fixed record, even for repeated IDs.
' Source: record:how-the-vba-engine-is-checked-decision-a9
' Python: native_bootstrap:_funding_row
Private Sub AuditRank(ByVal code As Long, ByRef badYear As Long)
    Dim fields() As Double
    Dim present() As Boolean
    Dim review() As Double
    Dim results() As Double
    Dim ended As Long
    Dim whyCode As Long
    Dim j As Long
    Dim k As Long
    Dim at As Long
    CopyRecord code, fields, present
    ended = EngineKernel_RankedAudit(code, mSettings, mGuard(1), mGuard(2), mGuard(3), fields, present, _
                                    results, badYear, whyCode, review)
    If ended = ENGINE_PATH_POSTED Then
        If UBound(results, 1) <> mLength Or UBound(results, 2) <> 38 Then InvalidBatch "Wrong audit dimensions."
        at = mBatch(MB_AUDITED) + 1
        mAuditedCode(at) = code
        For k = 0 To mLength
            For j = 1 To 38
                mAudits(at, k, j) = results(k, j)
            Next j
        Next k
    End If
    EngineMarket_Accept code, ended, badYear, whyCode, review, "", False
End Sub

' Run the next path of the batch, or the next check of a ranked trial.
' Rule: advance exactly one path between cancellation checks. Keep prices only until its matching flexible leg.
' Source: record:how-the-vba-engine-is-checked-decision-a9
' Python: native_bootstrap:build_captures
Public Function EngineMarket_Advance() As Long
    Dim code As Long
    Dim activePeriod As Long
    Dim badYear As Long
    Dim failure As Long
    Dim reason As String
    Dim review() As Double
    Dim codes() As Long
    code = EngineMarket_Next()
    If code = 0 Or mExecuting Then InvalidBatch "No pending path."
    mExecuting = True
    On Error GoTo Failed
    If mBatch(MB_STAGE) = MB_PATHS Then
        RecordPath code, activePeriod, badYear
    Else
        AuditRank code, badYear
    End If
    If mBatch(MB_STAGE) = MB_RANKING Then
        EngineKernel_Rank mRecords, mFlags, mBatch(MB_PAIRS), codes
        EngineMarket_Ranks codes
    End If
    GoTo RetirePath
Failed:
    failure = Err.Number
    reason = Err.Description
    Resume RetirePath
RetirePath:
    On Error GoTo 0
    mExecuting = False
    If failure <> 0 And activePeriod > 0 And EngineFacts_Ready() Then
        badYear = EngineFacts_Year(activePeriod, FACT_YEAR)
    End If
    If failure <> 0 And badYear = 0 Then badYear = EngineFacts_IndexFailureYear()
    If failure = 0 And mPending = code And mBatch(MB_STAGE) = MB_PATHS Then
        EngineKernel_Invalidate
    Else
        EngineFacts_Reset
        RetirePair
    End If
    EnginePaths_Reset
    If failure <> 0 Then
        If code <> EngineMarket_Next() Then
            mBatch(MB_STAGE) = MB_INVALID
            Err.Raise failure, "EngineMarket", reason
        End If
        EngineMarket_Accept code, MB_FAULT, badYear, failure, review, reason, False
        RetirePair
    End If
    EngineMarket_Advance = mBatch(MB_STAGE)
End Function

' Hand over one stored trial of a complete batch.
' Rule: an incomplete result has no readable rows. The caller receives its own copy, never engine storage.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Public Sub EngineMarket_Record(ByVal at As Long, ByRef fields() As Double, ByRef present() As Boolean)
    Erase fields
    Erase present
    If mBatch(MB_STAGE) <> MB_COMPLETE Or at < 1 Or at > mBatch(MB_TOTAL) Then
        Err.Raise ENGINE_ERROR, "EngineMarket", "Market record unavailable."
    End If
    CopyRecord at, fields, present
End Sub

' The trial chosen for one of the three ranks.
' Rule: preserve the selected IDs before the audit reruns. Never rank saved balances a second time.
' Source: record:how-the-vba-engine-is-checked-decision-a9
' Python: risk_engine.report:_representative_trials
Public Function EngineMarket_RankedID(ByVal rankIndex As Long) As Long
    If mBatch(MB_STAGE) <> MB_COMPLETE Or rankIndex < 1 Or rankIndex > 3 Then
        Err.Raise ENGINE_ERROR, "EngineMarket", "Market rank unavailable."
    End If
    If mRanked(rankIndex) <> mAuditedCode(rankIndex) Then InvalidBatch "Wrong ranked audit."
    EngineMarket_RankedID = mRanked(rankIndex)
End Function

' Hand over the ledger of one ranked trial.
' Rule: an audit is one independent ranked rerun, including the opening row.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Public Sub EngineMarket_Audit(ByVal rankIndex As Long, ByRef code As Long, ByRef results() As Double)
    Dim k As Long
    Dim j As Long
    code = 0
    Erase results
    If mBatch(MB_STAGE) <> MB_COMPLETE Or rankIndex < 1 Or rankIndex > 3 Then
        Err.Raise ENGINE_ERROR, "EngineMarket", "Market audit unavailable."
    End If
    ReDim results(0 To mLength, 1 To 38)
    For k = 0 To mLength
        For j = 1 To 38
            results(k, j) = mAudits(rankIndex, k, j)
        Next j
    Next k
    code = mAuditedCode(rankIndex)
End Sub

' Run one path again for the path view.
' Rule: reprice the selected path from current inputs without using or replacing any batch records.
' Source: record:how-the-vba-engine-is-checked-decision-a9
' Python: risk_engine.market:path_model
Public Function EngineMarket_Replay(ByVal code As Long, ByVal pairs As Long, ByVal seed As Double, _
        ByRef fields() As Double, ByRef present() As Boolean, ByRef grid() As Double, _
        ByRef badYear As Long, ByRef whyCode As Long) As Long
    Dim vec() As Double
    Dim guard(1 To 3) As Double
    Dim j As Long
    Dim activePeriod As Long
    Dim ended As Long
    Dim failure As Long
    Dim reason As String
    Erase fields
    Erase present
    Erase grid
    badYear = 0
    whyCode = 0
    If mExecuting Or (mBatch(MB_STAGE) >= MB_PATHS And mBatch(MB_STAGE) <= MB_AUDITS) Then
        Err.Raise ENGINE_ERROR, "EngineMarket", "Market run in progress."
    End If
    mExecuting = True
    On Error GoTo Failed
    EngineFacts_Build False
    EngineMarket_Settings vec
    If pairs <> vec(PS_PAIRS) Or seed <> vec(PS_SEED) Then Err.Raise ENGINE_ERROR, "EngineMarket", "Market settings changed."
    For j = 1 To 3
        guard(j) = EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_GUARDRAIL_1 + j - 1, 1)
        If Not (guard(j) >= 0 And guard(j) <= 1) Then Err.Raise ENGINE_ERROR, "EngineMarket", "Invalid guardrail."
    Next j
    ended = EngineKernel_Scenario(code, vec, guard(1), guard(2), guard(3), activePeriod)
    If ended = ENGINE_PATH_POSTED Then
        EngineKernel_ViewRows code, fields, present, grid, badYear
    Else
        whyCode = EngineFunding_Code()
        badYear = EngineFacts_Year(activePeriod, FACT_YEAR)
    End If
    GoTo RetireView
Failed:
    failure = Err.Number
    reason = Err.Description
    Resume RetireView
RetireView:
    On Error GoTo 0
    mExecuting = False
    If failure <> 0 And badYear = 0 Then badYear = EngineFacts_IndexFailureYear()
    EngineKernel_Invalidate
    EngineFacts_Reset
    EnginePaths_Reset
    If failure <> 0 Then
        Erase fields
        Erase present
        Erase grid
        Err.Raise failure, "EngineMarket", reason
    End If
    EngineMarket_Replay = ended
End Function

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
Private mFailureText As String

' Rule: check the pair count before any arithmetic on the caller's count or index.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub CheckPairs(ByVal pairs As Long)
    If pairs < 1 Or pairs > PATH_PAIRS_LIMIT Then Err.Raise ENGINE_ERROR, "EngineMarket", "Invalid pair count."
End Sub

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

' Rule: starting or abandoning a run retires all previously selected codes and diagnostics.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Public Sub EngineMarket_Reset()
    Dim j As Long
    For j = 1 To MB_REASON
        mBatch(j) = 0
    Next j
    For j = 1 To 3
        mRanked(j) = 0
    Next j
    mFailureText = ""
End Sub

' Rule: a caller protocol error makes a previously completed run unusable too.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub InvalidBatch(ByVal reason As String)
    mBatch(MB_STAGE) = MB_INVALID
    Err.Raise ENGINE_ERROR, "EngineMarket", reason
End Sub

' Rule: reserve all fixed, flexible and stress rows or reject the run before its first path.
' Source: record:how-the-vba-engine-is-checked-decision-a9
' Python: native_bootstrap:build_captures
Public Sub EngineMarket_Begin(ByVal pairs As Long, ByVal capacity As Long)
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

' Rule: the three fixed IDs are supplied only after the last clean stress. Repeat selections are executed again.
' Source: record:how-the-vba-engine-is-checked-decision-a9
' Python: risk_engine.report:_representative_trials
Public Sub EngineMarket_Ranks(ByRef codes() As Long)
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

' Rule: verify a whole diagnostic before conversion, even for subsequent reviews.
' Source: record:the-walk-in-vba
Private Function ReviewNumber(ByVal value As Double, ByVal lowest As Long, ByVal highest As Long) As Long
    If Not (value >= lowest And value <= highest) Then InvalidBatch "Invalid review value."
    If value <> Int(value) Then InvalidBatch "Fractional review value."
    ReviewNumber = CLng(value)
End Function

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

' Rule: record paths in execution order. A review allows counting further reviews but precludes publication.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Public Sub EngineMarket_Accept(ByVal code As Long, ByVal ended As Long, ByVal calendarYear As Long, _
        ByVal whyCode As Long, ByRef review() As Double, Optional ByVal note As String = "")
    Dim stage As Long
    Dim stopKind As Long
    stage = mBatch(MB_STAGE)
    If code < 1 Or code <> EngineMarket_Next() Then InvalidBatch "Unexpected path result."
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
    If stage = MB_PATHS Then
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

' Rule: cancellation can still prevent publication after the last audit. Keep any earlier review.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Public Sub EngineMarket_Cancel()
    Select Case mBatch(MB_STAGE)
        Case MB_PATHS, MB_RANKING, MB_AUDITS, MB_COMPLETE
            mBatch(MB_STOP) = MB_STOP_CANCEL
            mBatch(MB_STOP_CODE) = mBatch(MB_LAST)
            mBatch(MB_STAGE) = MB_CANCELLED
            If mBatch(MB_REVIEWS) > 0 Then mBatch(MB_STAGE) = MB_INCOMPLETE
    End Select
End Sub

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

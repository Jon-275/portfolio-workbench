Attribute VB_Name = "EngineWalk"
Option Explicit

' The funding walk of one pass over a pooled year (units K-5b and K-5c, design K-5 sections 2 and 3), a port of
' funding_direct._Pass line for line, with its counters and its trace step for step: zero first, the pieces of the
' cash margin from the local quote, the first paying legal request on each piece from both roots, near ties on a
' rising root (I12), one move down, the review rules and the step budget (K-5b); a declared jump held pending and
' judged lazily, its two edge cents listed only where the margin really jumps (I11) and a knot on a cent owned by the
' side its priced margin matches (I13), the capacity rules, the listed points at capacity and best failed (K-5c); with
' the year's scale, the reprice threshold and the walk's own constants, each equal to Python's by hex. No sheet, no
' file, no text.
'
' The walk prices only through WalkPlain and WalkLocal, the quote seam. In the product they ask K-4's quote
' (EngineQuote_Plain, EngineQuote_Local) for the year EngineQuote_Load loaded. With the table flag set
' (EngineWalk_UseTable True, called only by the parity harness, never by a packaged module) they read a replay of
' Python's two quotes keyed by (draw, side) instead, and compute nothing; a draw the replay does not hold ends the
' pass with TABLE_MISS, counted.

' The step budget: local quotes a pass may take (funding_direct.STEP_BUDGET).
Private Const STEP_BUDGET As Long = 600
' The threshold's units in the last place of the year's scale (funding_direct.REPRICE_ULPS).
Private Const REPRICE_ULPS As Double = 8
' The scale from which 8 ulp of it passes 1e-6: 2^30 (design 4.8), a whole literal.
Private Const THRESHOLD_BRANCH As Double = 1073741824
' The module's own fault (WalkDomain): a request outside what EngineWalk numbers.
Private Const WALK_FAULT As Long = 20728
' A draw the replay table does not hold.
Private Const TABLE_MISS As Long = 20727
' How a pass ends (EngineWalk_Walk's answer): selected (Funded or Unfunded), a review, a refusal only VBA makes, or a
' fault (tests/engine_funding_export.WALK_END).
Private Const WALK_END_SELECTED As Long = 0
Private Const WALK_END_REVIEW As Long = 1
Private Const WALK_END_REFUSED As Long = 2
Private Const WALK_END_FAULT As Long = 3
' The review rules (funding_direct.WalkNeedsReview.rule; export WALK_RULES).
Private Const WALK_RULE_MISSED_KNOT As Long = 1
Private Const WALK_RULE_STEP_BUDGET As Long = 2
Private Const WALK_RULE_NO_PROGRESS As Long = 3
Private Const WALK_RULE_UNKNOWN_SHAPE As Long = 4
' The site that raised a review (export WALK_DETAILS).
Private Const WALK_DETAIL_REPRICES As Long = 1
Private Const WALK_DETAIL_BELOW_PAYS As Long = 2
Private Const WALK_DETAIL_SECOND_MOVE As Long = 3
Private Const WALK_DETAIL_LISTED_PAYS As Long = 4
Private Const WALK_DETAIL_NO_ADVANCE As Long = 5
Private Const WALK_DETAIL_AFTER_NOT_ABOVE As Long = 6
Private Const WALK_DETAIL_BUDGET As Long = 7
Private Const WALK_DETAIL_PLAIN_CANNOT_PRICE As Long = 8
Private Const WALK_DETAIL_LOCAL_CANNOT_DESCRIBE As Long = 9
' The refusals only VBA makes: K-4's NotPorted and SignedZero statuses, and a capacity past 2^53 cents (export
' WALK_REFUSALS).
Private Const WALK_REFUSED_NOT_PORTED As Long = 17
Private Const WALK_REFUSED_SIGNED_ZERO As Long = 18
Private Const WALK_REFUSED_CENT_LIMIT As Long = 19
' The kinds of a priced draw in the trace (funding_direct._Pass.margin_at's kind, and local; export WALK_KINDS).
Private Const WALK_KIND_ZERO As Long = 1
Private Const WALK_KIND_CANDIDATE As Long = 2
Private Const WALK_KIND_BELOW As Long = 3
Private Const WALK_KIND_EDGE As Long = 4
Private Const WALK_KIND_BEST As Long = 5
Private Const WALK_KIND_LISTED As Long = 6
Private Const WALK_KIND_LOCAL As Long = 7
' The counters the walk moves, by their place in funding_direct.Counters (1 to 15).
Private Const WALK_COUNTER_LOCAL_QUOTES As Long = 1
Private Const WALK_COUNTER_PLAIN_QUOTES As Long = 2
Private Const WALK_COUNTER_PIECES As Long = 3
Private Const WALK_COUNTER_NEAR_TIES As Long = 4
Private Const WALK_COUNTER_MOVES_DOWN As Long = 5
Private Const WALK_COUNTER_BETWEEN_DOLLARS As Long = 6
Private Const WALK_COUNTER_EDGES As Long = 7
Private Const WALK_COUNTER_EDGES_ON_A_CENT As Long = 8
Private Const WALK_COUNTER_DECLARED_JUMPS As Long = 9
Private Const WALK_COUNTER_FLAT_JUMPS As Long = 10
Private Const WALK_COUNTER_PAID_INSIDE_THE_ALLOWANCE As Long = 12
Private Const WALK_COUNTERS As Long = 15
' The year facts a walk reads (YearFact): the allocation facts in EngineQuote's QA_ order, then cash income, required
' spending, PAYING and REPRICE.
Private Const YEAR_FACTS As Long = 11

' The quote seam: True when the harness has set the replay table.
Private mTable As Boolean
' The replay: each entry's draw, side (0 plain, 1 local), K-4 status (0 when priced), and its first value and value
' count in mTableValues.
Private mTableDraw() As Double
Private mTableSide() As Long
Private mTableStatus() As Long
Private mTableFirst() As Long
Private mTableSize() As Long
Private mTableCount As Long
Private mTableRoom As Long
Private mTableValues() As Double
Private mTableFilled As Long
Private mTableValueRoom As Long
' The year the replay stands for, in YearFact's order.
Private mTableFacts(1 To 11) As Double
' Counted since EngineWalk_UseTable was last called: draws the replay did not hold, and the walk's own SignedZero
' refusals of a root (apart from K-4's quote calls).
Private mLookupMisses As Long
Private mSignedZero As Long

' The pass.
Private mConvert As Boolean
Private mMandatory As Double
Private mCapacity As Double
Private mThreshold As Double
Private mNear As Double
Private mPaying As Double
Private mWindowOpen As Boolean
' Public for the annual loop, which reads it with the module in front. Only this module writes it (port rule 25).
' Each walk sets it to 0 at its start.
Public mCounters(1 To 15) As Long
' How the pass ended, and its record.
Private mEnd As Long
Private mEnded As Boolean
Private mCode As Long
Private mPiece As Long
Private mDetail As Long
Private mDraw As Double
Private mLower As Double
Private mFunded As Boolean
' The current local quote: value, piece v, s, q, distance, and whether a change it names is a jump.
Private mHereValue As Double
Private mHereV As Double
Private mHereS As Double
Private mHereQ As Double
Private mHereDistance As Double
Private mHereJump As Boolean
' A declared jump at the current piece's end, not judged yet: its end, the piece's start and the piece v, s, q.
Private mPending As Boolean
Private mPendingEnd As Double
Private mPendingPos As Double
Private mPendingV As Double
Private mPendingS As Double
Private mPendingQ As Double
' True when judging a jump took the local quote at its end, which is then the current local quote of the next piece.
Private mFollowing As Boolean
' A real jump judged at capacity: capacity's own margin is then not the last piece's to predict.
Private mJumpAtCapacity As Boolean
' The pieces walked (start, end, v, s, q), sized by their own counter.
Private mPiecePos() As Double
Private mPieceEnd() As Double
Private mPieceV() As Double
Private mPieceS() As Double
Private mPieceQ() As Double
Private mPieceCount As Long
Private mPieceRoom As Long
' Best failed's candidates, ascending, each once, sized by their own counter.
Private mCandidate() As Double
Private mCandidateCount As Long
Private mCandidateRoom As Long
' The priced map, draw -> plain margin, first key kept, sized by its own counter.
Private mPricedDraw() As Double
Private mPricedMargin() As Double
Private mPricedCount As Long
Private mPricedRoom As Long
' The trace (draw, side, kind), sized by its own counter.
Private mTraceDraw() As Double
Private mTraceSide() As Long
Private mTraceKind() As Long
Private mTraceCount As Long
Private mTraceRoom As Long

' Stop with the module's fault, never an answer.
' Rule: a request EngineWalk does not number ends with its fault, named.
' Source: record:the-walk-in-vba
Private Sub WalkFault(ByVal reason As String)
    Err.Raise WALK_FAULT, "EngineWalk", "WalkDomain: " & reason
End Sub

' The year's scale: the largest of capacity, cash income and required spending (the first kept on a tie).
' Rule: the reprice threshold scales with the year (design 4.8, port rule 13).
' Source: record:search-tolerances
' Python: risk_engine.funding_direct:year_scale
Public Function EngineWalk_YearScale(ByVal capacity As Double, ByVal cashIncome As Double, _
                                     ByVal requiredSpending As Double) As Double
    EngineWalk_YearScale = PyMax(PyMax(capacity, Abs(cashIncome)), Abs(requiredSpending))
End Function

' The missed-knot threshold of a year: REPRICE below a scale of size 2^30, else the larger of REPRICE and 8 ulp of
' the scale's size (Python's ulp of a negative number is the ulp of its size), for every finite scale.
' Rule: below 2^30, 8 ulp of the scale is at most 2^-20 < 1e-6, so REPRICE governs (design 4.8).
' Source: record:search-tolerances
' Python: risk_engine.funding_direct:reprice_threshold
Public Function EngineWalk_RepriceThreshold(ByVal yearSize As Double, ByVal reprice As Double) As Double
    Dim size As Double
    size = Abs(yearSize)
    If size < THRESHOLD_BRANCH Then
        EngineWalk_RepriceThreshold = reprice
    Else
        EngineWalk_RepriceThreshold = PyMax(reprice, REPRICE_ULPS * EngineMath_Ulp(size))
    End If
End Function

' One constant of the walk, for the start-of-run check by hex: 1 the threshold branch 2^30, 2 REPRICE_ULPS, 3 the
' step budget; any other number is the module's fault.
' Rule: every constant of the walk is checked against Python's by hex before it is used.
' Source: record:the-walk-in-vba
Public Function EngineWalk_Constant(ByVal which As Long) As Double
    If which = 1 Then
        EngineWalk_Constant = THRESHOLD_BRANCH
    ElseIf which = 2 Then
        EngineWalk_Constant = REPRICE_ULPS
    ElseIf which = 3 Then
        EngineWalk_Constant = CDbl(STEP_BUDGET)
    Else
        WalkFault "no such constant."
    End If
End Function

' Set or clear the replay table of the quote seam; empties the replay and the counts of lookup misses and of the
' walk's SignedZero refusals. Called only by the parity harness (a test holds that no packaged module calls it).
' Rule: the table seam computes nothing and no packaged module sets it (design 6.1, ruling Q4).
' Source: record:the-walk-in-vba
Public Sub EngineWalk_UseTable(ByVal useTable As Boolean)
    mTable = useTable
    mLookupMisses = 0
    mSignedZero = 0
    mTableCount = 0
    mTableRoom = 64
    ReDim mTableDraw(1 To mTableRoom)
    ReDim mTableSide(1 To mTableRoom)
    ReDim mTableStatus(1 To mTableRoom)
    ReDim mTableFirst(1 To mTableRoom)
    ReDim mTableSize(1 To mTableRoom)
    mTableFilled = 0
    mTableValueRoom = 512
    ReDim mTableValues(1 To mTableValueRoom)
End Sub

' One fact of the year the replay stands for, by its place in YearFact's order (1 to 11).
' Rule: the table seam reads what Python wrote and computes nothing.
' Source: record:the-walk-in-vba
Public Sub EngineWalk_TableFact(ByVal which As Long, ByVal value As Double)
    If which < 1 Or which > YEAR_FACTS Then WalkFault "no such year fact."
    mTableFacts(which) = value
End Sub

' One entry of the replay: a draw, its side (0 plain, 1 local), the quote's status (0 when priced) and its values
' values(first To last) (plain: the margin; local: value, v, s, q, distance, then 1 or 0 for each change's jump flag).
' Rule: the table seam reads what Python wrote and computes nothing.
' Source: record:the-walk-in-vba
Public Sub EngineWalk_TableEntry(ByVal draw As Double, ByVal side As Long, ByVal status As Long, _
                                 ByRef values() As Double, ByVal first As Long, ByVal last As Long)
    Dim k As Long
    If mTableCount = mTableRoom Then
        mTableRoom = 2 * mTableRoom
        ReDim Preserve mTableDraw(1 To mTableRoom)
        ReDim Preserve mTableSide(1 To mTableRoom)
        ReDim Preserve mTableStatus(1 To mTableRoom)
        ReDim Preserve mTableFirst(1 To mTableRoom)
        ReDim Preserve mTableSize(1 To mTableRoom)
    End If
    mTableCount = mTableCount + 1
    mTableDraw(mTableCount) = draw
    mTableSide(mTableCount) = side
    mTableStatus(mTableCount) = status
    mTableFirst(mTableCount) = mTableFilled + 1
    mTableSize(mTableCount) = last - first + 1
    For k = first To last
        If mTableFilled = mTableValueRoom Then
            mTableValueRoom = 2 * mTableValueRoom
            ReDim Preserve mTableValues(1 To mTableValueRoom)
        End If
        mTableFilled = mTableFilled + 1
        mTableValues(mTableFilled) = values(k)
    Next k
End Sub

' The replay entry of a draw and a side; a draw the replay does not hold is counted and ends the pass (TABLE_MISS).
' Rule: a draw the walk prices that Python did not is a named failure, never a guess.
' Source: record:the-walk-in-vba
Private Function TableEntry(ByVal draw As Double, ByVal side As Long) As Long
    Dim k As Long
    For k = 1 To mTableCount
        If mTableSide(k) = side Then
            If mTableDraw(k) = draw Then
                TableEntry = k
                Exit Function
            End If
        End If
    Next k
    mLookupMisses = mLookupMisses + 1
    Err.Raise TABLE_MISS, "EngineWalk", "VBA priced a draw Python did not."
End Function

' Count the last pass's request as paid inside the allowance (counter 12): the settlement calls it when the posted
' request pays with a margin below 0 (unit K-5d).
' Rule: paid_inside_the_allowance is 1 when the posted request paid with a margin in [-1e-9, 0); the settlement sets it.
' Source: record:margins-close-to-zero
' Python: risk_engine.funding:_settle
Public Sub EngineWalk_CountAllowance()
    mCounters(WALK_COUNTER_PAID_INSIDE_THE_ALLOWANCE) = mCounters(WALK_COUNTER_PAID_INSIDE_THE_ALLOWANCE) + 1
End Sub

' Draws the replay did not hold since EngineWalk_UseTable was last called.
' Rule: a lookup miss is counted and named.
' Source: record:the-walk-in-vba
Public Function EngineWalk_LookupMisses() As Long
    EngineWalk_LookupMisses = mLookupMisses
End Function

' The walk's own root calls refused SignedZero since EngineWalk_UseTable was last called (apart from K-4's quote).
' Rule: the walk's SignedZero refusals are counted apart from the quote's (design 5, test 3).
' Source: record:the-walk-in-vba
Public Function EngineWalk_SignedZeroCalls() As Long
    EngineWalk_SignedZeroCalls = mSignedZero
End Function

' A fact of the year the walk reads: from the replay's header in table mode, else from K-4's loaded year (1 to 7 the
' allocation facts by their QA_ place, 8 cash income, 9 required spending, 10 PAYING, 11 REPRICE).
' Rule: the walk reads only the year's facts and its two quotes (I7).
' Source: record:the-walk-in-vba
Private Function YearFact(ByVal which As Long) As Double
    If mTable Then
        YearFact = mTableFacts(which)
    ElseIf which <= QA_ROTH Then
        YearFact = EngineQuote_Allocation(which)
    ElseIf which = 8 Then
        YearFact = EngineQuote.mF(QF_CASH_INCOME)
    ElseIf which = 9 Then
        YearFact = EngineQuote.mF(QF_REQUIRED_SPENDING)
    ElseIf which = 10 Then
        YearFact = EngineQuote.mF(QF_PAYING)
    Else
        YearFact = EngineQuote.mF(QF_REPRICE)
    End If
End Function

' The plain margin of a draw through the seam; returns K-4's status (0 when priced).
' Rule: the walk prices a draw only through the plain quote (I7).
' Source: record:the-walk-in-vba
' Python: risk_engine.quote:quote_cash
Private Function WalkPlain(ByVal draw As Double, ByRef margin As Double) As Long
    Dim k As Long
    If mTable Then
        k = TableEntry(draw, 0)
        WalkPlain = mTableStatus(k)
        If WalkPlain = 0 Then margin = mTableValues(mTableFirst(k))
        Exit Function
    End If
    WalkPlain = EngineQuote_Plain(draw, mConvert)
    If WalkPlain = QS_PRICED Then margin = EngineQuote.mOut(QO_MARGIN)
End Function

' The local quote at a draw through the seam, into the current local quote; returns K-4's status (0 when priced).
' Rule: the walk reads the margin's shape only through the local quote (I7).
' Source: record:the-walk-in-vba
' Python: risk_engine.quote_local:local_quote
Private Function WalkLocal(ByVal draw As Double) As Long
    Dim entry As Long
    Dim k As Long
    Dim j As Long
    mHereJump = False
    If mTable Then
        entry = TableEntry(draw, 1)
        WalkLocal = mTableStatus(entry)
        If WalkLocal <> 0 Then Exit Function
        k = mTableFirst(entry)
        mHereValue = mTableValues(k)
        mHereV = mTableValues(k + 1)
        mHereS = mTableValues(k + 2)
        mHereQ = mTableValues(k + 3)
        mHereDistance = mTableValues(k + 4)
        For j = k + 5 To k + mTableSize(entry) - 1
            If mTableValues(j) <> 0 Then mHereJump = True
        Next j
        Exit Function
    End If
    WalkLocal = EngineQuote_Local(draw, mConvert, 1)
    If WalkLocal <> QS_PRICED Then Exit Function
    mHereValue = EngineQuote_LocalValue()
    mHereV = EngineQuote_LocalPiece(1)
    mHereS = EngineQuote_LocalPiece(2)
    mHereQ = EngineQuote_LocalPiece(3)
    mHereDistance = EngineQuote_LocalDistance()
    For j = 1 To EngineQuote_LocalChanges()
        If EngineQuote_ChangeJump(j) Then mHereJump = True
    Next j
End Function

' End the pass in review: the rule, the piece count now, and the site.
' Rule: a pass the walk cannot prove needs review, never a fallback (I4).
' Source: record:the-walk-in-vba
' Python: risk_engine.funding_direct:_Pass.review
Private Sub ToReview(ByVal rule As Long, ByVal detail As Long)
    mEnd = WALK_END_REVIEW
    mEnded = True
    mCode = rule
    mPiece = mCounters(WALK_COUNTER_PIECES)
    mDetail = detail
End Sub

' End the pass with a refusal only VBA makes, or a fault a quote raised (Python's ValueError).
' Rule: a refusal is counted and named, never a parity pass; a fault ends the pass (design 2.3).
' Source: record:the-walk-in-vba
Private Sub EndWithCode(ByVal endKind As Long, ByVal code As Long)
    mEnd = endKind
    mEnded = True
    mCode = code
End Sub

' End the pass for a quote that was not priced, by the class of the exception Python raises for its status.
' Rule: NeedsReview (10 to 16) is review UnknownShape; ValueError (1 to 9) a fault; 17 and 18 VBA's own refusals.
' Source: record:the-walk-in-vba
Private Sub Unpriced(ByVal status As Long, ByVal detail As Long)
    Dim kind As Long
    kind = EngineSchedule_StatusClass(status)
    If kind = QC_NEEDS_REVIEW Then
        ToReview WALK_RULE_UNKNOWN_SHAPE, detail
    ElseIf kind = QC_VBA_ONLY Then
        EndWithCode WALK_END_REFUSED, status
    Else
        EndWithCode WALK_END_FAULT, status
    End If
End Sub

' End the pass selected: the request, the legal request below it and whether it pays.
' Rule: a selection names its draw, its lower request and its status.
' Source: record:the-walk-in-vba
' Python: risk_engine.funding_direct:_Pass.selected
Private Sub Selected(ByVal draw As Double, ByVal lower As Double, ByVal funded As Boolean)
    mEnd = WALK_END_SELECTED
    mEnded = True
    mCode = 0
    mDraw = draw
    mLower = lower
    mFunded = funded
End Sub

' Add one step to the trace: the draw as passed, the side and the kind.
' Rule: the trace is the walk's priced positions in order (W2).
' Source: record:the-walk-in-vba
Private Sub Traced(ByVal draw As Double, ByVal side As Long, ByVal kind As Long)
    If mTraceCount = mTraceRoom Then
        mTraceRoom = 2 * mTraceRoom
        ReDim Preserve mTraceDraw(1 To mTraceRoom)
        ReDim Preserve mTraceSide(1 To mTraceRoom)
        ReDim Preserve mTraceKind(1 To mTraceRoom)
    End If
    mTraceCount = mTraceCount + 1
    mTraceDraw(mTraceCount) = draw
    mTraceSide(mTraceCount) = side
    mTraceKind(mTraceCount) = kind
End Sub

' The place of a draw in the priced map, or 0: -0.0 and 0.0 are one key, as in Python's dict.
' Rule: a draw is priced once (I7).
' Source: record:the-walk-in-vba
Private Function PricedAt(ByVal draw As Double) As Long
    Dim k As Long
    For k = 1 To mPricedCount
        If mPricedDraw(k) = draw Then
            PricedAt = k
            Exit Function
        End If
    Next k
    PricedAt = 0
End Function

' Keep a draw's margin in the priced map, after the last.
' Rule: the first price of a draw is kept and never overwritten.
' Source: record:the-walk-in-vba
Private Sub Keep(ByVal draw As Double, ByVal margin As Double)
    If mPricedCount = mPricedRoom Then
        mPricedRoom = 2 * mPricedRoom
        ReDim Preserve mPricedDraw(1 To mPricedRoom)
        ReDim Preserve mPricedMargin(1 To mPricedRoom)
    End If
    mPricedCount = mPricedCount + 1
    mPricedDraw(mPricedCount) = draw
    mPricedMargin(mPricedCount) = margin
End Sub

' The plain margin of a draw, priced once and traced with its kind; the pass may end here (mEnded).
' Rule: one price per draw; a draw the plain quote cannot price is review UnknownShape (I4, I7).
' Source: record:the-walk-in-vba
' Python: risk_engine.funding_direct:_Pass.margin_at
Private Function MarginAt(ByVal draw As Double, ByVal kind As Long) As Double
    Dim k As Long
    Dim margin As Double
    Dim status As Long
    k = PricedAt(draw)
    If k > 0 Then
        MarginAt = mPricedMargin(k)
        Exit Function
    End If
    mCounters(WALK_COUNTER_PLAIN_QUOTES) = mCounters(WALK_COUNTER_PLAIN_QUOTES) + 1
    status = WalkPlain(draw, margin)
    If status <> QS_PRICED Then
        Unpriced status, WALK_DETAIL_PLAIN_CANNOT_PRICE
        Exit Function
    End If
    Keep draw, margin
    Traced draw, 0, kind
    MarginAt = margin
End Function

' The local quote at a draw, counted before the budget is checked and traced before it is asked, into the current
' local quote; the pass may end here (mEnded).
' Rule: at most 600 local quotes a pass, counted first (I10); the local value never overwrites a plain price.
' Source: record:the-walk-in-vba
' Python: risk_engine.funding_direct:_Pass.local
Private Sub LocalAt(ByVal draw As Double)
    Dim status As Long
    Dim k As Long
    mCounters(WALK_COUNTER_LOCAL_QUOTES) = mCounters(WALK_COUNTER_LOCAL_QUOTES) + 1
    If mCounters(WALK_COUNTER_LOCAL_QUOTES) > STEP_BUDGET Then
        ToReview WALK_RULE_STEP_BUDGET, WALK_DETAIL_BUDGET
        Exit Sub
    End If
    Traced draw, 1, WALK_KIND_LOCAL
    status = WalkLocal(draw)
    If status <> QS_PRICED Then
        Unpriced status, WALK_DETAIL_LOCAL_CANNOT_DESCRIBE
        Exit Sub
    End If
    k = PricedAt(draw)
    If k = 0 Then Keep draw, mHereValue
End Sub

' Whether a plain margin pays: at least PAYING (-1e-9, transported), inclusive.
' Rule: a request pays when its margin is at least the transported -1e-9 (W4).
' Source: record:margins-close-to-zero
' Python: risk_engine.funding_direct:pays
Private Function Pays(ByVal margin As Double) As Boolean
    Pays = (margin >= mPaying)
End Function

' Confirm a paying request: the legal request below it must fail; move down once when it pays by no more than the
' threshold, and send a larger margin or a second move to review. The request below is priced only when there is
' one (nested, never a non-short-circuit Or).
' Rule: the selected request is the smallest paying legal request (I1, I4).
' Source: record:the-walk-in-vba
' Python: risk_engine.funding_direct:_Pass.found
Private Sub ConfirmPaying(ByVal r As Double)
    Dim below As Double
    Dim lower As Double
    Dim margin As Double
    Dim belowFound As Boolean
    Dim lowerFound As Boolean
    below = EngineLegal_Below(r, belowFound)
    If Not belowFound Then
        Selected r, mMandatory, True
        Exit Sub
    End If
    margin = MarginAt(below, WALK_KIND_BELOW)
    If mEnded Then Exit Sub
    If Not Pays(margin) Then
        Selected r, below, True
        Exit Sub
    End If
    If margin > mThreshold Then
        ToReview WALK_RULE_MISSED_KNOT, WALK_DETAIL_BELOW_PAYS
        Exit Sub
    End If
    mCounters(WALK_COUNTER_MOVES_DOWN) = mCounters(WALK_COUNTER_MOVES_DOWN) + 1
    lower = EngineLegal_Below(below, lowerFound)
    If Not lowerFound Then
        Selected below, mMandatory, True
        Exit Sub
    End If
    margin = MarginAt(lower, WALK_KIND_BELOW)
    If mEnded Then Exit Sub
    If Not Pays(margin) Then
        Selected below, lower, True
        Exit Sub
    End If
    ToReview WALK_RULE_MISSED_KNOT, WALK_DETAIL_SECOND_MOVE
End Sub

' The piece's prediction at r when r lies inside the piece, away from both ends by more than near; inside is False
' (Python's None) otherwise.
' Rule: a candidate within near of a piece end is priced, never predicted (two comparisons, never chained).
' Source: record:the-walk-in-vba
' Python: risk_engine.funding_direct:_Pass.predicted
Private Function PredictAt(ByVal r As Double, ByVal pos As Double, ByVal pieceEnd As Double, ByVal v As Double, _
                           ByVal s As Double, ByVal q As Double, ByRef inside As Boolean) As Double
    Dim t As Double
    inside = False
    If pos + mNear < r And r < pieceEnd - mNear Then
        inside = True
        t = r - pos
        PredictAt = (v + s * t) + (q * t) * t
    End If
End Function

' Whether the piece's margin rises at r: its slope there is above zero.
' Rule: a rising root is not a closed window (I12).
' Source: record:the-walk-in-vba
' Python: risk_engine.funding_direct:_Pass.rising
Private Function Rising(ByVal r As Double, ByVal pos As Double, ByVal s As Double, ByVal q As Double) As Boolean
    Rising = (s + (2 * q) * (r - pos) > 0)
End Function

' Send the pass to review when a repriced margin is more than the threshold from its prediction.
' Rule: a missed knot is review, never a fallback (I4).
' Source: record:the-walk-in-vba
' Python: risk_engine.funding_direct:_Pass.check
Private Sub RepriceCheck(ByVal margin As Double, ByVal inside As Boolean, ByVal prediction As Double)
    If inside Then
        If Abs(margin - prediction) > mThreshold Then ToReview WALK_RULE_MISSED_KNOT, WALK_DETAIL_REPRICES
    End If
End Sub

' The whole cent inside the draw range a knot sits on, within near (found False for Python's None).
' Rule: a knot within near of a whole cent inside [M, C] is on it, compared exactly (I13).
' Source: record:the-walk-in-vba, record:exact-cents-in-vba
' Python: risk_engine.funding_direct:_Pass.cent
Private Function CentAt(ByVal at As Double, ByRef found As Boolean) As Double
    CentAt = EngineLegal_CentOf(at, mNear, mMandatory, mCapacity, found)
End Function

' The piece's prediction at its own end (or at any draw on it): the margin's value just before pieceEnd.
' Rule: a jump is read against the ending piece's own prediction (I11).
' Source: record:the-walk-in-vba
' Python: risk_engine.funding_direct:_Pass.at_end
Private Function AtEnd(ByVal pieceEnd As Double, ByVal pos As Double, ByVal v As Double, ByVal s As Double, _
                       ByVal q As Double) As Double
    Dim t As Double
    t = pieceEnd - pos
    AtEnd = (v + s * t) + (q * t) * t
End Function

' Whether the margin jumps at a declared jump's piece end: the value just after it (the next piece's start, held in the
' current local quote when hasAfter, or at capacity the plain margin there, priced as an edge) differs from the ending
' piece's prediction by more than the threshold; the pass may end here (mEnded).
' Rule: only a real jump lists cents; a declared step that leaves the margin continuous is flat (I11).
' Source: record:the-walk-in-vba
' Python: risk_engine.funding_direct:_Pass.jumps
Private Function Jumps(ByVal pieceEnd As Double, ByVal pos As Double, ByVal v As Double, ByVal s As Double, _
                       ByVal q As Double, ByVal hasAfter As Boolean) As Boolean
    Dim rightValue As Double
    If hasAfter Then
        rightValue = mHereV
    Else
        rightValue = MarginAt(pieceEnd, WALK_KIND_EDGE)
        If mEnded Then Exit Function
    End If
    Jumps = (Abs(rightValue - AtEnd(pieceEnd, pos, v, s, q)) > mThreshold)
End Function

' List the two whole cents either side of a jump at pieceEnd; on a cent, price the cent to see which side owns it: the
' side whose prediction its margin matches within the threshold (left when it matches the ending piece). A jump at
' capacity sets mJumpAtCapacity. The pass may end here (mEnded).
' Rule: the two listed cents are the last cent before the jump and the first after it (I13).
' Source: record:the-walk-in-vba, record:exact-cents-in-vba
' Python: risk_engine.funding_direct:_Pass.edges
Private Sub Edges(ByVal pieceEnd As Double, ByVal pos As Double, ByVal v As Double, ByVal s As Double, _
                  ByVal q As Double)
    Dim leftOwns As Boolean
    Dim hasCent As Boolean
    Dim cent As Double
    Dim at As Double
    Dim margin As Double
    Dim below As Double
    Dim above As Double
    leftOwns = True
    cent = CentAt(pieceEnd, hasCent)
    If hasCent Then
        at = cent / 100
        margin = MarginAt(at, WALK_KIND_EDGE)
        If mEnded Then Exit Sub
        leftOwns = (Abs(margin - AtEnd(at, pos, v, s, q)) <= mThreshold)
        mCounters(WALK_COUNTER_EDGES_ON_A_CENT) = mCounters(WALK_COUNTER_EDGES_ON_A_CENT) + 1
    End If
    EngineLegal_EdgePair pieceEnd, leftOwns, cent, hasCent, below, above
    EngineLegal_Add below
    EngineLegal_Add above
    mCounters(WALK_COUNTER_EDGES) = mCounters(WALK_COUNTER_EDGES) + 1
    If pieceEnd >= mCapacity Then mJumpAtCapacity = True
End Sub

' Judge the pending declared jump once: take the local quote at its end (kept as the next piece's, mFollowing) below
' capacity, and list its cents only if the margin jumps there, else count a flat jump. The pass may end here (mEnded).
' Rule: a declared jump is judged lazily, at most once, and only a real jump lists cents (I11).
' Source: record:the-walk-in-vba
' Python: risk_engine.funding_direct:_Pass.settle
Private Sub Settle()
    Dim hasAfter As Boolean
    Dim jumped As Boolean
    If Not mPending Then Exit Sub
    mPending = False
    hasAfter = False
    mFollowing = False
    If mPendingEnd < mCapacity Then
        LocalAt mPendingEnd
        If mEnded Then Exit Sub
        mFollowing = True
        hasAfter = True
    End If
    jumped = Jumps(mPendingEnd, mPendingPos, mPendingV, mPendingS, mPendingQ, hasAfter)
    If mEnded Then Exit Sub
    If jumped Then
        Edges mPendingEnd, mPendingPos, mPendingV, mPendingS, mPendingQ
    Else
        mCounters(WALK_COUNTER_FLAT_JUMPS) = mCounters(WALK_COUNTER_FLAT_JUMPS) + 1
    End If
End Sub

' Judge the pending jump first when the request r reaches the lowest cent it could list (the cent below the knot's own
' cent, or the cent below the knot between cents); then the legal request is looked up again with the new cents. The
' pending end is read only when a jump is pending and r was found (nested, never a non-short-circuit And).
' Rule: the cents of a jump come before any request at or past them (I11, I13; the lazy order of design 2.1).
' Source: record:the-walk-in-vba
Private Function JudgedFirst(ByVal r As Double, ByVal rFound As Boolean) As Boolean
    Dim hasCent As Boolean
    Dim cent As Double
    Dim lowest As Double
    Dim other As Double
    JudgedFirst = False
    If Not mPending Then Exit Function
    If Not rFound Then Exit Function
    cent = CentAt(mPendingEnd, hasCent)
    EngineLegal_EdgePair mPendingEnd, False, cent, hasCent, lowest, other
    If r >= lowest Then
        Settle
        JudgedFirst = True
    End If
End Function

' The first legal request at or above x, judging a pending jump first when its cents could come first; found is False
' above capacity. The pass may end here (mEnded).
' Rule: the legal requests include the cents of every real jump the walk meets (I11, I13).
' Source: record:the-walk-in-vba
' Python: risk_engine.funding_direct:_Pass.next_request
Private Function NextRequest(ByVal x As Double, ByRef found As Boolean) As Double
    Dim r As Double
    r = EngineLegal_Next(x, found)
    If JudgedFirst(r, found) Then
        If mEnded Then Exit Function
        r = EngineLegal_Next(x, found)
    End If
    NextRequest = r
End Function

' The first legal request strictly above r, Python's next_request(nextafter(r, inf)), with no subnormal formed; found is
' False at or above capacity. The pass may end here (mEnded).
' Rule: "strictly above" is an exact lookup, never r plus a small number (design 4.5).
' Source: record:the-walk-in-vba, record:exact-cents-in-vba
Private Function NextRequestAbove(ByVal r As Double, ByRef found As Boolean) As Double
    Dim after As Double
    after = EngineLegal_NextAbove(r, found)
    If JudgedFirst(after, found) Then
        If mEnded Then Exit Function
        after = EngineLegal_NextAbove(r, found)
    End If
    NextRequestAbove = after
End Function

' The first paying legal request in (pos, end], as the piece predicts and the plain quote confirms; True when the
' pass ended here (selected, review, refused or fault).
' Rule: both roots of the piece, near ties on a rising root, no bisection (I1, I5, I12).
' Source: record:the-walk-in-vba
' Python: risk_engine.funding_direct:_Pass.first_paying
Private Function FirstPaying(ByVal pos As Double, ByVal pieceEnd As Double, ByVal v As Double, ByVal s As Double, _
                             ByVal q As Double) As Boolean
    Dim t0 As Double
    Dim hasRoot As Boolean
    Dim signedZero As Boolean
    Dim start As Double
    Dim r As Double
    Dim after As Double
    Dim rFound As Boolean
    Dim afterFound As Boolean
    Dim margin As Double
    Dim prediction As Double
    Dim inside As Boolean
    FirstPaying = True
    If v >= mPaying Then
        t0 = 0
        hasRoot = True
    Else
        t0 = EngineSchedule_FirstRootAfter(v - mPaying, s, q, 0, hasRoot, signedZero)
        If signedZero Then
            mSignedZero = mSignedZero + 1
            EndWithCode WALK_END_REFUSED, WALK_REFUSED_SIGNED_ZERO
            Exit Function
        End If
    End If
    FirstPaying = False
    If Not hasRoot Then Exit Function
    If pos + t0 > pieceEnd Then Exit Function
    If t0 > 0 Then
        start = pos + t0
    Else
        start = pos - mNear
    End If
    r = NextRequest(start, rFound)
    If mEnded Then
        FirstPaying = True
        Exit Function
    End If
    If Not rFound Then
        mWindowOpen = True
        Exit Function
    End If
    If r > pieceEnd + mNear Then
        mWindowOpen = True
        Exit Function
    End If
    Do
        If Not rFound Then Exit Do
        If Not (r <= pieceEnd + mNear) Then Exit Do
        margin = MarginAt(r, WALK_KIND_CANDIDATE)
        If mEnded Then
            FirstPaying = True
            Exit Function
        End If
        prediction = PredictAt(r, pos, pieceEnd, v, s, q, inside)
        If Pays(margin) Then
            FirstPaying = True
            RepriceCheck margin, inside, prediction
            If mEnded Then Exit Function
            ConfirmPaying r
            Exit Function
        End If
        If inside Then
            If Not Pays(prediction) Then
                If Not Rising(r, pos, s, q) Then
                    ' The predicted window closed before this request: it held no legal request.
                    mCounters(WALK_COUNTER_BETWEEN_DOLLARS) = mCounters(WALK_COUNTER_BETWEEN_DOLLARS) + 1
                    Exit Function
                End If
            End If
            ' A paying prediction, or a rising piece whose root rounds just past this request.
            RepriceCheck margin, inside, prediction
            If mEnded Then
                FirstPaying = True
                Exit Function
            End If
            mCounters(WALK_COUNTER_NEAR_TIES) = mCounters(WALK_COUNTER_NEAR_TIES) + 1
        End If
        after = NextRequestAbove(r, afterFound)
        If mEnded Then
            FirstPaying = True
            Exit Function
        End If
        If afterFound Then
            If Not (after > r) Then
                FirstPaying = True
                ToReview WALK_RULE_NO_PROGRESS, WALK_DETAIL_AFTER_NOT_ABOVE
                Exit Function
            End If
        End If
        r = after
        rFound = afterFound
    Loop
End Function

' Add a candidate of best failed in order, once (equal doubles are one candidate, as in Python's set).
' Rule: best failed weighs each legal request once, in ascending order.
' Source: record:the-walk-in-vba
Private Sub AddCandidate(ByVal point As Double)
    Dim index As Long
    Dim k As Long
    index = 0
    Do While index < mCandidateCount
        If Not (mCandidate(index + 1) < point) Then Exit Do
        index = index + 1
    Loop
    If index < mCandidateCount Then
        If mCandidate(index + 1) = point Then Exit Sub
    End If
    If mCandidateCount = mCandidateRoom Then
        mCandidateRoom = 2 * mCandidateRoom
        ReDim Preserve mCandidate(1 To mCandidateRoom)
    End If
    For k = mCandidateCount To index + 1 Step -1
        mCandidate(k + 1) = mCandidate(k)
    Next k
    mCandidate(index + 1) = point
    mCandidateCount = mCandidateCount + 1
End Sub

' Add a legal request found on a piece to best failed's candidates when it lies in (pos, end + near].
' Rule: a candidate belongs to the piece it lies on (two comparisons, never chained; the request read only when found).
' Source: record:the-walk-in-vba
Private Sub CandidateOn(ByVal point As Double, ByVal found As Boolean, ByVal pos As Double, ByVal limit As Double)
    If found Then
        If pos < point And point <= limit Then AddCandidate point
    End If
End Sub

' The earliest legal request with the largest plain margin over every piece walked, from M: the first and last legal
' requests on each piece, its listed points and, on a piece that turns down, the requests either side of its turn;
' each candidate inside a piece is checked against the piece first. Ends the pass Unfunded there, or in review
' (mEnded).
' Rule: Unfunded names the earliest member with the largest plain margin; a candidate off its piece is review (I2, I4).
' Source: record:the-walk-in-vba
' Python: risk_engine.funding_direct:_Pass.best_failed
Private Sub BestFailed()
    Dim bestDraw As Double
    Dim bestMargin As Double
    Dim margin As Double
    Dim point As Double
    Dim pos As Double
    Dim pieceEnd As Double
    Dim limit As Double
    Dim turn As Double
    Dim prediction As Double
    Dim inside As Boolean
    Dim found As Boolean
    Dim index As Long
    Dim j As Long
    ' M was priced first (zero), so this reads the priced map and adds nothing to the trace.
    bestDraw = mMandatory
    bestMargin = MarginAt(mMandatory, WALK_KIND_ZERO)
    If mEnded Then Exit Sub
    mCandidateCount = 0
    mCandidateRoom = 16
    ReDim mCandidate(1 To mCandidateRoom)
    For j = 1 To mPieceCount
        pos = mPiecePos(j)
        pieceEnd = mPieceEnd(j)
        limit = pieceEnd + mNear
        point = EngineLegal_NextAbove(pos, found)
        CandidateOn point, found, pos, limit
        point = EngineLegal_AtOrBelow(limit, found)
        CandidateOn point, found, pos, limit
        index = EngineLegal_FirstAbove(pos)
        Do While index < EngineLegal.mCount()
            If Not (EngineLegal.mPoints(index + 1) <= limit) Then Exit Do
            AddCandidate EngineLegal.mPoints(index + 1)
            index = index + 1
        Loop
        If mPieceQ(j) < 0 Then
            turn = pos - mPieceS(j) / (2 * mPieceQ(j))
            If pos < turn And turn < pieceEnd Then
                point = EngineLegal_Next(turn, found)
                CandidateOn point, found, pos, limit
                point = EngineLegal_Below(turn, found)
                CandidateOn point, found, pos, limit
            End If
        End If
    Next j
    ' Each candidate inside a piece is checked against the piece, so a rule the schedules left out reaches review in an
    ' Unfunded pass too.
    For j = 1 To mPieceCount
        pos = mPiecePos(j)
        pieceEnd = mPieceEnd(j)
        index = 0
        Do While index < mCandidateCount
            If Not (mCandidate(index + 1) <= pos + mNear) Then Exit Do
            index = index + 1
        Loop
        Do While index < mCandidateCount
            If Not (mCandidate(index + 1) < pieceEnd - mNear) Then Exit Do
            point = mCandidate(index + 1)
            margin = MarginAt(point, WALK_KIND_BEST)
            If mEnded Then Exit Sub
            prediction = PredictAt(point, pos, pieceEnd, mPieceV(j), mPieceS(j), mPieceQ(j), inside)
            RepriceCheck margin, inside, prediction
            If mEnded Then Exit Sub
            index = index + 1
        Loop
    Next j
    For index = 1 To mCandidateCount
        margin = MarginAt(mCandidate(index), WALK_KIND_BEST)
        If mEnded Then Exit Sub
        If margin > bestMargin Then
            bestDraw = mCandidate(index)
            bestMargin = margin
        End If
    Next index
    Selected bestDraw, mMandatory, False
End Sub

' Keep a piece walked: its start, end and v, s, q.
' Rule: best failed weighs the pieces the walk met.
' Source: record:the-walk-in-vba
Private Sub KeepPiece(ByVal pos As Double, ByVal pieceEnd As Double, ByVal v As Double, ByVal s As Double, _
                      ByVal q As Double)
    If mPieceCount = mPieceRoom Then
        mPieceRoom = 2 * mPieceRoom
        ReDim Preserve mPiecePos(1 To mPieceRoom)
        ReDim Preserve mPieceEnd(1 To mPieceRoom)
        ReDim Preserve mPieceV(1 To mPieceRoom)
        ReDim Preserve mPieceS(1 To mPieceRoom)
        ReDim Preserve mPieceQ(1 To mPieceRoom)
    End If
    mPieceCount = mPieceCount + 1
    mPiecePos(mPieceCount) = pos
    mPieceEnd(mPieceCount) = pieceEnd
    mPieceV(mPieceCount) = v
    mPieceS(mPieceCount) = s
    mPieceQ(mPieceCount) = q
End Sub

' Walk the pass from M to capacity: each declared jump is held pending and judged when a request reaches its cents or
' its piece ends; past capacity every listed point is priced, and a paying one is review except capacity past a real
' jump at capacity, which funds; with none paying, best failed.
' Rule: zero first, then each piece's first paying legal request, then the listed points, then best failed (design 2.1).
' Source: record:the-walk-in-vba
' Python: risk_engine.funding_direct:_Pass.run
Private Sub WalkPass()
    Dim zero As Double
    Dim pos As Double
    Dim pieceEnd As Double
    Dim k As Long
    Dim point As Double
    Dim margin As Double
    zero = MarginAt(mMandatory, WALK_KIND_ZERO)
    If mEnded Then Exit Sub
    If Pays(zero) Then
        Selected mMandatory, mMandatory, True
        Exit Sub
    End If
    If mCapacity <= mMandatory Then
        Selected mMandatory, mMandatory, False
        Exit Sub
    End If
    pos = mMandatory
    LocalAt pos
    If mEnded Then Exit Sub
    Do
        pieceEnd = PyMin(pos + mHereDistance, mCapacity)
        If Not (pieceEnd > pos) Then
            ToReview WALK_RULE_NO_PROGRESS, WALK_DETAIL_NO_ADVANCE
            Exit Sub
        End If
        mCounters(WALK_COUNTER_PIECES) = mCounters(WALK_COUNTER_PIECES) + 1
        If mWindowOpen Then
            If mHereV < mPaying Then
                mCounters(WALK_COUNTER_BETWEEN_DOLLARS) = mCounters(WALK_COUNTER_BETWEEN_DOLLARS) + 1
            End If
        End If
        mWindowOpen = False
        mFollowing = False
        ' A jump at capacity counts too: the cent below it is a legal request inside the range.
        If pos + mHereDistance <= mCapacity Then
            If mHereJump Then
                mPending = True
                mPendingEnd = pieceEnd
                mPendingPos = pos
                mPendingV = mHereV
                mPendingS = mHereS
                mPendingQ = mHereQ
                mCounters(WALK_COUNTER_DECLARED_JUMPS) = mCounters(WALK_COUNTER_DECLARED_JUMPS) + 1
            End If
        End If
        KeepPiece pos, pieceEnd, mHereV, mHereS, mHereQ
        If FirstPaying(pos, pieceEnd, mHereV, mHereS, mHereQ) Then Exit Sub
        Settle
        If mEnded Then Exit Sub
        If pieceEnd >= mCapacity Then Exit Do
        pos = pieceEnd
        If Not mFollowing Then
            LocalAt pos
            If mEnded Then Exit Sub
        End If
    Loop
    For k = 1 To EngineLegal.mCount()
        point = EngineLegal.mPoints(k)
        margin = MarginAt(point, WALK_KIND_LISTED)
        If mEnded Then Exit Sub
        If Pays(margin) Then
            If point = mCapacity Then
                If mJumpAtCapacity Then
                    ' Past a real jump at capacity, capacity is the first paying request (no listed point below pays).
                    ConfirmPaying point
                    Exit Sub
                End If
            End If
            ToReview WALK_RULE_MISSED_KNOT, WALK_DETAIL_LISTED_PAYS
            Exit Sub
        End If
    Next k
    BestFailed
End Sub

' Walk one pass of the loaded year (or of the replay in table mode) from the forced distribution M to capacity, with
' the year's Roth access layers limits(1 To layers) as exhaustion points. Returns how it ended (0 selected, 1 review,
' 2 refused, 3 fault); the EngineWalk_ readers and EngineLegal's listed points give the rest. Owned brokerage is
' refused (NotPorted), and a capacity past 2^53 cents before anything is priced (DrawAboveCentLimit). EngineLegal's
' constants must be set first (EngineLegal_SetConstants).
' Rule: one pass of the funding walk, as Python walks it (design 2.1, I1 to I13).
' Source: record:the-walk-in-vba, record:legal-requests-and-the-selection-rule
' Python: risk_engine.funding_direct:walk
Public Function EngineWalk_Walk(ByVal convert As Boolean, ByRef limits() As Double, ByVal layers As Long) As Long
    Dim points() As Double
    Dim total As Long
    Dim k As Long
    mConvert = convert
    mEnded = False
    mEnd = WALK_END_FAULT
    mCode = 0
    mPiece = 0
    mDetail = 0
    mDraw = 0
    mLower = 0
    mFunded = False
    mWindowOpen = False
    mPending = False
    mFollowing = False
    mJumpAtCapacity = False
    mPieceCount = 0
    mPieceRoom = 16
    ReDim mPiecePos(1 To mPieceRoom)
    ReDim mPieceEnd(1 To mPieceRoom)
    ReDim mPieceV(1 To mPieceRoom)
    ReDim mPieceS(1 To mPieceRoom)
    ReDim mPieceQ(1 To mPieceRoom)
    For k = 1 To WALK_COUNTERS
        mCounters(k) = 0
    Next k
    mPricedCount = 0
    mPricedRoom = 16
    ReDim mPricedDraw(1 To mPricedRoom)
    ReDim mPricedMargin(1 To mPricedRoom)
    mTraceCount = 0
    mTraceRoom = 32
    ReDim mTraceDraw(1 To mTraceRoom)
    ReDim mTraceSide(1 To mTraceRoom)
    ReDim mTraceKind(1 To mTraceRoom)
    If Not mTable Then
        If EngineQuote.mF(QF_OWNED) <> 0 Then
            EndWithCode WALK_END_REFUSED, WALK_REFUSED_NOT_PORTED
            EngineWalk_Walk = mEnd
            Exit Function
        End If
    End If
    mMandatory = YearFact(QA_MANDATORY)
    mCapacity = YearFact(QA_CAPACITY)
    mPaying = YearFact(10)
    If EngineLegal_RefuseLarge(mCapacity) Then
        EndWithCode WALK_END_REFUSED, WALK_REFUSED_CENT_LIMIT
        EngineWalk_Walk = mEnd
        Exit Function
    End If
    EngineLegal_Reset mMandatory, mCapacity
    total = EngineLegal_Exhaustion(mMandatory, YearFact(QA_BROKER_LOW), YearFact(QA_BROKER_HIGH), _
                                   YearFact(QA_TRADITIONAL), YearFact(QA_TRADITIONAL_HIGH), mCapacity, _
                                   YearFact(QA_ROTH), limits, layers, points)
    For k = 1 To total
        EngineLegal_Add points(k)
    Next k
    mThreshold = EngineWalk_RepriceThreshold(EngineWalk_YearScale(mCapacity, YearFact(8), YearFact(9)), YearFact(11))
    mNear = mThreshold
    WalkPass
    EngineWalk_Walk = mEnd
End Function

' How the last pass ended: its review rule, refusal code or fault status; 0 when selected.
' Rule: the end record of a pass is read only through its procedures.
' Source: record:the-walk-in-vba
Public Function EngineWalk_Code() As Long
    EngineWalk_Code = mCode
End Function

' The piece count when the last pass went to review.
' Rule: a review names the piece (I4).
' Source: record:the-walk-in-vba
Public Function EngineWalk_ReviewPiece() As Long
    EngineWalk_ReviewPiece = mPiece
End Function

' The site that sent the last pass to review (1 to 9, export WALK_DETAILS).
' Rule: a review names where it was raised.
' Source: record:the-walk-in-vba
Public Function EngineWalk_ReviewDetail() As Long
    EngineWalk_ReviewDetail = mDetail
End Function

' The selection of the last pass: 1 the request, 2 the legal request below it; any other number is the module's
' fault.
' Rule: a selection names its draw and its lower request.
' Source: record:the-walk-in-vba
Public Function EngineWalk_Selection(ByVal which As Long) As Double
    If which = 1 Then
        EngineWalk_Selection = mDraw
    ElseIf which = 2 Then
        EngineWalk_Selection = mLower
    Else
        WalkFault "no such part of a selection."
    End If
End Function

' Whether the last pass's request pays.
' Rule: a selection names its status.
' Source: record:the-walk-in-vba
Public Function EngineWalk_Funded() As Boolean
    EngineWalk_Funded = mFunded
End Function

' Counter k (1 to 15) of the last pass, in the order of funding_direct.Counters.
' Rule: the counters equal Python's field by field (W2).
' Source: record:the-walk-in-vba
Public Function EngineWalk_Counter(ByVal k As Long) As Long
    If k < 1 Or k > WALK_COUNTERS Then WalkFault "no such counter."
    EngineWalk_Counter = mCounters(k)
End Function

' The length of the last pass's trace.
' Rule: the trace equals Python's step by step (W2).
' Source: record:the-walk-in-vba
Public Function EngineWalk_TraceCount() As Long
    EngineWalk_TraceCount = mTraceCount
End Function

' Step k of the last pass's trace: part 1 the draw as passed, 2 the side, 3 the kind.
' Rule: the trace equals Python's step by step (W2).
' Source: record:the-walk-in-vba
Public Function EngineWalk_Trace(ByVal k As Long, ByVal part As Long) As Double
    If k < 1 Or k > mTraceCount Then WalkFault "no such step of the trace."
    If part = 1 Then
        EngineWalk_Trace = mTraceDraw(k)
    ElseIf part = 2 Then
        EngineWalk_Trace = CDbl(mTraceSide(k))
    ElseIf part = 3 Then
        EngineWalk_Trace = CDbl(mTraceKind(k))
    Else
        WalkFault "no such part of a step."
    End If
End Function

' Whether the pass that ended in review made a conversion.
' Rule: report the conversion choice of the pass that stopped in review.
' Source: record:the-walk-in-vba
Public Function EngineWalk_ReviewConvert() As Boolean
    If mEnd <> WALK_END_REVIEW Then Err.Raise ENGINE_ERROR, "EngineWalk", "No reviewing pass."
    EngineWalk_ReviewConvert = mConvert
End Function

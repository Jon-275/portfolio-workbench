Attribute VB_Name = "EngineFunding"
Option Explicit

' The passes and the settlement of one funding year (unit K-5d, design K-5 section 1, item 3), a port of
' funding.solve_funding_counted, _check_inputs, _settle, _legal and _posted: the input check first, the pass with
' the year's conversion, the pass without it only when the first pays nothing, a conversion was asked and the year is
' not exact (I9); a review, refusal or fault of a pass ends the year with no retry; then the settlement of the last
' pass (R6: the posted cash equals the plain quote at the selected request, and the status is the paying rule applied
' to its margin; R2: every exhaustion point is listed and the request is legal), the allowance counter, and the
' posting (a request equal to M is posted as 0 and quoted again there). No sheet, no file, no text.
'
' A year runs in steps: EngineFunding_Check on the facts vector before it is loaded, EngineFunding_Begin after
' EngineQuote_Load, EngineFunding_NextPass while it answers True (the harness writes each pass from EngineWalk's
' readers between them), then EngineFunding_Settle. EngineFunding_Solve runs the steps for the year loop. The
' EngineFunding_ readers give how the year ended, its code, the passes run, and when posted its status, request,
' lower request and convert flag; EngineQuote_Out holds the posted quote.

' The year's facts that are not finite or not valid (funding._check_inputs).
Private Const FUNDING_INPUTS As Long = 20729
' The settlement does not match the walk (R6), or the quote at the selected request does not price.
Private Const FUNDING_SETTLEMENT As Long = 20730
' An exhaustion point of the year the pass did not list (funding._legal).
Private Const FUNDING_NOT_LISTED As Long = 20731
' A selected request that is not a legal request (R2).
Private Const FUNDING_NOT_LEGAL As Long = 20732
' How a year ends: posted, or the end of the pass that ended it (EngineWalk_Walk: review, refused, fault).
Private Const FUNDING_END_POSTED As Long = 0
Private Const FUNDING_END_FAULT As Long = 3
' How a pass ends (EngineWalk_Walk).
Private Const WALK_END_SELECTED As Long = 0
' The counter the settlement moves: a request that pays inside the allowance (funding_direct.Counters, 12).
Private Const ALLOWANCE_COUNTER As Long = 12
' The cash fields of the plain quote (QO_ 1 to 6: margin, pre-tax margin, tax, credit, MAGI, AGI), which R6
' compares.
Private Const CASH_FIELDS As Long = 6

' A checked standalone result can be read but cannot authorize an annual post.
Private Const SETTLEMENT_NONE As Long = 0
Private Const SETTLEMENT_CHECKED As Long = 1
Private Const SETTLEMENT_ANNUAL As Long = 2

Private mSettlement As Long
Private mCanSettle As Boolean
Private mKind As Long
Private mSelectedDraw As Double
Private mEarlier(1 To 15) As Long
Private mLast(1 To 15) As Long
Private mExact As Boolean
Private mLimits() As Double
Private mLayers As Long
Private mEnd As Long
Private mCode As Long
Private mPasses As Long
Private mConvert As Boolean
Private mFunded As Boolean
Private mRequested As Double
Private mLower As Double
Private mLargest As Double

' Stop with a fault of the year; the end record reads the fault and its code before the error is raised.
' Rule: a year that cannot be settled ends as a fault with its own number, never as an answer.
' Source: record:the-walk-in-vba
Private Sub Fault(ByVal code As Long, ByVal reason As String)
    EngineFunding_ClearDetail
    mEnd = FUNDING_END_FAULT
    mCode = code
    Err.Raise code, "EngineFunding", reason
End Sub

' The largest finite double, built once from exact steps; it makes no infinity, so Excel raises no overflow for it.
' In Python: sys.float_info.max
' Rule: a number is finite when it lies within the largest double (Python's math.isfinite).
' Source: record:vba-port-rules
Private Sub SetLargest()
    Dim k As Long
    Dim unit As Double
    mLargest = 1
    For k = 1 To 1023
        mLargest = mLargest * 2
    Next k
    unit = 1
    For k = 1 To 52
        unit = unit / 2
    Next k
    mLargest = mLargest * (2 - unit)
End Sub

' Whether x is finite: NaN and both infinities lie outside the largest double.
' Rule: a number is finite when it lies within the largest double (Python's math.isfinite).
' Source: record:vba-port-rules
Private Function Finite(ByVal x As Double) As Boolean
    If mLargest = 0 Then SetLargest
    Finite = (Abs(x) <= mLargest)
End Function

' Whether x is finite and not below 0.
' In Python: funding._check_inputs
' Rule: an amount that cannot be negative is refused when it is, or when it is not finite.
' Source: record:the-walk-in-vba
Private Function NonNegative(ByVal x As Double) As Boolean
    If mLargest = 0 Then SetLargest
    NonNegative = (x >= 0 And x <= mLargest)
End Function

' Check a year's facts vector values(1 To QF_TOTAL) before it is loaded; returns 0 when the facts are valid and the
' fault FUNDING_INPUTS when they are not: an amount that cannot be negative is negative or not finite, a cash or tax
' fact is not finite, the forced distribution passes the traditional account, Treasury interest is more than all
' interest, or the draw order is not 1 or 2. The capacity, which the load derives, is checked by EngineFunding_Begin.
' Rule: funding refuses facts that are not finite or not valid before any pass (funding._check_inputs).
' Source: record:the-walk-in-vba
' Python: risk_engine.funding:_check_inputs
Public Function EngineFunding_Check(ByRef values() As Double) As Long
    Dim valid As Boolean
    EngineFunding_ClearDetail
    If LBound(values) <> 1 Or UBound(values) < QF_TOTAL Then GoTo Checked
    valid = NonNegative(values(QF_TAXABLE_AVAILABLE)) And NonNegative(values(QF_TRADITIONAL_AVAILABLE)) _
            And NonNegative(values(QF_ROTH_AVAILABLE)) And NonNegative(values(QF_MANDATORY)) And NonNegative(values(QF_HEADROOM)) _
            And NonNegative(values(QF_OPENING_TRADITIONAL)) And NonNegative(values(QF_BASIS_RATIO)) _
            And NonNegative(values(QF_REQUESTED_CONVERSION)) And NonNegative(values(QF_ACA_ACTUAL)) _
            And NonNegative(values(QF_ACA_BENCHMARK)) And NonNegative(values(QF_ACA_FPL)) _
            And NonNegative(values(QF_SOCIAL_SECURITY)) And NonNegative(values(QF_QUALIFIED_DIVIDENDS)) _
            And NonNegative(values(QF_OPENING_FEDERAL_LOSS)) And NonNegative(values(QF_OPENING_CA_LOSS)) _
            And NonNegative(values(QF_STATE_EXEMPT_INTEREST))
    If valid Then
        valid = Finite(values(QF_CASH_INCOME)) And Finite(values(QF_REQUIRED_SPENDING)) _
                And Finite(values(QF_HSA_PAID)) And Finite(values(QF_OPENING_TAX_PAYABLE)) _
                And Finite(values(QF_ORDINARY_INCOME)) And Finite(values(QF_INVESTMENT_INTEREST)) _
                And Finite(values(QF_TAX_EXEMPT_INTEREST)) And Finite(values(QF_HSA_CONTRIBUTION)) _
                And Finite(values(QF_PAYROLL_TAX)) And Finite(values(QF_SDI))
    End If
    If valid Then
        valid = (values(QF_MANDATORY) <= values(QF_TRADITIONAL_AVAILABLE)) _
                And (values(QF_ORDER) = 1 Or values(QF_ORDER) = 2) _
                And (values(QF_STATE_EXEMPT_INTEREST) = 0 Or values(QF_STATE_EXEMPT_INTEREST) <= values(QF_INVESTMENT_INTEREST))
    End If
Checked:
    mEnd = FUNDING_END_POSTED
    mCode = 0
    mPasses = 0
    If valid Then
        EngineFunding_Check = 0
    Else
        mEnd = FUNDING_END_FAULT
        mCode = FUNDING_INPUTS
        EngineFunding_Check = FUNDING_INPUTS
    End If
End Function

' Begin the year EngineQuote_Load loaded: its exact flag (a conversion comparison) and its Roth access layers
' limits(1 To layers). Returns 0, or FUNDING_INPUTS when the derived capacity is not finite; the year then ends as a
' fault before any pass.
' Rule: funding refuses facts that are not finite or not valid before any pass (funding._check_inputs).
' Source: record:the-walk-in-vba
' Python: risk_engine.funding:solve_funding_counted
Public Function EngineFunding_Begin(ByVal exact As Boolean, ByRef limits() As Double, ByVal layers As Long) As Long
    Dim k As Long
    EngineFunding_ClearDetail
    For k = 1 To 15
        mEarlier(k) = 0
    Next k
    mExact = exact
    mEnd = FUNDING_END_POSTED
    mCode = 0
    mPasses = 0
    mConvert = False
    mFunded = False
    mRequested = 0
    mLower = 0
    If layers < 0 Or layers > LEGAL_LAYER_LIMIT Then
        mCode = FUNDING_INPUTS
    ElseIf layers > 0 Then
        If LBound(limits) <> 1 Or UBound(limits) < layers Then mCode = FUNDING_INPUTS
    End If
    If mCode = 0 Then
        If Not Finite(EngineQuote_Allocation(QA_CAPACITY)) Then mCode = FUNDING_INPUTS
    End If
    If mCode <> 0 Then
        mEnd = FUNDING_END_FAULT
        EngineFunding_Begin = mCode
        Exit Function
    End If
    mLayers = layers
    ReDim mLimits(1 To layers + 1)
    For k = 1 To layers
        mLimits(k) = limits(k)
    Next k
End Function

' Walk the year's next pass when the pass rule asks for one; returns False when it does not. The first pass walks
' with the year's conversion; the second, without it, only when the first selected a request that pays nothing, it
' converted and the year is not exact. A pass that does not select ends the year as that pass ended (no retry).
' Rule: one conversion pass, then the plain pass only when the conversion pays nothing and the year is not exact (I9).
' Source: record:the-walk-in-vba
' Python: risk_engine.funding:solve_funding_counted
Public Function EngineFunding_NextPass() As Boolean
    Dim ended As Long
    Dim j As Long
    EngineFunding_NextPass = False
    If Not EngineFunding_PassDue() Then Exit Function
    EngineFunding_ClearDetail
    If mPasses = 0 Then
        mConvert = EngineQuote_Conversion()
    Else
        For j = 1 To 15
            mEarlier(j) = EngineWalk.mCounters(j)
        Next j
        mConvert = False
    End If
    mPasses = mPasses + 1
    ended = EngineWalk_Walk(mConvert, mLimits, mLayers)
    If ended <> WALK_END_SELECTED Then
        mEnd = ended
        mCode = EngineWalk_Code()
    Else
        mCanSettle = Not EngineFunding_PassDue()
    End If
    EngineFunding_NextPass = True
End Function

' Whether the pass rule asks for another pass now: the first, while the year has not ended; the second only when the
' first selected a request that pays nothing, it converted and the year is not exact.
' Rule: one conversion pass, then the plain pass only when the conversion pays nothing and the year is not exact (I9).
' Source: record:the-walk-in-vba
' Python: risk_engine.funding:solve_funding_counted
Public Function EngineFunding_PassDue() As Boolean
    EngineFunding_PassDue = False
    If mEnd <> FUNDING_END_POSTED Then Exit Function
    If mPasses = 0 Then
        EngineFunding_PassDue = True
    ElseIf mPasses = 1 Then
        If Not EngineWalk_Funded() And mConvert And Not mExact Then EngineFunding_PassDue = True
    End If
End Function

' Price the request with the plain quote; a request it cannot price is the settlement's fault.
' Rule: the settlement prices only requests the walk priced.
' Source: record:the-walk-in-vba
' Python: risk_engine.quote:quote
Private Sub QuoteAt(ByVal draw As Double)
    If EngineQuote_Plain(draw, mConvert) <> QS_PRICED Then
        Fault FUNDING_SETTLEMENT, "The settlement cannot price the request the walk selected."
    End If
End Sub

' Settle the last pass, when it selected a request, and post the year. R6: the cash fields of the quote at the
' selected request equal those of a second quote there, field by field, and its margin's paying rule is the pass's
' status. R2: every exhaustion point of the year is listed and the request is the legal request at or above itself.
' A request that pays inside the allowance moves the pass's allowance counter. A request equal to M is posted as 0
' and quoted again there, unless it already equals 0 (an M of -0.0 keeps the -0.0 the walk selected, since Python
' posts the quote's own draw and quotes again only a draw that changed); a lower request equal to M is posted as 0.
' EngineQuote_Out then holds the posted quote.
' Rule: the posted cash equals the plain quote that selected it, the request is legal, and the status is the paying
' rule applied to the posted margin (I7, R2, R6).
' Source: record:the-walk-in-vba, record:legal-requests-and-the-selection-rule
' Python: risk_engine.funding:_settle
Public Sub EngineFunding_Settle()
    Dim cash(1 To CASH_FIELDS) As Double
    Dim points() As Double
    Dim total As Long
    Dim k As Long
    Dim j As Long
    Dim listed As Boolean
    Dim found As Boolean
    Dim request As Double
    Dim mandatory As Double
    Dim kind As Long
    If mSettlement <> SETTLEMENT_NONE Then Fault FUNDING_SETTLEMENT, "Already settled."
    If EngineFunding_PassDue() Then Fault FUNDING_SETTLEMENT, "Another pass is due."
    If mEnd <> FUNDING_END_POSTED Or mPasses = 0 Then Exit Sub
    If Not mCanSettle Then Fault FUNDING_SETTLEMENT, "No pending settlement."
    EngineFunding_ClearDetail
    request = EngineWalk_Selection(1)
    QuoteAt request
    For k = 1 To CASH_FIELDS
        cash(k) = EngineQuote.mOut(k)
    Next k
    QuoteAt request
    For k = 1 To CASH_FIELDS
        If EngineQuote.mOut(k) <> cash(k) Then Fault FUNDING_SETTLEMENT, "The settlement does not match the funding walk."
    Next k
    mFunded = (EngineQuote.mOut(QO_MARGIN) >= EngineQuote.mF(QF_PAYING))
    If mFunded <> EngineWalk_Funded() Then Fault FUNDING_SETTLEMENT, "The settlement does not match the funding walk."
    mandatory = EngineQuote_Allocation(QA_MANDATORY)
    total = EngineLegal_Exhaustion(mandatory, EngineQuote_Allocation(QA_BROKER_LOW), _
                                   EngineQuote_Allocation(QA_BROKER_HIGH), EngineQuote_Allocation(QA_TRADITIONAL), _
                                   EngineQuote_Allocation(QA_TRADITIONAL_HIGH), EngineQuote_Allocation(QA_CAPACITY), _
                                   EngineQuote_Allocation(QA_ROTH), mLimits, mLayers, points)
    For k = 1 To total
        listed = False
        For j = 1 To EngineLegal.mCount
            If EngineLegal.mPoints(j) = points(k) Then listed = True
        Next j
        If Not listed Then Fault FUNDING_NOT_LISTED, "The funding walk did not list every exhaustion point of the year."
    Next k
    If EngineLegal_Next(request, found) <> request Or Not found Then
        Fault FUNDING_NOT_LEGAL, "The selected request is not a legal request."
    End If
    kind = LegalKindOf(request, mandatory, points, total)
    If mFunded And EngineQuote.mOut(QO_MARGIN) < 0 Then EngineWalk_CountAllowance
    mLower = EngineWalk_Selection(2)
    If mLower = mandatory Then mLower = 0
    mRequested = request
    If request = mandatory Then
        If request <> 0 Then
            mRequested = 0
            QuoteAt mRequested
        End If
    End If
    For k = 1 To 15
        mLast(k) = EngineWalk.mCounters(k)
    Next k
    mSelectedDraw = request
    mKind = kind
    mSettlement = SETTLEMENT_CHECKED
End Sub

' Solve the year EngineQuote_Load loaded: the passes, then the settlement. Returns how the year ended (0 posted, 1
' review, 2 refused, 3 fault). The facts vector must have passed EngineFunding_Check before it was loaded.
' Rule: a year's request is the first paying legal request of its last pass, or its best failed, posted (I9, I7).
' Source: record:the-walk-in-vba
' Python: risk_engine.funding:solve_funding_counted
Public Function EngineFunding_Solve(ByVal exact As Boolean, ByRef limits() As Double, ByVal layers As Long) As Long
    If EngineFunding_Begin(exact, limits, layers) = 0 Then
        Do While EngineFunding_NextPass()
        Loop
        EngineFunding_Settle
    End If
    EngineFunding_Solve = mEnd
End Function

' How the year ended: 0 posted, else as its last pass ended (1 review, 2 refused, 3 fault).
' Rule: the end record of a year is read only through its procedures.
' Source: record:the-walk-in-vba
Public Function EngineFunding_End() As Long
    EngineFunding_End = mEnd
End Function

' The year's code: 0 when posted, else the review rule, refusal or fault of the pass or check that ended it.
' Rule: the end record of a year is read only through its procedures.
' Source: record:the-walk-in-vba
Public Function EngineFunding_Code() As Long
    EngineFunding_Code = mCode
End Function

' How many passes the year walked (0 to 2).
' Rule: the end record of a year is read only through its procedures.
' Source: record:the-walk-in-vba
Public Function EngineFunding_Passes() As Long
    EngineFunding_Passes = mPasses
End Function

' Use only the open year's facts and access limits to authorize an annual post.
' Rule: an independent solve can supply checked detail but cannot restore a retired selection.
' Source: record:the-walk-in-vba
Public Function EngineFunding_SelectAnnual() As Long
    Dim limits(1 To ACCESS_LAYER_COUNT) As Double
    Dim j As Long
    If EngineYear_Load() <> 0 Then
        EngineFunding_SelectAnnual = mEnd
        Exit Function
    End If
    For j = 1 To ACCESS_LAYER_COUNT
        limits(j) = EngineYear.mAccess(j)
    Next j
    EngineFunding_SelectAnnual = EngineFunding_Solve(False, limits, ACCESS_LAYER_COUNT)
    If mEnd = FUNDING_END_POSTED And mSettlement = SETTLEMENT_CHECKED Then mSettlement = SETTLEMENT_ANNUAL
End Function

' A standalone quote can replace the outputs that annual posting reads.
' Rule: preserve checked funding detail, but revoke permission to post before any quote can fail.
' Source: record:the-walk-in-vba
Public Sub EngineFunding_RevokeAnnual()
    If mSettlement = SETTLEMENT_ANNUAL Then mSettlement = SETTLEMENT_CHECKED
End Sub

' Reprice only the selected year's posted request, preserving its sign and conversion mode.
' Rule: only a successful replay from an authorized settlement can retain posting permission.
' Source: record:the-walk-in-vba
Public Function EngineFunding_RepriceAnnual() As Long
    Dim original(1 To QO_TOTAL) As Double
    Dim k As Long
    If mSettlement <> SETTLEMENT_ANNUAL Then Fault FUNDING_SETTLEMENT, "No annual selection to reprice."
    mSettlement = SETTLEMENT_CHECKED
    If Not EngineQuote_Pure() Then Fault FUNDING_SETTLEMENT, "Annual quote inputs changed."
    For k = 1 To QO_TOTAL
        original(k) = EngineQuote.mOut(k)
    Next k
    EngineFunding_RepriceAnnual = EngineQuote_Plain(mRequested, mConvert)
    If EngineFunding_RepriceAnnual <> QS_PRICED Then Exit Function
    If Not EngineQuote_Pure() Then Fault FUNDING_SETTLEMENT, "Annual repricing changed inputs."
    For k = 1 To QO_TOTAL
        If original(k) <> EngineQuote.mOut(k) Then Fault FUNDING_SETTLEMENT, "Annual repricing changed the quote."
    Next k
    mSettlement = SETTLEMENT_ANNUAL
End Function

' Report whether the annual selection still owns the current settlement.
' Rule: replacing a quote or starting any new solve revokes annual posting authority.
' Source: record:the-walk-in-vba
Public Function EngineFunding_AnnualSelected() As Boolean
    EngineFunding_AnnualSelected = (mSettlement = SETTLEMENT_ANNUAL)
End Function

' Whether the posted request pays (Funded).
' Rule: the end record of a year is read only through its procedures.
' Source: record:the-walk-in-vba
Public Function EngineFunding_Funded() As Boolean
    If mSettlement = SETTLEMENT_NONE Then Fault FUNDING_SETTLEMENT, "No settled funding detail."
    EngineFunding_Funded = mFunded
End Function

' The posted request: 1 the request, 2 the legal request below it; any other number is the module's fault.
' Rule: the end record of a year is read only through its procedures.
' Source: record:the-walk-in-vba
Public Function EngineFunding_Posted(ByVal which As Long) As Double
    If mSettlement = SETTLEMENT_NONE Then Fault FUNDING_SETTLEMENT, "No settled funding detail."
    If which = 1 Then
        EngineFunding_Posted = mRequested
    ElseIf which = 2 Then
        EngineFunding_Posted = mLower
    Else
        Fault FUNDING_SETTLEMENT, "No such part of a posted request."
    End If
End Function

' Whether the year's last pass converted.
' Rule: the end record of a year is read only through its procedures.
' Source: record:the-walk-in-vba
Public Function EngineFunding_Convert() As Boolean
    EngineFunding_Convert = mConvert
End Function

' Forget the last settlement and what it selected.
' Rule: only a completed settlement can supply the selected request and its counter history.
' Source: record:the-walk-in-vba
Public Sub EngineFunding_ClearDetail()
    mCanSettle = False
    mSettlement = SETTLEMENT_NONE
    mKind = 0
End Sub

' The code of what kind of request the year selected.
' Rule: positive mandatory draw precedes whole dollars, then exhaustion, then another listed point.
' Owned accounts have no scalar VBA funding route. Never invent a fallback code.
' Source: record:legal-requests-and-the-selection-rule
' Python: risk_engine.funding:legal_kind
Private Function LegalKindOf(ByVal request As Double, ByVal mandatory As Double, _
                              ByRef points() As Double, ByVal total As Long) As Long
    Dim j As Long
    If mandatory > 0 And request = mandatory Then
        LegalKindOf = 1
    ElseIf request = Int(request) Then
        LegalKindOf = 2
    Else
        For j = 1 To total
            If request = points(j) Then
                LegalKindOf = 3
                Exit Function
            End If
        Next j
        For j = 1 To EngineLegal.mCount
            If request = EngineLegal.mPoints(j) Then
                LegalKindOf = 4
                Exit Function
            End If
        Next j
        Fault FUNDING_NOT_LEGAL, "Unclassified funding request."
    End If
End Function

' The code of what kind of request the settled year selected.
' Rule: name the selected draw before the mandatory distribution is posted as zero.
' Source: record:legal-requests-and-the-selection-rule
' Python: risk_engine.funding:legal_kind
Public Function EngineFunding_LegalKind() As Long
    If mSettlement = SETTLEMENT_NONE Then Fault FUNDING_SETTLEMENT, "No settled funding detail."
    EngineFunding_LegalKind = mKind
End Function

' Copy the 15 counters of the year into row k of the funding detail: all passes from column 15, the last pass from 30.
' Rule: the counters exist only after a settlement.
' Source: record:the-walk-in-vba
Public Sub EngineFunding_CopyCounters(ByVal k As Long, ByRef detail() As Double)
    Dim j As Long
    If mSettlement = SETTLEMENT_NONE Then Fault FUNDING_SETTLEMENT, "No such funding counter."
    For j = 1 To 15
        detail(k, 14 + j) = mLast(j) + mEarlier(j)
        detail(k, 29 + j) = mLast(j)
    Next j
End Sub

' One of the 15 search counters of the settled year.
' Rule: the first pass contributes to totals only when the year needed a second pass.
' Source: record:the-walk-in-vba
Public Function EngineFunding_Counter(ByVal j As Long, ByVal allPasses As Boolean) As Long
    If mSettlement = SETTLEMENT_NONE Or j < 1 Or j > 15 Then Fault FUNDING_SETTLEMENT, "No such funding counter."
    EngineFunding_Counter = mLast(j)
    If allPasses Then EngineFunding_Counter = mLast(j) + mEarlier(j)
End Function

' The draw the search selected for the settled year.
' Rule: keep the selected draw independent of the request that was actually posted.
' Source: record:the-walk-in-vba
Public Function EngineFunding_Selected() As Double
    If mSettlement = SETTLEMENT_NONE Then Fault FUNDING_SETTLEMENT, "No selected draw."
    EngineFunding_Selected = mSelectedDraw
End Function

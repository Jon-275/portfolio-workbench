Attribute VB_Name = "EngineQuote"
Option Explicit

' The quote of one year for a total draw: the account split, federal tax, payroll, the premium
' credit and the state tax, as one plain price (EngineQuote_Plain) or as the piece of the cash
' margin near the draw (EngineQuote_Local).
' Python: tools/risk_engine/quote.py (quote, quote_cash, pooled_sale), allocation.py
' (allocation_facts, plain_draws, schedules, local_draws, split_knots, knot_ahead), tax.py
' (YearTax._candidate, premium_credit, _Brackets.tax, _closing_loss) and quote_local.py
' (local_quote, _federal, _premium_credit, _from_knot). The state tax is EngineState's.
'
' The year's facts arrive as one vector (EngineQuote_Load): the fixed places QF_ below, in the
' order of tests/engine_quote_fixture.QUOTE_FACT_FIELDS, then the ordinary and gains charts,
' then the state schedules. A quote reads only these facts and the request, and writes only
' its own results, so two calls give the same bits (invariant I6).
'
' A quote returns a status and raises nothing for a request it refuses: QS_PRICED, or the
' code of the first reason Python raises. Owned brokerage and the Missouri at-par quote need
' review (design 9.1): the plain quote refuses owned brokerage (QS_REVIEW_OWNED) as Python does
' a draw that is not an exact decimal, and the local quote refuses both as Python does.
' QS_NOT_PORTED marks a quote no workbook input reaches (the Kansas candidate, the dated
' California credit): VBA refuses what Python prices there, and each is counted and named.

' The fixed places of the facts vector (tests/engine_quote_fixture.QUOTE_FACT_FIELDS).
Public Const QF_STATE_KIND As Long = 1
Public Const QF_OWNED As Long = 2
Public Const QF_MISSOURI_AT_PAR As Long = 3
Public Const QF_FEDERAL_DEDUCTION As Long = 4
Public Const QF_LOSS_LIMIT As Long = 5
Public Const QF_SS_LOW As Long = 6
Public Const QF_SS_HIGH As Long = 7
Public Const QF_SS_LOW_RATE As Long = 8
Public Const QF_SS_HIGH_RATE As Long = 9
Public Const QF_NIIT_RATE As Long = 10
Public Const QF_NIIT_THRESHOLD As Long = 11
Public Const QF_AMT_EXEMPTION As Long = 12
Public Const QF_AMT_PHASEOUT As Long = 13
Public Const QF_AMT_PHASEOUT_RATE As Long = 14
Public Const QF_AMT_THRESHOLD As Long = 15
Public Const QF_AMT_RATE As Long = 16
Public Const QF_AMT_UPPER_RATE As Long = 17
Public Const QF_ACA_1_START As Long = 18
Public Const QF_ACA_1_END As Long = 19
Public Const QF_ACA_1_LOW As Long = 20
Public Const QF_ACA_1_HIGH As Long = 21
Public Const QF_ACA_2_START As Long = 22
Public Const QF_ACA_2_END As Long = 23
Public Const QF_ACA_2_LOW As Long = 24
Public Const QF_ACA_2_HIGH As Long = 25
Public Const QF_ACA_3_START As Long = 26
Public Const QF_ACA_3_END As Long = 27
Public Const QF_ACA_3_LOW As Long = 28
Public Const QF_ACA_3_HIGH As Long = 29
Public Const QF_ACA_4_START As Long = 30
Public Const QF_ACA_4_END As Long = 31
Public Const QF_ACA_4_LOW As Long = 32
Public Const QF_ACA_4_HIGH As Long = 33
Public Const QF_ACA_5_START As Long = 34
Public Const QF_ACA_5_END As Long = 35
Public Const QF_ACA_5_LOW As Long = 36
Public Const QF_ACA_5_HIGH As Long = 37
Public Const QF_ACA_6_START As Long = 38
Public Const QF_ACA_6_END As Long = 39
Public Const QF_ACA_6_LOW As Long = 40
Public Const QF_ACA_6_HIGH As Long = 41
Public Const QF_ORDINARY_INCOME As Long = 42
Public Const QF_QUALIFIED_DIVIDENDS As Long = 43
Public Const QF_INVESTMENT_INTEREST As Long = 44
Public Const QF_TAX_EXEMPT_INTEREST As Long = 45
Public Const QF_SOCIAL_SECURITY As Long = 46
Public Const QF_HSA_CONTRIBUTION As Long = 47
Public Const QF_PAYROLL_TAX As Long = 48
Public Const QF_SDI As Long = 49
Public Const QF_OPENING_FEDERAL_LOSS As Long = 50
Public Const QF_OPENING_CA_LOSS As Long = 51
Public Const QF_HAS_HOUSEHOLD As Long = 52
Public Const QF_HH_PRIMARY_BENEFIT_SHARE As Long = 53
Public Const QF_HH_PRIMARY_WAGES As Long = 54
Public Const QF_HH_PRIMARY_DEFERRAL As Long = 55
Public Const QF_HH_PRIMARY_HSA As Long = 56
Public Const QF_HH_OTHER_INCOME As Long = 57
Public Const QF_HH_ACCOUNT_OWNER As Long = 58
Public Const QF_HH_ACTUAL As Long = 59
Public Const QF_HH_BENCHMARK As Long = 60
Public Const QF_HH_FPL As Long = 61
Public Const QF_CASH_INCOME As Long = 62
Public Const QF_REQUIRED_SPENDING As Long = 63
Public Const QF_HSA_PAID As Long = 64
Public Const QF_OPENING_TAX_PAYABLE As Long = 65
Public Const QF_TAXABLE_AVAILABLE As Long = 66
Public Const QF_TRADITIONAL_AVAILABLE As Long = 67
Public Const QF_ROTH_AVAILABLE As Long = 68
Public Const QF_MANDATORY As Long = 69
Public Const QF_HEADROOM As Long = 70
Public Const QF_OPENING_TRADITIONAL As Long = 71
Public Const QF_BASIS_RATIO As Long = 72
Public Const QF_REQUESTED_CONVERSION As Long = 73
Public Const QF_ORDER As Long = 74
Public Const QF_CONVERSION_ALLOWED As Long = 75
Public Const QF_ACA_ACTUAL As Long = 76
Public Const QF_ACA_BENCHMARK As Long = 77
Public Const QF_ACA_FPL As Long = 78
Public Const QF_HAS_OPENING_BASIS As Long = 79
Public Const QF_OPENING_BROKERAGE_BASIS As Long = 80
Public Const QF_CA_DEDUCTION As Long = 81
Public Const QF_CA_SURTAX_THRESHOLD As Long = 82
Public Const QF_CA_SURTAX_RATE As Long = 83
Public Const QF_CA_CREDIT As Long = 84
Public Const QF_CA_CREDIT_COUNT As Long = 85
Public Const QF_CA_CREDIT_THRESHOLD As Long = 86
Public Const QF_CA_CREDIT_REDUCTION As Long = 87
Public Const QF_CA_CREDIT_STEP As Long = 88
Public Const QF_CA_HAS_SDI_RATE As Long = 89
Public Const QF_CA_POLICY_V1 As Long = 90
Public Const QF_CA_STEPS_REVIEW As Long = 91
Public Const QF_STATE_YEAR As Long = 92
Public Const QF_STATE_FIRST_YEAR As Long = 93
Public Const QF_STATE_JOINT As Long = 94
Public Const QF_STATE_PRIMARY_AGE As Long = 95
Public Const QF_STATE_SPOUSE_AGE As Long = 96
Public Const QF_STATE_TAX_INDEX As Long = 97
Public Const QF_STATE_INFLATION As Long = 98
Public Const QF_STATE_FEDERAL_DEDUCTION As Long = 99
Public Const QF_KS_DEDUCTION As Long = 100
Public Const QF_KS_EXEMPTION As Long = 101
Public Const QF_OR_DEDUCTION As Long = 102
Public Const QF_MO_PENSION_CAP As Long = 103
Public Const QF_MO_PENSION_LIMIT As Long = 104
Public Const QF_MO_DEDUCTION_CAP As Long = 105
Public Const QF_BIG As Long = 106
Public Const QF_T0 As Long = 107
Public Const QF_JUMP As Long = 108
Public Const QF_NEAR As Long = 109
Public Const QF_REPRICE As Long = 110
Public Const QF_REPRICE_ULPS As Long = 111
Public Const QF_PAYING As Long = 112
Public Const QF_SENIOR_PEOPLE As Long = 113
Public Const QF_SENIOR_AMOUNT As Long = 114
Public Const QF_SENIOR_PHASEOUT_RATE As Long = 115
Public Const QF_SENIOR_PHASEOUT_START As Long = 116
Public Const QF_STATE_EXEMPT_INTEREST As Long = 117
Public Const QF_TOTAL As Long = 117
' The allocation facts the funding walk reads (EngineQuote_Allocation, unit K-5b, design section 0 item 2), in the
' order EngineLegal_Exhaustion takes them: M, broker low, broker high, traditional, traditional high, capacity, Roth.
Public Const QA_MANDATORY As Long = 1
Public Const QA_BROKER_LOW As Long = 2
Public Const QA_BROKER_HIGH As Long = 3
Public Const QA_TRADITIONAL As Long = 4
Public Const QA_TRADITIONAL_HIGH As Long = 5
Public Const QA_CAPACITY As Long = 6
Public Const QA_ROTH As Long = 7
' The rule codes: the 1-based place of each name in schedule_rules.RULES.
Public Const RULE_BROKERAGE_DRAW As Long = 1
Public Const RULE_TRADITIONAL_DRAW As Long = 2
Public Const RULE_ROTH_DRAW As Long = 3
Public Const RULE_CONVERSION_BALANCE_CAP As Long = 4
Public Const RULE_CONVERSION_REQUEST_CAP As Long = 5
Public Const RULE_CONVERSION_HEADROOM_CAP As Long = 6
Public Const RULE_FEDERAL_LOSS_LIMIT As Long = 7
Public Const RULE_GAIN_SIGN As Long = 8
Public Const RULE_SOCIAL_SECURITY_LOW As Long = 9
Public Const RULE_SOCIAL_SECURITY_PLATEAU As Long = 10
Public Const RULE_SOCIAL_SECURITY_HIGH As Long = 11
Public Const RULE_SOCIAL_SECURITY_CAP As Long = 12
Public Const RULE_FEDERAL_DEDUCTION As Long = 13
Public Const RULE_ORDINARY_CHART As Long = 14
Public Const RULE_TAXABLE_INCOME_FLOOR As Long = 15
Public Const RULE_GAIN_TAXABLE_FLOOR As Long = 16
Public Const RULE_GAINS_CHART As Long = 17
Public Const RULE_GAINS_TAX_CAP As Long = 18
Public Const RULE_GAINS_TAX_FLOOR As Long = 19
Public Const RULE_NIIT_INCOME_FLOOR As Long = 20
Public Const RULE_NIIT_THRESHOLD As Long = 21
Public Const RULE_NIIT_SWITCH As Long = 22
Public Const RULE_AMT_PHASE_OUT As Long = 23
Public Const RULE_AMT_EXEMPTION_GONE As Long = 24
Public Const RULE_AMT_INCOME_FLOOR As Long = 25
Public Const RULE_AMT_PREFERENTIAL_CAP As Long = 26
Public Const RULE_AMT_RATES As Long = 27
Public Const RULE_AMT_PREFERENTIAL_SWITCH As Long = 28
Public Const RULE_AMT_FLOOR As Long = 29
Public Const RULE_FEDERAL_PAYROLL As Long = 30
Public Const RULE_STATE_PAYROLL As Long = 31
Public Const RULE_MARKETPLACE_FLOOR As Long = 32
Public Const RULE_MARKETPLACE_CLIFF As Long = 33
Public Const RULE_MARKETPLACE_BANDS As Long = 34
Public Const RULE_MARKETPLACE_CREDIT_FLOOR As Long = 35
Public Const RULE_MARKETPLACE_CAP As Long = 36
Public Const RULE_CALIFORNIA_LOSS_LIMIT As Long = 37
Public Const RULE_CALIFORNIA_DEDUCTION As Long = 38
Public Const RULE_CALIFORNIA_CHART As Long = 39
Public Const RULE_CALIFORNIA_SURCHARGE As Long = 40
Public Const RULE_CALIFORNIA_CREDIT_FLOOR As Long = 41
Public Const RULE_CALIFORNIA_EXEMPTION_STEPS As Long = 42
Public Const RULE_CALIFORNIA_PHASE_OUT_START As Long = 43
Public Const RULE_CALIFORNIA_PHASE_OUT_END As Long = 44
Public Const RULE_KANSAS_CHART As Long = 45
Public Const RULE_OREGON_CAP_TIER As Long = 46
Public Const RULE_OREGON_ELIGIBLE_TAX_FLOOR As Long = 47
Public Const RULE_OREGON_SUBTRACTION_CAP As Long = 48
Public Const RULE_OREGON_TAXABLE_FLOOR As Long = 49
Public Const RULE_OREGON_CHART As Long = 50
Public Const RULE_OREGON_EXEMPTION_CUTOFF As Long = 51
Public Const RULE_OREGON_CREDIT_FLOOR As Long = 52
Public Const RULE_MISSOURI_OWNER_AGI_FLOOR As Long = 53
Public Const RULE_MISSOURI_OWNER_AGI_CAP As Long = 54
Public Const RULE_MISSOURI_GAIN_SUBTRACTION As Long = 55
Public Const RULE_MISSOURI_PENSION_CAP As Long = 56
Public Const RULE_MISSOURI_PENSION_PHASE_OUT As Long = 57
Public Const RULE_MISSOURI_PENSION_FLOOR As Long = 58
Public Const RULE_MISSOURI_ELIGIBLE_TAX_FLOOR As Long = 59
Public Const RULE_MISSOURI_FEDERAL_DEDUCTION_TIER As Long = 60
Public Const RULE_MISSOURI_FEDERAL_DEDUCTION_CAP As Long = 61
Public Const RULE_MISSOURI_TAXABLE_FLOOR As Long = 62
Public Const RULE_MISSOURI_OWNER_SHARE As Long = 63
Public Const RULE_MISSOURI_CHART_PRIMARY As Long = 64
Public Const RULE_MISSOURI_CHART_SPOUSE As Long = 65
Public Const RULE_SENIOR_PHASE_OUT As Long = 66
Public Const RULE_SENIOR_DEDUCTION_GONE As Long = 67

Public Const STATE_NONE As Long = 0
Public Const STATE_CALIFORNIA As Long = 1
Public Const STATE_KANSAS As Long = 2
Public Const STATE_OREGON As Long = 3
Public Const STATE_MISSOURI As Long = 4
Public Const STATE_NOT_PORTED As Long = 5

' The plain quote's outputs, in the order of engine_quote_fixture.PLAIN_FIELDS.
Public Const QO_MARGIN As Long = 1
Public Const QO_PRE_TAX_MARGIN As Long = 2
Public Const QO_CASH_TAX As Long = 3
Public Const QO_CASH_CREDIT As Long = 4
Public Const QO_CASH_MAGI As Long = 5
Public Const QO_CASH_AGI As Long = 6
Public Const QO_TAXABLE_DRAW As Long = 7
Public Const QO_TRADITIONAL_DRAW As Long = 8
Public Const QO_ROTH_DRAW As Long = 9
Public Const QO_CONVERSION As Long = 10
Public Const QO_REALIZED_GAIN As Long = 11
Public Const QO_INTEREST As Long = 12
Public Const QO_DIVIDENDS As Long = 13
Public Const QO_BASIS_SOLD As Long = 14
Public Const QO_QUOTE_MARGIN As Long = 15
Public Const QO_PREMIUM_CREDIT As Long = 16
Public Const QO_TOTAL_TAX As Long = 17
Public Const QO_AGI As Long = 18
Public Const QO_TAXABLE_SS As Long = 19
Public Const QO_FEDERAL_LOSS As Long = 20
Public Const QO_CA_LOSS As Long = 21
Public Const QO_ACA_MAGI As Long = 22
Public Const QO_ORDINARY_BEFORE_SS As Long = 23
Public Const QO_PROVISIONAL_INCOME As Long = 24
Public Const QO_ORDINARY_INCOME As Long = 25
Public Const QO_ORDINARY_TAXABLE As Long = 26
Public Const QO_FEDERAL_ORDINARY As Long = 27
Public Const QO_FEDERAL_GAINS As Long = 28
Public Const QO_NIIT As Long = 29
Public Const QO_AMT As Long = 30
Public Const QO_CALIFORNIA_TAXABLE As Long = 31
Public Const QO_CALIFORNIA_TAX As Long = 32
Public Const QO_FEDERAL_CAPITAL_INCOME As Long = 33
Public Const QO_CA_CAPITAL_INCOME As Long = 34
Public Const QO_AMT_TAXABLE As Long = 35
Public Const QO_AMT_PREFERENTIAL As Long = 36
Public Const QO_AMT_TENTATIVE As Long = 37
Public Const QO_CALIFORNIA_AGI As Long = 38
Public Const QO_CALIFORNIA_EXEMPTION_CREDIT As Long = 39
Public Const QO_STATE_INCOME_TAX As Long = 40
Public Const QO_TOTAL As Long = 40

Private Const QUOTE_FAULT As Long = 20721
Private Const BRACKET_LIMIT As Long = 16
Private Const BREAKPOINT_WIDTH As Long = 4
Private Const LOCAL_CHANGE_LIMIT As Long = 1024

' Public for the annual loop, which reads it with the module in front. Only this module writes it (port rule 25).
' EngineQuote_Load erases it, and mOut below, before it reads the next year's facts.
Public mF() As Double
' The facts and the account split as the load left them, for the purity check (I6).
Private mFSeal(1 To 117) As Double
Private mSplitSeal(1 To 12) As Double
Private mLoaded As Boolean
Private mOrdCount As Long
Private mOrdFloor(1 To 16) As Double
Private mOrdRate(1 To 16) As Double
Private mOrdBase(1 To 16) As Double
Private mGainCount As Long
Private mGainFloor(1 To 16) As Double
Private mGainRate(1 To 16) As Double
Private mGainBase(1 To 16) As Double

' Allocation facts. Python: allocation.AllocationFacts.
Private mTaxable As Double
Private mTraditional As Double
Private mRoth As Double
Private mMandatory As Double
Private mHeadroom As Double
Private mOpeningTraditional As Double
Private mRequested As Double
Private mOrder As Long
Private mBrokerLow As Double
Private mBrokerHigh As Double
Private mTraditionalHigh As Double
Private mCapacity As Double
Private mOrdered As Boolean
Private mMarketplace As Boolean
Private mConversion As Boolean
' Public as mF is; -1 while no year's facts are loaded.
Public mStateKind As Long

' The year's schedules, built at load.
Private mSchOrdinary As Long
Private mSchGains As Long
Private mSchAmt As Long
Private mSchBrokerage As Long
Private mSchTraditional As Long
Private mSchRoth As Long
Private mCashFloor As Long
Private mCashCliff As Long
Private mCashBands As Long
Private mHomeFloor As Long
Private mHomeCliff As Long
Private mHomeBands As Long

' Results, Public as mF is.
Public mOut() As Double
Private mLocValue As Double
Private mLocV As Double
Private mLocS As Double
Private mLocQ As Double
Private mLocDistance As Double
Private mLocQuadratic As Boolean
Private mLocChanges As Long
Private mLocChDistance(1 To 1024) As Double
Private mLocChRule(1 To 1024) As Long
Private mLocChJump(1 To 1024) As Boolean
Private mLocChOwner(1 To 1024) As Long

' Stop with an internal fault: the facts vector does not fit the layout. Never a refusal of a request.
' Rule: facts that do not fit the layout are a fault of the program, never a refusal of a year.
' Source: record:run-states-and-invariants
Private Sub Fault(ByVal reason As String)
    Err.Raise QUOTE_FAULT, "EngineQuote", reason
End Sub

' Python's max(a, b): b only when it is larger, so a tie returns the first argument.
' Rule: on a tie the first argument is kept, as Python's max does.
' Source: record:vba-port-rules
Public Function PyMax(ByVal a As Double, ByVal b As Double) As Double
    If b > a Then
        PyMax = b
    Else
        PyMax = a
    End If
End Function

' Python's min(a, b): b only when it is smaller, so a tie returns the first argument.
' Rule: on a tie the first argument is kept, as Python's min does.
' Source: record:vba-port-rules
Public Function PyMin(ByVal a As Double, ByVal b As Double) As Double
    If b < a Then
        PyMin = b
    Else
        PyMin = a
    End If
End Function

' One fixed place of the year's facts.
' Rule: a quote is priced from the year's facts alone, so nothing is read before they are loaded.
' Source: record:engine-modules
Public Function EngineQuote_Fact(ByVal place As Long) As Double
    If Not mLoaded Then Fault "No year's facts are loaded."
    EngineQuote_Fact = mF(place)
End Function

' One allocation fact of the loaded year, by its QA_ place: the takeover draws the load derived (AllocationFacts).
' Rule: the walk reads the year's account split, never computes its own (I7).
' Source: record:the-walk-in-vba
Public Function EngineQuote_Allocation(ByVal which As Long) As Double
    If Not mLoaded Then Fault "No year's facts are loaded."
    If which = QA_MANDATORY Then
        EngineQuote_Allocation = mMandatory
    ElseIf which = QA_BROKER_LOW Then
        EngineQuote_Allocation = mBrokerLow
    ElseIf which = QA_BROKER_HIGH Then
        EngineQuote_Allocation = mBrokerHigh
    ElseIf which = QA_TRADITIONAL Then
        EngineQuote_Allocation = mTraditional
    ElseIf which = QA_TRADITIONAL_HIGH Then
        EngineQuote_Allocation = mTraditionalHigh
    ElseIf which = QA_CAPACITY Then
        EngineQuote_Allocation = mCapacity
    ElseIf which = QA_ROTH Then
        EngineQuote_Allocation = mRoth
    Else
        Fault "No such allocation fact."
    End If
End Function

' Whether a conversion can apply to the loaded year: allowed, asked for and with a traditional account to convert;
' funding.solve_funding_counted reads it for its first pass (unit K-5d).
' In Python: risk_engine.quote:QuoteFacts.conversion
' Rule: the first pass of a year converts only when a conversion can apply (I9).
' Source: record:the-walk-in-vba
Public Function EngineQuote_Conversion() As Boolean
    If Not mLoaded Then Fault "No year's facts are loaded."
    EngineQuote_Conversion = mConversion
End Function

' The state kind of the year: STATE_NONE, a ported state, or STATE_NOT_PORTED.
' Rule: every state is priced through its own schedules, chosen by this one code.
' Source: record:s3-one-state-form
Public Function EngineQuote_StateKind() As Long
    If Not mLoaded Then Fault "No year's facts are loaded."
    EngineQuote_StateKind = mStateKind
End Function

' Read a whole number that the facts vector holds as a count or a code.
' Rule: CLng is used only on a value that is already whole and that a Long can hold.
' Source: record:vba-port-rules
Private Function WholeAt(ByRef values() As Double, ByVal place As Long, ByVal limit As Long) As Long
    Dim x As Double
    x = values(place)
    If x <> Int(x) Or x < 0 Or x > limit Then Fault "The facts vector holds a count or code that is not a whole number in range."
    WholeAt = CLng(x)
End Function

' Read one bracket chart from the vector at place; return the place after it.
' Rule: the vector is refused when a chart does not fit it, so no missing number is read as 0.
' Source: record:parity-contract
Private Function ReadChart(ByRef values() As Double, ByVal total As Long, ByVal place As Long, ByRef itemCount As Long, _
                           ByRef bandFloors() As Double, ByRef rates() As Double, ByRef bases() As Double) As Long
    Dim k As Long
    If place > total Then Fault "The facts vector ends before a bracket chart."
    itemCount = WholeAt(values, place, BRACKET_LIMIT)
    If itemCount < 1 Or place + 3 * itemCount > total Then Fault "A bracket chart does not fit the facts vector."
    For k = 1 To itemCount
        bandFloors(k) = values(place + k)
        rates(k) = values(place + itemCount + k)
        bases(k) = values(place + 2 * itemCount + k)
    Next k
    ReadChart = place + 3 * itemCount + 1
End Function

' The count is already bound to the formula facts. Verify the remaining fields as we load them.
' In Python: state_schedules.california_schedules, formula credit only.
' Rule: the vector carries the credit steps in full, and each must equal the year's own facts.
' Source: record:parity-contract
Private Sub ReadDenseCredit(ByRef values() As Double, ByVal at As Long, ByVal itemCount As Long)
    Dim sch As Long
    Dim k As Long
    Dim pieceAt As Long
    Dim slopeAt As Long
    Dim ownerAt As Long
    Dim knotValue As Double
    Dim amount As Double
    Dim stored() As Double
    pieceAt = at + itemCount
    slopeAt = pieceAt + itemCount + 1
    ownerAt = slopeAt + itemCount + 1
    If values(ownerAt + itemCount) <> 0 Then Fault "Expected an unanchored California exemption schedule."
    ' What is stored is what is computed here, so a -0 in the vector never reaches the schedule.
    ReDim stored(1 To 4 * itemCount + 2)
    sch = SchBegin(RULE_CALIFORNIA_EXEMPTION_STEPS, itemCount, False)
    For k = 0 To itemCount - 1
        knotValue = mF(QF_CA_CREDIT_THRESHOLD) + k * mF(QF_CA_CREDIT_STEP) + 0.5
        If values(at + k) <> knotValue Or values(ownerAt + k) <> OWNER_RIGHT Then
            Fault "Wrong California exemption breakpoint or owner."
        End If
        stored(1 + k) = knotValue
        stored(3 * itemCount + 3 + k) = OWNER_RIGHT
    Next k
    For k = 0 To itemCount
        amount = mF(QF_CA_CREDIT) - mF(QF_CA_CREDIT_REDUCTION) * k
        If amount <= 0 Then amount = 0
        amount = mF(QF_CA_CREDIT_COUNT) * amount
        If values(pieceAt + k) <> amount Or values(slopeAt + k) <> 0 Then
            Fault "Wrong California exemption height or slope."
        End If
        stored(itemCount + 1 + k) = amount
    Next k
    ' The slopes, places 2 * itemCount + 2 to 3 * itemCount + 2, stay 0.
    SchFill sch, itemCount, stored, 1, itemCount + 1, 2 * itemCount + 2, 3 * itemCount + 3, 0
End Sub

' Read one schedule from the vector at place into EngineSchedule; return the place after it.
' Rule: a schedule read from the vector keeps its rule, knots, pieces and owners unchanged.
' Source: record:schedule-format, record:parity-contract
Private Function ReadSchedule(ByRef values() As Double, ByVal total As Long, ByVal place As Long, _
                              Optional ByVal allowCa As Boolean = False) As Long
    Dim rule As Long
    Dim itemCount As Long
    Dim sch As Long
    Dim k As Long
    Dim at As Long
    Dim owner As Long
    Dim knotAt As Long
    Dim anchorAt As Long
    Dim anchored As Boolean
    If place + 1 > total Then Fault "The facts vector ends before a schedule."
    rule = WholeAt(values, place, RULE_MISSOURI_CHART_SPOUSE)
    ' The only compact tail is the formula credit after a California chart. The copied scalars
    ' must describe this year's own credit, including the exact count derived from those facts.
    If values(place + 1) = -1 Then
        If Not allowCa Or total - place <> 7 Or rule <> RULE_CALIFORNIA_EXEMPTION_STEPS Or _
                mStateKind <> STATE_CALIFORNIA Or mF(QF_CA_POLICY_V1) <> 0 Or mF(QF_CA_STEPS_REVIEW) <> 0 Then
            Fault "Unexpected compact California schedule."
        End If
        If SchRule(1) <> RULE_CALIFORNIA_CHART Or values(place + 3) <> mF(QF_CA_CREDIT_THRESHOLD) Or _
                values(place + 4) <> mF(QF_CA_CREDIT_STEP) Or values(place + 5) <> mF(QF_CA_CREDIT) Or _
                values(place + 6) <> mF(QF_CA_CREDIT_REDUCTION) Or values(place + 7) <> mF(QF_CA_CREDIT_COUNT) Then
            Fault "The California schedule differs from its fixed facts."
        End If
        EngineSchedule_CaLoad values, place + 2
        ReadSchedule = place + 8
        Exit Function
    End If
    ' Dense schedules need four fields per breakpoint before any optional anchors.
    If total - place < 4 Then Fault "A schedule does not fit the facts vector."
    itemCount = WholeAt(values, place + 1, (total - place - 4) \ BREAKPOINT_WIDTH)
    at = place + 2
    If allowCa Then
        If total - place <> 4 * itemCount + 4 Then Fault "Wrong California exemption schedule length."
        ReadDenseCredit values, at, itemCount
        ReadSchedule = total + 1
        Exit Function
    End If
    If at + itemCount + 2 * (itemCount + 1) + itemCount > total Then Fault "A schedule does not fit the facts vector."
    anchored = (values(at + itemCount + 2 * (itemCount + 1) + itemCount) = 1)
    sch = SchBegin(rule, itemCount, anchored)
    For k = 1 To itemCount
        owner = WholeAt(values, at + itemCount + 2 * (itemCount + 1) + k - 1, OWNER_RIGHT)
    Next k
    knotAt = at
    at = at + itemCount + 2 * (itemCount + 1) + itemCount + 1
    If anchored Then
        If at + itemCount > total Then Fault "A schedule's anchors do not fit the facts vector."
        anchorAt = at
        at = at + itemCount + 1
    End If
    SchFill sch, itemCount, values, knotAt, knotAt + itemCount, knotAt + 2 * itemCount + 1, _
            knotAt + 3 * itemCount + 2, anchorAt
    ReadSchedule = at
End Function

' A cumulative bracket chart as a schedule: the band above a floor owns it, pieces base - floor * rate
' plus rate times the amount.
' Rule: a tax chart is continuous, so its floors change the slope and are no jumps.
' Source: record:schedule-format
' Python: risk_engine.quote_local:_chart
Private Function ChartSchedule(ByVal rule As Long, ByVal itemCount As Long, ByRef bandFloors() As Double, _
                               ByRef rates() As Double, ByRef bases() As Double) As Long
    Dim sch As Long
    sch = SchBegin(rule, itemCount - 1, False)
    SchChart sch, itemCount, bandFloors, rates, bases
    ChartSchedule = sch
End Function

' The Marketplace floor, cliff and contribution rate schedules for one poverty line.
' Rule: the credit starts at 100% of the poverty line and ends above 400%.
' Source: law:aca.credit_income_limit, record:jump-sources
' Python: risk_engine.quote_local:_marketplace
Private Sub MarketplaceSchedules(ByVal poverty As Double, ByRef floorSch As Long, ByRef cliffSch As Long, _
                                 ByRef bandSch As Long)
    Dim band As Long
    Dim rise As Double
    Dim start As Double
    Dim finish As Double
    Dim low As Double
    Dim high As Double
    floorSch = SchBegin(RULE_MARKETPLACE_FLOOR, 1, False)
    SchKnot floorSch, 1, poverty, OWNER_RIGHT
    SchPiece floorSch, 0, 0, 0
    SchPiece floorSch, 1, 1, 0
    cliffSch = SchBegin(RULE_MARKETPLACE_CLIFF, 1, False)
    SchKnot cliffSch, 1, 4 * poverty, OWNER_LEFT
    SchPiece cliffSch, 0, 1, 0
    SchPiece cliffSch, 1, 0, 0
    bandSch = SchBegin(RULE_MARKETPLACE_BANDS, 5, False)
    SchKnot bandSch, 1, mF(QF_ACA_1_END), OWNER_RIGHT
    SchPiece bandSch, 0, mF(QF_ACA_1_LOW), 0
    For band = 2 To 5
        start = mF(QF_ACA_1_START + 4 * (band - 1))
        finish = mF(QF_ACA_1_END + 4 * (band - 1))
        low = mF(QF_ACA_1_LOW + 4 * (band - 1))
        high = mF(QF_ACA_1_HIGH + 4 * (band - 1))
        rise = (high - low) / (finish - start)
        SchPiece bandSch, band - 1, low - start * rise, rise
        SchKnot bandSch, band, finish, OWNER_RIGHT
    Next band
    SchPiece bandSch, 5, mF(QF_ACA_6_LOW), 0
End Sub

' Derive the takeover draws from the year's account access.
' Rule: order 1 sells taxable investments first; order 2 draws traditional savings to the ceiling first.
' Source: doc:docs/model-methods.md#withdrawals-and-taxes
' Python: risk_engine.allocation:allocation_facts
Private Sub AllocationFacts()
    Dim room As Double
    Dim preferred As Double
    ' Funding owns the policy on integer order codes. Never round a fractional transport.
    mOrder = WholeAt(mF, QF_ORDER, 2147483647)
    mTaxable = mF(QF_TAXABLE_AVAILABLE)
    mTraditional = mF(QF_TRADITIONAL_AVAILABLE)
    mRoth = mF(QF_ROTH_AVAILABLE)
    mMandatory = mF(QF_MANDATORY)
    mHeadroom = mF(QF_HEADROOM)
    mOpeningTraditional = mF(QF_OPENING_TRADITIONAL)
    mRequested = mF(QF_REQUESTED_CONVERSION)
    mCapacity = mTaxable + mTraditional + mRoth
    room = PyMax(0, mTraditional - mMandatory)
    If mOrder = 2 Then
        preferred = PyMin(room, mHeadroom)
    Else
        preferred = 0
    End If
    If preferred >= room Then
        mBrokerLow = mTraditional
    Else
        mBrokerLow = mMandatory + preferred
    End If
    mBrokerHigh = mBrokerLow + mTaxable
    mTraditionalHigh = mTraditional + mTaxable
    mOrdered = (0 <= mMandatory And mMandatory <= mBrokerLow And mBrokerLow <= mBrokerHigh _
                And mBrokerHigh <= mTraditionalHigh And mTraditionalHigh <= mCapacity)
End Sub

' The three account schedules of the total draw.
' Rule: the split over the accounts is made of schedules in the total draw too.
' Source: record:schedule-format
' Python: risk_engine.allocation:schedules
Private Sub AccountSchedules()
    Dim waits As Long
    mSchBrokerage = SchBegin(RULE_BROKERAGE_DRAW, 2, False)
    SchKnot mSchBrokerage, 1, mBrokerLow, OWNER_RIGHT
    SchKnot mSchBrokerage, 2, mBrokerHigh, OWNER_RIGHT
    SchPiece mSchBrokerage, 0, 0, 0
    SchPiece mSchBrokerage, 1, -mBrokerLow, 1
    SchPiece mSchBrokerage, 2, mTaxable, 0
    If mBrokerHigh < mTraditionalHigh Then
        waits = OWNER_LEFT
    Else
        waits = OWNER_RIGHT
    End If
    mSchTraditional = SchBegin(RULE_TRADITIONAL_DRAW, 4, False)
    SchKnot mSchTraditional, 1, mMandatory, OWNER_RIGHT
    SchKnot mSchTraditional, 2, mBrokerLow, OWNER_RIGHT
    SchKnot mSchTraditional, 3, mBrokerHigh, waits
    SchKnot mSchTraditional, 4, mTraditionalHigh, OWNER_RIGHT
    SchPiece mSchTraditional, 0, mMandatory, 0
    SchPiece mSchTraditional, 1, 0, 1
    SchPiece mSchTraditional, 2, mBrokerLow, 0
    SchPiece mSchTraditional, 3, -mTaxable, 1
    SchPiece mSchTraditional, 4, mTraditional, 0
    mSchRoth = SchBegin(RULE_ROTH_DRAW, 2, False)
    SchKnot mSchRoth, 1, mTraditionalHigh, OWNER_RIGHT
    SchKnot mSchRoth, 2, mCapacity, OWNER_RIGHT
    SchPiece mSchRoth, 0, 0, 0
    SchPiece mSchRoth, 1, -mTraditionalHigh, 1
    SchPiece mSchRoth, 2, mRoth, 0
End Sub

' Load one year's facts from the vector values(1 To total) and build its schedules.
' In Python: quote.quote_facts builds the same facts from the year's own objects, not from a vector.
' Rule: the year's facts come first, and every quote of the year reads these and no others.
' Source: record:engine-modules
Public Sub EngineQuote_Load(ByRef values() As Double, ByVal total As Long)
    Dim k As Long
    Dim place As Long
    Dim itemCount As Long
    Dim caMarker As Double
    mLoaded = False
    mStateKind = -1
    Erase mF
    Erase mOut
    EngineFunding_ClearDetail
    If total < QF_TOTAL Then Fault "The facts vector is shorter than its fixed places."
    If LBound(values) <> 1 Or UBound(values) <> total Then Fault "Wrong facts vector bounds."
    ReDim mF(1 To QF_TOTAL)
    ReDim mOut(1 To QO_TOTAL)
    For k = 1 To QF_TOTAL
        mF(k) = values(k)
    Next k
    mStateKind = WholeAt(values, QF_STATE_KIND, STATE_NOT_PORTED)
    EngineSchedule_SetConstants mF(QF_BIG), mF(QF_T0), mF(QF_JUMP), mF(QF_NEAR)
    EngineSchedule_ClearSchedules
    place = ReadChart(values, total, QF_TOTAL + 1, mOrdCount, mOrdFloor, mOrdRate, mOrdBase)
    place = ReadChart(values, total, place, mGainCount, mGainFloor, mGainRate, mGainBase)
    If place > total Then Fault "The facts vector ends before its state schedules."
    itemCount = WholeAt(values, place, 16)
    place = place + 1
    If mStateKind = STATE_CALIFORNIA Then
        ' Derive the required wire shape from the fixed facts even when the tag itself is missing.
        If place > total Then Fault "Missing California chart."
        If values(place) <> RULE_CALIFORNIA_CHART Then Fault "Wrong California chart."
        If mF(QF_CA_POLICY_V1) <> 0 Or mF(QF_CA_STEPS_REVIEW) <> 0 Then
            If itemCount <> 1 Then Fault "Expected only the California chart."
        Else
            If itemCount <> 2 Then Fault "Missing California exemption schedule."
            caMarker = EngineSchedule_CaCount(mF(QF_CA_CREDIT_THRESHOLD), mF(QF_CA_CREDIT_STEP), _
                                               mF(QF_CA_CREDIT), mF(QF_CA_CREDIT_REDUCTION), mF(QF_CA_CREDIT_COUNT))
            If caMarker > CA_DENSE_KNOTS Then caMarker = -1
        End If
    End If
    For k = 1 To itemCount
        If k = 2 And mStateKind = STATE_CALIFORNIA Then
            If total - place < 1 Then Fault "Missing California exemption header."
            If values(place) <> RULE_CALIFORNIA_EXEMPTION_STEPS Or values(place + 1) <> caMarker Then
                Fault "Wrong California exemption schedule for these facts."
            End If
        End If
        place = ReadSchedule(values, total, place, (k = 2 And mStateKind = STATE_CALIFORNIA))
    Next k
    If place <> total + 1 Then Fault "The facts vector holds numbers after its last schedule."
    EngineState_Bind itemCount
    AllocationFacts
    mMarketplace = (mF(QF_ACA_ACTUAL) > 0 And mF(QF_ACA_BENCHMARK) > 0 And mF(QF_ACA_FPL) > 0)
    mConversion = (mF(QF_CONVERSION_ALLOWED) <> 0 And mRequested > 0 And mOpeningTraditional > 0)
    mSchOrdinary = ChartSchedule(RULE_ORDINARY_CHART, mOrdCount, mOrdFloor, mOrdRate, mOrdBase)
    mSchGains = ChartSchedule(RULE_GAINS_CHART, mGainCount, mGainFloor, mGainRate, mGainBase)
    mSchAmt = SchBegin(RULE_AMT_RATES, 1, False)
    SchKnot mSchAmt, 1, mF(QF_AMT_THRESHOLD), OWNER_LEFT
    SchPiece mSchAmt, 0, 0, mF(QF_AMT_RATE)
    SchPiece mSchAmt, 1, mF(QF_AMT_RATE) * mF(QF_AMT_THRESHOLD) - mF(QF_AMT_UPPER_RATE) * mF(QF_AMT_THRESHOLD), _
        mF(QF_AMT_UPPER_RATE)
    AccountSchedules
    If mF(QF_ACA_FPL) > 0 Then MarketplaceSchedules mF(QF_ACA_FPL), mCashFloor, mCashCliff, mCashBands
    If mF(QF_HAS_HOUSEHOLD) <> 0 And mF(QF_HH_FPL) > 0 Then
        MarketplaceSchedules mF(QF_HH_FPL), mHomeFloor, mHomeCliff, mHomeBands
    End If
    For k = 1 To QF_TOTAL
        mFSeal(k) = mF(k)
    Next k
    SplitValues mSplitSeal
    EngineSchedule_Seal
    mLoaded = True
End Sub

' The account split the load computed from the facts, as twelve numbers.
' Rule: the split is kept, so a quote that changes it is found.
' Source: record:engine-modules
Private Sub SplitValues(ByRef held() As Double)
    held(1) = mTaxable
    held(2) = mTraditional
    held(3) = mRoth
    held(4) = mMandatory
    held(5) = mHeadroom
    held(6) = mOpeningTraditional
    held(7) = mRequested
    held(8) = mOrder
    held(9) = mBrokerLow
    held(10) = mBrokerHigh
    held(11) = mTraditionalHigh
    held(12) = mCapacity
End Sub

' Invariant I6: whether the year's facts, its account split and its schedules are still what the
' load left. A quote reads them and writes only its own results.
' Rule: a quote is a pure function: it writes only its own results.
' Source: record:engine-modules
Public Function EngineQuote_Pure() As Boolean
    Dim k As Long
    Dim current(1 To 12) As Double
    EngineQuote_Pure = False
    If Not mLoaded Then Exit Function
    For k = 1 To QF_TOTAL
        If mF(k) <> mFSeal(k) Then Exit Function
    Next k
    SplitValues current
    For k = 1 To 12
        If current(k) <> mSplitSeal(k) Then Exit Function
    Next k
    EngineQuote_Pure = EngineSchedule_Unchanged()
End Function

' The account draws for a total draw.
' Rule: the total draw alone decides what each account gives, in the entered order.
' Source: doc:docs/model-methods.md#withdrawals-and-taxes, record:legal-requests-and-the-selection-rule
' Python: risk_engine.allocation:plain_draws
Private Sub PlainDraws(ByVal draw As Double, ByVal convert As Boolean, ByRef taxable As Double, _
                       ByRef traditional As Double, ByRef roth As Double, ByRef conversion As Double)
    Dim room As Double
    Dim forced As Double
    If draw >= mBrokerHigh Then
        taxable = mTaxable
    Else
        taxable = 0
        If draw - mBrokerLow > taxable Then taxable = draw - mBrokerLow
        If Not taxable < mTaxable Then taxable = mTaxable
    End If
    If draw >= mTraditionalHigh Then
        traditional = mTraditional
    ElseIf draw <= mBrokerHigh Then
        traditional = draw
        If mMandatory > traditional Then traditional = mMandatory
        If mBrokerLow < traditional Then traditional = mBrokerLow
    Else
        traditional = mBrokerLow
        If draw - mTaxable > traditional Then traditional = draw - mTaxable
        If Not traditional < mTraditional Then traditional = mTraditional
    End If
    If draw >= mCapacity Then
        roth = mRoth
    Else
        roth = 0
        If draw - mTraditionalHigh > roth Then roth = draw - mTraditionalHigh
        If Not roth < mRoth Then roth = mRoth
    End If
    conversion = 0
    If convert Then
        If mOpeningTraditional - traditional > conversion Then conversion = mOpeningTraditional - traditional
        If mRequested < conversion Then conversion = mRequested
        If mOrder = 2 Then
            forced = 0
            If traditional - mMandatory > forced Then forced = traditional - mMandatory
            room = 0
            If mHeadroom - forced > room Then room = mHeadroom - forced
            If room < conversion Then conversion = room
        End If
    End If
End Sub

' One sale from the pooled account: the share kept, the basis sold, the gain and the income kept.
' A sale outside zero to the value is refused.
' Rule: interest and dividends are taxed on the share of the account that the sale leaves invested.
' Source: record:h2-brokerage-income-on-what-a-sale-leaves-invested
' Python: risk_engine.quote:pooled_sale
Private Sub PooledSale(ByVal value As Double, ByVal basis As Double, ByVal basisRatio As Double, ByVal sale As Double, _
                       ByVal unsoldInterest As Double, ByVal unsoldDividends As Double, ByRef share As Double, _
                       ByRef basisSold As Double, ByRef gain As Double, ByRef interest As Double, ByRef dividends As Double)
    Dim retained As Double
    If sale < 0 Or sale > value Or (sale > 0 And value <= 0) Then
        EngineSchedule_Refuse QS_SALE_RANGE
        Exit Sub
    End If
    If value - sale > 0 Then retained = value - sale
    If value > 0 Then
        share = retained / value
    Else
        share = 1
    End If
    If retained <> 0 Then
        basisSold = basis
        If sale * basisRatio < basisSold Then basisSold = sale * basisRatio
    Else
        basisSold = basis
    End If
    gain = sale * (1 - basisRatio)
    interest = unsoldInterest * share
    dividends = unsoldDividends * share
End Sub

' Tax on a non-negative amount from a cumulative chart. In Python: _Brackets.tax (bisect_right, and
' index -1 is the last band).
' Rule: a band's tax is its base and its rate times the amount above its floor.
' Source: record:s3-one-state-form
' Python: risk_engine.tax_charts:_Brackets.tax
Private Function ChartTax(ByVal itemCount As Long, ByRef bandFloors() As Double, ByRef rates() As Double, _
                          ByRef bases() As Double, ByVal amount As Double) As Double
    Dim band As Long
    band = 0
    Do While band < itemCount
        If bandFloors(band + 1) > amount Then Exit Do
        band = band + 1
    Loop
    If band = 0 Then band = itemCount
    ChartTax = bases(band) + (amount - bandFloors(band)) * rates(band)
End Function

' Federal ordinary chart tax. In Python: YearTax._ordinary.tax.
' Rule: ordinary income is taxed band by band at the rates of the law.
' Source: law:fed.ordinary.rates
Private Function OrdinaryChartTax(ByVal amount As Double) As Double
    OrdinaryChartTax = ChartTax(mOrdCount, mOrdFloor, mOrdRate, mOrdBase, amount)
End Function

' Federal gains chart tax. In Python: YearTax._gains.tax.
' Rule: long-term gains and qualified dividends have rates of their own.
' Source: law:fed.gain.rates
Private Function GainsChartTax(ByVal amount As Double) As Double
    GainsChartTax = ChartTax(mGainCount, mGainFloor, mGainRate, mGainBase, amount)
End Function

' The two AMT rates.
' Rule: the federal tax includes the alternative minimum tax, whose rates come from Tax_Tables.
' Source: doc:docs/model-methods.md#tax-rates-and-healthcare-credits, record:engine-modules
' Python: risk_engine.tax:YearTax._amt_rates
Private Function AmtRates(ByVal amount As Double) As Double
    If amount > mF(QF_AMT_THRESHOLD) Then
        AmtRates = mF(QF_AMT_RATE) * mF(QF_AMT_THRESHOLD) + mF(QF_AMT_UPPER_RATE) * (amount - mF(QF_AMT_THRESHOLD))
    Else
        AmtRates = mF(QF_AMT_RATE) * amount + mF(QF_AMT_UPPER_RATE) * 0
    End If
End Function

' The ACA premium credit, inclusive at 100% and 400% of the poverty line.
' Rule: there is no credit below 100% or above 400% of the poverty line.
' Source: law:aca.credit_income_limit, record:jump-sources
' Python: risk_engine.tax:YearTax.premium_credit
Private Function PremiumCredit(ByVal magi As Double, ByVal actual As Double, ByVal benchmark As Double, _
                               ByVal fpl As Double) As Double
    Dim ratio As Double
    Dim rate As Double
    Dim band As Long
    Dim start As Double
    Dim finish As Double
    If actual <= 0 Or benchmark <= 0 Or fpl <= 0 Then Exit Function
    If magi < fpl Or magi > 4 * fpl Then Exit Function
    ratio = magi / fpl
    If ratio < mF(QF_ACA_1_END) Then
        rate = mF(QF_ACA_1_LOW)
    Else
        rate = mF(QF_ACA_6_LOW)
        For band = 2 To 5
            start = mF(QF_ACA_1_START + 4 * (band - 1))
            finish = mF(QF_ACA_1_END + 4 * (band - 1))
            If ratio < finish Then
                rate = mF(QF_ACA_1_LOW + 4 * (band - 1)) + ((ratio - start) * _
                    (mF(QF_ACA_1_HIGH + 4 * (band - 1)) - mF(QF_ACA_1_LOW + 4 * (band - 1)))) / (finish - start)
                Exit For
            End If
        Next band
    End If
    PremiumCredit = PyMin(actual, PyMax(0, benchmark - magi * rate))
End Function

' Carry forward the unused capital loss.
' Rule: only the loss that lowers taxable income after the standard deduction is used up; the rest carries forward.
' Source: law:fed.capital_loss_limit, record:kernel-base-audit-and-review-checks
' Python: risk_engine.tax_charts:_closing_loss
Public Function ClosingLoss(ByVal realized As Double, ByVal opening As Double, ByVal capitalIncome As Double, _
                            ByVal agi As Double, ByVal deduction As Double) As Double
    Dim claimed As Double
    Dim room As Double
    Dim used As Double
    If -capitalIncome > claimed Then claimed = -capitalIncome
    If (agi - deduction) + claimed > room Then room = (agi - deduction) + claimed
    used = claimed
    If room < used Then used = room
    If (opening - realized) - used > 0 Then ClosingLoss = (opening - realized) - used
End Function

' Price one candidate year's taxes on scalars, writing the tax result into EngineQuote_Out.
' Rule: one transaction is priced once: its income measures, federal tax, premium credit and state tax.
' Source: record:engine-modules
' Python: risk_engine.tax:YearTax._candidate
Private Sub Candidate(ByVal traditionalDraw As Double, ByVal conversion As Double, ByVal realizedGain As Double, _
                      ByVal interest As Double, ByVal dividends As Double, ByVal share As Double)
    Dim social As Double
    Dim exempt As Double
    Dim beforeSs As Double
    Dim fedCap As Double
    Dim provisional As Double
    Dim taxableSs As Double
    Dim positiveGains As Double
    Dim ordinary As Double
    Dim agi As Double
    Dim deduction As Double
    Dim ordinaryTaxable As Double
    Dim federalOrdinary As Double
    Dim taxable As Double
    Dim gainTaxable As Double
    Dim federalGains As Double
    Dim stacked As Double
    Dim niit As Double
    Dim amtTaxable As Double
    Dim amtPreferential As Double
    Dim tentative As Double
    Dim amt As Double
    Dim magi As Double
    Dim credit As Double
    Dim stateTax As Double
    Dim statePayroll As Double
    Dim x As Double
    Dim over As Double
    social = mF(QF_SOCIAL_SECURITY)
    exempt = mF(QF_TAX_EXEMPT_INTEREST)
    beforeSs = ((mF(QF_ORDINARY_INCOME) + traditionalDraw) + conversion) + interest
    fedCap = -mF(QF_LOSS_LIMIT)
    x = realizedGain - mF(QF_OPENING_FEDERAL_LOSS)
    If x > fedCap Then fedCap = x
    provisional = (((beforeSs + fedCap) + dividends) + exempt) + 0.5 * social
    If social <> 0 Then
        ' The low band, at most the plateau; then the high band; then the cap.
        x = provisional - mF(QF_SS_LOW)
        If Not x > 0 Then x = 0
        If mF(QF_SS_HIGH) - mF(QF_SS_LOW) < x Then x = mF(QF_SS_HIGH) - mF(QF_SS_LOW)
        x = mF(QF_SS_LOW_RATE) * x
        If mF(QF_SS_LOW_RATE) * social < x Then x = mF(QF_SS_LOW_RATE) * social
        over = provisional - mF(QF_SS_HIGH)
        If Not over > 0 Then over = 0
        x = x + mF(QF_SS_HIGH_RATE) * over
        taxableSs = mF(QF_SS_HIGH_RATE) * social
        If x < taxableSs Then taxableSs = x
    Else
        taxableSs = 0
    End If
    x = 0
    If fedCap < 0 Then x = fedCap
    If fedCap > 0 Then positiveGains = fedCap
    ordinary = (beforeSs + taxableSs) + x
    agi = (ordinary + positiveGains) + dividends
    deduction = mF(QF_FEDERAL_DEDUCTION)
    ' For each person aged 65 or over, the amount less the rate on the income above the start (Python: SeniorDeduction.at).
    If mF(QF_SENIOR_PEOPLE) <> 0 Then
        over = agi - mF(QF_SENIOR_PHASEOUT_START)
        If Not over > 0 Then over = 0
        x = mF(QF_SENIOR_AMOUNT) - mF(QF_SENIOR_PHASEOUT_RATE) * over
        If Not x > 0 Then x = 0
        deduction = deduction + mF(QF_SENIOR_PEOPLE) * x
    End If
    If ordinary - deduction > 0 Then ordinaryTaxable = ordinary - deduction
    If ordinaryTaxable <> 0 Then
        federalOrdinary = OrdinaryChartTax(ordinaryTaxable)
    Else
        federalOrdinary = 0
    End If
    If agi - deduction > 0 Then taxable = agi - deduction
    If (agi - deduction) - ordinaryTaxable > 0 Then gainTaxable = (agi - deduction) - ordinaryTaxable
    federalGains = 0
    If gainTaxable <> 0 Then
        stacked = GainsChartTax(ordinaryTaxable + gainTaxable) - GainsChartTax(ordinaryTaxable)
        x = OrdinaryChartTax(taxable) - federalOrdinary
        If x < stacked Then stacked = x
        If stacked > 0 Then federalGains = stacked
    End If
    If agi > mF(QF_NIIT_THRESHOLD) Then
        x = (interest + dividends) + fedCap
        If Not x > 0 Then x = 0
        over = agi - mF(QF_NIIT_THRESHOLD)
        If Not over > 0 Then over = 0
        If over < x Then x = over
        niit = mF(QF_NIIT_RATE) * x
    Else
        niit = 0
    End If
    over = agi - mF(QF_AMT_PHASEOUT)
    If Not over > 0 Then over = 0
    x = mF(QF_AMT_EXEMPTION) - mF(QF_AMT_PHASEOUT_RATE) * over
    If Not x > 0 Then x = 0
    If agi - x > 0 Then amtTaxable = agi - x
    amtPreferential = amtTaxable
    If positiveGains + dividends < amtPreferential Then amtPreferential = positiveGains + dividends
    tentative = 0
    If amtTaxable <> 0 Then
        tentative = AmtRates(amtTaxable)
        If amtPreferential <> 0 Then
            stacked = GainsChartTax(ordinaryTaxable + amtPreferential) - GainsChartTax(ordinaryTaxable)
            x = AmtRates(amtTaxable - amtPreferential) + stacked
            If x < tentative Then tentative = x
        End If
    End If
    If (tentative - federalOrdinary) - federalGains > 0 Then amt = (tentative - federalOrdinary) - federalGains
    magi = ((agi + social) - taxableSs) + exempt
    If mF(QF_HAS_HOUSEHOLD) <> 0 Then
        credit = PremiumCredit(magi, mF(QF_HH_ACTUAL), mF(QF_HH_BENCHMARK), mF(QF_HH_FPL))
    Else
        credit = 0
    End If
    EngineState_PricePoint agi, taxableSs, traditionalDraw, conversion, realizedGain, fedCap, _
        ((federalOrdinary + federalGains) + amt) - credit, share
    stateTax = EngineState.mPlainTax
    statePayroll = EngineState.mPlainPayroll
    mOut(QO_TOTAL_TAX) = (((((federalOrdinary + federalGains) + niit) + amt) + mF(QF_PAYROLL_TAX)) + stateTax) + _
        statePayroll
    mOut(QO_AGI) = agi
    mOut(QO_TAXABLE_SS) = taxableSs
    mOut(QO_FEDERAL_LOSS) = ClosingLoss(realizedGain, mF(QF_OPENING_FEDERAL_LOSS), fedCap, agi, _
        mF(QF_FEDERAL_DEDUCTION))
    mOut(QO_CA_LOSS) = EngineState_ClosingLoss(realizedGain)
    mOut(QO_ACA_MAGI) = magi
    mOut(QO_ORDINARY_BEFORE_SS) = beforeSs
    mOut(QO_PROVISIONAL_INCOME) = provisional
    mOut(QO_ORDINARY_INCOME) = ordinary
    mOut(QO_ORDINARY_TAXABLE) = ordinaryTaxable
    mOut(QO_FEDERAL_ORDINARY) = federalOrdinary
    mOut(QO_FEDERAL_GAINS) = federalGains
    mOut(QO_NIIT) = niit
    mOut(QO_AMT) = amt
    mOut(QO_CALIFORNIA_TAXABLE) = EngineState.mPlainTaxable
    If mStateKind = STATE_CALIFORNIA Then
        mOut(QO_CALIFORNIA_TAX) = stateTax
    Else
        mOut(QO_CALIFORNIA_TAX) = 0
    End If
    mOut(QO_FEDERAL_CAPITAL_INCOME) = fedCap
    mOut(QO_CA_CAPITAL_INCOME) = EngineState.mPlainCapital
    mOut(QO_AMT_TAXABLE) = amtTaxable
    mOut(QO_AMT_PREFERENTIAL) = amtPreferential
    mOut(QO_AMT_TENTATIVE) = tentative
    mOut(QO_CALIFORNIA_AGI) = EngineState.mPlainAgi
    mOut(QO_CALIFORNIA_EXEMPTION_CREDIT) = EngineState.mPlainCredit
    mOut(QO_STATE_INCOME_TAX) = stateTax
End Sub

' Price one draw in full: the split, the taxes, the credit and the cash. Returns the status.
' Rule: the full quote alone decides whether a request pays.
' Source: record:margins-close-to-zero
' Python: risk_engine.quote:quote
Private Function PlainQuote(ByVal draw As Double, ByVal convert As Boolean) As Long
    Dim taxable As Double
    Dim traditional As Double
    Dim roth As Double
    Dim conversion As Double
    Dim basis As Double
    Dim share As Double
    Dim basisSold As Double
    Dim gain As Double
    Dim soldInterest As Double
    Dim soldDividends As Double
    Dim interest As Double
    Dim dividends As Double
    Dim credit As Double
    Dim preTax As Double
    Dim k As Long
    For k = 1 To QO_TOTAL
        mOut(k) = 0
    Next k
    If mF(QF_OWNED) <> 0 Then
        EngineSchedule_Refuse QS_REVIEW_OWNED
    ElseIf mF(QF_MISSOURI_AT_PAR) <> 0 Then
        EngineSchedule_Refuse QS_REVIEW_MISSOURI_AT_PAR
    ElseIf mStateKind = STATE_NOT_PORTED Then
        EngineSchedule_Refuse QS_NOT_PORTED
    End If
    If EngineSchedule.mStatus <> QS_PRICED Then
        PlainQuote = EngineSchedule.mStatus
        Exit Function
    End If
    PlainDraws draw, convert, taxable, traditional, roth, conversion
    If mF(QF_HAS_OPENING_BASIS) <> 0 Then
        basis = mF(QF_OPENING_BROKERAGE_BASIS)
    Else
        basis = mF(QF_TAXABLE_AVAILABLE) * mF(QF_BASIS_RATIO)
    End If
    PooledSale mF(QF_TAXABLE_AVAILABLE), basis, mF(QF_BASIS_RATIO), taxable, mF(QF_INVESTMENT_INTEREST), _
        mF(QF_QUALIFIED_DIVIDENDS), share, basisSold, gain, soldInterest, soldDividends
    If EngineSchedule.mStatus <> QS_PRICED Then
        PlainQuote = EngineSchedule.mStatus
        Exit Function
    End If
    If soldInterest = mF(QF_INVESTMENT_INTEREST) And soldDividends = mF(QF_QUALIFIED_DIVIDENDS) Then
        interest = mF(QF_INVESTMENT_INTEREST)
        dividends = mF(QF_QUALIFIED_DIVIDENDS)
        share = 1
    Else
        interest = soldInterest
        dividends = soldDividends
    End If
    Candidate traditional, conversion, gain, interest, dividends, share
    If EngineSchedule.mStatus <> QS_PRICED Then
        PlainQuote = EngineSchedule.mStatus
        Exit Function
    End If
    If mMarketplace Then
        credit = PremiumCredit(mOut(QO_ACA_MAGI), mF(QF_ACA_ACTUAL), mF(QF_ACA_BENCHMARK), mF(QF_ACA_FPL))
    Else
        credit = 0
    End If
    preTax = ((((mF(QF_CASH_INCOME) + ((taxable + traditional) + roth)) - mF(QF_REQUIRED_SPENDING)) + _
        mF(QF_HSA_PAID)) - mF(QF_OPENING_TAX_PAYABLE)) - 0
    preTax = preTax + 0
    mOut(QO_PRE_TAX_MARGIN) = preTax
    mOut(QO_CASH_TAX) = mOut(QO_TOTAL_TAX)
    mOut(QO_CASH_CREDIT) = credit
    mOut(QO_CASH_MAGI) = mOut(QO_ACA_MAGI)
    mOut(QO_CASH_AGI) = mOut(QO_AGI)
    mOut(QO_MARGIN) = (preTax - mOut(QO_TOTAL_TAX)) + credit
    mOut(QO_QUOTE_MARGIN) = mOut(QO_MARGIN)
    mOut(QO_PREMIUM_CREDIT) = credit
    mOut(QO_TAXABLE_DRAW) = taxable
    mOut(QO_TRADITIONAL_DRAW) = traditional
    mOut(QO_ROTH_DRAW) = roth
    mOut(QO_CONVERSION) = conversion
    mOut(QO_REALIZED_GAIN) = gain
    mOut(QO_INTEREST) = interest
    mOut(QO_DIVIDENDS) = dividends
    mOut(QO_BASIS_SOLD) = basisSold
    PlainQuote = QS_PRICED
End Function

' Price one draw with the plain quote. Returns the status; EngineQuote_Out reads the fields.
' Rule: the full quote alone decides whether a request pays.
' Source: record:margins-close-to-zero
Public Function EngineQuote_Plain(ByVal draw As Double, ByVal convert As Boolean) As Long
    EngineFunding_RevokeAnnual
    If Not mLoaded Then Fault "No year's facts are loaded."
    EngineSchedule_Reset 1
    EngineQuote_Plain = PlainQuote(draw, convert)
End Function

' The year's check threshold: REPRICE, or REPRICE_ULPS units in the last place of the year's scale
' (the largest of capacity, cash income and required spending) when that is larger.
' In Python: funding_direct.reprice_threshold(year_scale(facts)).
' Rule: the threshold is 1e-6, or 8 units in the last place of the year's scale when that is larger.
' Source: record:the-walk-as-built-p-5
Private Function CheckThreshold() As Double
    Dim amount As Double
    Dim unit As Double
    Dim k As Long
    amount = PyMax(PyMax(mCapacity, Abs(mF(QF_CASH_INCOME))), Abs(mF(QF_REQUIRED_SPENDING)))
    ' The unit in the last place: the power of two at or below the amount, times 2^-52; the
    ' smallest subnormal for zero. Every step doubles or halves, so each is exact.
    unit = 1
    If amount >= 1 Then
        Do While unit * 2 <= amount
            unit = unit * 2
        Loop
    ElseIf amount > 0 Then
        Do While unit > amount
            unit = unit * 0.5
        Loop
    Else
        unit = 0
    End If
    If unit > 0 Then
        For k = 1 To 52
            unit = unit * 0.5
        Next k
    End If
    If unit = 0 Or unit * 0.5 = 0 Then
        ' Below the normal range every double is a whole number of the smallest subnormal.
        unit = 1
        For k = 1 To 1074
            unit = unit * 0.5
        Next k
    End If
    CheckThreshold = PyMax(mF(QF_REPRICE), mF(QF_REPRICE_ULPS) * unit)
End Function

' Invariant I3, VBA's own self-check: after a local quote at pos, halfway to the nearest change
' (when that is more than twice the year's check threshold away, Python's near distance there, and
' the plain quote prices there), the piece's prediction must be within the threshold of the plain margin. Returns 0 when it holds and 1 when
' it does not. In Python: funding_direct's predicted and check; engine_quote_fixture.self_check.
' Rule: the full quote halfway along a piece must match the prediction, or a rule change was missed.
' Source: record:run-time-checks-on-every-walk
Public Function EngineQuote_SelfCheck(ByVal pos As Double, ByVal convert As Boolean, ByVal side As Long) As Long
    Dim t As Double
    Dim predicted As Double
    Dim threshold As Double
    EngineQuote_SelfCheck = 0
    threshold = CheckThreshold()
    If mLocDistance >= mF(QF_BIG) Or mLocDistance <= 2 * threshold Then Exit Function
    t = CDbl(side) * (mLocDistance * 0.5)
    predicted = (mLocV + mLocS * t) + (mLocQ * t) * t
    If EngineQuote_Plain(pos + t, convert) <> QS_PRICED Then Exit Function
    If Abs(mOut(QO_MARGIN) - predicted) > threshold Then EngineQuote_SelfCheck = 1
End Function

' One output of the last plain quote, by its QO_ place.
' Rule: the posted year takes its amounts from the quote that was priced, and prices nothing again.
' Source: record:engine-modules
Public Function EngineQuote_Out(ByVal place As Long) As Double
    If Not mLoaded Then Fault "No year's facts are loaded."
    EngineQuote_Out = mOut(place)
End Function

' The local value with the value of plain replaced.
' Rule: a prediction starts from the exact value of the plain split, not from a rounded copy.
' Source: record:run-time-checks-on-every-walk
' Python: risk_engine.allocation:_valued
Private Function Valued(ByVal value As Double, ByVal a As Long) As Long
    Valued = LNew(value, EngineSchedule.mS(a), EngineSchedule.mQ(a))
End Function

' The three draws and the conversion as local values; their values are the plain split's.
' Rule: the account draws and the conversion caps are schedules in the draw too.
' Source: record:schedule-format
' Python: risk_engine.allocation:local_draws
Private Sub LocalDraws(ByVal d As Long, ByVal convert As Boolean, ByRef taxable As Long, ByRef traditional As Long, _
                       ByRef roth As Long, ByRef conversion As Long)
    Dim pt As Double
    Dim ptr As Double
    Dim pr As Double
    Dim pc As Double
    Dim zero As Long
    Dim leftOver As Long
    Dim used As Long
    Dim unused As Long
    PlainDraws EngineSchedule.mV(d), convert, pt, ptr, pr, pc
    taxable = Valued(pt, Lookup(mSchBrokerage, d))
    traditional = Valued(ptr, Lookup(mSchTraditional, d))
    roth = Valued(pr, Lookup(mSchRoth, d))
    zero = SLOT_ZERO
    If Not convert Then
        conversion = zero
        Exit Sub
    End If
    leftOver = Extreme(RULE_CONVERSION_BALANCE_CAP, zero, LFrom(mOpeningTraditional, traditional), WANT_LARGER)
    conversion = Extreme(RULE_CONVERSION_REQUEST_CAP, leftOver, LConst(mRequested), WANT_SMALLER)
    If mOrder = 2 Then
        used = LMinus(traditional, mMandatory)
        unused = Extreme(RULE_CONVERSION_HEADROOM_CAP, zero, LFrom(mHeadroom, used), WANT_LARGER)
        conversion = Extreme(RULE_CONVERSION_HEADROOM_CAP, conversion, unused, WANT_SMALLER)
    End If
    conversion = Valued(pc, conversion)
End Sub

' The premium credit near the position for one set of Marketplace amounts.
' Rule: the credit can jump at 100% and at 400% of the poverty line, and at the first band.
' Source: record:jump-sources
' Python: risk_engine.quote_local:_premium_credit
Private Function LocalCredit(ByVal magi As Long, ByVal actual As Double, ByVal benchmark As Double, _
                             ByVal poverty As Double, ByVal floorSch As Long, ByVal cliffSch As Long, _
                             ByVal bandSch As Long) As Long
    Dim zero As Long
    Dim atFloor As Long
    Dim atCliff As Long
    Dim eligible As Long
    Dim rate As Long
    Dim contribution As Long
    Dim floored As Long
    Dim credit As Long
    zero = SLOT_ZERO
    If actual <= 0 Or benchmark <= 0 Or poverty <= 0 Then
        LocalCredit = zero
        Exit Function
    End If
    atFloor = Lookup(floorSch, magi)
    atCliff = Lookup(cliffSch, magi)
    eligible = LMul(atFloor, atCliff)
    rate = RatioLookup(bandSch, magi, LConst(poverty))
    contribution = LMul(magi, rate)
    floored = Extreme(RULE_MARKETPLACE_CREDIT_FLOOR, zero, LFrom(benchmark, contribution), WANT_LARGER)
    credit = Extreme(RULE_MARKETPLACE_CAP, LConst(actual), floored, WANT_SMALLER)
    LocalCredit = LMul(eligible, credit)
End Function

' Walk the federal return on local values. Returns the federal tax
' without the NIIT; niit and credit are set, and the measures EngineState reads are handed over.
' Rule: each min and max of the return registers its own switch point.
' Source: record:schedule-format
' Python: risk_engine.quote_local:_federal
Private Function LocalFederal(ByVal share As Long, ByVal traditional As Long, ByVal conversion As Long, _
                              ByVal realized As Long, ByRef niit As Long, ByRef credit As Long) As Long
    Dim zero As Long
    Dim social As Double
    Dim exempt As Double
    Dim interest As Long
    Dim dividends As Long
    Dim beforeSs As Long
    Dim capital As Long
    Dim provisional As Long
    Dim taxableSs As Long
    Dim overLow As Long
    Dim band As Long
    Dim lower As Long
    Dim overHigh As Long
    Dim gains As Long
    Dim ordinary As Long
    Dim agi As Long
    Dim deduction As Long
    Dim above As Long
    Dim onePerson As Long
    Dim ordinaryTaxable As Long
    Dim ordinaryTax As Long
    Dim taxable As Long
    Dim gainTaxable As Long
    Dim under As Long
    Dim stacked As Long
    Dim gainsTax As Long
    Dim capped As Long
    Dim investment As Long
    Dim over As Long
    Dim phased As Long
    Dim exemption As Long
    Dim amtIncome As Long
    Dim preferential As Long
    Dim splitRates As Long
    Dim splitGains As Long
    Dim splitTotal As Long
    Dim fullRates As Long
    Dim tentative As Long
    Dim amt As Long
    Dim magi As Long
    Dim stateCredit As Long
    Dim federal As Long
    Dim sameAmounts As Boolean
    zero = SLOT_ZERO
    social = mF(QF_SOCIAL_SECURITY)
    exempt = mF(QF_TAX_EXEMPT_INTEREST)
    interest = LScale(mF(QF_INVESTMENT_INTEREST), share)
    dividends = LScale(mF(QF_QUALIFIED_DIVIDENDS), share)
    ' Income
    beforeSs = LAdd(LAdd(LPlus(traditional, mF(QF_ORDINARY_INCOME)), conversion), interest)
    capital = Extreme(RULE_FEDERAL_LOSS_LIMIT, LConst(-mF(QF_LOSS_LIMIT)), LMinus(realized, mF(QF_OPENING_FEDERAL_LOSS)), WANT_LARGER)
    provisional = LPlus(LPlus(LAdd(LAdd(beforeSs, capital), dividends), exempt), 0.5 * social)
    ' SocialSecurity
    taxableSs = zero
    If social <> 0 Then
        overLow = Extreme(RULE_SOCIAL_SECURITY_LOW, zero, LMinus(provisional, mF(QF_SS_LOW)), WANT_LARGER)
        band = Extreme(RULE_SOCIAL_SECURITY_HIGH, overLow, LConst(mF(QF_SS_HIGH) - mF(QF_SS_LOW)), WANT_SMALLER)
        lower = Extreme(RULE_SOCIAL_SECURITY_PLATEAU, LScale(mF(QF_SS_LOW_RATE), band), _
                     LConst(mF(QF_SS_LOW_RATE) * social), WANT_SMALLER)
        overHigh = Extreme(RULE_SOCIAL_SECURITY_HIGH, zero, LMinus(provisional, mF(QF_SS_HIGH)), WANT_LARGER)
        taxableSs = Extreme(RULE_SOCIAL_SECURITY_CAP, LConst(mF(QF_SS_HIGH_RATE) * social), _
                         LAdd(lower, LScale(mF(QF_SS_HIGH_RATE), overHigh)), WANT_SMALLER)
    End If
    ' OrdinaryChartTax
    gains = Extreme(RULE_GAIN_SIGN, zero, capital, WANT_LARGER)
    ordinary = LAdd(LAdd(beforeSs, taxableSs), Extreme(RULE_GAIN_SIGN, zero, capital, WANT_SMALLER))
    agi = LAdd(LAdd(ordinary, gains), dividends)
    deduction = LConst(mF(QF_FEDERAL_DEDUCTION))
    If mF(QF_SENIOR_PEOPLE) <> 0 Then
        above = Extreme(RULE_SENIOR_PHASE_OUT, zero, LMinus(agi, mF(QF_SENIOR_PHASEOUT_START)), WANT_LARGER)
        onePerson = Extreme(RULE_SENIOR_DEDUCTION_GONE, zero, _
                    LFrom(mF(QF_SENIOR_AMOUNT), LScale(mF(QF_SENIOR_PHASEOUT_RATE), above)), WANT_LARGER)
        deduction = LAdd(deduction, LScale(mF(QF_SENIOR_PEOPLE), onePerson))
    End If
    ordinaryTaxable = Extreme(RULE_FEDERAL_DEDUCTION, zero, LSub(ordinary, deduction), WANT_LARGER)
    ordinaryTax = Lookup(mSchOrdinary, ordinaryTaxable)
    ' GainsChartTax
    taxable = Extreme(RULE_TAXABLE_INCOME_FLOOR, zero, LSub(agi, deduction), WANT_LARGER)
    gainTaxable = Extreme(RULE_GAIN_TAXABLE_FLOOR, zero, LSub(LSub(agi, deduction), ordinaryTaxable), WANT_LARGER)
    under = Lookup(mSchGains, ordinaryTaxable)
    stacked = LSub(Lookup(mSchGains, LAdd(ordinaryTaxable, gainTaxable)), under)
    capped = Extreme(RULE_GAINS_TAX_CAP, stacked, LSub(Lookup(mSchOrdinary, taxable), ordinaryTax), WANT_SMALLER)
    gainsTax = Extreme(RULE_GAINS_TAX_FLOOR, zero, capped, WANT_LARGER)
    ' Niit
    investment = Extreme(RULE_NIIT_INCOME_FLOOR, zero, LAdd(LAdd(interest, dividends), capital), WANT_LARGER)
    over = Extreme(RULE_NIIT_THRESHOLD, zero, LMinus(agi, mF(QF_NIIT_THRESHOLD)), WANT_LARGER)
    niit = LScale(mF(QF_NIIT_RATE), Extreme(RULE_NIIT_SWITCH, investment, over, WANT_SMALLER))
    ' Amt
    phased = LScale(mF(QF_AMT_PHASEOUT_RATE), Extreme(RULE_AMT_PHASE_OUT, zero, LMinus(agi, mF(QF_AMT_PHASEOUT)), WANT_LARGER))
    exemption = Extreme(RULE_AMT_EXEMPTION_GONE, zero, LFrom(mF(QF_AMT_EXEMPTION), phased), WANT_LARGER)
    amtIncome = Extreme(RULE_AMT_INCOME_FLOOR, zero, LSub(agi, exemption), WANT_LARGER)
    preferential = Extreme(RULE_AMT_PREFERENTIAL_CAP, amtIncome, LAdd(gains, dividends), WANT_SMALLER)
    splitRates = Lookup(mSchAmt, LSub(amtIncome, preferential))
    splitGains = LSub(Lookup(mSchGains, LAdd(ordinaryTaxable, preferential)), under)
    splitTotal = LAdd(splitRates, splitGains)
    fullRates = Lookup(mSchAmt, amtIncome)
    tentative = Extreme(RULE_AMT_PREFERENTIAL_SWITCH, fullRates, splitTotal, WANT_SMALLER)
    amt = Extreme(RULE_AMT_FLOOR, zero, LSub(LSub(tentative, ordinaryTax), gainsTax), WANT_LARGER)
    ' Magi
    magi = LPlus(LSub(LPlus(agi, social), taxableSs), exempt)
    ' PremiumCredit
    If mMarketplace Then
        credit = LocalCredit(magi, mF(QF_ACA_ACTUAL), mF(QF_ACA_BENCHMARK), mF(QF_ACA_FPL), mCashFloor, _
                             mCashCliff, mCashBands)
    Else
        credit = zero
    End If
    stateCredit = zero
    If mF(QF_HAS_HOUSEHOLD) <> 0 Then
        sameAmounts = (mF(QF_HH_ACTUAL) = mF(QF_ACA_ACTUAL) And mF(QF_HH_BENCHMARK) = mF(QF_ACA_BENCHMARK) _
                       And mF(QF_HH_FPL) = mF(QF_ACA_FPL))
        If sameAmounts Then
            stateCredit = credit
        Else
            stateCredit = LocalCredit(magi, mF(QF_HH_ACTUAL), mF(QF_HH_BENCHMARK), mF(QF_HH_FPL), mHomeFloor, _
                                      mHomeCliff, mHomeBands)
        End If
    End If
    federal = LAdd(LAdd(ordinaryTax, gainsTax), amt)
    EngineState_Measures agi, taxableSs, traditional, conversion, realized, capital, LSub(federal, stateCredit), share
    LocalFederal = federal
End Function

' The split knots in ascending order, each once: the account schedules' knots and, with a
' conversion, the draws at which a conversion cap is reached.
' Rule: account segments, conversion caps and exhaustion points are rule changes in the draw.
' Source: record:schedule-format
' Python: risk_engine.allocation:split_knots
Private Function SplitKnots(ByVal convert As Boolean, ByRef knots() As Double) As Long
    Dim found(1 To 12) As Double
    Dim total As Long
    Dim targets(1 To 4) As Double
    Dim targetCount As Long
    Dim k As Long
    Dim j As Long
    Dim x As Double
    Dim kept As Long
    found(1) = mBrokerLow
    found(2) = mBrokerHigh
    found(3) = mMandatory
    found(4) = mTraditionalHigh
    found(5) = mCapacity
    total = 5
    If convert Then
        targets(1) = mOpeningTraditional
        targets(2) = mOpeningTraditional - mRequested
        targetCount = 2
        If mOrder = 2 Then
            targets(3) = mMandatory + mHeadroom
            targets(4) = (mMandatory + mHeadroom) - mRequested
            targetCount = 4
        End If
        For k = 1 To targetCount
            If mMandatory < targets(k) And targets(k) < mBrokerLow Then
                total = total + 1
                found(total) = targets(k)
            ElseIf mBrokerLow < targets(k) And targets(k) < mTraditional Then
                total = total + 1
                found(total) = targets(k) + mTaxable
            End If
        Next k
    End If
    For k = 2 To total
        x = found(k)
        j = k - 1
        Do While j >= 1
            If found(j) <= x Then Exit Do
            found(j + 1) = found(j)
            j = j - 1
        Loop
        found(j + 1) = x
    Next k
    kept = 0
    For k = 1 To total
        If mMandatory <= found(k) And found(k) <= mCapacity Then
            If kept = 0 Then
                kept = kept + 1
                knots(kept) = found(k)
            ElseIf knots(kept) <> found(k) Then
                kept = kept + 1
                knots(kept) = found(k)
            End If
        End If
    Next k
    SplitKnots = kept
End Function

' The nearest split knot strictly between the position and T0 past it.
' Rule: a knot closer than the probe offset would hide the piece beyond it, so it is looked for first.
' Source: record:schedule-format
' Python: risk_engine.allocation:knot_ahead
Private Function KnotAhead(ByVal pos As Double, ByVal side As Long, ByVal convert As Boolean, _
                           ByRef found As Boolean) As Double
    Dim knots(1 To 12) As Double
    Dim itemCount As Long
    Dim k As Long
    Dim gap As Double
    Dim best As Double
    found = False
    itemCount = SplitKnots(convert, knots)
    For k = 1 To itemCount
        gap = CDbl(side) * (knots(k) - pos)
        If 0 < gap And gap < EngineSchedule.mT0 Then
            If Not found Or gap < best Then
                best = gap
                KnotAhead = knots(k)
                found = True
            End If
        End If
    Next k
End Function

' The local quote at pos on the trace of the side. In Python: quote_local.local_quote after its knot check.
' Rule: a schedule gives the value, the piece just after the draw and the distance to the next change.
' Source: record:schedule-format
Private Function LocalAt(ByVal pos As Double, ByVal convert As Boolean, ByVal side As Long) As Long
    Dim draw As Long
    Dim taxable As Long
    Dim traditional As Long
    Dim roth As Long
    Dim conversion As Long
    Dim realized As Long
    Dim share As Long
    Dim kept As Double
    Dim slope As Double
    Dim basisSold As Double
    Dim gain As Double
    Dim soldInterest As Double
    Dim soldDividends As Double
    Dim federal As Long
    Dim niit As Long
    Dim credit As Long
    Dim stateTax As Long
    Dim total As Long
    Dim beforeTax As Long
    Dim piece As Long
    Dim nearest As Double
    Dim k As Long
    EngineSchedule_Reset side
    If pos > mCapacity Then
        EngineSchedule_Refuse QS_DRAW_ABOVE_CAPACITY
        LocalAt = EngineSchedule.mStatus
        Exit Function
    End If
    ' Allocation
    draw = LNew(pos, 1, 0)
    LocalDraws draw, convert, taxable, traditional, roth, conversion
    realized = LScale(1 - mF(QF_BASIS_RATIO), taxable)
    PooledSale mF(QF_TAXABLE_AVAILABLE), 0, mF(QF_BASIS_RATIO), EngineSchedule.mV(taxable), 0, 0, kept, basisSold, gain, _
        soldInterest, soldDividends
    If mF(QF_TAXABLE_AVAILABLE) > 0 Then
        slope = -EngineSchedule.mS(taxable) / mF(QF_TAXABLE_AVAILABLE)
    Else
        slope = 0
    End If
    share = LNew(kept, slope, 0)
    ' Income to PremiumCredit
    federal = LocalFederal(share, traditional, conversion, realized, niit, credit)
    ' StateTax
    If mStateKind <> STATE_NONE Then
        stateTax = EngineState_Local()
    Else
        stateTax = SLOT_ZERO
    End If
    ' Total
    total = LPlus(LAdd(LPlus(LAdd(federal, niit), mF(QF_PAYROLL_TAX)), stateTax), EngineState_PayrollCharge())
    ' Margin
    beforeTax = LMinus(LPlus(LMinus(LPlus(LAdd(LAdd(taxable, traditional), roth), mF(QF_CASH_INCOME)), mF(QF_REQUIRED_SPENDING)), mF(QF_HSA_PAID)), mF(QF_OPENING_TAX_PAYABLE))
    piece = LAdd(LSub(beforeTax, total), credit)
    EngineSchedule_SetQuadratic (EngineSchedule.mQ(piece) <> 0)
    mLocV = EngineSchedule.mV(piece)
    mLocS = EngineSchedule.mS(piece)
    mLocQ = EngineSchedule.mQ(piece)
    mLocQuadratic = EngineSchedule_Quadratic()
    nearest = EngineSchedule_Nearest()
    mLocDistance = nearest
    mLocChanges = 0
    For k = 1 To EngineSchedule.mChTotal
        If EngineSchedule.mChDistance(k) - nearest <= EngineSchedule.mNear Then
            mLocChanges = mLocChanges + 1
            mLocChDistance(mLocChanges) = EngineSchedule.mChDistance(k)
            mLocChRule(mLocChanges) = EngineSchedule.mChRule(k)
            mLocChJump(mLocChanges) = EngineSchedule.mChJump(k)
            mLocChOwner(mLocChanges) = EngineSchedule.mChOwner(k)
        End If
    Next k
    If EngineSchedule.mStatus = QS_PRICED Then
        k = PlainQuote(pos, convert)
        mLocValue = mOut(QO_MARGIN)
    End If
    LocalAt = EngineSchedule.mStatus
End Function

' The local quote at pos, from the piece beyond a split knot when one lies less than T0 ahead.
' In Python: quote_local.local_quote after its first checks, and _from_knot, which calls local_quote
' again at the knot (so a knot within T0 of that knot is followed in turn).
' Rule: a value "just after" a point is read on the piece beyond a knot that lies closer than T0.
' Source: record:schedule-format
Private Function LocalQuote(ByVal pos As Double, ByVal convert As Boolean, ByVal side As Long) As Long
    Dim knot As Double
    Dim ahead As Boolean
    Dim gap As Double
    Dim shift As Double
    Dim v As Double
    Dim s As Double
    Dim q As Double
    Dim k As Long
    knot = KnotAhead(pos, side, convert, ahead)
    If Not ahead Then
        LocalQuote = LocalAt(pos, convert, side)
        Exit Function
    End If
    If LocalQuote(knot, convert, side) <> QS_PRICED Then
        LocalQuote = EngineSchedule.mStatus
        Exit Function
    End If
    gap = knot - pos
    shift = Abs(gap)
    v = mLocV
    s = mLocS
    q = mLocQ
    mLocV = (v - s * gap) + (q * gap) * gap
    mLocS = s - ((2 * q) * gap)
    mLocDistance = mLocDistance + shift
    For k = 1 To mLocChanges
        mLocChDistance(k) = mLocChDistance(k) + shift
    Next k
    k = PlainQuote(pos, convert)
    mLocValue = mOut(QO_MARGIN)
    LocalQuote = EngineSchedule.mStatus
End Function

' Describe the cash margin near one draw. Returns the status; the EngineQuote_Local* readers give
' the result.
' Rule: the walk predicts from this piece, and the full quote then decides.
' Source: record:search-tolerances
' Python: risk_engine.quote_local:local_quote
Public Function EngineQuote_Local(ByVal pos As Double, ByVal convert As Boolean, ByVal side As Long) As Long
    EngineFunding_RevokeAnnual
    If Not mLoaded Then Fault "No year's facts are loaded."
    EngineSchedule_Reset 1
    mLocChanges = 0
    If mF(QF_MISSOURI_AT_PAR) <> 0 Then
        EngineSchedule_Refuse QS_REVIEW_MISSOURI_AT_PAR
    ElseIf mF(QF_OWNED) <> 0 Then
        EngineSchedule_Refuse QS_REVIEW_OWNED
    ElseIf side <> 1 And side <> -1 Then
        EngineSchedule_Refuse QS_BAD_SIDE
    ElseIf mStateKind = STATE_NOT_PORTED Then
        EngineSchedule_Refuse QS_NOT_PORTED
    ElseIf Not mOrdered Then
        EngineSchedule_Refuse QS_TAKEOVER_ORDER
    End If
    If EngineSchedule.mStatus <> QS_PRICED Then
        EngineQuote_Local = EngineSchedule.mStatus
        Exit Function
    End If
    EngineQuote_Local = LocalQuote(pos, convert, side)
End Function

' The plain margin at the position of the last local quote. In Python: LocalQuote.value.
' Rule: the first answer of a local quote is the value at the draw itself.
' Source: record:schedule-format
Public Function EngineQuote_LocalValue() As Double
    If Not mLoaded Then Fault "No year's facts are loaded."
    EngineQuote_LocalValue = mLocValue
End Function

' One part of the piece of the last local quote: 1 value, 2 slope, 3 curvature. In Python: LocalQuote.piece.
' Rule: the second answer of a local quote is its piece: a line or a quadratic.
' Source: record:schedule-format
Public Function EngineQuote_LocalPiece(ByVal part As Long) As Double
    If Not mLoaded Then Fault "No year's facts are loaded."
    If part = 1 Then
        EngineQuote_LocalPiece = mLocV
    ElseIf part = 2 Then
        EngineQuote_LocalPiece = mLocS
    Else
        EngineQuote_LocalPiece = mLocQ
    End If
End Function

' The distance to the nearest change of the last local quote. In Python: LocalQuote.distance.
' Rule: the third answer of a local quote is the distance to the next rule change.
' Source: record:schedule-format
Public Function EngineQuote_LocalDistance() As Double
    If Not mLoaded Then Fault "No year's facts are loaded."
    EngineQuote_LocalDistance = mLocDistance
End Function

' Whether the last local quote's piece is quadratic. In Python: LocalQuote.quadratic.
' Rule: the requests that pay on a quadratic piece can form two ranges, so the walk must know.
' Source: record:schedule-format
Public Function EngineQuote_LocalQuadratic() As Boolean
    If Not mLoaded Then Fault "No year's facts are loaded."
    EngineQuote_LocalQuadratic = mLocQuadratic
End Function

' The number of nearest changes of the last local quote. In Python: len(LocalQuote.changes).
' Rule: rule changes at one place are all listed, each under its own name.
' Source: record:jump-sources
Public Function EngineQuote_LocalChanges() As Long
    If Not mLoaded Then Fault "No year's facts are loaded."
    EngineQuote_LocalChanges = mLocChanges
End Function

' The distance of nearest change k of the last local quote.
' Rule: the distance to a rule change is in draw space.
' Source: record:schedule-format
Public Function EngineQuote_ChangeDistance(ByVal k As Long) As Double
    If Not mLoaded Then Fault "No year's facts are loaded."
    EngineQuote_ChangeDistance = mLocChDistance(k)
End Function

' The rule code of nearest change k of the last local quote.
' Rule: rule changes at one place are all listed, each under its own name.
' Source: record:jump-sources
Public Function EngineQuote_ChangeRule(ByVal k As Long) As Long
    If Not mLoaded Then Fault "No year's facts are loaded."
    EngineQuote_ChangeRule = mLocChRule(k)
End Function

' Whether nearest change k of the last local quote is a jump.
' Rule: only a jump makes the cents beside it legal requests.
' Source: record:schedule-format
Public Function EngineQuote_ChangeJump(ByVal k As Long) As Boolean
    If Not mLoaded Then Fault "No year's facts are loaded."
    EngineQuote_ChangeJump = mLocChJump(k)
End Function

' The owner code of nearest change k of the last local quote.
' Rule: the inclusive side of a knot says which piece owns the value exactly at it.
' Source: record:schedule-format
Public Function EngineQuote_ChangeOwner(ByVal k As Long) As Long
    If Not mLoaded Then Fault "No year's facts are loaded."
    EngineQuote_ChangeOwner = mLocChOwner(k)
End Function

Attribute VB_Name = "EngineState"
Option Explicit

' The year's state income tax: California, Kansas (shared), Oregon and Missouri, priced by one
' composition. Python: tools/risk_engine/state_schedules.py (_california, _kansas, _oregon,
' _missouri, price_state, refuse_request, state_local).
'
' The composition runs on EngineSchedule's slots. In plain mode (EngineState_PricePoint) every
' operation is the value at one point, as _Ops(None) computes it, and the return's lines are
' kept; in trace mode (EngineState_Local) the operations carry slope and curvature and note each
' rule change ahead, as _Ops(trace) does. The state schedules are the first ones the year loads
' (EngineQuote_Load), in the order year_schedules gives them.
'
' Invariants: the plain tax is a function of the measures and the year's facts only; a
' refusal sets the first reason Python raises (EngineSchedule_Refuse keeps the first) and
' computes on, so no division or error follows from it; operations with side effects (a
' lookup or a switch notes a change) run one by one in Python's order.

Private mScheduleCount As Long
' The results of the last plain price.
' Public for the annual loop, which reads it with the module in front. Only this module writes it (port rule 25).
Public mPlainAgi As Double
Public mPlainTaxable As Double
Public mPlainCredit As Double
Public mPlainCapital As Double
Private mPlainBefore As Double
Public mPlainTax As Double
Public mPlainPayroll As Double
Private mHasCapital As Boolean

' The local measures the federal steps filled, as slots.
Private mSlotAgi As Long
Private mSlotTaxableSs As Long
Private mSlotTraditional As Long
Private mSlotConversion As Long
Private mSlotRealized As Long
Private mSlotCapital As Long
Private mSlotEligible As Long
Private mSlotShare As Long

' The notes of the last composition. Python: _Ops.note.
Private mNoteAgi As Double
Private mNoteTaxable As Double
Private mNoteCredit As Double
Private mNoteCapital As Double
Private mNoteBefore As Double
Private mHasTaxableNote As Boolean
Private mHasCreditNote As Boolean

' Remember how many state schedules the year loaded; they are schedules 1 to total.
' Rule: the state schedules come first in the store, in the order the year loads them.
' Source: record:s3-one-state-form
Public Sub EngineState_Bind(ByVal total As Long)
    mScheduleCount = total
End Sub

' Whether a number is finite: infinity and not-a-number fail x - x = 0.
' Rule: a measure that is not finite is refused, so each one is tested.
' Source: record:s3-one-state-form
Private Function IsFiniteNumber(ByVal x As Double) As Boolean
    IsFiniteNumber = (x - x = 0)
End Function

' The year's state is a shared quote (Kansas, Oregon or Missouri).
' Rule: Kansas, Oregon and Missouri price a household's shared facts; California has its own form.
' Source: record:s3-one-state-form
Private Function IsShared() As Boolean
    Dim kind As Long
    kind = EngineQuote.mStateKind
    IsShared = (kind = STATE_KANSAS Or kind = STATE_OREGON Or kind = STATE_MISSOURI)
End Function

' The employee state payroll charge, which does not depend on the draw. In Python: quote_local._state_payroll
' and the payroll of price_state.
' Rule: California lists its disability insurance rate; Florida and Texas charge no payroll tax.
' Source: doc:docs/model-methods.md#tax-rates-and-healthcare-credits
' Python: risk_engine.quote_local:_state_payroll
Public Function EngineState_PayrollCharge() As Double
    Dim kind As Long
    kind = EngineQuote.mStateKind
    If kind = STATE_CALIFORNIA Then
        If EngineQuote.mF(QF_CA_HAS_SDI_RATE) <> 0 Then EngineState_PayrollCharge = EngineQuote.mF(QF_SDI)
    ElseIf IsShared() Then
        EngineState_PayrollCharge = EngineQuote.mF(QF_SDI)
    End If
End Function

' The part of a sale-zero income amount that what stays invested earns.
' Rule: retained interest and dividends are the share kept times the amount.
' Source: record:s3-one-state-form, record:h2-brokerage-income-on-what-a-sale-leaves-invested
' Python: risk_engine.state_schedules:_kept
Private Function KeptSlot(ByVal amount As Double) As Long
    KeptSlot = LScale(amount, mSlotShare)
End Function

' A local value of zero.
' Rule: a floor at zero is a max of two values, so it registers its own switch point.
' Source: record:schedule-format
Private Function ZeroSlot() As Long
    ZeroSlot = LConst(0)
End Function

' Keep one line of the return; the value at the point is the slot's value.
' Rule: the posted year reads the same lines the quote made, so a quote equals its posting.
' Source: record:s3-one-state-form
Private Sub NoteLine(ByVal lineName As String, ByVal a As Long)
    Select Case lineName
        Case "state_agi"
            mNoteAgi = EngineSchedule.mV(a)
        Case "taxable"
            mNoteTaxable = EngineSchedule.mV(a)
            mHasTaxableNote = True
        Case "credit"
            mNoteCredit = EngineSchedule.mV(a)
            mHasCreditNote = True
        Case "capital"
            mNoteCapital = EngineSchedule.mV(a)
        Case "before_credit"
            mNoteBefore = EngineSchedule.mV(a)
    End Select
End Sub

' A California formula exemption credit at one AGI, by the return's formula.
' Rule: the credit falls by a step for each started interval of rounded AGI above the threshold.
' Source: doc:docs/development/model-contracts.md#california-exemption-credit-steps, record:s3-one-state-form
' Python: risk_engine.state_schedules:_formula_credit
Private Function FormulaCredit(ByVal federalAgi As Double) As Double
    Dim reduction As Double
    Dim excess As Double
    Dim steps As Double
    If EngineQuote.mF(QF_CA_POLICY_V1) <> 0 Then
        reduction = (EngineQuote.mF(QF_CA_CREDIT_REDUCTION) * PyMax(0, federalAgi - EngineQuote.mF(QF_CA_CREDIT_THRESHOLD))) _
            / EngineQuote.mF(QF_CA_CREDIT_STEP)
        FormulaCredit = PyMax(0, EngineQuote.mF(QF_CA_CREDIT_COUNT) * (EngineQuote.mF(QF_CA_CREDIT) - reduction))
        Exit Function
    End If
    excess = PyMax(0, Int(federalAgi + 0.5) - EngineQuote.mF(QF_CA_CREDIT_THRESHOLD))
    steps = -Int(-(excess / EngineQuote.mF(QF_CA_CREDIT_STEP)))
    FormulaCredit = EngineQuote.mF(QF_CA_CREDIT_COUNT) * PyMax(0, EngineQuote.mF(QF_CA_CREDIT) - _
        EngineQuote.mF(QF_CA_CREDIT_REDUCTION) * steps)
End Function

' California (state_plain.py:52-66): its own loss limit, chart, surcharge and credit.
' Rule: gains count as ordinary income, Social Security is left out, and HSA savings are added back.
' Source: doc:docs/model-methods.md#tax-rates-and-healthcare-credits
' Python: risk_engine.state_schedules:_california
Private Function PriceCalifornia() As Long
    Dim capital As Long
    Dim beforeSs As Long
    Dim agi As Long
    Dim taxable As Long
    Dim surcharge As Long
    Dim charted As Long
    Dim before As Long
    Dim credit As Long
    Dim excess As Long
    capital = Max2(RULE_CALIFORNIA_LOSS_LIMIT, LConst(-EngineQuote.mF(QF_LOSS_LIMIT)), _
                   LSub(mSlotRealized, LConst(EngineQuote.mF(QF_OPENING_CA_LOSS))))
    beforeSs = LAdd(LAdd(LAdd(LConst(EngineQuote.mF(QF_ORDINARY_INCOME)), mSlotTraditional), mSlotConversion), _
                    KeptSlot(EngineQuote.mF(QF_INVESTMENT_INTEREST)))
    NoteLine "capital", capital
    agi = LAdd(LAdd(LAdd(beforeSs, LConst(EngineQuote.mF(QF_HSA_CONTRIBUTION))), capital), _
               KeptSlot(EngineQuote.mF(QF_QUALIFIED_DIVIDENDS)))
    NoteLine "state_agi", agi
    taxable = Max2(RULE_CALIFORNIA_DEDUCTION, ZeroSlot(), LSub(agi, LConst(EngineQuote.mF(QF_CA_DEDUCTION))))
    NoteLine "taxable", taxable
    surcharge = Max2(RULE_CALIFORNIA_SURCHARGE, ZeroSlot(), LSub(taxable, LConst(EngineQuote.mF(QF_CA_SURTAX_THRESHOLD))))
    charted = Lookup(1, taxable)
    before = LAdd(charted, LScale(EngineQuote.mF(QF_CA_SURTAX_RATE), surcharge))
    NoteLine "before_credit", before
    If EngineSchedule.mPlain Then
        credit = LConst(FormulaCredit(EngineSchedule.mV(mSlotAgi)))
    ElseIf EngineQuote.mF(QF_CA_POLICY_V1) = 0 Then
        If EngineQuote.mF(QF_CA_STEPS_REVIEW) <> 0 Or mScheduleCount < 2 Then
            EngineSchedule_Refuse QS_REVIEW_CALIFORNIA_STEPS
            credit = ZeroSlot()
        Else
            credit = Lookup(2, mSlotAgi)
        End If
    Else
        excess = Max2(RULE_CALIFORNIA_PHASE_OUT_START, ZeroSlot(), _
                      LSub(mSlotAgi, LConst(EngineQuote.mF(QF_CA_CREDIT_THRESHOLD))))
        credit = Max2(RULE_CALIFORNIA_PHASE_OUT_END, ZeroSlot(), LSub( _
            LConst(EngineQuote.mF(QF_CA_CREDIT_COUNT) * EngineQuote.mF(QF_CA_CREDIT)), _
            LScale((EngineQuote.mF(QF_CA_CREDIT_COUNT) * EngineQuote.mF(QF_CA_CREDIT_REDUCTION)) / _
                   EngineQuote.mF(QF_CA_CREDIT_STEP), excess)))
    End If
    NoteLine "credit", credit
    PriceCalifornia = Max2(RULE_CALIFORNIA_CREDIT_FLOOR, ZeroSlot(), LSub(before, credit))
End Function

' Kansas (kansas_tax.py:158-171) for the shared quote: Kansas AGI on one chart.
' Rule: Kansas leaves out all taxable Social Security.
' Source: doc:docs/model-methods.md#missouri-and-a-couples-benefits
' Python: risk_engine.state_schedules:_kansas
Private Function PriceKansas() As Long
    Dim agi As Long
    agi = LSub(mSlotAgi, mSlotTaxableSs)
    NoteLine "state_agi", agi
    PriceKansas = Lookup(1, agi)
End Function

' Oregon (oregon_shared_quote.py:89-97): capped federal-tax subtraction, chart, credit.
' Rule: the federal tax subtraction is capped by AGI tier, and a credit ends at an AGI limit.
' Source: record:jump-sources, law:or.exemption_credit.federal_agi_limit_per_filer, law:or.federal_tax_subtraction.first_step_per_filer
' Python: risk_engine.state_schedules:_oregon
Private Function PriceOregon() As Long
    Dim eligible As Long
    Dim tier As Long
    Dim subtraction As Long
    Dim agi As Long
    Dim taxable As Long
    Dim charted As Long
    Dim credit As Long
    eligible = Max2(RULE_OREGON_ELIGIBLE_TAX_FLOOR, ZeroSlot(), mSlotEligible)
    tier = Lookup(1, mSlotAgi)
    subtraction = Min2(RULE_OREGON_SUBTRACTION_CAP, eligible, tier)
    agi = LSub(mSlotAgi, mSlotTaxableSs)
    NoteLine "state_agi", agi
    taxable = Max2(RULE_OREGON_TAXABLE_FLOOR, ZeroSlot(), _
                   LSub(LSub(agi, LConst(EngineQuote.mF(QF_OR_DEDUCTION))), subtraction))
    NoteLine "taxable", taxable
    charted = Lookup(2, taxable)
    credit = Lookup(3, mSlotAgi)
    NoteLine "credit", credit
    PriceOregon = Max2(RULE_OREGON_CREDIT_FLOOR, ZeroSlot(), LSub(charted, credit))
End Function

' One owner's federal AGI, floored at zero and capped at the return's, less the owner's share of
' the gain subtraction. In Python: the owners comprehension of _missouri.
' Rule: each owner has their own Missouri income, because a joint return taxes each on it.
' Source: doc:docs/model-methods.md#missouri-and-a-couples-benefits
Private Function MissouriOwner(ByVal owner As Long, ByVal gain As Long, ByVal portion As Double) As Long
    Dim inner As Long
    Dim capped As Long
    Dim outer As Long
    inner = Max2(RULE_MISSOURI_OWNER_AGI_FLOOR, ZeroSlot(), owner)
    capped = Min2(RULE_MISSOURI_OWNER_AGI_CAP, mSlotAgi, inner)
    outer = Max2(RULE_MISSOURI_OWNER_AGI_FLOOR, ZeroSlot(), capped)
    MissouriOwner = LSub(outer, LScale(portion, gain))
End Function

' One owner's Missouri tax: the 2027 chart on amount / scale, times scale. In Python: owner_tax in _missouri.
' Rule: the 2027 chart is read on income divided by the year's scale, and the tax is times the scale.
' Source: record:s3-one-state-form
Private Function OwnerTax(ByVal chart As Long, ByVal amount As Long, ByVal factor As Double) As Long
    OwnerTax = LScale(factor, Lookup(chart, LDiv(amount, factor)))
End Function

' Missouri (missouri_shared_quote.py:77-105, missouri_tax.py:198-231) owner by owner.
' Rule: each spouse is taxed on their own income; benefits are free from age 62.
' Source: doc:docs/model-methods.md#missouri-and-a-couples-benefits
' Python: risk_engine.state_schedules:_missouri
Private Function PriceMissouri() As Long
    Dim gain As Long
    Dim joint As Boolean
    Dim sharedHalf As Long
    Dim first As Long
    Dim owner1 As Long
    Dim owner2 As Long
    Dim primaryExempt As Boolean
    Dim exempt As Long
    Dim ownBenefits As Long
    Dim agi As Long
    Dim phaseOut As Long
    Dim capped As Long
    Dim pension As Long
    Dim eligible As Long
    Dim tier As Long
    Dim deduction As Long
    Dim remaining As Long
    Dim taxable As Long
    Dim factor As Double
    Dim percent As Long
    Dim firstTaxable As Long
    Dim primaryTax As Long
    Dim spouseTax As Long
    If EngineQuote.mF(QF_HAS_HOUSEHOLD) = 0 Then
        EngineSchedule_Refuse QS_REVIEW_MISSOURI_HOUSEHOLD
        PriceMissouri = ZeroSlot()
        Exit Function
    End If
    gain = Max2(RULE_MISSOURI_GAIN_SUBTRACTION, ZeroSlot(), mSlotCapital)
    joint = (EngineQuote.mF(QF_STATE_JOINT) <> 0)
    ' Taxable benefits belong to whoever receives them. Each person's part is exempt from that person's own 62.
    primaryExempt = (EngineQuote.mF(QF_STATE_PRIMARY_AGE) >= 62)
    If primaryExempt Then exempt = mSlotTaxableSs Else exempt = ZeroSlot()
    If joint Then
        ownBenefits = LScale(EngineQuote.mF(QF_HH_PRIMARY_BENEFIT_SHARE), mSlotTaxableSs)
        If primaryExempt <> (EngineQuote.mF(QF_STATE_SPOUSE_AGE) >= 62) Then
            If primaryExempt Then exempt = ownBenefits Else exempt = LSub(mSlotTaxableSs, ownBenefits)
        End If
        sharedHalf = LScale(0.5, LAdd(LAdd(LAdd(LConst(EngineQuote.mF(QF_HH_OTHER_INCOME)), _
            KeptSlot(EngineQuote.mF(QF_INVESTMENT_INTEREST))), KeptSlot(EngineQuote.mF(QF_QUALIFIED_DIVIDENDS))), _
            mSlotCapital))
        first = LConst(EngineQuote.mF(QF_HH_PRIMARY_WAGES) - EngineQuote.mF(QF_HH_PRIMARY_DEFERRAL) _
            - EngineQuote.mF(QF_HH_PRIMARY_HSA))
        If EngineQuote.mF(QF_HH_ACCOUNT_OWNER) = 1 Then first = LAdd(first, LAdd(mSlotTraditional, mSlotConversion))
        first = LAdd(LAdd(first, sharedHalf), ownBenefits)
        owner2 = LSub(mSlotAgi, first)
        owner1 = MissouriOwner(first, gain, 0.5)
        owner2 = MissouriOwner(owner2, gain, 0.5)
        agi = LAdd(owner1, owner2)
    Else
        owner1 = MissouriOwner(mSlotAgi, gain, 1)
        agi = owner1
    End If
    NoteLine "state_agi", agi
    phaseOut = Max2(RULE_MISSOURI_PENSION_PHASE_OUT, ZeroSlot(), _
                    LSub(LSub(agi, mSlotTaxableSs), LConst(EngineQuote.mF(QF_MO_PENSION_LIMIT))))
    capped = Min2(RULE_MISSOURI_PENSION_CAP, LConst(EngineQuote.mF(QF_MO_PENSION_CAP)), mSlotTraditional)
    pension = Max2(RULE_MISSOURI_PENSION_FLOOR, ZeroSlot(), LSub(capped, phaseOut))
    eligible = Max2(RULE_MISSOURI_ELIGIBLE_TAX_FLOOR, ZeroSlot(), mSlotEligible)
    tier = Lookup(1, agi)
    deduction = Min2(RULE_MISSOURI_FEDERAL_DEDUCTION_CAP, LConst(EngineQuote.mF(QF_MO_DEDUCTION_CAP)), _
                     LMul(tier, eligible))
    remaining = LSub(LSub(LSub(agi, exempt), pension), deduction)
    taxable = Max2(RULE_MISSOURI_TAXABLE_FLOOR, ZeroSlot(), _
                   LSub(remaining, LConst(EngineQuote.mF(QF_STATE_FEDERAL_DEDUCTION))))
    NoteLine "taxable", taxable
    factor = EngineQuote.mF(QF_STATE_TAX_INDEX) / (1 + EngineQuote.mF(QF_STATE_INFLATION))
    If Not joint Then
        PriceMissouri = OwnerTax(3, taxable, factor)
        Exit Function
    End If
    If EngineSchedule.mPlain Then
        percent = LConst(CDbl(EngineDecimal_OwnerPercent(EngineSchedule.mV(owner1), EngineSchedule.mV(owner2))))
    ElseIf AboveZero(agi) Then
        percent = RatioLookup(2, owner1, agi)
    Else
        ' No income above zero, exactly or by a rounding: there is no taxable income to split.
        percent = LConst(SchValueAt(2, 0))
    End If
    If EngineSchedule.mV(percent) >= 100 Then
        firstTaxable = taxable
    ElseIf EngineSchedule.mV(percent) <= 0 Then
        firstTaxable = ZeroSlot()
    Else
        firstTaxable = LDiv(LMul(taxable, percent), 100)
    End If
    primaryTax = OwnerTax(3, firstTaxable, factor)
    spouseTax = OwnerTax(4, LSub(taxable, firstTaxable), factor)
    PriceMissouri = LAdd(primaryTax, spouseTax)
End Function

' The year's state income tax on the current mode's arithmetic.
' Rule: the quote and the posted year read this one composition.
' Source: record:s3-one-state-form
' Python: risk_engine.state_schedules:_state
Private Function Compose() As Long
    mHasTaxableNote = False
    mHasCreditNote = False
    mNoteAgi = 0
    mNoteTaxable = 0
    mNoteCredit = 0
    mNoteCapital = 0
    mNoteBefore = 0
    Select Case EngineQuote.mStateKind
        Case STATE_CALIFORNIA
            Compose = PriceCalifornia()
        Case STATE_OREGON
            Compose = PriceOregon()
        Case STATE_MISSOURI
            Compose = PriceMissouri()
        Case STATE_KANSAS
            Compose = PriceKansas()
        Case Else
            Compose = ZeroSlot()
    End Select
End Function

' Refuse a request that is not a legal state request.
' Rule: a measure that is not finite, and a negative draw, conversion or benefit, is refused.
' Source: record:s3-one-state-form
' Python: risk_engine.state_schedules:refuse_request
Private Sub RefuseRequest(ByVal agi As Double, ByVal taxableSs As Double, ByVal traditional As Double, _
                          ByVal conversion As Double, ByVal realized As Double, ByVal capital As Double, _
                          ByVal eligible As Double, ByVal share As Double)
    Dim low As Double
    If Not (IsFiniteNumber(agi) And IsFiniteNumber(taxableSs) And IsFiniteNumber(traditional) And _
            IsFiniteNumber(conversion) And IsFiniteNumber(realized) And IsFiniteNumber(capital) And _
            IsFiniteNumber(eligible) And IsFiniteNumber(share)) Then
        EngineSchedule_Refuse QS_STATE_NOT_FINITE
        Exit Sub
    End If
    low = PyMin(PyMin(traditional, conversion), taxableSs)
    If low < 0 Then
        EngineSchedule_Refuse QS_STATE_NEGATIVE
        Exit Sub
    End If
    If IsShared() Then
        If EngineQuote.mF(QF_STATE_YEAR) < EngineQuote.mF(QF_STATE_FIRST_YEAR) Then
            EngineSchedule_Refuse QS_SHARED_FIRST_YEAR
        ElseIf Not (IsFiniteNumber(EngineQuote.mF(QF_STATE_TAX_INDEX)) And _
                    IsFiniteNumber(EngineQuote.mF(QF_STATE_INFLATION))) Then
            EngineSchedule_Refuse QS_SHARED_NOT_FINITE
        End If
    End If
End Sub

' Price one request's state income tax and payroll at one point, keeping the return's lines.
' The arguments are the request's measures.
' Rule: the tax at a point equals the traced schedule at that point, bit for bit.
' Source: record:s3-one-state-form
' Python: risk_engine.state_schedules:price_state
Public Sub EngineState_PricePoint(ByVal agi As Double, ByVal taxableSs As Double, ByVal traditional As Double, _
                                  ByVal conversion As Double, ByVal realized As Double, ByVal capital As Double, _
                                  ByVal eligible As Double, ByVal share As Double)
    Dim found As Long
    Dim wasPlain As Boolean
    Dim kind As Long
    mPlainAgi = 0
    mPlainTaxable = 0
    mPlainCredit = 0
    mPlainCapital = 0
    mPlainBefore = 0
    mPlainTax = 0
    mPlainPayroll = 0
    mHasCapital = False
    kind = EngineQuote.mStateKind
    If kind = STATE_NONE Then Exit Sub
    If IsShared() And EngineQuote.mF(QF_HAS_HOUSEHOLD) = 0 Then
        EngineSchedule_Refuse QS_SHARED_NO_HOUSEHOLD
        Exit Sub
    End If
    RefuseRequest agi, taxableSs, traditional, conversion, realized, capital, eligible, share
    If EngineSchedule.mStatus <> QS_PRICED Then Exit Sub
    wasPlain = EngineSchedule.mPlain
    EngineSchedule_SetPlain True
    mSlotAgi = LConst(agi)
    mSlotTaxableSs = LConst(taxableSs)
    mSlotTraditional = LConst(traditional)
    mSlotConversion = LConst(conversion)
    mSlotRealized = LConst(realized)
    mSlotCapital = LConst(capital)
    mSlotEligible = LConst(eligible)
    mSlotShare = LConst(share)
    found = Compose()
    EngineSchedule_SetPlain wasPlain
    mPlainTax = EngineSchedule.mV(found)
    mPlainAgi = mNoteAgi
    If mHasTaxableNote Then mPlainTaxable = mNoteTaxable
    If mHasCreditNote Then mPlainCredit = mNoteCredit
    mPlainPayroll = EngineState_PayrollCharge()
    If kind = STATE_CALIFORNIA Then
        mPlainCapital = mNoteCapital
        mHasCapital = True
        mPlainBefore = mNoteBefore
    ElseIf kind = STATE_KANSAS Then
        mPlainTaxable = PyMax(0, (mPlainAgi - EngineQuote.mF(QF_KS_DEDUCTION)) - EngineQuote.mF(QF_KS_EXEMPTION))
    End If
End Sub

' The state income tax of the last point. In Python: StateQuoteResult.income_tax.
' Rule: the posted year takes the tax that the quote priced.
' Source: record:s3-one-state-form
Public Function EngineState_IncomeTax() As Double
    EngineState_IncomeTax = mPlainTax
End Function

' The state payroll of the last point. In Python: StateQuoteResult.payroll.
' Rule: the posted year takes the state payroll charge that the quote priced.
' Source: record:s3-one-state-form
Public Function EngineState_Payroll() As Double
    EngineState_Payroll = mPlainPayroll
End Function

' The state AGI of the last point. In Python: StateQuoteResult.state_agi.
' Rule: the posted year takes the state AGI that the quote priced.
' Source: record:s3-one-state-form
Public Function EngineState_Agi() As Double
    EngineState_Agi = mPlainAgi
End Function

' The state taxable income of the last point. In Python: StateQuoteResult.taxable.
' Rule: the posted year takes the taxable income that the quote priced.
' Source: record:s3-one-state-form
Public Function EngineState_Taxable() As Double
    EngineState_Taxable = mPlainTaxable
End Function

' The exemption credit of the last point. In Python: StateQuoteResult.exemption_credit.
' Rule: the posted year takes the credit that the quote priced.
' Source: record:s3-one-state-form
Public Function EngineState_Credit() As Double
    EngineState_Credit = mPlainCredit
End Function

' California's capital income of the last point, zero elsewhere. In Python: StateQuoteResult.capital_income.
' Rule: California's own loss carryforward applies only to California.
' Source: doc:docs/model-methods.md#tax-rates-and-healthcare-credits
Public Function EngineState_Capital() As Double
    EngineState_Capital = mPlainCapital
End Function

' California's closing loss carry of the last point, zero elsewhere. In Python: price_state with detail.
' Rule: California's own loss carryforward applies only to California.
' Source: doc:docs/model-methods.md#tax-rates-and-healthcare-credits
Public Function EngineState_ClosingLoss(ByVal realized As Double) As Double
    If Not mHasCapital Then Exit Function
    EngineState_ClosingLoss = ClosingLoss(realized, EngineQuote.mF(QF_OPENING_CA_LOSS), mPlainCapital, mPlainAgi, _
                                          EngineQuote.mF(QF_CA_DEDUCTION))
End Function

' Hand over the local measures the federal steps filled. In Python: the measures quote_local passes to state_local.
' Rule: state tax reads the measures of the same proposed withdrawal as federal tax.
' Source: doc:docs/development/model-contracts.md#oregon-candidate-tax-and-wages
Public Sub EngineState_Measures(ByVal agi As Long, ByVal taxableSs As Long, ByVal traditional As Long, _
                                ByVal conversion As Long, ByVal realized As Long, ByVal capital As Long, _
                                ByVal eligible As Long, ByVal share As Long)
    mSlotAgi = agi
    mSlotTaxableSs = taxableSs
    mSlotTraditional = traditional
    mSlotConversion = conversion
    mSlotRealized = realized
    mSlotCapital = capital
    mSlotEligible = eligible
    mSlotShare = share
End Sub

' Whether every part of a slot is finite.
' Rule: a measure that is not finite is refused, in its value, slope and curvature.
' Source: record:s3-one-state-form
Private Function SlotFinite(ByVal a As Long) As Boolean
    SlotFinite = IsFiniteNumber(EngineSchedule.mV(a)) And IsFiniteNumber(EngineSchedule.mS(a)) And IsFiniteNumber(EngineSchedule.mQ(a))
End Function

' The state income tax near the position as a slot.
' Rule: the traced schedule and the price at a point use one composition.
' Source: record:s3-one-state-form
' Python: risk_engine.state_schedules:state_local
Public Function EngineState_Local() As Long
    If Not (SlotFinite(mSlotAgi) And SlotFinite(mSlotTaxableSs) And SlotFinite(mSlotTraditional) And SlotFinite(mSlotConversion) _
            And SlotFinite(mSlotRealized) And SlotFinite(mSlotCapital) And SlotFinite(mSlotEligible) And SlotFinite(mSlotShare)) Then
        EngineSchedule_Refuse QS_STATE_NOT_FINITE
        EngineState_Local = ZeroSlot()
        Exit Function
    End If
    EngineState_Local = Compose()
End Function

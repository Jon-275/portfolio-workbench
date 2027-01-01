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

' A local value of zero.
' Rule: a floor at zero is a max of two values, so it registers its own switch point.
' Source: record:schedule-format
Private Function ZeroSlot() As Long
    ZeroSlot = LConst(0)
End Function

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
    excess = Int(federalAgi + 0.5) - EngineQuote.mF(QF_CA_CREDIT_THRESHOLD)
    If Not excess > 0 Then excess = 0
    steps = -Int(-(excess / EngineQuote.mF(QF_CA_CREDIT_STEP)))
    reduction = EngineQuote.mF(QF_CA_CREDIT) - EngineQuote.mF(QF_CA_CREDIT_REDUCTION) * steps
    If Not reduction > 0 Then reduction = 0
    FormulaCredit = EngineQuote.mF(QF_CA_CREDIT_COUNT) * reduction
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
    ' What stays invested keeps its income: state_schedules._kept is the scale by mSlotShare, in place.
    capital = Max2(RULE_CALIFORNIA_LOSS_LIMIT, LConst(-EngineQuote.mF(QF_LOSS_LIMIT)), _
                   LMinus(mSlotRealized, EngineQuote.mF(QF_OPENING_CA_LOSS)))
    beforeSs = LAdd(LAdd(LPlus(mSlotTraditional, EngineQuote.mF(QF_ORDINARY_INCOME)), mSlotConversion), _
                    LScale(EngineQuote.mF(QF_INVESTMENT_INTEREST), mSlotShare))
    mNoteCapital = EngineSchedule.mV(capital)
    agi = LAdd(LAdd(LPlus(beforeSs, EngineQuote.mF(QF_HSA_CONTRIBUTION)), capital), _
               LScale(EngineQuote.mF(QF_QUALIFIED_DIVIDENDS), mSlotShare))
    If EngineQuote.mF(QF_STATE_EXEMPT_INTEREST) <> 0 Then agi = LSub(agi, ExemptInterest())
    mNoteAgi = EngineSchedule.mV(agi)
    taxable = Max2(RULE_CALIFORNIA_DEDUCTION, SLOT_ZERO, LMinus(agi, EngineQuote.mF(QF_CA_DEDUCTION)))
    mNoteTaxable = EngineSchedule.mV(taxable)
    mHasTaxableNote = True
    surcharge = Max2(RULE_CALIFORNIA_SURCHARGE, SLOT_ZERO, LMinus(taxable, EngineQuote.mF(QF_CA_SURTAX_THRESHOLD)))
    charted = Lookup(1, taxable)
    before = LAdd(charted, LScale(EngineQuote.mF(QF_CA_SURTAX_RATE), surcharge))
    mNoteBefore = EngineSchedule.mV(before)
    If EngineSchedule.mPlain Then
        credit = LConst(FormulaCredit(EngineSchedule.mV(mSlotAgi)))
    ElseIf EngineQuote.mF(QF_CA_POLICY_V1) = 0 Then
        If EngineQuote.mF(QF_CA_STEPS_REVIEW) <> 0 Or mScheduleCount < 2 Then
            EngineSchedule_Refuse QS_REVIEW_CALIFORNIA_STEPS
            credit = SLOT_ZERO
        Else
            credit = Lookup(2, mSlotAgi)
        End If
    Else
        excess = Max2(RULE_CALIFORNIA_PHASE_OUT_START, SLOT_ZERO, _
                      LMinus(mSlotAgi, EngineQuote.mF(QF_CA_CREDIT_THRESHOLD)))
        credit = Max2(RULE_CALIFORNIA_PHASE_OUT_END, SLOT_ZERO, LFrom(EngineQuote.mF(QF_CA_CREDIT_COUNT) * EngineQuote.mF(QF_CA_CREDIT), _
            LScale((EngineQuote.mF(QF_CA_CREDIT_COUNT) * EngineQuote.mF(QF_CA_CREDIT_REDUCTION)) / _
                   EngineQuote.mF(QF_CA_CREDIT_STEP), excess)))
    End If
    mNoteCredit = EngineSchedule.mV(credit)
    mHasCreditNote = True
    PriceCalifornia = Max2(RULE_CALIFORNIA_CREDIT_FLOOR, SLOT_ZERO, LSub(before, credit))
End Function

' The Treasury interest a state leaves out: the part of the interest what stays invested earns.
' Rule: each state subtracts it once, from its own income. Every rule that reads federal income still sees it.
' Source: doc:docs/model-methods.md#treasury-interest-and-state-tax
' Python: risk_engine.state_schedules:_exempt
Private Function ExemptInterest() As Long
    ExemptInterest = LScale(EngineQuote.mF(QF_STATE_EXEMPT_INTEREST), mSlotShare)
End Function

' The account's income without the exempt interest, for a state that taxes by steps.
' Added and taken off again, the interest would move the last digit with each sale, and an income on a step would change sides.
' Rule: the same income as in federal income, less the exempt interest.
' Source: doc:docs/model-methods.md#treasury-interest-and-state-tax
' Python: risk_engine.state_schedules:_kept_income
Private Function KeptIncome(ByVal capital As Long) As Long
    Dim interest As Long
    interest = LScale(EngineQuote.mF(QF_INVESTMENT_INTEREST) - EngineQuote.mF(QF_STATE_EXEMPT_INTEREST), mSlotShare)
    KeptIncome = LAdd(LAdd(interest, LScale(EngineQuote.mF(QF_QUALIFIED_DIVIDENDS), mSlotShare)), capital)
End Function

' Kansas (kansas_tax.py:158-171) for the shared quote: Kansas AGI on one chart.
' Rule: Kansas leaves out all taxable Social Security.
' Source: doc:docs/model-methods.md#missouri-and-a-couples-benefits
' Python: risk_engine.state_schedules:_kansas
Private Function PriceKansas() As Long
    Dim agi As Long
    agi = LSub(mSlotAgi, mSlotTaxableSs)
    If EngineQuote.mF(QF_STATE_EXEMPT_INTEREST) <> 0 Then agi = LSub(agi, ExemptInterest())
    mNoteAgi = EngineSchedule.mV(agi)
    PriceKansas = Lookup(1, agi)
End Function

' Oregon (oregon_shared_quote.py:138-146): capped federal-tax subtraction, chart, credit.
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
    eligible = Max2(RULE_OREGON_ELIGIBLE_TAX_FLOOR, SLOT_ZERO, mSlotEligible)
    tier = Lookup(1, mSlotAgi)
    subtraction = Min2(RULE_OREGON_SUBTRACTION_CAP, eligible, tier)
    If EngineQuote.mF(QF_STATE_EXEMPT_INTEREST) <> 0 Then
        agi = LAdd(LPlus(LAdd(mSlotTraditional, mSlotConversion), EngineQuote.mF(QF_ORDINARY_INCOME)), KeptIncome(mSlotCapital))
    Else
        agi = LSub(mSlotAgi, mSlotTaxableSs)
    End If
    mNoteAgi = EngineSchedule.mV(agi)
    taxable = Max2(RULE_OREGON_TAXABLE_FLOOR, SLOT_ZERO, _
                   LSub(LMinus(agi, EngineQuote.mF(QF_OR_DEDUCTION)), subtraction))
    mNoteTaxable = EngineSchedule.mV(taxable)
    mHasTaxableNote = True
    charted = Lookup(2, taxable)
    credit = Lookup(3, mSlotAgi)
    mNoteCredit = EngineSchedule.mV(credit)
    mHasCreditNote = True
    PriceOregon = Max2(RULE_OREGON_CREDIT_FLOOR, SLOT_ZERO, LSub(charted, credit))
End Function

' One owner's federal AGI, floored at zero and capped at the return's. In Python: limited in _missouri.
' The limits are those less what a year with Treasury interest leaves out.
' Rule: each owner has their own Missouri income, because a joint return taxes each on it.
' Source: doc:docs/model-methods.md#missouri-and-a-couples-benefits
Private Function MissouriOwner(ByVal owner As Long, ByVal low As Long, ByVal high As Long) As Long
    Dim inner As Long
    Dim capped As Long
    inner = Max2(RULE_MISSOURI_OWNER_AGI_FLOOR, low, owner)
    capped = Min2(RULE_MISSOURI_OWNER_AGI_CAP, high, inner)
    MissouriOwner = Max2(RULE_MISSOURI_OWNER_AGI_FLOOR, low, capped)
End Function

' One owner's Missouri tax: the 2027 chart on amount / scale, times scale. In Python: owner_tax in _missouri.
' Rule: the 2027 chart is read on income divided by the year's scale, and the tax is times the scale.
' Source: record:s3-one-state-form
Private Function OwnerTax(ByVal chart As Long, ByVal amount As Long, ByVal factor As Double) As Long
    OwnerTax = LScale(factor, Lookup(chart, LDiv(amount, factor)))
End Function

' Missouri (missouri_shared_quote.py:85-125, missouri_tax.py:200-234) owner by owner.
' Rule: each spouse is taxed on their own income; benefits are free from age 62.
' Source: doc:docs/model-methods.md#missouri-and-a-couples-benefits
' Python: risk_engine.state_schedules:_missouri
Private Function PriceMissouri() As Long
    Dim gain As Long
    Dim excluded As Boolean
    Dim kept As Long
    Dim leftOut As Long
    Dim part As Long
    Dim moved As Long
    Dim joint As Boolean
    Dim sharedIncome As Long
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
    Dim still As Boolean
    Dim percent As Long
    Dim firstTaxable As Long
    Dim primaryTax As Long
    Dim spouseTax As Long
    If EngineQuote.mF(QF_HAS_HOUSEHOLD) = 0 Then
        EngineSchedule_Refuse QS_REVIEW_MISSOURI_HOUSEHOLD
        PriceMissouri = SLOT_ZERO
        Exit Function
    End If
    gain = Max2(RULE_MISSOURI_GAIN_SUBTRACTION, SLOT_ZERO, mSlotCapital)
    joint = (EngineQuote.mF(QF_STATE_JOINT) <> 0)
    excluded = (EngineQuote.mF(QF_STATE_EXEMPT_INTEREST) <> 0)
    moved = LAdd(mSlotTraditional, mSlotConversion)
    If excluded Then
        ' The gain is not added either, for the same reason (KeptIncome). Capital then counts only as a loss, and the limit moves
        ' down by what is left out.
        kept = KeptIncome(LSub(mSlotCapital, gain))
        leftOut = LAdd(ExemptInterest(), gain)
        agi = Max2(RULE_MISSOURI_OWNER_AGI_FLOOR, LSub(SLOT_ZERO, leftOut), _
                   LAdd(LAdd(LPlus(moved, EngineQuote.mF(QF_ORDINARY_INCOME)), kept), mSlotTaxableSs))
    End If
    ' Taxable benefits belong to whoever receives them. Each person's part is exempt from that person's own 62.
    primaryExempt = (EngineQuote.mF(QF_STATE_PRIMARY_AGE) >= 62)
    If primaryExempt Then exempt = mSlotTaxableSs Else exempt = SLOT_ZERO
    If joint Then
        ownBenefits = LScale(EngineQuote.mF(QF_HH_PRIMARY_BENEFIT_SHARE), mSlotTaxableSs)
        If primaryExempt <> (EngineQuote.mF(QF_STATE_SPOUSE_AGE) >= 62) Then
            If primaryExempt Then exempt = ownBenefits Else exempt = LSub(mSlotTaxableSs, ownBenefits)
        End If
        If excluded Then
            sharedIncome = LPlus(kept, EngineQuote.mF(QF_HH_OTHER_INCOME))
        Else
            sharedIncome = LAdd(LAdd(LPlus(LScale(EngineQuote.mF(QF_INVESTMENT_INTEREST), mSlotShare), _
                EngineQuote.mF(QF_HH_OTHER_INCOME)), LScale(EngineQuote.mF(QF_QUALIFIED_DIVIDENDS), mSlotShare)), mSlotCapital)
        End If
        first = LConst(EngineQuote.mF(QF_HH_PRIMARY_WAGES) - EngineQuote.mF(QF_HH_PRIMARY_DEFERRAL) _
            - EngineQuote.mF(QF_HH_PRIMARY_HSA))
        If EngineQuote.mF(QF_HH_ACCOUNT_OWNER) = 1 Then first = LAdd(first, moved)
        first = LAdd(LAdd(first, LScale(0.5, sharedIncome)), ownBenefits)
        If excluded Then
            ' The brokerage account is shared, so each owner of a couple leaves out half. The first owner's income sets only the
            ' percent of the split, which is held to 0 through 100, so it needs no limits of its own.
            owner1 = first
            owner2 = LSub(agi, owner1)
        Else
            part = LScale(0.5, gain)
            owner1 = LSub(MissouriOwner(first, SLOT_ZERO, mSlotAgi), part)
            owner2 = LSub(MissouriOwner(LSub(mSlotAgi, first), SLOT_ZERO, mSlotAgi), part)
            agi = LAdd(owner1, owner2)
        End If
    Else
        If Not excluded Then agi = LSub(MissouriOwner(mSlotAgi, SLOT_ZERO, mSlotAgi), gain)
        owner1 = agi
    End If
    mNoteAgi = EngineSchedule.mV(agi)
    phaseOut = Max2(RULE_MISSOURI_PENSION_PHASE_OUT, SLOT_ZERO, _
                    LMinus(LSub(agi, mSlotTaxableSs), EngineQuote.mF(QF_MO_PENSION_LIMIT)))
    capped = Min2(RULE_MISSOURI_PENSION_CAP, LConst(EngineQuote.mF(QF_MO_PENSION_CAP)), mSlotTraditional)
    pension = Max2(RULE_MISSOURI_PENSION_FLOOR, SLOT_ZERO, LSub(capped, phaseOut))
    eligible = Max2(RULE_MISSOURI_ELIGIBLE_TAX_FLOOR, SLOT_ZERO, mSlotEligible)
    tier = Lookup(1, agi)
    deduction = Min2(RULE_MISSOURI_FEDERAL_DEDUCTION_CAP, LConst(EngineQuote.mF(QF_MO_DEDUCTION_CAP)), _
                     LMul(tier, eligible))
    remaining = LSub(LSub(LSub(agi, exempt), pension), deduction)
    taxable = Max2(RULE_MISSOURI_TAXABLE_FLOOR, SLOT_ZERO, _
                   LMinus(remaining, EngineQuote.mF(QF_STATE_FEDERAL_DEDUCTION)))
    mNoteTaxable = EngineSchedule.mV(taxable)
    mHasTaxableNote = True
    factor = EngineQuote.mF(QF_STATE_TAX_INDEX) / (1 + EngineQuote.mF(QF_STATE_INFLATION))
    If Not joint Then
        PriceMissouri = OwnerTax(3, taxable, factor)
        Exit Function
    End If
    ' Two incomes that no sale moves can stay on a half percent, so a trace then reads the return's own rounding too.
    still = EngineSchedule.mPlain
    If Not still Then still = (EngineSchedule.mS(owner1) = 0 And EngineSchedule.mQ(owner1) = 0 And _
                               EngineSchedule.mS(agi) = 0 And EngineSchedule.mQ(agi) = 0)
    If still Then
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
        firstTaxable = SLOT_ZERO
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
    ' Each number is finite (IsFiniteNumber), in place.
    If Not (agi - agi = 0 And taxableSs - taxableSs = 0 And traditional - traditional = 0 And _
            conversion - conversion = 0 And realized - realized = 0 And capital - capital = 0 And _
            eligible - eligible = 0 And share - share = 0) Then
        EngineSchedule_Refuse QS_STATE_NOT_FINITE
        Exit Sub
    End If
    If traditional < 0 Or conversion < 0 Or taxableSs < 0 Then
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
    Dim measures(1 To 8) As Double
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
    measures(1) = agi
    measures(2) = taxableSs
    measures(3) = traditional
    measures(4) = conversion
    measures(5) = realized
    measures(6) = capital
    measures(7) = eligible
    measures(8) = share
    mSlotAgi = LConstRun(measures, 8)
    mSlotTaxableSs = mSlotAgi + 1
    mSlotTraditional = mSlotAgi + 2
    mSlotConversion = mSlotAgi + 3
    mSlotRealized = mSlotAgi + 4
    mSlotCapital = mSlotAgi + 5
    mSlotEligible = mSlotAgi + 6
    mSlotShare = mSlotAgi + 7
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
    SlotFinite = (EngineSchedule.mV(a) - EngineSchedule.mV(a) = 0) And (EngineSchedule.mS(a) - EngineSchedule.mS(a) = 0) And (EngineSchedule.mQ(a) - EngineSchedule.mQ(a) = 0)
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

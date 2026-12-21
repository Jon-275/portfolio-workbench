Attribute VB_Name = "EngineYear"
Option Explicit

' The opening of a plan year (unit K-5e, design K-5 section 1, item 4), a port of AnnualModel._opening_state, the
' top of AnnualModel.run's loop (the SEPP rule) and AnnualModel._advance up to its funding question: the Medicare
' surcharge, healthcare, the qualified care and the HSA paid, the required spending, the unsold yields, the basis
' ratio, the SEPP distribution, the RMD, the mandatory amount, the bracket headroom, the traditional limit, the Roth
' access and the payroll branch (K-3p's confirmed payroll, or the policy's payroll taxes), written with the year's
' policy into K-4's facts vector; then the year's request by EngineFunding (K-5d). No sheet, no file, no text.
'
' A run calls EngineYear_Start once, after EngineFacts_Build, EnginePolicy_Build and EngineStatePolicy_Build, and
' EngineYear_SetConstants with the facts vector's transport constants. For each plan year k in order: the state at
' the top of the year (EngineYear_Start's for k = 1; the posted state of year k - 1 once K-5f posts, or a state the
' caller sets with EngineYear_SetState), then EngineYear_Open k, then EngineYear_Select. Each path uses
' baseline or supplied returns, with optional market spending cuts and medical reserve.

' The year's state cannot be opened: a state vector of the wrong length, owned brokerage, a state policy that does
' not price the year, or a plan year out of range.
Private Const YEAR_FAULT As Long = 20733
' The places of the state at the top of a year (tests/parity_fields.STATE_PLACES); the conversion history's pairs
' follow them in a state vector.
Public Const YS_TAXABLE As Long = 1
Public Const YS_BASIS As Long = 2
Public Const YS_TRADITIONAL As Long = 3
Public Const YS_HSA As Long = 4
Public Const YS_ROTH_1 As Long = 5
Public Const YS_REGULAR_1 As Long = 9
Public Const YS_CONVERSIONS_1 As Long = 11
Public Const YS_SEASONED_1 As Long = 13
Public Const YS_FIRST_IRA_YEAR_1 As Long = 15
Public Const YS_FEDERAL_LOSS As Long = 17
Public Const YS_CA_LOSS As Long = 18
Public Const YS_IRMAA_MAGI_1 As Long = 19
Public Const YS_IRMAA_MAGI_2 As Long = 20
Public Const YS_PAYABLE As Long = 21
Public Const YS_SPENDING_PAYABLE As Long = 22
Public Const YS_CUMULATIVE_UNPAID As Long = 23
Public Const YS_SEPP_BALANCE As Long = 24
Public Const YS_WORKPLACE_YEARS As Long = 25
Public Const YS_WORKPLACE_YEAR_1_SET As Long = 26
Public Const YS_WORKPLACE_YEAR_1 As Long = 27
Public Const YS_WORKPLACE_YEAR_2_SET As Long = 28
Public Const YS_WORKPLACE_YEAR_2 As Long = 29
Public Const YS_HISTORY As Long = 30
Public Const YS_TOTAL As Long = 30
' The opening amounts a caller reads (EngineYear_Opened): the SEPP balance after the loop's rule, the surcharge and
' each owner's seasoned conversions.
Public Const YO_SEPP_BALANCE As Long = 1
Public Const YO_SURCHARGE As Long = 2
Public Const YO_SEASONED_1 As Long = 3
Public Const YO_SEASONED_2 As Long = 4
Public Const YO_SEPP As Long = 5
Public Const YO_RMD As Long = 6
Public Const YO_HEALTHCARE As Long = 7
Public Const YO_QUALIFIED As Long = 8
Public Const YO_TOTAL As Long = 8
' The constants of the facts vector that travel in the exact transport (QF_BIG to QF_PAYING).
Private Const TRANSPORTED As Long = 7
' The Roth access layers: each owner's IRA, then each owner's workplace Roth.
Public Const ACCESS_LAYER_COUNT As Long = 4
Private Const OWNER_COUNT As Long = 2
Private Const MIDPOINT_DIVISOR As Long = 2

Private mRates(1 To 4) As Double
Private mRateYear As Long
Private mState(1 To YS_TOTAL) As Double
Private mHistory() As Double
Private mHistoryCount As Long
Private mStateReady As Boolean
Private mOpened(1 To YO_TOTAL) As Double
Private mAccess(1 To ACCESS_LAYER_COUNT) As Double
Private mVector() As Double
Private mVectorTotal As Long
Private mConstants(1 To TRANSPORTED) As Double
Private mConstantsSet As Boolean
Private mYear As Long
Private mSelected As Long
Private mPosting As Long
Private mCurrentRequired As Double

' Stop with the module's fault.
' Rule: a year that cannot be opened ends the run with its own number, never as an answer.
' Source: record:the-year-opening-in-vba
Private Sub Fault(ByVal reason As String)
    Err.Raise YEAR_FAULT, "EngineYear", reason
End Sub

' A ratio of two whole numbers, divided once at run time: the double nearest it, as Python reads its decimal literal
' (port rule 10: a literal that is not exact is built from variables).
' Rule: a decimal constant is the double nearest its value, built once from exact whole numbers.
' Source: record:vba-port-rules
Private Function YearRatio(ByVal numerator As Double, ByVal denominator As Double) As Double
    YearRatio = numerator / denominator
End Function

' One entered Inputs row (EnginePlan_Number; a blank or text row is refused, as Python's KeyError or arithmetic is).
' Rule: the year reads the plan's entered rows as the annual model holds them.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.annual:AnnualModel.inputs
Private Function Row(ByVal r As Double) As Double
    Row = EnginePlan_Number(r)
End Function

' The plan's state at the start of a run, from VBA's own opening facts: the balances, the Roth accounts, the owners'
' regular contributions, conversions, seasoned amounts and first IRA years, the losses, the Medicare lookback, the
' opening tax payable (0 when it is 0), no payable spending, no unpaid spending, no SEPP balance and no conversion
' history; the first workplace Roth years only for a plan with confirmed payroll: row 93 (and 94) as a whole number,
' or, when it is 0, no year when the owner's Roth plan holds a balance and 0 when it does not.
' Rule: a run starts from the plan's opening facts (AnnualModel._opening_state).
' Source: record:the-year-opening-in-vba
' Python: risk_engine.annual:AnnualModel._opening_state
Public Sub EngineYear_Start()
    Dim k As Long
    Dim first As Double
    mStateReady = False
    EngineKernel_Invalidate
    InvalidateOpening
    If Not mConstantsSet Then Fault "The year constants are not set."
    For k = 1 To YS_TOTAL
        mState(k) = 0
    Next k
    mState(YS_TAXABLE) = EngineFacts_Opening(OPENING_TAXABLE)
    mState(YS_BASIS) = EngineFacts_Opening(OPENING_BASIS)
    mState(YS_TRADITIONAL) = EngineFacts_Opening(OPENING_TRADITIONAL)
    mState(YS_HSA) = EngineFacts_Opening(OPENING_HSA)
    mState(YS_ROTH_1) = EngineFacts_Opening(OPENING_ROTH_IRA_PRIMARY)
    mState(YS_ROTH_1 + 1) = EngineFacts_Opening(OPENING_ROTH_IRA_SPOUSE)
    mState(YS_ROTH_1 + 2) = EngineFacts_Opening(OPENING_ROTH_PLAN_PRIMARY)
    mState(YS_ROTH_1 + 3) = EngineFacts_Opening(OPENING_ROTH_PLAN_SPOUSE)
    mState(YS_REGULAR_1) = EngineFacts_Opening(OPENING_REGULAR_PRIMARY)
    mState(YS_REGULAR_1 + 1) = EngineFacts_Opening(OPENING_REGULAR_SPOUSE)
    mState(YS_CONVERSIONS_1) = EngineFacts_Opening(OPENING_CONVERSIONS_PRIMARY)
    mState(YS_CONVERSIONS_1 + 1) = EngineFacts_Opening(OPENING_CONVERSIONS_SPOUSE)
    mState(YS_SEASONED_1) = EngineFacts_Opening(OPENING_SEASONED_PRIMARY)
    mState(YS_SEASONED_1 + 1) = EngineFacts_Opening(OPENING_SEASONED_SPOUSE)
    mState(YS_FIRST_IRA_YEAR_1) = EngineFacts_Opening(OPENING_FIRST_IRA_YEAR_PRIMARY)
    mState(YS_FIRST_IRA_YEAR_1 + 1) = EngineFacts_Opening(OPENING_FIRST_IRA_YEAR_SPOUSE)
    mState(YS_FEDERAL_LOSS) = EngineFacts_Opening(OPENING_FEDERAL_LOSS)
    mState(YS_CA_LOSS) = EngineFacts_Opening(OPENING_STATE_LOSS)
    mState(YS_IRMAA_MAGI_1) = EngineFacts_Opening(OPENING_IRMAA_LOOKBACK_PRIOR_YEAR)
    mState(YS_IRMAA_MAGI_2) = EngineFacts_Opening(OPENING_IRMAA_LOOKBACK_OPENING_YEAR)
    If EngineFacts_Opening(OPENING_TAX_PAYABLE) <> 0 Then mState(YS_PAYABLE) = EngineFacts_Opening(OPENING_TAX_PAYABLE)
    If EnginePlan_PayrollTotal() > 0 Then
        mState(YS_WORKPLACE_YEARS) = 1
        For k = 0 To 1
            first = EnginePlan_Whole(Row(93 + k))
            If first <> 0 Then
                mState(YS_WORKPLACE_YEAR_1_SET + 2 * k) = 1
                mState(YS_WORKPLACE_YEAR_1 + 2 * k) = first
            ElseIf EngineFacts_Opening(OPENING_ROTH_PLAN_PRIMARY + k) = 0 Then
                mState(YS_WORKPLACE_YEAR_1_SET + 2 * k) = 1
            End If
        Next k
    End If
    ' Slot zero is unused and keeps opening-only plans valid.
    ReDim mHistory(0 To EngineFacts_YearTotal(), 1 To 2)
    mHistoryCount = 0
    mStateReady = True
End Sub

' Set the state at the top of a year from a state vector: YS_TOTAL places, then the conversion history's pairs (the
' count at YS_HISTORY). The caller is the harness until K-5f posts the year into this state itself.
' Rule: a year opens from the state its loop holds at its top.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.annual:State
Public Sub EngineYear_SetState(ByRef values() As Double, ByVal stateSize As Long)
    Dim k As Long
    Dim n As Long
    Dim years As Long
    mStateReady = False
    EngineKernel_Invalidate
    InvalidateOpening
    If stateSize < YS_TOTAL Then Fault "A state vector is shorter than its places."
    If LBound(values) <> 1 Or UBound(values) <> stateSize Then Fault "Wrong state vector bounds."
    years = EngineFacts_YearTotal()
    If values(YS_HISTORY) < 0 Or values(YS_HISTORY) > years Then Fault "Conversion history exceeds the plan horizon."
    If EnginePlan_Whole(values(YS_HISTORY)) <> values(YS_HISTORY) Then Fault "Fractional history count."
    n = EnginePlan_Count(values(YS_HISTORY))
    If stateSize <> YS_TOTAL + 2 * n Then Fault "A state vector does not hold its conversion history."
    ' Reserve the remaining years even for a replacement with no deposits yet.
    ReDim mHistory(0 To years, 1 To 2)
    For k = 1 To n
        mHistory(k, 1) = values(YS_TOTAL + 2 * k - 1)
        mHistory(k, 2) = values(YS_TOTAL + 2 * k)
    Next k
    For k = 1 To YS_TOTAL
        mState(k) = values(k)
    Next k
    mHistoryCount = n
    mStateReady = True
End Sub

' One place of the state, YS_TAXABLE to YS_HISTORY (after EngineYear_Open, the SEPP balance is the rule's).
' Rule: the year's state is read only through its procedures.
' Source: record:the-year-opening-in-vba
Public Function EngineYear_State(ByVal place As Long) As Double
    If Not mStateReady Then Fault "No valid annual state."
    EngineYear_State = mState(place)
End Function

' Set the seven constants of the facts vector's exact transport (BIG, T0, JUMP, NEAR, REPRICE, REPRICE_ULPS,
' PAYING), values(first) onward, as the isolated leg's vector carries them (port rules 10 to 12).
' Rule: the facts vector's constants travel exactly; the year writes them as it receives them.
' Source: record:vba-port-rules
Public Sub EngineYear_SetConstants(ByRef values() As Double, ByVal first As Long)
    Dim k As Long
    EngineMarket_InputsChanged
    EngineKernel_Invalidate
    InvalidateOpening
    mStateReady = False
    mConstantsSet = False
    If first < LBound(values) Or first > 2147483647 - (TRANSPORTED - 1) Then Fault "Incomplete year constants."
    If first + (TRANSPORTED - 1) > UBound(values) Then Fault "Incomplete year constants."
    For k = 1 To TRANSPORTED
        mConstants(k) = values(first + (k - 1))
    Next k
    mConstantsSet = True
End Sub

' Python's bisect_right of x into six sorted limits(first To first + 5): the number of limits at or below x, found by
' halving as bisect does.
' Rule: the simple budget's Medicare tier is the last lookback limit at or below the indexed income.
' Source: record:the-year-opening-in-vba
' Python: bisect:bisect_right
Private Function BisectRight(ByRef limits() As Double, ByVal x As Double) As Long
    Dim lo As Long
    Dim hi As Long
    Dim pivotIndex As Long
    lo = 0
    hi = 6
    Do While lo < hi
        pivotIndex = (lo + hi) \ MIDPOINT_DIVISOR
        If x < limits(pivotIndex + 1) Then
            hi = pivotIndex
        Else
            lo = pivotIndex + 1
        End If
    Loop
    BisectRight = lo
End Function

' A Medicare threshold indexed and rounded to the nearest thousand: floor(value * factor / 1000 + 0.5) * 1000.
' Rule: the detailed budget's surcharge thresholds are indexed and rounded to whole thousands.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.annual:AnnualModel._surcharge
Private Function SurchargeThreshold(ByVal value As Double, ByVal factor As Double) As Double
    SurchargeThreshold = Int(value * factor / 1000 + 0.5) * 1000
End Function

' The year's Medicare surcharge. The simple budget: the surcharge of the lookback tier (the income two years back over
' the tax index, against the single or joint limits) times the index and the Medicare count. The detailed budget: 0
' with no Medicare member or a negative lookback income; else one tier for each of the middle single limits the
' income passes (indexed, rounded, times 2 for a couple), one more when it reaches the top limit (indexed by the
' year's own index over its dating rate after 2027, rounded, times 1.5 for a couple), the tier's surcharge times the
' index and the count.
' Rule: the Medicare surcharge follows the income two years back (AnnualModel._surcharge, _legacy_tier).
' Source: record:the-year-opening-in-vba
' Python: risk_engine.annual:AnnualModel._surcharge
Private Function YearSurcharge(ByVal k As Long) As Double
    Dim limits(1 To 6) As Double
    Dim singleLimits(1 To 6) As Double
    Dim j As Long
    Dim tier As Long
    Dim magi As Double
    Dim index As Double
    Dim joint As Double
    Dim topJoint As Double
    Dim topIndex As Double
    Dim irmaaSingle As Boolean
    magi = mState(YS_IRMAA_MAGI_1)
    index = EngineFacts_Year(k, FACT_TAX_INDEX)
    irmaaSingle = (EngineFacts_Year(k, FACT_IRMAA_SINGLE) <> 0)
    For j = 1 To 6
        singleLimits(j) = EnginePlan_Law(181 + j, 2)
        If irmaaSingle Then
            limits(j) = singleLimits(j)
        Else
            limits(j) = EnginePlan_Law(88 + j, 2)
        End If
    Next j
    If Row(101) <> 1 Then
        tier = BisectRight(limits, magi / index) - 1
        If tier < 0 Then tier = 0
        YearSurcharge = EnginePlan_Law(89 + tier, 5) * index * EngineFacts_Year(k, FACT_LEGACY_IRMAA_COUNT)
        Exit Function
    End If
    YearSurcharge = 0
    If EngineFacts_Year(k, FACT_MEDICARE_COUNT) = 0 Then Exit Function
    If magi < 0 Then Exit Function
    If irmaaSingle Then
        joint = 1
        topJoint = 1
    Else
        joint = 2
        topJoint = YearRatio(3, 2)
    End If
    If EngineFacts_Year(k, FACT_YEAR) <= 2027 Then
        topIndex = 1
    Else
        topIndex = PyMax(1, index / (1 + EngineFacts_Year(k, FACT_DATING_RATE)))
    End If
    tier = 0
    For j = 2 To 5
        If magi > SurchargeThreshold(singleLimits(j), index) * joint Then tier = tier + 1
    Next j
    If magi >= SurchargeThreshold(singleLimits(6), topIndex) * topJoint Then tier = tier + 1
    YearSurcharge = EnginePlan_Law(89 + tier, 5) * index * EngineFacts_Year(k, FACT_MEDICARE_COUNT)
End Function

' The year's Roth access: each owner's seasoned conversions (all of them from age 60; before, the seasoned amount and
' the conversion made five years back, at most the conversions), each owner's IRA access (the whole account from 60
' once the first IRA year is five years past; before, the regular contributions and the seasoned conversions, at most
' the account) and each owner's workplace Roth (the whole account once the owner is past the later of 60 and the
' plan's access age, that age is below 126, and the first workplace Roth year, the state's or else row 93 and 94, is
' five years past; else 0). Fills mAccess and the seasoned amounts.
' Rule: Roth money is reachable by the five-year and age-60 rules on the Roth access ledger.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.annual:AnnualModel._roth_access
Private Sub RothAccess(ByVal k As Long)
    Dim j As Long
    Dim age As Double
    Dim calendarYear As Double
    Dim matured As Double
    Dim seasoned As Double
    Dim accessAge As Double
    Dim workplaceYear As Double
    Dim workplaceSet As Boolean
    calendarYear = EngineFacts_Year(k, FACT_YEAR)
    For j = 0 To 1
        If j = 0 Then
            age = EngineFacts_Year(k, FACT_AGE)
        Else
            age = EngineFacts_Year(k, FACT_SPOUSE_AGE)
        End If
        matured = 0
        If mHistoryCount >= 5 Then matured = mHistory(mHistoryCount - 4, j + 1)
        If age >= 60 Then
            seasoned = mState(YS_CONVERSIONS_1 + j)
        Else
            seasoned = PyMin(mState(YS_CONVERSIONS_1 + j), mState(YS_SEASONED_1 + j) + matured)
        End If
        mOpened(YO_SEASONED_1 + j) = seasoned
        mAccess(1 + j) = PyMin(mState(YS_ROTH_1 + j), mState(YS_REGULAR_1 + j) + seasoned)
        If age >= 60 Then
            If 0 < mState(YS_FIRST_IRA_YEAR_1 + j) And mState(YS_FIRST_IRA_YEAR_1 + j) <= calendarYear - 5 Then
                mAccess(1 + j) = mState(YS_ROTH_1 + j)
            End If
        End If
        If mState(YS_WORKPLACE_YEARS) <> 0 Then
            workplaceSet = (mState(YS_WORKPLACE_YEAR_1_SET + 2 * j) <> 0)
            workplaceYear = mState(YS_WORKPLACE_YEAR_1 + 2 * j)
        Else
            workplaceSet = True
            workplaceYear = Row(93 + j)
        End If
        accessAge = Row(95 + j)
        mAccess(3 + j) = 0
        If PyMax(60, accessAge) <= age And accessAge < 126 And workplaceSet Then
            If 0 < workplaceYear And workplaceYear <= calendarYear - 5 Then mAccess(3 + j) = mState(YS_ROTH_1 + 2 + j)
        End If
    Next j
End Sub

' The year's employee payroll taxes on its wages when it has no confirmed payroll: federal Social Security on each
' earner's wages up to the wage cap, Medicare on all wages and the additional Medicare above its threshold; and the
' state's employee payroll: California's SDI on all wages, Oregon's transit tax on all wages and its paid leave share
' on each earner's wages up to the wage base, nothing in Kansas and Missouri (their rates are 0) or with no state tax.
' Rule: a year without confirmed payroll pays the payroll taxes its policy prices (YearTax.payroll_taxes).
' Source: record:the-year-opening-in-vba
' Python: risk_engine.tax:YearTax.payroll_taxes
Private Sub PayrollTaxes(ByVal k As Long, ByRef payroll As Double, ByRef sdi As Double)
    Dim primary As Double
    Dim spouse As Double
    Dim wages As Double
    Dim cap As Double
    Dim kind As Double
    Dim allRate As Double
    Dim cappedRate As Double
    primary = EngineFacts_Year(k, FACT_PRIMARY_WAGES)
    spouse = EngineFacts_Year(k, FACT_SPOUSE_WAGES)
    wages = primary + spouse
    cap = EnginePolicy_Value(k, POLICY_PAYROLL_WAGE_CAP)
    payroll = EnginePolicy_Value(k, POLICY_PAYROLL_SS_RATE) * (PyMin(primary, cap) + PyMin(spouse, cap)) _
              + EnginePolicy_Value(k, POLICY_PAYROLL_MEDICARE_RATE) * wages _
              + EnginePolicy_Value(k, POLICY_PAYROLL_ADD_MEDICARE_RATE) _
              * PyMax(0, wages - EnginePolicy_Value(k, POLICY_PAYROLL_ADD_MEDICARE_THRESHOLD))
    kind = EngineStatePolicy_Value(k, SPV_STATE_KIND)
    sdi = 0
    If kind = SK_CALIFORNIA Then
        If EngineStatePolicy_Value(k, SPV_CA_HAS_SDI_RATE) <> 0 Then
            sdi = (primary + spouse) * EngineStatePolicy_Value(k, SPV_CA_SDI_RATE)
        End If
    ElseIf kind = SK_KANSAS Or kind = SK_OREGON Or kind = SK_MISSOURI Then
        allRate = 0
        cappedRate = 0
        If kind = SK_OREGON Then
            allRate = YearRatio(1, 1000)
            cappedRate = YearRatio(1, 100) * YearRatio(6, 10)
        End If
        cap = EngineStatePolicy_Value(k, SPV_STATE_WAGE_BASE)
        sdi = wages * allRate + cappedRate * (PyMin(primary, cap) + PyMin(spouse, cap))
    End If
End Sub

' The vector's places that come from the year's federal and state policy and its facts, then the bracket charts and
' the state schedules: v(1 To QF_TOTAL) holds the other fixed places on entry and is grown to the whole vector.
' Returns the vector's length. The household places are written only for a state with a shared household (Kansas,
' Oregon, Missouri) and are 0 otherwise; the payroll branch may write some of them again (EngineYear_Open).
' Rule: every policy place of the facts vector comes from the year's own policy and facts (K-4's chained leg).
' Source: record:the-year-opening-in-vba
' Python: tests/engine_chained_fixture.py:chained_vector
Public Function EngineYear_PolicyPlaces(ByVal k As Long, ByRef v() As Double) As Long
    Dim j As Long
    Dim s As Long
    Dim n As Long
    Dim schedules As Long
    Dim total As Long
    Dim at As Long
    Dim kind As Double
    If k < 1 Or k > EngineFacts_YearTotal() Then Fault "No such plan year."
    If EngineStatePolicy_Status(k) <> PS_PRICED Then Fault "The state policy does not price the year."
    schedules = EnginePlan_Count(EngineStatePolicy_Value(k, SPV_SCHEDULE_COUNT))
    ' The fixed places, the ordinary chart (count and 7 floors, rates and bases: 22), the gains chart (10) and the
    ' schedule count, then the schedules.
    total = QF_TOTAL + 22 + 10 + 1
    For s = 1 To schedules
        total = total + EngineStatePolicy_Schedule(k, s)
    Next s
    ReDim Preserve v(1 To total)
    v(QF_FEDERAL_DEDUCTION) = EnginePolicy_Value(k, POLICY_FEDERAL_DEDUCTION)
    v(QF_LOSS_LIMIT) = EnginePolicy_Value(k, POLICY_LOSS_LIMIT)
    v(QF_SS_LOW) = EnginePolicy_Value(k, POLICY_SS_LOW)
    v(QF_SS_HIGH) = EnginePolicy_Value(k, POLICY_SS_HIGH)
    v(QF_SS_LOW_RATE) = EnginePolicy_Value(k, POLICY_SS_LOW_RATE)
    v(QF_SS_HIGH_RATE) = EnginePolicy_Value(k, POLICY_SS_HIGH_RATE)
    v(QF_NIIT_RATE) = EnginePolicy_Value(k, POLICY_NIIT_RATE)
    v(QF_NIIT_THRESHOLD) = EnginePolicy_Value(k, POLICY_NIIT_THRESHOLD)
    v(QF_AMT_EXEMPTION) = EnginePolicy_Value(k, POLICY_AMT_EXEMPTION)
    v(QF_AMT_PHASEOUT) = EnginePolicy_Value(k, POLICY_AMT_PHASEOUT)
    v(QF_AMT_PHASEOUT_RATE) = EnginePolicy_Value(k, POLICY_AMT_PHASEOUT_RATE)
    v(QF_AMT_THRESHOLD) = EnginePolicy_Value(k, POLICY_AMT_THRESHOLD)
    v(QF_AMT_RATE) = EnginePolicy_Value(k, POLICY_AMT_RATE)
    v(QF_AMT_UPPER_RATE) = EnginePolicy_Value(k, POLICY_AMT_UPPER_RATE)
    ' The six Marketplace bands, four places each, in the policy's order.
    For j = 0 To 23
        v(QF_ACA_1_START + j) = EnginePolicy_Value(k, POLICY_ACA_BAND_1_START + j)
    Next j
    v(QF_STATE_KIND) = EngineStatePolicy_Value(k, SPV_STATE_KIND)
    v(QF_CA_DEDUCTION) = EngineStatePolicy_Value(k, SPV_CA_DEDUCTION)
    v(QF_CA_SURTAX_THRESHOLD) = EngineStatePolicy_Value(k, SPV_CA_SURTAX_THRESHOLD)
    v(QF_CA_SURTAX_RATE) = EngineStatePolicy_Value(k, SPV_CA_SURTAX_RATE)
    v(QF_CA_CREDIT) = EngineStatePolicy_Value(k, SPV_CA_CREDIT)
    v(QF_CA_CREDIT_COUNT) = EngineStatePolicy_Value(k, SPV_CA_CREDIT_COUNT)
    v(QF_CA_CREDIT_THRESHOLD) = EngineStatePolicy_Value(k, SPV_CA_CREDIT_THRESHOLD)
    v(QF_CA_CREDIT_REDUCTION) = EngineStatePolicy_Value(k, SPV_CA_CREDIT_REDUCTION)
    v(QF_CA_CREDIT_STEP) = EngineStatePolicy_Value(k, SPV_CA_CREDIT_STEP)
    v(QF_CA_HAS_SDI_RATE) = EngineStatePolicy_Value(k, SPV_CA_HAS_SDI_RATE)
    v(QF_CA_POLICY_V1) = EngineStatePolicy_Value(k, SPV_CA_POLICY_V1)
    v(QF_CA_STEPS_REVIEW) = EngineStatePolicy_Value(k, SPV_CA_STEPS_REVIEW)
    v(QF_STATE_YEAR) = EngineStatePolicy_Value(k, SPV_STATE_YEAR)
    v(QF_STATE_FIRST_YEAR) = EngineStatePolicy_Value(k, SPV_STATE_FIRST_YEAR)
    v(QF_STATE_JOINT) = EngineStatePolicy_Value(k, SPV_STATE_JOINT)
    v(QF_STATE_PRIMARY_AGE) = EngineStatePolicy_Value(k, SPV_STATE_PRIMARY_AGE)
    v(QF_STATE_SPOUSE_AGE) = EngineStatePolicy_Value(k, SPV_STATE_SPOUSE_AGE)
    v(QF_STATE_TAX_INDEX) = EngineStatePolicy_Value(k, SPV_STATE_TAX_INDEX)
    v(QF_STATE_INFLATION) = EngineStatePolicy_Value(k, SPV_STATE_INFLATION)
    v(QF_STATE_FEDERAL_DEDUCTION) = EngineStatePolicy_Value(k, SPV_STATE_FEDERAL_DEDUCTION)
    v(QF_KS_DEDUCTION) = EngineStatePolicy_Value(k, SPV_KS_DEDUCTION)
    v(QF_KS_EXEMPTION) = EngineStatePolicy_Value(k, SPV_KS_EXEMPTION)
    v(QF_OR_DEDUCTION) = EngineStatePolicy_Value(k, SPV_OR_DEDUCTION)
    v(QF_MO_PENSION_CAP) = EngineStatePolicy_Value(k, SPV_MO_PENSION_CAP)
    v(QF_MO_PENSION_LIMIT) = EngineStatePolicy_Value(k, SPV_MO_PENSION_LIMIT)
    v(QF_MO_DEDUCTION_CAP) = EngineStatePolicy_Value(k, SPV_MO_DEDUCTION_CAP)
    v(QF_SOCIAL_SECURITY) = EngineFacts_Year(k, FACT_SOCIAL_SECURITY)
    v(QF_TAX_EXEMPT_INTEREST) = EngineFacts_Year(k, FACT_EXEMPT)
    v(QF_HSA_CONTRIBUTION) = EngineFacts_Year(k, FACT_HSA_CONTRIBUTION)
    v(QF_CASH_INCOME) = EngineFacts_Year(k, FACT_CASH_INCOME)
    v(QF_ACA_ACTUAL) = EngineFacts_Year(k, FACT_ACA_ACTUAL)
    v(QF_ACA_BENCHMARK) = EngineFacts_Year(k, FACT_ACA_BENCHMARK)
    v(QF_ACA_FPL) = EngineFacts_Year(k, FACT_ACA_GUIDELINE)
    kind = EngineStatePolicy_Value(k, SPV_STATE_KIND)
    If kind = SK_KANSAS Or kind = SK_OREGON Or kind = SK_MISSOURI Then
        v(QF_HAS_HOUSEHOLD) = 1
        v(QF_HH_WAGES) = EngineFacts_Year(k, FACT_WAGES)
        v(QF_HH_PRIMARY_WAGES) = EngineFacts_Year(k, FACT_PRIMARY_WAGES)
        v(QF_HH_DEFERRAL) = EngineFacts_Year(k, FACT_DEFERRAL)
        v(QF_HH_HSA) = EngineFacts_Year(k, FACT_HSA_CONTRIBUTION)
        v(QF_HH_OTHER_INCOME) = EngineFacts_Year(k, FACT_OTHER_INCOME)
        v(QF_HH_ACTUAL) = EngineFacts_Year(k, FACT_ACA_ACTUAL)
        v(QF_HH_BENCHMARK) = EngineFacts_Year(k, FACT_ACA_BENCHMARK)
        v(QF_HH_FPL) = EngineFacts_Year(k, FACT_ACA_GUIDELINE)
    Else
        v(QF_HAS_HOUSEHOLD) = 0
        For j = QF_HH_WAGES To QF_HH_FPL
            If j <> QF_HH_ACCOUNT_OWNER Then v(j) = 0
        Next j
    End If
    at = QF_TOTAL + 1
    v(at) = 7
    For j = 0 To 6
        v(at + 1 + j) = EnginePolicy_Value(k, POLICY_ORDINARY_FLOOR_1 + j)
        v(at + 8 + j) = EngineStatePolicy_Value(k, SPV_ORDINARY_RATE_1 + j)
        v(at + 15 + j) = EngineStatePolicy_Value(k, SPV_ORDINARY_BASE_1 + j)
    Next j
    at = at + 22
    v(at) = 3
    For j = 0 To 2
        v(at + 1 + j) = EnginePolicy_Value(k, POLICY_GAINS_FLOOR_1 + j)
        v(at + 4 + j) = EngineStatePolicy_Value(k, SPV_GAINS_RATE_1 + j)
        v(at + 7 + j) = EngineStatePolicy_Value(k, SPV_GAINS_BASE_1 + j)
    Next j
    at = at + 10
    v(at) = schedules
    For s = 1 To schedules
        n = EngineStatePolicy_Schedule(k, s)
        For j = 1 To n
            v(at + j) = EngineStatePolicy_Row(j)
        Next j
        at = at + n
    Next s
    EngineYear_PolicyPlaces = total
End Function

' Open plan year k from the state at its top: the loop's SEPP rule (at the year max(1, retirement age - opening age)
' the SEPP balance becomes the traditional balance), then _advance up to its funding question: the surcharge,
' healthcare (the medical cost and, on the detailed budget or once retired, the surcharge), the qualified care (at
' most healthcare), the HSA paid (at most the HSA), the required spending (core, less the cut, one-off, healthcare,
' then the payable spending), the unsold yields (the working or retired yields on the taxable balance), the basis
' ratio, the SEPP distribution, the RMD, the mandatory amount, the headroom, the traditional limit, the Roth access
' and its sum, and the payroll branch; all written with the policy places into the facts vector.
' Rule: the funding question of a year is the annual model's, built from the year's facts and its opening state.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.annual:AnnualModel._advance
Public Sub EngineYear_Open(ByVal k As Long)
    InvalidateOpening
    If Not mStateReady Then Fault "No valid annual state."
    If k < 1 Or k > EngineFacts_YearTotal() Then Fault "No such plan year."
    EngineYear_OpenRates k, EngineFacts_Year(k, FACT_BASELINE_TAXABLE), EngineFacts_Year(k, FACT_BASELINE_TRADITIONAL), _
                         EngineFacts_Year(k, FACT_BASELINE_ROTH), EngineFacts_Year(k, FACT_BASELINE_HSA)
End Sub

' Rule: use one validated four-account return row for the entire transaction.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.annual:AnnualModel.run
Public Sub EngineYear_OpenRates(ByVal k As Long, ByVal taxableRate As Double, ByVal traditionalRate As Double, _
                                ByVal rothRate As Double, ByVal hsaRate As Double, _
                                Optional ByVal flexible As Boolean = False, Optional ByVal reduction As Double = 0, _
                                Optional ByVal medicalFloor As Double = 0)
    Dim targetCare As Double
    Dim extraCare As Double
    Dim v() As Double
    Dim j As Long
    Dim offset As Long
    Dim taxable As Double
    Dim traditional As Double
    Dim working As Boolean
    Dim detailed As Boolean
    Dim surchargeAmount As Double
    Dim healthcare As Double
    Dim qualified As Double
    Dim hsaPaid As Double
    Dim cut As Double
    Dim currentRequired As Double
    Dim required As Double
    Dim unsoldInterest As Double
    Dim unsoldDividends As Double
    Dim basisRatio As Double
    Dim sepp As Double
    Dim rmd As Double
    Dim mandatory As Double
    Dim headroom As Double
    Dim traditionalLimit As Double
    Dim rothLimit As Double
    Dim taxableWages As Double
    Dim preTaxCash As Double
    Dim payroll As Double
    Dim sdi As Double
    Dim deferral As Double
    Dim hsa As Double
    Dim addback As Double
    Dim seppStart As Double
    Dim kind As Double
    Dim rate As Double
    InvalidateOpening
    If Not mStateReady Then Fault "No valid annual state."
    If k < 1 Or k > EngineFacts_YearTotal() Then Fault "No such plan year."
    If k <> mHistoryCount + 1 Then Fault "The next year must follow the last close."
    mRates(1) = taxableRate
    mRates(2) = traditionalRate
    mRates(3) = rothRate
    mRates(4) = hsaRate
    For j = 1 To 4
        rate = mRates(j)
        If rate < -1 Or Not EngineMath_Finite(rate) Then Fault "Invalid market return."
    Next j
    seppStart = PyMax(1, EnginePlan_Whole(Row(10)) - EnginePlan_Whole(Row(8)))
    If k = seppStart Then mState(YS_SEPP_BALANCE) = mState(YS_TRADITIONAL)
    mOpened(YO_SEPP_BALANCE) = mState(YS_SEPP_BALANCE)
    taxable = mState(YS_TAXABLE)
    traditional = mState(YS_TRADITIONAL)
    working = (EngineFacts_Year(k, FACT_WORKING) <> 0)
    detailed = (Row(101) = 1)
    surchargeAmount = YearSurcharge(k)
    mOpened(YO_SURCHARGE) = surchargeAmount
    healthcare = EngineFacts_Year(k, FACT_MEDICAL)
    If Not working And medicalFloor > 0 Then
        targetCare = medicalFloor * EngineFacts_Year(k, FACT_MEDICAL_INDEX)
        If EngineFacts_Year(k, FACT_SURVIVOR) <> 0 Then targetCare = targetCare * Row(57)
        extraCare = PyMax(0, targetCare - (healthcare + surchargeAmount - EngineFacts_Year(k, FACT_LONG_TERM_CARE)))
        healthcare = healthcare + extraCare
    End If
    If detailed Or Not working Then
        healthcare = healthcare + surchargeAmount
    Else
        healthcare = healthcare + 0
    End If
    If EngineFacts_Year(k, FACT_SURCHARGE_QUALIFIES) <> 0 Then
        qualified = PyMin(healthcare, EngineFacts_Year(k, FACT_QUALIFIED_MEDICAL) + surchargeAmount)
    Else
        qualified = PyMin(healthcare, EngineFacts_Year(k, FACT_QUALIFIED_MEDICAL) + 0)
    End If
    hsaPaid = PyMin(mState(YS_HSA), qualified)
    ' A fixed path adds integer zero. A flexible path subtracts the nominal reduction, including signed zero.
    cut = 0
    If flexible Then cut = -reduction
    currentRequired = EngineFacts_Year(k, FACT_CORE_SPENDING) + cut
    currentRequired = currentRequired + EngineFacts_Year(k, FACT_ONE_OFF)
    currentRequired = currentRequired + healthcare
    mCurrentRequired = currentRequired
    required = currentRequired + mState(YS_SPENDING_PAYABLE)
    offset = 0
    If Not working Then offset = 1
    unsoldInterest = taxable * EngineFacts_Assume(ASSUME_YIELDS_WORKING_INTEREST + 2 * offset)
    unsoldDividends = taxable * EngineFacts_Assume(ASSUME_YIELDS_WORKING_QUALIFIED + 2 * offset)
    basisRatio = 0
    If taxable > 0 Then basisRatio = mState(YS_BASIS) / taxable
    sepp = 0
    If EngineFacts_Year(k, FACT_SEPP_WINDOW) <> 0 Then sepp = PyMin(traditional, mState(YS_SEPP_BALANCE) * Row(69))
    rmd = 0
    If EngineFacts_Year(k, FACT_RMD_DIVISOR) <> 0 Then rmd = traditional / EngineFacts_Year(k, FACT_RMD_DIVISOR)
    mOpened(YO_SEPP) = sepp
    mOpened(YO_RMD) = rmd
    mOpened(YO_HEALTHCARE) = healthcare
    mOpened(YO_QUALIFIED) = qualified
    mandatory = PyMin(traditional, PyMax(sepp, rmd))
    headroom = PyMax(0, Row(49) * EngineFacts_Year(k, FACT_CPI) + EnginePolicy_Value(k, POLICY_FEDERAL_DEDUCTION) _
                        - (mandatory + EngineFacts_Year(k, FACT_OTHER_INCOME) + unsoldInterest _
                           + YearRatio(85, 100) * EngineFacts_Year(k, FACT_SOCIAL_SECURITY)))
    If working Or EngineFacts_Year(k, FACT_OWNER_AGE) < 60 Or sepp > 0 Then
        traditionalLimit = mandatory
    Else
        traditionalLimit = traditional
    End If
    RothAccess k
    rothLimit = EngineMath_Sum(mAccess, 1, ACCESS_LAYER_COUNT)
    If EngineFacts_PayConfirmed(k) Then
        taxableWages = EngineFacts_Pay(k, PAY_FEDERAL_INCOME)
        preTaxCash = EngineFacts_Pay(k, PAY_PRE_TAX_CASH) + EngineFacts_Year(k, FACT_SOCIAL_SECURITY) _
                     + EngineFacts_Year(k, FACT_OTHER_INCOME) * Row(86) + EngineFacts_Year(k, FACT_EXEMPT) * Row(89)
        payroll = EngineFacts_Pay(k, PAY_FEDERAL_PAYROLL_TAX)
        sdi = EngineFacts_Pay(k, PAY_SDI)
        deferral = EngineFacts_Pay(k, PAY_TRADITIONAL_DEFERRAL)
        hsa = EngineFacts_Pay(k, PAY_HSA_DEPOSIT)
        addback = EngineFacts_Pay(k, PAY_CALIFORNIA_ADDBACK)
    Else
        taxableWages = EngineFacts_Year(k, FACT_WAGES) - EngineFacts_Year(k, FACT_DEFERRAL) _
                       - EngineFacts_Year(k, FACT_HSA_CONTRIBUTION)
        preTaxCash = EngineFacts_Year(k, FACT_CASH_INCOME)
        PayrollTaxes k, payroll, sdi
        deferral = EngineFacts_Year(k, FACT_DEFERRAL)
        hsa = EngineFacts_Year(k, FACT_HSA_CONTRIBUTION)
        addback = hsa
    End If
    ReDim v(1 To QF_TOTAL)
    For j = 1 To TRANSPORTED
        v(QF_BIG + j - 1) = mConstants(j)
    Next j
    mVectorTotal = EngineYear_PolicyPlaces(k, v)
    v(QF_ORDINARY_INCOME) = taxableWages + EngineFacts_Year(k, FACT_OTHER_INCOME)
    v(QF_QUALIFIED_DIVIDENDS) = unsoldDividends
    v(QF_INVESTMENT_INTEREST) = unsoldInterest
    v(QF_HSA_CONTRIBUTION) = addback
    v(QF_PAYROLL_TAX) = payroll
    v(QF_SDI) = sdi
    v(QF_OPENING_FEDERAL_LOSS) = mState(YS_FEDERAL_LOSS)
    v(QF_OPENING_CA_LOSS) = mState(YS_CA_LOSS)
    kind = v(QF_STATE_KIND)
    If kind = SK_KANSAS Or kind = SK_OREGON Or kind = SK_MISSOURI Then
        v(QF_HH_DEFERRAL) = deferral
        v(QF_HH_HSA) = hsa
        v(QF_HH_ACCOUNT_OWNER) = EnginePlan_Whole(Row(97))
    End If
    v(QF_CASH_INCOME) = preTaxCash
    v(QF_REQUIRED_SPENDING) = required
    v(QF_HSA_PAID) = hsaPaid
    v(QF_OPENING_TAX_PAYABLE) = mState(YS_PAYABLE)
    v(QF_TAXABLE_AVAILABLE) = taxable
    v(QF_TRADITIONAL_AVAILABLE) = traditionalLimit
    v(QF_ROTH_AVAILABLE) = rothLimit
    v(QF_MANDATORY) = mandatory
    v(QF_HEADROOM) = headroom
    v(QF_OPENING_TRADITIONAL) = traditional
    v(QF_BASIS_RATIO) = basisRatio
    v(QF_REQUESTED_CONVERSION) = Row(47) * EngineFacts_Year(k, FACT_CPI)
    v(QF_ORDER) = EnginePlan_Whole(Row(48))
    v(QF_CONVERSION_ALLOWED) = 0
    If Not working And sepp = 0 And EngineFacts_Year(k, FACT_OWNER_AGE) <= Row(50) Then v(QF_CONVERSION_ALLOWED) = 1
    v(QF_HAS_OPENING_BASIS) = 1
    v(QF_OPENING_BROKERAGE_BASIS) = mState(YS_BASIS)
    mVector = v
    mRateYear = k
    mYear = k
End Sub

' One opening amount of the year opened last, YO_SEPP_BALANCE to YO_QUALIFIED.
' Rule: the year's opening amounts are read only through its procedures.
' Source: record:the-year-opening-in-vba
Public Function EngineYear_Opened(ByVal place As Long) As Double
    If mRateYear = 0 Then Fault "No annual opening."
    EngineYear_Opened = mOpened(place)
End Function

' How many Roth access layers the year has: each owner's IRA, then each owner's workplace Roth.
' Rule: the year's opening amounts are read only through its procedures.
' Source: record:the-year-opening-in-vba
Public Function EngineYear_Layers() As Long
    EngineYear_Layers = ACCESS_LAYER_COUNT
End Function

' One Roth access layer of the year opened last, 1 to EngineYear_Layers.
' Rule: the year's opening amounts are read only through its procedures.
' Source: record:the-year-opening-in-vba
Public Function EngineYear_Access(ByVal layer As Long) As Double
    If mRateYear = 0 Then Fault "No annual opening."
    EngineYear_Access = mAccess(layer)
End Function

' The length of the facts vector of the year opened last.
' Rule: the year's opening amounts are read only through its procedures.
' Source: record:the-year-opening-in-vba
Public Function EngineYear_VectorTotal() As Long
    If mRateYear = 0 Then Fault "No annual opening."
    EngineYear_VectorTotal = mVectorTotal
End Function

' One place of the facts vector of the year opened last, 1 to EngineYear_VectorTotal.
' Rule: the year's opening amounts are read only through its procedures.
' Source: record:the-year-opening-in-vba
Public Function EngineYear_Vector(ByVal place As Long) As Double
    If mRateYear = 0 Then Fault "No annual opening."
    EngineYear_Vector = mVector(place)
End Function

' Check the facts vector of the year opened last (a failure ends the year as a fault before any price) and, when it
' passes, load it into K-4's quote. Returns 0, or the check's fault (EngineFunding_End and _Code then hold it). Owned
' brokerage and Missouri's at-par rule are not ported and stop the run (EngineYear_Open writes them 0).
' Rule: funding refuses facts that are not finite or not valid before any pass (funding._check_inputs).
' Source: record:the-year-opening-in-vba, record:the-walk-in-vba
' Python: risk_engine.funding:solve_funding_counted
Public Function EngineYear_Load() As Long
    If mYear = 0 Then Fault "No year is open."
    If mVector(QF_OWNED) <> 0 Or mVector(QF_MISSOURI_AT_PAR) <> 0 Then Fault "Owned brokerage is not ported."
    EngineYear_Load = EngineFunding_Check(mVector)
    If EngineYear_Load = 0 Then EngineQuote_Load mVector, mVectorTotal
End Function

' Select the request of the year opened last: EngineYear_Load, then K-5d's passes, settlement and posting with the
' year's Roth access layers; the year is not exact (the annual model asks no exact year). Returns how the year ended
' (0 posted, 1 review, 2 refused, 3 fault); EngineFunding's readers give its code, passes and posted request,
' EngineQuote_Out the posted quote.
' Rule: a year's request is the first paying legal request of its last pass, or its best failed, posted (I9, I7).
' Source: record:the-year-opening-in-vba, record:the-walk-in-vba
' Python: risk_engine.annual:AnnualModel._fund
Public Function EngineYear_Select() As Long
    mSelected = 0
    mPosting = 0
    EngineYear_Select = EngineFunding_SelectAnnual()
    If EngineFunding_AnnualSelected() Then mSelected = mYear
End Function

' Rule: current spending excludes unpaid obligations carried in from a prior year.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.annual:AnnualModel._advance
Public Function EngineYear_BeginPost(ByVal k As Long) As Double
    If k < 1 Or k <> mSelected Or k <> mHistoryCount + 1 Then Fault "No matching year to post."
    mSelected = 0
    If Not EngineFunding_AnnualSelected() Then Fault "No matching year to post."
    mPosting = k
    EngineYear_BeginPost = mCurrentRequired
End Function

' Rule: apply the verified close once, including this year's two conversion deposits.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.annual:AnnualModel._advance
Public Sub EngineYear_Commit(ByVal k As Long, ByRef closing() As Double, ByRef converted() As Double)
    Dim j As Long
    If k <> mYear Or k <> mPosting Or k <> mHistoryCount + 1 Then Fault "Invalid posting order."
    If Not EngineFunding_AnnualSelected() Then
        mPosting = 0
        Fault "The selected settlement changed during posting."
    End If
    If LBound(closing) <> 1 Or UBound(closing) <> YS_TOTAL Or LBound(converted) <> 1 Or UBound(converted) <> OWNER_COUNT Then
        mStateReady = False
        EngineKernel_Invalidate
        Fault "Wrong closing state or deposit bounds."
    End If
    mHistory(k, 1) = converted(1)
    mHistory(k, 2) = converted(2)
    For j = 1 To YS_TOTAL
        mState(j) = closing(j)
    Next j
    mHistoryCount = k
    mPosting = 0
    mState(YS_HISTORY) = k
    mYear = 0
End Sub

' Rule: history retains a separate pair of owner deposits for every completed year.
' Source: record:the-year-opening-in-vba
Public Function EngineYear_History(ByVal place As Long) As Double
    If Not mStateReady Then Fault "No valid annual state."
    If place < 1 Or place > 2 * mHistoryCount Then Fault "Invalid conversion history index."
    EngineYear_History = mHistory((place + 1) \ OWNER_COUNT, 1 + (place - 1) Mod OWNER_COUNT)
End Function

' Rule: growth uses the returns of this year in taxable, traditional, Roth and HSA order.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.annual:AnnualModel._advance
Public Function EngineYear_Rate(ByVal k As Long, ByVal account As Long) As Double
    If k < 1 Or k <> mRateYear Or account < 1 Or account > 4 Then Fault "No matching rate row."
    EngineYear_Rate = mRates(account)
End Function

' Rule: discard the pending year and last checked settlement before validating a replacement transaction.
' Source: record:the-year-opening-in-vba
Public Sub EngineYear_Cancel()
    InvalidateOpening
End Sub

' Rule: a rejected opening must revoke the previous selection and its checked results.
' Source: record:the-year-opening-in-vba
Private Sub InvalidateOpening()
    EngineFunding_ClearDetail
    mYear = 0
    mSelected = 0
    mPosting = 0
    mRateYear = 0
    EngineSettle_Reset
End Sub

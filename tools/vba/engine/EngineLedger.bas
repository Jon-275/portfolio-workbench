Attribute VB_Name = "EngineLedger"
Option Explicit

' Fill one year's row of the tax policy sheet.
' Rule: each priced year keeps the policy its quote used. The first policy row is the first plan year.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.ledger_view:_policy_row
Public Sub EngineLedger_PolicyRow(ByVal k As Long, ByRef grid() As Double)
    Dim j As Long
    Dim federalBase As Long
    Dim caBase As Long
    If EngineStatePolicy_Status(k) <> PS_PRICED Then
        Err.Raise ENGINE_ERROR, "EngineLedger", "No priced state policy for this year."
    End If
    grid(k, YEAR_POLICY_YEAR) = EngineFacts.mFact(k, FACT_YEAR)
    grid(k, YEAR_POLICY_RMD_DIVISOR) = EngineFacts.mFact(k, FACT_RMD_DIVISOR)
    For j = 0 To YEAR_POLICY_HSA_CATCH_UP_LIMIT - YEAR_POLICY_DEFERRAL_LIMIT
        grid(k, YEAR_POLICY_DEFERRAL_LIMIT + j) = EngineFacts.mFact(k, FACT_CONTRIBUTION_LIMITS_DEFERRAL + j)
    Next j
    grid(k, YEAR_POLICY_CONTRIBUTION_LIMITS_BASE_YEAR) = LIMITS_BASE_YEAR
    grid(k, YEAR_POLICY_EARNINGS_TEST_EXEMPT_BELOW_FRA) = EngineFacts.mFact(k, FACT_EARNINGS_TEST_EXEMPT_BEFORE)
    grid(k, YEAR_POLICY_EARNINGS_TEST_EXEMPT_FRA_YEAR) = EngineFacts.mFact(k, FACT_EARNINGS_TEST_EXEMPT_DURING)
    grid(k, YEAR_POLICY_EARNINGS_TEST_BASE_YEAR) = EXEMPT_BASE_YEAR
    For j = 1 To SURCHARGE_TOTAL
        grid(k, YEAR_POLICY_SURCHARGE_FLOOR_SINGLE_1 + j - 1) = EnginePolicy.mSurcharge(k, j)
    Next j
    For j = 1 To SENIOR_TOTAL
        grid(k, YEAR_POLICY_SENIOR_DEDUCTION_PER_PERSON + j - 1) = EnginePolicy_Senior(k, j)
    Next j
    For j = 1 To POLICY_TOTAL
        grid(k, YEAR_POLICY_FEDERAL_DEDUCTION + j - 1) = EnginePolicy.mPolicy(k, j)
    Next j
    For j = 1 To SPV_TOTAL
        grid(k, YEAR_POLICY_ORDINARY_RATE_1 + j - 1) = EngineStatePolicy.mValue(k, j)
    Next j
    federalBase = EnginePolicy_BaseYear(k)
    For j = YEAR_POLICY_FEDERAL_DEDUCTION_BASE_YEAR To YEAR_POLICY_GAINS_FLOORS_BASE_YEAR
        grid(k, j) = federalBase
    Next j
    If grid(k, YEAR_POLICY_STATE_KIND) = SK_CALIFORNIA Then
        caBase = EngineStatePolicy_CaBase(k)
        For j = YEAR_POLICY_CA_DEDUCTION_BASE_YEAR To YEAR_POLICY_CA_CREDIT_THRESHOLD_BASE_YEAR
            grid(k, j) = caBase
        Next j
    End If
End Sub

' One entered number, or 0 for a blank.
' Rule: blank numeric inputs read as zero in opening and display formulas.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.ledger_view:_number
Private Function InputValue(ByVal place As Long) As Double
    If EnginePlan_Has(place) Then InputValue = EnginePlan_Number(place)
End Function

' Set what kind of cell each column of one row holds.
' Rule: the first five sheets have an opening row. Codes and numbers both have payloads, including zero.
' Source: record:the-year-opening-in-vba
Private Sub RowKinds(ByVal r As Long, ByRef kinds() As Long)
    Dim j As Long
    For j = 1 To POLICY_AT
        kinds(r, j) = ENGINE_CELL_NUMBER
    Next j
    EngineLedgerFields_BlankStaged r, kinds
    kinds(r, PROJECTION_PHASE) = ENGINE_CELL_TEXT
    kinds(r, PROJECTION_FILING_STATUS) = ENGINE_CELL_TEXT
    kinds(r, PROJECTION_HOUSEHOLD_PROFILE) = ENGINE_CELL_TEXT
    kinds(r, PROJECTION_RMD_START_AGE_BASIS) = ENGINE_CELL_TEXT
    kinds(r, PROJECTION_SURCHARGE_LOOKBACK_STATUS) = ENGINE_CELL_TEXT
    kinds(r, PROJECTION_CONTRIBUTION_STATUS_PRIMARY) = ENGINE_CELL_TEXT
    kinds(r, PROJECTION_CONTRIBUTION_STATUS_SPOUSE) = ENGINE_CELL_TEXT
    kinds(r, PROJECTION_HSA_CONTRIBUTION_STATUS) = ENGINE_CELL_TEXT
    kinds(r, PROJECTION_BENEFIT_TIMING_STATUS_PRIMARY) = ENGINE_CELL_TEXT
    kinds(r, PROJECTION_BENEFIT_TIMING_STATUS_SPOUSE) = ENGINE_CELL_TEXT
    kinds(r, FLOW_AT + CASH_FLOW_FUNDING_STATUS) = ENGINE_CELL_TEXT
    kinds(r, FLOW_AT + CASH_FLOW_RECONCILIATION) = ENGINE_CELL_TEXT
    kinds(r, CARE_AT + HEALTHCARE_PRIMARY_COVERAGE) = ENGINE_CELL_TEXT
    kinds(r, CARE_AT + HEALTHCARE_SPOUSE_COVERAGE) = ENGINE_CELL_TEXT
    kinds(r, CARE_AT + HEALTHCARE_HEALTHCARE_STATUS) = ENGINE_CELL_TEXT
    kinds(r, CARE_AT + HEALTHCARE_IRMAA_LOOKBACK_FILING_STATUS) = ENGINE_CELL_TEXT
    kinds(r, CHECKS_AT + CHECKS_FUNDING_CALCULATION) = ENGINE_CELL_TEXT
    kinds(r, CHECKS_AT + CHECKS_RECONCILIATION) = ENGINE_CELL_TEXT
End Sub

' How much of a Roth IRA its owner can take out.
' Rule: an IRA uses the entered first year, with basis immediately available before qualification.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.ledger_view:_opening
Private Function IraAccess(ByVal age As Double, ByVal first As Double, ByVal yr As Double, _
                           ByVal balance As Double, ByVal basis As Double) As Double
    IraAccess = PyMin(balance, basis + 0#)
    If age >= 60 And first > 0 And yr >= first + 5 Then IraAccess = balance
End Function

' How much of a workplace Roth its owner can take out.
' Rule: workplace Roth requires both separation and seasoning.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.ledger_view:_opening
Private Function PlanAccess(ByVal age As Double, ByVal first As Double, ByVal yr As Double, _
                            ByVal separation As Double, ByVal balance As Double) As Double
    If age >= PyMax(60, separation) And separation < 126 And first > 0 And yr >= first + 5 Then PlanAccess = balance
End Function

' Add up the four Roth accounts of one row.
' Rule: total accessible amounts and closing balances in owner order.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.ledger_view:_year_rows
Private Sub RothTotals(ByVal r As Long, ByRef grid() As Double)
    grid(r, ROTH_AT + ROTH_ACCESS_ROTH_ACCESSIBLE) = grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_ROTH_IRA_ACCESSIBLE) + _
            grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_ROTH_IRA_ACCESSIBLE) + grid(r, ROTH_AT + _
            ROTH_ACCESS_PRIMARY_WORKPLACE_ROTH_ACCESSIBLE) + grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_WORKPLACE_ROTH_ACCESSIBLE)
    grid(r, ROTH_AT + ROTH_ACCESS_ROTH_CLOSING) = grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_ROTH_IRA_CLOSING) + grid(r, _
            ROTH_AT + ROTH_ACCESS_SPOUSE_ROTH_IRA_CLOSING) + grid(r, ROTH_AT + _
            ROTH_ACCESS_PRIMARY_WORKPLACE_ROTH_CLOSING) + grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_WORKPLACE_ROTH_CLOSING)
End Sub

' Fill the opening row of the five sheets that have one.
' Rule: row five is the opening position, even for a plan with no subsequent years.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.ledger_view:_opening
Private Sub OpeningRow(ByVal r As Long, ByRef grid() As Double)
    Dim solo As Boolean
    solo = EnginePlan_IsText(137, "Single")
    grid(r, PROJECTION_CALENDAR_YEAR) = EngineFacts_Opening(OPENING_YEAR)
    grid(r, PROJECTION_PRIMARY_AGE) = InputValue(8)
    If Not solo Then grid(r, PROJECTION_SPOUSE_AGE) = InputValue(9)
    grid(r, PROJECTION_PHASE) = CODE_PHASE_START
    grid(r, PROJECTION_FILING_STATUS) = CODE_FILING_STATUS_MFJ
    grid(r, PROJECTION_HOUSEHOLD_PROFILE) = CODE_HOUSEHOLD_JOINT
    If solo Then
        grid(r, PROJECTION_FILING_STATUS) = CODE_FILING_STATUS_SINGLE
        grid(r, PROJECTION_HOUSEHOLD_PROFILE) = CODE_HOUSEHOLD_SINGLE
    End If
    grid(r, PROJECTION_INFLATION_INDEX) = 1
    grid(r, PROJECTION_TAX_INDEX_FACTOR) = EngineFacts_Compound(1 + InputValue(14), grid(r, PROJECTION_CALENDAR_YEAR) - 2026)
    grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_ROTH_IRA_OPENING) = EngineFacts_Opening(OPENING_ROTH_IRA_PRIMARY)
    grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_ROTH_IRA_OPENING) = EngineFacts_Opening(OPENING_ROTH_IRA_SPOUSE)
    grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_WORKPLACE_ROTH_OPENING) = EngineFacts_Opening(OPENING_ROTH_PLAN_PRIMARY)
    grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_WORKPLACE_ROTH_OPENING) = EngineFacts_Opening(OPENING_ROTH_PLAN_SPOUSE)
    grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_ELIGIBLE_OPENING_BASIS) = EngineFacts_Opening(OPENING_REGULAR_PRIMARY)
    grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_ELIGIBLE_OPENING_BASIS) = EngineFacts_Opening(OPENING_REGULAR_SPOUSE)
    grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_ROTH_IRA_FIRST_YEAR) = InputValue(29)
    If Not solo Then grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_ROTH_IRA_FIRST_YEAR) = InputValue(92)
    grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_ROTH_IRA_ACCESSIBLE) = IraAccess(grid(r, PROJECTION_PRIMARY_AGE), grid(r, _
            ROTH_AT + ROTH_ACCESS_PRIMARY_ROTH_IRA_FIRST_YEAR), grid(r, PROJECTION_CALENDAR_YEAR), grid(r, ROTH_AT + _
            ROTH_ACCESS_PRIMARY_ROTH_IRA_OPENING), grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_ELIGIBLE_OPENING_BASIS))
    grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_ROTH_IRA_ACCESSIBLE) = IraAccess(grid(r, PROJECTION_SPOUSE_AGE), grid(r, _
            ROTH_AT + ROTH_ACCESS_SPOUSE_ROTH_IRA_FIRST_YEAR), grid(r, PROJECTION_CALENDAR_YEAR), grid(r, ROTH_AT + _
            ROTH_ACCESS_SPOUSE_ROTH_IRA_OPENING), grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_ELIGIBLE_OPENING_BASIS))
    grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_WORKPLACE_ROTH_ACCESSIBLE) = PlanAccess(grid(r, PROJECTION_PRIMARY_AGE), _
            InputValue(93), grid(r, PROJECTION_CALENDAR_YEAR), InputValue(95), grid(r, ROTH_AT + _
            ROTH_ACCESS_PRIMARY_WORKPLACE_ROTH_OPENING))
    If Not solo Then grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_WORKPLACE_ROTH_ACCESSIBLE) = PlanAccess(grid(r, _
            PROJECTION_SPOUSE_AGE), InputValue(94), grid(r, PROJECTION_CALENDAR_YEAR), InputValue(96), grid(r, _
            ROTH_AT + ROTH_ACCESS_SPOUSE_WORKPLACE_ROTH_OPENING))
    grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_BASIS_REMAINING) = grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_ELIGIBLE_OPENING_BASIS)
    grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_BASIS_REMAINING) = grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_ELIGIBLE_OPENING_BASIS)
    grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_ROTH_IRA_CLOSING) = grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_ROTH_IRA_OPENING)
    grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_ROTH_IRA_CLOSING) = grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_ROTH_IRA_OPENING)
    grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_WORKPLACE_ROTH_CLOSING) = grid(r, ROTH_AT + _
            ROTH_ACCESS_PRIMARY_WORKPLACE_ROTH_OPENING)
    grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_WORKPLACE_ROTH_CLOSING) = grid(r, ROTH_AT + _
            ROTH_ACCESS_SPOUSE_WORKPLACE_ROTH_OPENING)
    RothTotals r, grid
    grid(r, PROJECTION_ACCESSIBLE_ROTH_AT_YEAR_START) = grid(r, ROTH_AT + ROTH_ACCESS_ROTH_ACCESSIBLE)
    grid(r, PROJECTION_TAXABLE_BALANCE) = InputValue(25)
    grid(r, PROJECTION_TAXABLE_COST_BASIS) = InputValue(51)
    grid(r, PROJECTION_TRADITIONAL_BALANCE) = InputValue(26)
    grid(r, PROJECTION_ROTH_BALANCE) = grid(r, ROTH_AT + ROTH_ACCESS_ROTH_CLOSING)
    grid(r, PROJECTION_HSA_BALANCE) = InputValue(31)
    If grid(r, PROJECTION_TAXABLE_BALANCE) > 0 Then grid(r, PROJECTION_BASIS_PER_TAXABLE_DOLLAR) = grid(r, _
            PROJECTION_TAXABLE_COST_BASIS) / grid(r, PROJECTION_TAXABLE_BALANCE)
    grid(r, PROJECTION_TOTAL_PORTFOLIO) = grid(r, PROJECTION_TAXABLE_BALANCE) + grid(r, _
            PROJECTION_TRADITIONAL_BALANCE) + grid(r, PROJECTION_ROTH_BALANCE) + grid(r, PROJECTION_HSA_BALANCE)
    grid(r, PROJECTION_AFTER_TAX_NET_WORTH) = grid(r, PROJECTION_TOTAL_PORTFOLIO) - grid(r, _
            PROJECTION_TRADITIONAL_BALANCE) * InputValue(61)
    grid(r, PROJECTION_PORTFOLIO_IN_TODAYS_DOLLARS) = grid(r, PROJECTION_TOTAL_PORTFOLIO)
    grid(r, PROJECTION_PORTFOLIO_IN_HORIZON) = 1000000000000#
    grid(r, PROJECTION_FEDERAL_CAPITAL_LOSS_CARRYFORWARD) = InputValue(127)
    grid(r, PROJECTION_CALIFORNIA_CAPITAL_LOSS_CARRYFORWARD) = InputValue(128)
    grid(r, PROJECTION_SOCIAL_SECURITY_PRICE_INDEX) = 1
    grid(r, FLOW_AT + CASH_FLOW_FUNDING_STATUS) = 3
    grid(r, CARE_AT + HEALTHCARE_PRIMARY_COVERAGE) = 9
    grid(r, CARE_AT + HEALTHCARE_SPOUSE_COVERAGE) = 9
    grid(r, CARE_AT + HEALTHCARE_HEALTHCARE_STATUS) = 7
    grid(r, PROJECTION_SURCHARGE_LOOKBACK_STATUS) = 4
    grid(r, PROJECTION_CONTRIBUTION_STATUS_PRIMARY) = 1
    grid(r, PROJECTION_CONTRIBUTION_STATUS_SPOUSE) = 1
    grid(r, PROJECTION_HSA_CONTRIBUTION_STATUS) = 1
    grid(r, PROJECTION_BENEFIT_TIMING_STATUS_PRIMARY) = 7
    grid(r, PROJECTION_BENEFIT_TIMING_STATUS_SPOUSE) = 7
    grid(r, CARE_AT + HEALTHCARE_IRMAA_LOOKBACK_FILING_STATUS) = grid(r, PROJECTION_FILING_STATUS)
End Sub

' One amount as a share of another, or an error when that has no meaning.
' Rule: no arbitrary minimum rate. Reject a zero indexed divisor or an unrepresentable report value.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.ledger_view:_report_ratio
Private Function ReportRatio(ByVal amount As Double, ByVal basis As Double, ByVal price As Double, _
                             ByVal legacy As Boolean) As Double
    Dim denominator As Double
    Dim result As Double
    On Error GoTo Invalid
    If Not EngineMath_Finite(basis) Or Not EngineMath_Finite(price) Or basis <= 0 Or price <= 0 Then GoTo Invalid
    denominator = basis
    If legacy Then denominator = basis * price
    If denominator = 0 Or Not EngineMath_Finite(denominator) Then GoTo Invalid
    If legacy Then
        result = amount / denominator * 4
    Else
        result = amount * price / denominator
    End If
    If Not EngineMath_Finite(result) Or (amount <> 0 And result = 0) Then GoTo Invalid
    ReportRatio = result
    Exit Function
Invalid:
    On Error GoTo 0
    If legacy Then Err.Raise ENGINE_ERROR, "EngineLedger", "Cannot calculate income as a share of the poverty line. " & _
            "Check Legacy Marketplace income reference and Inflation (CPI) in Plan Inputs."
    Err.Raise ENGINE_ERROR, "EngineLedger", "Cannot calculate the savings target. " & _
            "Check Safe withdrawal rate and Inflation (CPI) in Plan Inputs."
End Function

' Fill the columns that the opening row and the plan years have in common.
' Rule: reconcile all flows to a cent and preserve the distinction between funding and balance checks.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.ledger_view:_checks
Private Sub SharedRow(ByVal r As Long, ByRef grid() As Double)
    Dim j As Long
    Dim cent As Double
    Dim lawAge As Double
    Dim usedAge As Double
    Dim basis As Double
    grid(r, PROJECTION_FI_TARGET) = ReportRatio(PyMax(0, InputValue(37) - InputValue(38)) + InputValue(42), _
            InputValue(41), grid(r, PROJECTION_INFLATION_INDEX), False)
    EngineFacts_StartAge lawAge, usedAge, basis
    grid(r, PROJECTION_RMD_START_AGE_STATUTORY) = lawAge
    grid(r, PROJECTION_RMD_START_AGE_USED) = usedAge
    grid(r, PROJECTION_RMD_START_AGE_BASIS) = basis
    cent = 1
    cent = cent / 100
    grid(r, PROJECTION_DEFERRED_TAX_ON_TRADITIONAL) = grid(r, PROJECTION_TRADITIONAL_BALANCE) * InputValue(61)
    grid(r, ROTH_AT + ROTH_ACCESS_YEAR) = grid(r, PROJECTION_CALENDAR_YEAR)
    grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_AGE) = grid(r, PROJECTION_PRIMARY_AGE)
    grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_AGE) = grid(r, PROJECTION_SPOUSE_AGE)
    grid(r, CARE_AT + HEALTHCARE_YEAR) = grid(r, PROJECTION_CALENDAR_YEAR)
    grid(r, CARE_AT + HEALTHCARE_PRIMARY_AGE) = grid(r, PROJECTION_PRIMARY_AGE)
    grid(r, CARE_AT + HEALTHCARE_SPOUSE_AGE) = grid(r, PROJECTION_SPOUSE_AGE)
    grid(r, FLOW_AT + CASH_FLOW_YEAR) = grid(r, PROJECTION_CALENDAR_YEAR)
    grid(r, FLOW_AT + CASH_FLOW_AGE) = grid(r, PROJECTION_PRIMARY_AGE)
    grid(r, FLOW_AT + CASH_FLOW_NEGATIVE_ACCOUNT_BALANCE) = PyMin(PyMin(PyMin(PyMin(0, grid(r, _
            PROJECTION_TAXABLE_BALANCE)), grid(r, PROJECTION_TRADITIONAL_BALANCE)), grid(r, PROJECTION_ROTH_BALANCE)), _
            grid(r, PROJECTION_HSA_BALANCE))
    grid(r, FLOW_AT + CASH_FLOW_RECONCILIATION) = 1
    For j = FLOW_AT + CASH_FLOW_CASH_BALANCE_ERROR To FLOW_AT + CASH_FLOW_TAXABLE_BASIS_RECONCILIATION
        If Abs(grid(r, j)) > cent Then grid(r, FLOW_AT + CASH_FLOW_RECONCILIATION) = 2
    Next j
    If Abs(grid(r, FLOW_AT + CASH_FLOW_SPENDING_OBLIGATION_RECONCILIATION)) > cent Then grid(r, FLOW_AT + _
            CASH_FLOW_RECONCILIATION) = 2
    grid(r, CHECKS_AT + CHECKS_YEAR) = grid(r, PROJECTION_CALENDAR_YEAR)
    grid(r, CHECKS_AT + CHECKS_AGE) = grid(r, PROJECTION_PRIMARY_AGE)
    grid(r, CHECKS_AT + CHECKS_CASH_BALANCE_ERROR) = grid(r, FLOW_AT + CASH_FLOW_CASH_BALANCE_ERROR)
    grid(r, CHECKS_AT + CHECKS_TAX_BALANCE_ERROR) = grid(r, FLOW_AT + CASH_FLOW_TAX_BALANCE_ERROR)
    grid(r, CHECKS_AT + CHECKS_ROTH_BALANCE_ERROR) = grid(r, FLOW_AT + CASH_FLOW_ROTH_BALANCE_ERROR)
    grid(r, CHECKS_AT + CHECKS_PORTFOLIO_FLOW_ERROR) = grid(r, FLOW_AT + CASH_FLOW_PORTFOLIO_FLOW_ERROR)
    grid(r, CHECKS_AT + CHECKS_ROTH_DRAW_OVER_ACCESS) = grid(r, FLOW_AT + CASH_FLOW_ROTH_DRAW_OVER_ACCESS)
    grid(r, CHECKS_AT + CHECKS_NEGATIVE_ACCOUNT_BALANCE) = grid(r, FLOW_AT + CASH_FLOW_NEGATIVE_ACCOUNT_BALANCE)
    grid(r, CHECKS_AT + CHECKS_FUNDING_CALCULATION) = grid(r, FLOW_AT + CASH_FLOW_FUNDING_STATUS)
    grid(r, CHECKS_AT + CHECKS_RECONCILIATION) = grid(r, FLOW_AT + CASH_FLOW_RECONCILIATION)
    grid(r, CHECKS_AT + CHECKS_ACA_CREDIT_RECONCILIATION) = grid(r, FLOW_AT + CASH_FLOW_ACA_CREDIT_RECONCILIATION)
    grid(r, CHECKS_AT + CHECKS_HSA_OVER_ELIGIBLE_COSTS) = grid(r, FLOW_AT + CASH_FLOW_HSA_OVER_ELIGIBLE_COSTS)
    grid(r, CHECKS_AT + CHECKS_TAXABLE_BASIS_RECONCILIATION) = grid(r, FLOW_AT + CASH_FLOW_TAXABLE_BASIS_RECONCILIATION)
End Sub

' Copy the year's facts and posted amounts into its row.
' Rule: the base and path exports use one mapping of the posted amounts and this path's saved facts.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.ledger_view:_year_rows
Private Sub PostedAmounts(ByVal r As Long, ByVal k As Long, ByRef savedFacts() As Double, ByRef amounts() As Double, _
                          ByRef grid() As Double)
    grid(r, PROJECTION_PLAN_YEAR_NUMBER) = savedFacts(k, 1)
    grid(r, PROJECTION_CALENDAR_YEAR) = savedFacts(k, 2)
    grid(r, PROJECTION_PRIMARY_AGE) = savedFacts(k, 3)
    grid(r, PROJECTION_SPOUSE_AGE) = savedFacts(k, 4)
    grid(r, PROJECTION_PHASE) = savedFacts(k, 5)
    grid(r, PROJECTION_FILING_STATUS) = savedFacts(k, 6)
    grid(r, PROJECTION_INFLATION_INDEX) = savedFacts(k, 7)
    grid(r, PROJECTION_TAX_INDEX_FACTOR) = savedFacts(k, 8)
    grid(r, PROJECTION_GROSS_WAGES) = savedFacts(k, 9)
    grid(r, PROJECTION_DEFERRALS_401K) = savedFacts(k, 10)
    grid(r, PROJECTION_HSA_CONTRIBUTION) = savedFacts(k, 11)
    grid(r, PROJECTION_EMPLOYER_MATCH) = savedFacts(k, 12)
    grid(r, PROJECTION_SOCIAL_SECURITY) = savedFacts(k, 13)
    grid(r, PROJECTION_OTHER_TAXABLE_INCOME) = savedFacts(k, 14)
    grid(r, PROJECTION_TAX_EXEMPT_INTEREST) = savedFacts(k, 15)
    grid(r, PROJECTION_SPENDING) = savedFacts(k, 16)
    grid(r, PROJECTION_ONE_OFF_EXPENSES) = savedFacts(k, 17)
    grid(r, PROJECTION_LONG_TERM_CARE) = savedFacts(k, 18)
    grid(r, PROJECTION_PRIMARY_WAGES) = savedFacts(k, 19)
    grid(r, PROJECTION_SPOUSE_WAGES) = savedFacts(k, 20)
    grid(r, PROJECTION_HOUSEHOLD_PROFILE) = savedFacts(k, 21)
    grid(r, CARE_AT + HEALTHCARE_PRIMARY_COVERAGE) = savedFacts(k, 22)
    grid(r, CARE_AT + HEALTHCARE_SPOUSE_COVERAGE) = savedFacts(k, 23)
    grid(r, CARE_AT + HEALTHCARE_PRIMARY_PREMIUMS) = savedFacts(k, 24)
    grid(r, CARE_AT + HEALTHCARE_SPOUSE_PREMIUMS) = savedFacts(k, 25)
    grid(r, CARE_AT + HEALTHCARE_PRIMARY_QUALIFIED_EXPENSES) = savedFacts(k, 26)
    grid(r, CARE_AT + HEALTHCARE_SPOUSE_QUALIFIED_EXPENSES) = savedFacts(k, 27)
    grid(r, CARE_AT + HEALTHCARE_OTHER_EXPENSES) = savedFacts(k, 28)
    grid(r, CARE_AT + HEALTHCARE_LONG_TERM_CARE) = savedFacts(k, 29)
    grid(r, CARE_AT + HEALTHCARE_ELIGIBLE_MARKETPLACE_PREMIUMS) = savedFacts(k, 30)
    grid(r, CARE_AT + HEALTHCARE_ELIGIBLE_MARKETPLACE_BENCHMARK) = savedFacts(k, 31)
    grid(r, CARE_AT + HEALTHCARE_APPLICABLE_POVERTY_GUIDELINE) = savedFacts(k, 32)
    grid(r, CARE_AT + HEALTHCARE_PRIMARY_MEDICARE) = savedFacts(k, 33)
    grid(r, CARE_AT + HEALTHCARE_SPOUSE_MEDICARE) = savedFacts(k, 34)
    grid(r, CARE_AT + HEALTHCARE_HSA_QUALIFIED_BUDGET_PORTION) = savedFacts(k, 35)
    grid(r, CARE_AT + HEALTHCARE_HSA_QUALIFIED_LTC_PORTION) = savedFacts(k, 36)
    grid(r, PROJECTION_DEFERRAL_EXCESS_PRIMARY) = savedFacts(k, 37)
    grid(r, PROJECTION_DEFERRAL_EXCESS_SPOUSE) = savedFacts(k, 38)
    grid(r, PROJECTION_CONTRIBUTION_STATUS_PRIMARY) = savedFacts(k, 39)
    grid(r, PROJECTION_CONTRIBUTION_STATUS_SPOUSE) = savedFacts(k, 40)
    grid(r, PROJECTION_EMPLOYER_UNMADE_PRIMARY) = savedFacts(k, 41)
    grid(r, PROJECTION_EMPLOYER_UNMADE_SPOUSE) = savedFacts(k, 42)
    grid(r, PROJECTION_HSA_CONTRIBUTION_EXCESS) = savedFacts(k, 43)
    grid(r, PROJECTION_HSA_CONTRIBUTION_STATUS) = savedFacts(k, 44)
    grid(r, PROJECTION_BENEFIT_INDEX_PRIMARY) = savedFacts(k, 45)
    grid(r, PROJECTION_BENEFIT_INDEX_SPOUSE) = savedFacts(k, 46)
    grid(r, PROJECTION_BENEFIT_GROSS_PRIMARY) = savedFacts(k, 47)
    grid(r, PROJECTION_BENEFIT_GROSS_SPOUSE) = savedFacts(k, 48)
    grid(r, PROJECTION_BENEFIT_GROSS_TOTAL) = savedFacts(k, 49)
    grid(r, PROJECTION_BENEFIT_WITHHELD_PRIMARY) = savedFacts(k, 50)
    grid(r, PROJECTION_BENEFIT_WITHHELD_SPOUSE) = savedFacts(k, 51)
    grid(r, PROJECTION_BENEFIT_RECEIVED_PRIMARY) = savedFacts(k, 52)
    grid(r, PROJECTION_BENEFIT_RECEIVED_SPOUSE) = savedFacts(k, 53)
    grid(r, PROJECTION_BENEFIT_WITHHELD_TOTAL) = savedFacts(k, 54)
    grid(r, PROJECTION_BENEFIT_TIMING_STATUS_PRIMARY) = savedFacts(k, 55)
    grid(r, PROJECTION_BENEFIT_TIMING_STATUS_SPOUSE) = savedFacts(k, 56)
    grid(r, PROJECTION_ROTH_IRA_SAVINGS_FUNDED) = amounts(k, 1)
    grid(r, PROJECTION_HSA_REIMBURSEMENT_FOR_ELIGIBLE_HEALTHCARE) = amounts(k, 2)
    grid(r, PROJECTION_SEPP_72T_PAYMENT) = amounts(k, 3)
    grid(r, PROJECTION_RMD_REQUIRED) = amounts(k, 4)
    grid(r, PROJECTION_FORCED_DISTRIBUTIONS) = amounts(k, 5)
    grid(r, PROJECTION_ORDINARY_INCOME_HEADROOM) = amounts(k, 6)
    grid(r, PROJECTION_TAXABLE_WITHDRAWAL) = amounts(k, 7)
    grid(r, PROJECTION_TRADITIONAL_WITHDRAWAL) = amounts(k, 8)
    grid(r, PROJECTION_ACCESSIBLE_ROTH_AT_YEAR_START) = amounts(k, 9)
    grid(r, PROJECTION_ROTH_WITHDRAWAL) = amounts(k, 10)
    grid(r, PROJECTION_ESSENTIAL_FUNDING_SHORTFALL) = amounts(k, 11)
    grid(r, PROJECTION_ROTH_CONVERSION) = amounts(k, 12)
    grid(r, PROJECTION_TAXABLE_ACCOUNT_INTEREST) = amounts(k, 13)
    grid(r, PROJECTION_REALIZED_GAIN_OR_LOSS) = amounts(k, 14)
    grid(r, PROJECTION_QUALIFIED_DIVIDENDS) = amounts(k, 15)
    grid(r, PROJECTION_TAXABLE_SOCIAL_SECURITY) = amounts(k, 16)
    grid(r, PROJECTION_FEDERAL_AGI) = amounts(k, 17)
    grid(r, PROJECTION_FEDERAL_STANDARD_DEDUCTION) = amounts(k, 18)
    grid(r, PROJECTION_PAYROLL_TAX) = amounts(k, 19)
    grid(r, PROJECTION_STATE_PAYROLL_TAX) = amounts(k, 20)
    grid(r, PROJECTION_CURRENT_YEAR_TAX) = amounts(k, 21)
    grid(r, PROJECTION_IRMAA_SURCHARGE) = amounts(k, 22)
    grid(r, PROJECTION_GROSS_HEALTHCARE_BEFORE_MARKETPLACE_CREDIT) = amounts(k, 23)
    grid(r, PROJECTION_TAXABLE_SAVINGS_DEPOSITED) = amounts(k, 24)
    grid(r, PROJECTION_TAXABLE_BALANCE) = amounts(k, 25)
    grid(r, PROJECTION_TAXABLE_COST_BASIS) = amounts(k, 26)
    grid(r, PROJECTION_TRADITIONAL_BALANCE) = amounts(k, 27)
    grid(r, PROJECTION_ROTH_BALANCE) = amounts(k, 28)
    grid(r, PROJECTION_HSA_BALANCE) = amounts(k, 29)
    grid(r, PROJECTION_TOTAL_PORTFOLIO) = amounts(k, 30)
    grid(r, PROJECTION_AFTER_TAX_NET_WORTH) = amounts(k, 31)
    grid(r, PROJECTION_ACA_MAGI) = amounts(k, 32)
    grid(r, PROJECTION_PORTFOLIO_IN_TODAYS_DOLLARS) = amounts(k, 33)
    grid(r, PROJECTION_FEDERAL_CAPITAL_LOSS_CARRYFORWARD) = amounts(k, 34)
    grid(r, PROJECTION_CALIFORNIA_CAPITAL_LOSS_CARRYFORWARD) = amounts(k, 35)
    grid(r, PROJECTION_TAXABLE_BASIS_REMOVED) = amounts(k, 36)
    grid(r, PROJECTION_BASIS_ADDED_TO_RETAINED_INVESTMENTS) = amounts(k, 37)
    grid(r, FLOW_AT + CASH_FLOW_CASH_INCOME) = amounts(k, 38)
    grid(r, FLOW_AT + CASH_FLOW_REQUIRED_SPENDING) = amounts(k, 39)
    grid(r, FLOW_AT + CASH_FLOW_HSA_PAID) = amounts(k, 40)
    grid(r, FLOW_AT + CASH_FLOW_OPENING_TAX_PAYABLE) = amounts(k, 41)
    grid(r, FLOW_AT + CASH_FLOW_ROTH_TARGET) = amounts(k, 42)
    grid(r, FLOW_AT + CASH_FLOW_TAXABLE_AVAILABLE) = amounts(k, 43)
    grid(r, FLOW_AT + CASH_FLOW_TRADITIONAL_AVAILABLE) = amounts(k, 44)
    grid(r, FLOW_AT + CASH_FLOW_ROTH_AVAILABLE) = amounts(k, 45)
    grid(r, FLOW_AT + CASH_FLOW_CURRENT_TAX) = amounts(k, 46)
    grid(r, FLOW_AT + CASH_FLOW_TAX_PAID) = amounts(k, 47)
    grid(r, FLOW_AT + CASH_FLOW_ENDING_TAX_PAYABLE) = amounts(k, 48)
    grid(r, FLOW_AT + CASH_FLOW_SPENDING_PAID) = amounts(k, 49)
    grid(r, FLOW_AT + CASH_FLOW_UNPAID_SPENDING) = amounts(k, 50)
    grid(r, FLOW_AT + CASH_FLOW_ROTH_CONTRIBUTION) = amounts(k, 51)
    grid(r, FLOW_AT + CASH_FLOW_UNFUNDED_ROTH_TARGET) = amounts(k, 52)
    grid(r, FLOW_AT + CASH_FLOW_TAXABLE_DEPOSIT) = amounts(k, 53)
    grid(r, FLOW_AT + CASH_FLOW_ESSENTIAL_SHORTFALL) = amounts(k, 54)
    grid(r, FLOW_AT + CASH_FLOW_ELIGIBLE_ROTH_SAVINGS_CAP) = amounts(k, 55)
    grid(r, FLOW_AT + CASH_FLOW_CASH_BEFORE_PAYMENTS) = amounts(k, 56)
    grid(r, FLOW_AT + CASH_FLOW_CASH_INCOME_BEFORE_PREMIUM_CREDIT) = amounts(k, 57)
    grid(r, FLOW_AT + CASH_FLOW_ACA_PREMIUM_CREDIT) = amounts(k, 58)
    grid(r, FLOW_AT + CASH_FLOW_OPENING_UNPAID_SPENDING) = amounts(k, 59)
    grid(r, FLOW_AT + CASH_FLOW_PRIOR_SPENDING_REPAID) = amounts(k, 60)
    grid(r, FLOW_AT + CASH_FLOW_CURRENT_SPENDING_PAID) = amounts(k, 61)
    grid(r, FLOW_AT + CASH_FLOW_NEWLY_UNPAID_SPENDING) = amounts(k, 62)
    grid(r, FLOW_AT + CASH_FLOW_CUMULATIVE_NEWLY_UNPAID_SPENDING) = amounts(k, 63)
    grid(r, FLOW_AT + CASH_FLOW_SPENDING_OBLIGATION_RECONCILIATION) = amounts(k, 64)
    grid(r, CARE_AT + HEALTHCARE_MEDICARE_INCOME_SURCHARGE) = amounts(k, 65)
    grid(r, CARE_AT + HEALTHCARE_GROSS_HEALTHCARE_COST) = amounts(k, 66)
    grid(r, CARE_AT + HEALTHCARE_HSA_QUALIFIED_HEALTHCARE) = amounts(k, 67)
    grid(r, CARE_AT + HEALTHCARE_MARKETPLACE_TAX_CREDIT) = amounts(k, 68)
    grid(r, CARE_AT + HEALTHCARE_MARKETPLACE_HOUSEHOLD_MAGI) = amounts(k, 69)
    grid(r, CARE_AT + HEALTHCARE_HSA_REIMBURSEMENT) = amounts(k, 70)
    grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_ROTH_IRA_FIRST_YEAR) = amounts(k, 71)
    grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_ROTH_IRA_FIRST_YEAR) = amounts(k, 72)
    grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_ROTH_IRA_ACCESSIBLE) = amounts(k, 73)
    grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_ROTH_IRA_ACCESSIBLE) = amounts(k, 74)
    grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_WORKPLACE_ROTH_ACCESSIBLE) = amounts(k, 75)
    grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_WORKPLACE_ROTH_ACCESSIBLE) = amounts(k, 76)
    grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_ROTH_IRA_DRAW) = amounts(k, 77)
    grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_ROTH_IRA_DRAW) = amounts(k, 78)
    grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_WORKPLACE_ROTH_DRAW) = amounts(k, 79)
    grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_WORKPLACE_ROTH_DRAW) = amounts(k, 80)
    grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_SAVINGS) = amounts(k, 81)
    grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_SAVINGS) = amounts(k, 82)
    grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_CONVERSION) = amounts(k, 83)
    grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_CONVERSION) = amounts(k, 84)
    grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_BASIS_REMAINING) = amounts(k, 85)
    grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_BASIS_REMAINING) = amounts(k, 86)
    grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_CONVERSION_BASIS_REMAINING) = amounts(k, 87)
    grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_CONVERSION_BASIS_REMAINING) = amounts(k, 88)
    grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_SEASONED_BASIS_REMAINING) = amounts(k, 89)
    grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_SEASONED_BASIS_REMAINING) = amounts(k, 90)
    grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_ROTH_IRA_CLOSING) = amounts(k, 91)
    grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_ROTH_IRA_CLOSING) = amounts(k, 92)
    grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_WORKPLACE_ROTH_CLOSING) = amounts(k, 93)
    grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_WORKPLACE_ROTH_CLOSING) = amounts(k, 94)
    grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_SAVINGS_CAPACITY) = amounts(k, 95)
    grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_SAVINGS_CAPACITY) = amounts(k, 96)

    grid(r, FLOW_AT + CASH_FLOW_CASH_RESIDUAL) = grid(r, FLOW_AT + CASH_FLOW_CASH_BEFORE_PAYMENTS) - grid(r, FLOW_AT + _
            CASH_FLOW_TAX_PAID) - grid(r, FLOW_AT + CASH_FLOW_SPENDING_PAID) - grid(r, FLOW_AT + _
            CASH_FLOW_ROTH_CONTRIBUTION) - grid(r, FLOW_AT + CASH_FLOW_TAXABLE_DEPOSIT)
End Sub

' Fill the tax, payroll and state columns of one year.
' Rule: payroll and state-specific entries take precedence only when the posting actually supplied them.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.ledger_view:_year_rows
Private Sub AnnualAmounts(ByVal r As Long, ByVal k As Long, ByRef grid() As Double)
    Dim value As Double
    grid(r, PROJECTION_NON_SOCIAL_SECURITY_ORDINARY_INCOME) = EngineKernel_Extra(k, 1)
    grid(r, PROJECTION_PROVISIONAL_INCOME) = EngineKernel_Extra(k, 2)
    grid(r, PROJECTION_FEDERAL_ORDINARY_INCOME) = EngineKernel_Extra(k, 3)
    grid(r, PROJECTION_FEDERAL_ORDINARY_TAXABLE) = EngineKernel_Extra(k, 4)
    grid(r, PROJECTION_FEDERAL_ORDINARY_TAX) = EngineKernel_Extra(k, 5)
    grid(r, PROJECTION_FEDERAL_LTCG_TAX) = EngineKernel_Extra(k, 6)
    grid(r, PROJECTION_NIIT) = EngineKernel_Extra(k, 7)
    grid(r, PROJECTION_ADDITIONAL_FEDERAL_AMT) = EngineKernel_Extra(k, 8)
    grid(r, PROJECTION_STATE_TAXABLE_INCOME) = EngineKernel_Extra(k, 9)
    grid(r, PROJECTION_STATE_INCOME_TAX) = EngineKernel_Extra(k, 10)
    grid(r, PROJECTION_FEDERAL_CAPITAL_INCOME_IN_AGI) = EngineKernel_Extra(k, 11)
    grid(r, PROJECTION_CALIFORNIA_CAPITAL_INCOME_IN_AGI) = EngineKernel_Extra(k, 12)
    grid(r, PROJECTION_AMT_TAXABLE_AFTER_EXEMPTION) = EngineKernel_Extra(k, 13)
    grid(r, PROJECTION_AMT_INCOME_ELIGIBLE_FOR_GAIN_RATES) = EngineKernel_Extra(k, 14)
    grid(r, PROJECTION_TENTATIVE_MINIMUM_TAX) = EngineKernel_Extra(k, 15)
    grid(r, PROJECTION_STATE_ADJUSTED_GROSS_INCOME) = EngineKernel_Extra(k, 16)
    grid(r, PROJECTION_STATE_EXEMPTION_CREDIT) = EngineKernel_Extra(k, 17)
    If EngineKernel_Entry(k, 99, value) Then grid(r, PROJECTION_DEFERRALS_401K) = value
    If EngineKernel_Entry(k, 100, value) Then grid(r, PROJECTION_HSA_CONTRIBUTION) = value
    If EngineKernel_Entry(k, 101, value) Then grid(r, PROJECTION_EMPLOYER_MATCH) = value
    If EngineKernel_Entry(k, 102, value) Then grid(r, PROJECTION_STATE_TAXABLE_INCOME) = value
    If EngineKernel_Entry(k, 103, value) Then grid(r, PROJECTION_STATE_INCOME_TAX) = value
    If EngineKernel_Entry(k, 104, value) Then grid(r, PROJECTION_STATE_ADJUSTED_GROSS_INCOME) = value
    If EngineKernel_Entry(k, 105, value) Then grid(r, PROJECTION_STATE_EXEMPTION_CREDIT) = value

    If Not EngineKernel_Detail(k, FUNDING_DETAIL_STATUS, value) Then Err.Raise ENGINE_ERROR, "EngineLedger", _
            "Missing status."
    grid(r, FLOW_AT + CASH_FLOW_FUNDING_STATUS) = value
    grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_SEASONED_BASIS) = EngineKernel_Extra(k, 18)
    grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_SEASONED_BASIS) = EngineKernel_Extra(k, 19)
    grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_ROTH_IRA_OPENING) = grid(r - 1, ROTH_AT + ROTH_ACCESS_PRIMARY_ROTH_IRA_CLOSING)
    grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_ROTH_IRA_OPENING) = grid(r - 1, ROTH_AT + ROTH_ACCESS_SPOUSE_ROTH_IRA_CLOSING)
    grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_WORKPLACE_ROTH_OPENING) = grid(r - 1, ROTH_AT + _
            ROTH_ACCESS_PRIMARY_WORKPLACE_ROTH_CLOSING)
    grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_WORKPLACE_ROTH_OPENING) = grid(r - 1, ROTH_AT + _
            ROTH_ACCESS_SPOUSE_WORKPLACE_ROTH_CLOSING)
    grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_ELIGIBLE_OPENING_BASIS) = grid(r - 1, ROTH_AT + _
            ROTH_ACCESS_PRIMARY_BASIS_REMAINING)
    grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_ELIGIBLE_OPENING_BASIS) = grid(r - 1, ROTH_AT + ROTH_ACCESS_SPOUSE_BASIS_REMAINING)
    grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_CONVERSION_BASIS) = grid(r - 1, ROTH_AT + _
            ROTH_ACCESS_PRIMARY_CONVERSION_BASIS_REMAINING)
    grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_CONVERSION_BASIS) = grid(r - 1, ROTH_AT + _
            ROTH_ACCESS_SPOUSE_CONVERSION_BASIS_REMAINING)
    grid(r, ROTH_AT + ROTH_ACCESS_ROTH_NET_TRANSFER) = grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_SAVINGS) + grid(r, _
            ROTH_AT + ROTH_ACCESS_SPOUSE_SAVINGS) + grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_CONVERSION) + grid(r, _
            ROTH_AT + ROTH_ACCESS_SPOUSE_CONVERSION) - (grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_ROTH_IRA_DRAW) + grid(r, _
            ROTH_AT + ROTH_ACCESS_SPOUSE_ROTH_IRA_DRAW) + grid(r, ROTH_AT + ROTH_ACCESS_PRIMARY_WORKPLACE_ROTH_DRAW) + _
            grid(r, ROTH_AT + ROTH_ACCESS_SPOUSE_WORKPLACE_ROTH_DRAW))
    RothTotals r, grid
End Sub

' Fill the return and income ratio columns of one year.
' Rule: implied return is absent in the first year or without capital. Only a flat tape may suppress one ULP.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.ledger_view:implied_return
Private Sub InvestmentRow(ByVal r As Long, ByVal k As Long, ByRef grid() As Double, ByRef kinds() As Long)
    Dim capital As Double
    Dim flat As Boolean
    Dim j As Long
    Dim first As Long
    Dim working As Boolean
    Dim inflows As Double
    working = (grid(r, PROJECTION_PHASE) = CODE_PHASE_WORKING)
    If grid(r - 1, PROJECTION_TAXABLE_BALANCE) > 0 Then grid(r, PROJECTION_BASIS_PER_TAXABLE_DOLLAR) = grid(r - 1, _
            PROJECTION_TAXABLE_COST_BASIS) / grid(r - 1, PROJECTION_TAXABLE_BALANCE)
    If Not working Then grid(r, PROJECTION_MAGI_TO_FPL) = ReportRatio(grid(r, PROJECTION_ACA_MAGI), _
            InputValue(62), grid(r, PROJECTION_INFLATION_INDEX), True)
    inflows = grid(r, PROJECTION_DEFERRALS_401K) + grid(r, PROJECTION_HSA_CONTRIBUTION) + grid(r, _
            PROJECTION_EMPLOYER_MATCH) + grid(r, PROJECTION_ROTH_IRA_SAVINGS_FUNDED) + grid(r, _
            PROJECTION_TAXABLE_SAVINGS_DEPOSITED)
    grid(r, PROJECTION_NET_PORTFOLIO_CASH_FLOW) = inflows - (grid(r, PROJECTION_TAXABLE_WITHDRAWAL) + grid(r, _
            PROJECTION_TRADITIONAL_WITHDRAWAL)) - grid(r, PROJECTION_ROTH_WITHDRAWAL) - grid(r, _
            PROJECTION_HSA_REIMBURSEMENT_FOR_ELIGIBLE_HEALTHCARE)
    capital = grid(r - 1, PROJECTION_TOTAL_PORTFOLIO) + grid(r, PROJECTION_NET_PORTFOLIO_CASH_FLOW)
    If k = 1 Or capital = 0 Then
        kinds(r, PROJECTION_IMPLIED_PORTFOLIO_RETURN) = ENGINE_CELL_BLANK
    Else
        grid(r, PROJECTION_IMPLIED_PORTFOLIO_RETURN) = grid(r, PROJECTION_TOTAL_PORTFOLIO) / capital - 1
        flat = True
        For j = 20 To 23
            If EngineKernel_Extra(k, j) <> 0 Then flat = False
        Next j
        If flat And capital >= 1 And Abs(grid(r, PROJECTION_IMPLIED_PORTFOLIO_RETURN)) <= EngineMath_Ulp(1#) Then _
            grid(r, PROJECTION_IMPLIED_PORTFOLIO_RETURN) = 0
    End If
    grid(r, PROJECTION_PORTFOLIO_IN_HORIZON) = 1000000000000#
    If grid(r, PROJECTION_PRIMARY_AGE) <= InputValue(53) And Not working Then grid(r, _
            PROJECTION_PORTFOLIO_IN_HORIZON) = grid(r, PROJECTION_TOTAL_PORTFOLIO)
    grid(r, PROJECTION_SHORTFALL_IN_HORIZON) = grid(r, PROJECTION_ESSENTIAL_FUNDING_SHORTFALL)
    first = LEDGER_FIRST_ROW + CLng(PyMax(1, PyMin(k + 1, Fix(InputValue(45) - InputValue(8) + 1)))) - 1
    grid(r, PROJECTION_SOCIAL_SECURITY_PRICE_INDEX) = grid(first, PROJECTION_INFLATION_INDEX)
    For j = first + 1 To r
        grid(r, PROJECTION_SOCIAL_SECURITY_PRICE_INDEX) = PyMax(grid(r, PROJECTION_SOCIAL_SECURITY_PRICE_INDEX), _
            grid(j, PROJECTION_INFLATION_INDEX))
    Next j
    grid(r, FLOW_AT + CASH_FLOW_PORTFOLIO_FLOW_ERROR) = grid(r, PROJECTION_NET_PORTFOLIO_CASH_FLOW) - inflows + _
            (grid(r, PROJECTION_TAXABLE_WITHDRAWAL) + grid(r, PROJECTION_TRADITIONAL_WITHDRAWAL) + grid(r, _
            PROJECTION_ROTH_WITHDRAWAL) + grid(r, PROJECTION_HSA_REIMBURSEMENT_FOR_ELIGIBLE_HEALTHCARE))
End Sub

' Fill the cash flow columns of one year.
' Rule: preserve the audited left-to-right cash checks and the missing search width.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.ledger_view:_year_rows
Private Sub CashRow(ByVal r As Long, ByVal k As Long, ByRef grid() As Double, ByRef kinds() As Long)
    Dim expectedBasis As Double
    grid(r, FLOW_AT + CASH_FLOW_GROSS_DRAW_CAPACITY) = grid(r, FLOW_AT + CASH_FLOW_TAXABLE_AVAILABLE) + grid(r, _
            FLOW_AT + CASH_FLOW_TRADITIONAL_AVAILABLE) + grid(r, FLOW_AT + CASH_FLOW_ROTH_AVAILABLE)
    grid(r, FLOW_AT + CASH_FLOW_ELIGIBLE_ASSETS_BEFORE_DRAWS) = grid(r, FLOW_AT + CASH_FLOW_GROSS_DRAW_CAPACITY)
    grid(r, FLOW_AT + CASH_FLOW_NET_CASH_NEED_BEFORE_TAX) = grid(r, FLOW_AT + CASH_FLOW_REQUIRED_SPENDING) - grid(r, _
            FLOW_AT + CASH_FLOW_HSA_PAID) + grid(r, FLOW_AT + CASH_FLOW_OPENING_TAX_PAYABLE) - grid(r, FLOW_AT + _
            CASH_FLOW_CASH_INCOME)
    kinds(r, FLOW_AT + CASH_FLOW_DRAW_SEARCH_WIDTH) = ENGINE_CELL_BLANK
    grid(r, PROJECTION_CASH_NEED_BEFORE_CURRENT_TAX) = PyMax(0, grid(r, FLOW_AT + CASH_FLOW_NET_CASH_NEED_BEFORE_TAX))
    grid(r, FLOW_AT + CASH_FLOW_CASH_BALANCE_ERROR) = grid(r, FLOW_AT + CASH_FLOW_CASH_INCOME) + (grid(r, _
            PROJECTION_TAXABLE_WITHDRAWAL) + grid(r, PROJECTION_TRADITIONAL_WITHDRAWAL) + grid(r, _
            PROJECTION_ROTH_WITHDRAWAL)) - (grid(r, FLOW_AT + CASH_FLOW_TAX_PAID) + grid(r, FLOW_AT + _
            CASH_FLOW_SPENDING_PAID) + grid(r, FLOW_AT + CASH_FLOW_ROTH_CONTRIBUTION) + grid(r, FLOW_AT + _
            CASH_FLOW_TAXABLE_DEPOSIT))
    grid(r, FLOW_AT + CASH_FLOW_TAX_BALANCE_ERROR) = (grid(r, FLOW_AT + CASH_FLOW_OPENING_TAX_PAYABLE) + grid(r, _
            FLOW_AT + CASH_FLOW_CURRENT_TAX)) - (grid(r, FLOW_AT + CASH_FLOW_TAX_PAID) + grid(r, FLOW_AT + _
            CASH_FLOW_ENDING_TAX_PAYABLE))
    grid(r, FLOW_AT + CASH_FLOW_ROTH_BALANCE_ERROR) = grid(r, PROJECTION_ROTH_BALANCE) - (grid(r - 1, _
            PROJECTION_ROTH_BALANCE) + grid(r, ROTH_AT + ROTH_ACCESS_ROTH_NET_TRANSFER)) * (1 + EngineKernel_Extra(k, 22))
    grid(r, FLOW_AT + CASH_FLOW_ROTH_DRAW_OVER_ACCESS) = PyMax(0, grid(r, PROJECTION_ROTH_WITHDRAWAL) - grid(r, _
            ROTH_AT + ROTH_ACCESS_ROTH_ACCESSIBLE))
    grid(r, FLOW_AT + CASH_FLOW_ACA_CREDIT_RECONCILIATION) = grid(r, FLOW_AT + CASH_FLOW_ACA_PREMIUM_CREDIT) - grid(r, _
            CARE_AT + HEALTHCARE_MARKETPLACE_TAX_CREDIT)
    grid(r, FLOW_AT + CASH_FLOW_HSA_OVER_ELIGIBLE_COSTS) = PyMax(0, grid(r, _
            PROJECTION_HSA_REIMBURSEMENT_FOR_ELIGIBLE_HEALTHCARE) - grid(r, CARE_AT + HEALTHCARE_HSA_QUALIFIED_HEALTHCARE))
    If grid(r, PROJECTION_TAXABLE_BALANCE) > 0 Then expectedBasis = PyMax(0, grid(r - 1, _
            PROJECTION_TAXABLE_COST_BASIS) - grid(r, PROJECTION_TAXABLE_BASIS_REMOVED)) + grid(r, _
            PROJECTION_BASIS_ADDED_TO_RETAINED_INVESTMENTS)
    grid(r, FLOW_AT + CASH_FLOW_TAXABLE_BASIS_RECONCILIATION) = grid(r, PROJECTION_TAXABLE_COST_BASIS) - expectedBasis
    grid(r, FLOW_AT + CASH_FLOW_PAY_AFTER_PRE_TAX_SAVINGS) = grid(r, PROJECTION_GROSS_WAGES) - grid(r, _
            PROJECTION_DEFERRALS_401K) - grid(r, PROJECTION_HSA_CONTRIBUTION)
    grid(r, FLOW_AT + CASH_FLOW_SOCIAL_SECURITY) = grid(r, PROJECTION_SOCIAL_SECURITY)
    grid(r, FLOW_AT + CASH_FLOW_OTHER_SPENDABLE_INCOME) = grid(r, PROJECTION_OTHER_TAXABLE_INCOME) * InputValue(86)
    grid(r, FLOW_AT + CASH_FLOW_OUTSIDE_CASH_INTEREST) = grid(r, PROJECTION_TAX_EXEMPT_INTEREST) * InputValue(89)
End Sub

' Show the income and the filing status that the Medicare surcharge tests.
' Rule: use entered history in years one and two, then the filing status and MAGI from two posted years ago.
' Python: risk_engine.ledger_view:_irmaa_lookback
' Source: record:the-year-opening-in-vba, law:medicare.surcharge.lookback_years
Private Sub Lookback(ByVal r As Long, ByVal k As Long, ByRef grid() As Double, ByRef kinds() As Long)
    If grid(r, CARE_AT + HEALTHCARE_PRIMARY_MEDICARE) + grid(r, CARE_AT + HEALTHCARE_SPOUSE_MEDICARE) = 0 Then
        kinds(r, CARE_AT + HEALTHCARE_IRMAA_LOOKBACK_FILING_STATUS) = ENGINE_CELL_BLANK
        Exit Sub
    End If
    If k <= 2 Then
        grid(r, CARE_AT + HEALTHCARE_IRMAA_LOOKBACK_MAGI) = InputValue(121 + k)
        If EnginePlan_IsText(137 + k, "Single") Then
            grid(r, CARE_AT + HEALTHCARE_IRMAA_LOOKBACK_FILING_STATUS) = CODE_FILING_STATUS_SINGLE
        ElseIf EnginePlan_IsText(137 + k, "MFJ") Then
            grid(r, CARE_AT + HEALTHCARE_IRMAA_LOOKBACK_FILING_STATUS) = CODE_FILING_STATUS_MFJ
        ElseIf Not EnginePlan_Has(137 + k) Then
            kinds(r, CARE_AT + HEALTHCARE_IRMAA_LOOKBACK_FILING_STATUS) = ENGINE_CELL_BLANK
        Else
            Err.Raise ENGINE_ERROR, "EngineLedger", "Unknown lookback filing status."
        End If
    Else
        grid(r, CARE_AT + HEALTHCARE_IRMAA_LOOKBACK_MAGI) = grid(r - 2, PROJECTION_FEDERAL_AGI) + grid(r - 2, _
            PROJECTION_TAX_EXEMPT_INTEREST)
        grid(r, CARE_AT + HEALTHCARE_IRMAA_LOOKBACK_FILING_STATUS) = grid(r - 2, PROJECTION_FILING_STATUS)
    End If
    grid(r, CARE_AT + HEALTHCARE_IRMAA_PER_BENEFICIARY) = EnginePolicy_SurchargeAmount(k, EngineKernel_Extra(k, 25))
End Sub

' Show which return the Medicare surcharge tests, and its income.
' Rule: plan years 1 and 2 test a return a person entered (status 1) and later years the plan's own year two before (2). In a
' year when nobody has Medicare nothing is tested: the income is 0 and the status says so (3).
' Source: table:medicare_surcharge
' Python: risk_engine.ledger_view:_surcharge_return
Private Sub SurchargeReturn(ByVal r As Long, ByVal k As Long, ByRef grid() As Double)
    grid(r, PROJECTION_SURCHARGE_LOOKBACK_STATUS) = 3
    If EngineFacts.mFact(k, FACT_MEDICARE_COUNT) + EngineFacts.mFact(k, FACT_LEGACY_IRMAA_COUNT) = 0 Then Exit Sub
    grid(r, PROJECTION_SURCHARGE_MAGI_USED) = EngineKernel_Extra(k, 26)
    grid(r, PROJECTION_SURCHARGE_LOOKBACK_STATUS) = 2
    If k <= 2 Then grid(r, PROJECTION_SURCHARGE_LOOKBACK_STATUS) = 1
End Sub

' Show each person's tier of the Medicare surcharge.
' Rule: a covered person has the year's surcharge tier, and one who is not has 0. With costs by person their Medicare is on
' Healthcare. With yearly budgets everyone alive of 65 or more is covered in a year in which somebody pays.
' Source: table:medicare_surcharge
' Python: risk_engine.ledger_view:_surcharge_tiers
Private Sub SurchargeTiers(ByVal r As Long, ByVal k As Long, ByVal joint As Boolean, ByRef grid() As Double)
    Dim tier As Double
    tier = EngineKernel_Extra(k, 25)
    If InputValue(101) = 1 Then
        grid(r, PROJECTION_SURCHARGE_TIER_PRIMARY) = tier * grid(r, CARE_AT + HEALTHCARE_PRIMARY_MEDICARE)
        grid(r, PROJECTION_SURCHARGE_TIER_SPOUSE) = tier * grid(r, CARE_AT + HEALTHCARE_SPOUSE_MEDICARE)
    Else
        If grid(r, PROJECTION_PRIMARY_AGE) >= 65 Then grid(r, PROJECTION_SURCHARGE_TIER_PRIMARY) = tier
        If joint And grid(r, PROJECTION_SPOUSE_AGE) >= 65 Then grid(r, PROJECTION_SURCHARGE_TIER_SPOUSE) = tier
    End If
End Sub

' Show the year's deduction for people of 65 or over.
' Rule: each person of 65 or over has the year's amount less the rate on the adjusted gross income above the start for the
' filing status, and never less than 0. The figures are those the year was priced with.
' Source: table:senior_deduction
' Python: risk_engine.tax:SeniorDeduction.at
Private Sub SeniorDeduction(ByVal r As Long, ByVal k As Long, ByRef grid() As Double)
    Dim people As Double
    Dim amount As Double
    Dim rate As Double
    Dim start As Double
    Dim place As Long
    place = YEAR_POLICY_SENIOR_PHASEOUT_START_JOINT
    If grid(r, PROJECTION_FILING_STATUS) = CODE_FILING_STATUS_SINGLE Then place = YEAR_POLICY_SENIOR_PHASEOUT_START_SINGLE
    If Not (EngineKernel_Policy(k, YEAR_POLICY_SENIOR_DEDUCTION_QUALIFIED_COUNT, people) And _
            EngineKernel_Policy(k, YEAR_POLICY_SENIOR_DEDUCTION_PER_PERSON, amount) And _
            EngineKernel_Policy(k, YEAR_POLICY_SENIOR_PHASEOUT_RATE, rate) And EngineKernel_Policy(k, place, start)) Then
        Err.Raise ENGINE_ERROR, "EngineLedger", "Missing policy."
    End If
    grid(r, PROJECTION_SENIOR_DEDUCTION) = people * PyMax(0, amount - rate * PyMax(0, grid(r, PROJECTION_FEDERAL_AGI) - start))
End Sub

' Add up the premiums that the HSA may pay.
' Rule: with costs by person an HSA may pay COBRA premiums and, from its owner's 65, Medicare premiums. A survivor is the owner.
' Python: risk_engine.ledger_view:_qualified_premiums
' Source: record:the-year-opening-in-vba, law:hsa.medicare_premium_age
Private Sub QualifiedPremiums(ByVal r As Long, ByVal joint As Boolean, ByRef grid() As Double)
    Dim ownerAge As Double
    Dim parts As Double
    Dim total As Double
    Dim medical As Double
    If InputValue(101) <> 1 Or grid(r, PROJECTION_PHASE) = CODE_PHASE_WORKING Then Exit Sub
    ownerAge = grid(r, PROJECTION_PRIMARY_AGE)
    If InputValue(121) = 2 And joint Then ownerAge = grid(r, PROJECTION_SPOUSE_AGE)
    If grid(r, CARE_AT + HEALTHCARE_PRIMARY_COVERAGE) = CODE_COVERAGE_COBRA Then total = grid(r, CARE_AT + _
            HEALTHCARE_PRIMARY_PREMIUMS)
    If grid(r, CARE_AT + HEALTHCARE_SPOUSE_COVERAGE) = CODE_COVERAGE_COBRA Then total = total + grid(r, CARE_AT + _
            HEALTHCARE_SPOUSE_PREMIUMS)
    If ownerAge >= 65 Then
        parts = grid(r, CARE_AT + HEALTHCARE_PRIMARY_MEDICARE) * InputValue(108)
        If joint Then parts = parts + grid(r, CARE_AT + HEALTHCARE_SPOUSE_MEDICARE) * InputValue(109)
        medical = InputValue(14)
        If EnginePlan_Has(132) Then medical = InputValue(132)
        parts = parts * EngineFacts_Compound(1 + medical, grid(r, PROJECTION_PLAN_YEAR_NUMBER))
        total = total + (parts + grid(r, CARE_AT + HEALTHCARE_MEDICARE_INCOME_SURCHARGE))
    End If
    grid(r, CARE_AT + HEALTHCARE_QUALIFIED_INSURANCE_PREMIUMS) = total
End Sub

' Fill the healthcare columns and notices of one year.
' Rule: report coverage, credit eligibility and the first missing health input in the formula's priority order. Then, while
' the account holds money, the notice that a survivor has the HSA of the spouse who died, in both healthcare modes.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.ledger_view:_health_status
Private Sub HealthRow(ByVal r As Long, ByVal k As Long, ByRef grid() As Double, ByRef kinds() As Long)
    Dim joint As Boolean
    Dim missingQuote As Boolean
    Dim transferred As Boolean
    transferred = (grid(r, PROJECTION_HOUSEHOLD_PROFILE) = CODE_HOUSEHOLD_SURVIVOR And InputValue(121) = 2 And _
            grid(r - 1, PROJECTION_HSA_BALANCE) > 0)
    joint = (grid(r, PROJECTION_HOUSEHOLD_PROFILE) = CODE_HOUSEHOLD_JOINT)
    grid(r, CARE_AT + HEALTHCARE_NET_HEALTHCARE_COST) = PyMax(0, grid(r, CARE_AT + HEALTHCARE_GROSS_HEALTHCARE_COST) - _
            grid(r, CARE_AT + HEALTHCARE_MARKETPLACE_TAX_CREDIT))
    If grid(r, CARE_AT + HEALTHCARE_PRIMARY_COVERAGE) = CODE_COVERAGE_MARKETPLACE And InputValue(116) = 1 Then
        If grid(r, PROJECTION_PRIMARY_AGE) < 65 Or InputValue(102) = 4 Then grid(r, CARE_AT + _
            HEALTHCARE_PRIMARY_CREDIT_ELIGIBLE) = 1
    End If
    If joint And grid(r, CARE_AT + HEALTHCARE_SPOUSE_COVERAGE) = CODE_COVERAGE_MARKETPLACE And InputValue(117) = 1 Then
        If (grid(r, PROJECTION_SPOUSE_AGE) < 65 Or InputValue(103) = 4) And grid(r, _
            PROJECTION_SPOUSE_AGE) >= InputValue(72) Then grid(r, CARE_AT + HEALTHCARE_SPOUSE_CREDIT_ELIGIBLE) = 1
    End If
    Lookback r, k, grid, kinds
    SurchargeTiers r, k, joint, grid
    SurchargeReturn r, k, grid
    QualifiedPremiums r, joint, grid
    If grid(r, CARE_AT + HEALTHCARE_APPLICABLE_POVERTY_GUIDELINE) > 0 Then grid(r, CARE_AT + _
            HEALTHCARE_MARKETPLACE_MAGI_TO_FPL) = grid(r, CARE_AT + HEALTHCARE_MARKETPLACE_HOUSEHOLD_MAGI) / grid(r, _
            CARE_AT + HEALTHCARE_APPLICABLE_POVERTY_GUIDELINE)
    grid(r, CARE_AT + HEALTHCARE_HEALTHCARE_PAID_FROM_CASH) = PyMax(0, grid(r, CARE_AT + _
            HEALTHCARE_NET_HEALTHCARE_COST) - grid(r, CARE_AT + HEALTHCARE_HSA_REIMBURSEMENT))
    missingQuote = (grid(r, CARE_AT + HEALTHCARE_PRIMARY_COVERAGE) = CODE_COVERAGE_MARKETPLACE And grid(r, CARE_AT + _
            HEALTHCARE_PRIMARY_PREMIUMS) <= 0)
    If grid(r, CARE_AT + HEALTHCARE_SPOUSE_COVERAGE) = CODE_COVERAGE_MARKETPLACE And grid(r, CARE_AT + _
            HEALTHCARE_SPOUSE_PREMIUMS) <= 0 Then missingQuote = True
    If grid(r, CARE_AT + HEALTHCARE_PRIMARY_CREDIT_ELIGIBLE) + grid(r, CARE_AT + _
            HEALTHCARE_SPOUSE_CREDIT_ELIGIBLE) > 0 And grid(r, CARE_AT + _
            HEALTHCARE_ELIGIBLE_MARKETPLACE_BENCHMARK) <= 0 Then missingQuote = True
    If InputValue(101) = 0 And Not transferred Then
        grid(r, CARE_AT + HEALTHCARE_HEALTHCARE_STATUS) = 2
    ElseIf InputValue(101) = 0 Then
        grid(r, CARE_AT + HEALTHCARE_HEALTHCARE_STATUS) = 6
    ElseIf missingQuote Then
        grid(r, CARE_AT + HEALTHCARE_HEALTHCARE_STATUS) = 3
    ElseIf k <= 2 And grid(r, CARE_AT + HEALTHCARE_PRIMARY_MEDICARE) + grid(r, CARE_AT + _
            HEALTHCARE_SPOUSE_MEDICARE) > 0 And grid(r, CARE_AT + HEALTHCARE_IRMAA_LOOKBACK_MAGI) = -1 Then
        grid(r, CARE_AT + HEALTHCARE_HEALTHCARE_STATUS) = 4
    ElseIf (grid(r, CARE_AT + HEALTHCARE_PRIMARY_MEDICARE) = 1 And grid(r, CARE_AT + _
            HEALTHCARE_PRIMARY_PREMIUMS) <= 0) Or (grid(r, CARE_AT + HEALTHCARE_SPOUSE_MEDICARE) = 1 And grid(r, _
            CARE_AT + HEALTHCARE_SPOUSE_PREMIUMS) <= 0) Then
        grid(r, CARE_AT + HEALTHCARE_HEALTHCARE_STATUS) = 5
    ElseIf transferred Then
        grid(r, CARE_AT + HEALTHCARE_HEALTHCARE_STATUS) = 6
    Else
        grid(r, CARE_AT + HEALTHCARE_HEALTHCARE_STATUS) = 1
    End If
End Sub

' Fill the policy and funding columns of one year.
' Rule: policy and funding start one row before the annual balances. Conditional columns stay absent.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.ledger_view:written_view
Private Sub DecisionRows(ByVal r As Long, ByVal k As Long, ByRef grid() As Double, ByRef kinds() As Long)
    Dim j As Long
    Dim value As Double
    If k <= EngineKernel_Posted() Then
        For j = 1 To YEAR_POLICY_CA_CREDIT_THRESHOLD_BASE_YEAR
            If EngineKernel_Policy(k, j, value) Then
                grid(r, POLICY_AT + j) = value
                kinds(r, POLICY_AT + j) = ENGINE_CELL_NUMBER
            End If
        Next j
        For j = YEAR_POLICY_DEFERRAL_LIMIT To YEAR_POLICY_HSA_CATCH_UP_LIMIT
            If EngineKernel_Policy(k, j, value) Then
                grid(r, POLICY_AT + j) = value
                kinds(r, POLICY_AT + j) = ENGINE_CELL_NUMBER
            End If
        Next j
        For j = YEAR_POLICY_SURCHARGE_FLOOR_SINGLE_1 To YEAR_POLICY_SURCHARGE_BASE_YEAR
            If EngineKernel_Policy(k, j, value) Then
                grid(r, POLICY_AT + j) = value
                kinds(r, POLICY_AT + j) = ENGINE_CELL_NUMBER
            End If
        Next j
        If EngineKernel_Policy(k, YEAR_POLICY_CONTRIBUTION_LIMITS_BASE_YEAR, value) Then
            grid(r, POLICY_AT + YEAR_POLICY_CONTRIBUTION_LIMITS_BASE_YEAR) = value
            kinds(r, POLICY_AT + YEAR_POLICY_CONTRIBUTION_LIMITS_BASE_YEAR) = ENGINE_CELL_NUMBER
        End If
        For j = YEAR_POLICY_EARNINGS_TEST_EXEMPT_BELOW_FRA To YEAR_POLICY_EARNINGS_TEST_BASE_YEAR
            If EngineKernel_Policy(k, j, value) Then
                grid(r, POLICY_AT + j) = value
                kinds(r, POLICY_AT + j) = ENGINE_CELL_NUMBER
            End If
        Next j
        ' The divisor, then the five figures of the deduction for people aged 65 or over.
        For j = YEAR_POLICY_RMD_DIVISOR To YEAR_POLICY_SENIOR_DEDUCTION_QUALIFIED_COUNT
            If EngineKernel_Policy(k, j, value) Then
                grid(r, POLICY_AT + j) = value
                kinds(r, POLICY_AT + j) = ENGINE_CELL_NUMBER
            End If
        Next j
        kinds(r, POLICY_AT + YEAR_POLICY_STATE_KIND) = ENGINE_CELL_TEXT
    End If
    For j = 1 To FUNDING_DETAIL_REVIEW_DETAIL
        If EngineKernel_Detail(k, j, value) Then
            grid(r, DETAIL_AT + j) = value
            kinds(r, DETAIL_AT + j) = ENGINE_CELL_NUMBER
            If j = FUNDING_DETAIL_STATUS Or j = FUNDING_DETAIL_LEGAL_KIND Or j = FUNDING_DETAIL_SHORTFALL_REASON _
               Or j = FUNDING_DETAIL_REVIEW_RULE Or j = FUNDING_DETAIL_REVIEW_DETAIL Then
                kinds(r, DETAIL_AT + j) = ENGINE_CELL_TEXT
            End If
        End If
    Next j
End Sub

' Build every ledger row of the base plan.
' Rule: a review leaves balances through the last posted year and only the next decision row.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.ledger_view:written_view
Public Sub EngineLedger_Base(ByRef grid() As Double, ByRef kinds() As Long)
    Dim n As Long
    Dim k As Long
    Dim r As Long
    Dim selections() As Double
    Dim savedFacts() As Double
    Dim amounts() As Double
    Erase grid
    Erase kinds
    n = EngineKernel_Posted()
    If n > EngineFacts_YearTotal() Or EngineFacts_YearTotal() > LEDGER_LAST_ROW - LEDGER_FIRST_ROW Then
        Err.Raise ENGINE_ERROR, "EngineLedger", "Expected a complete projection."
    End If
    ReDim grid(LEDGER_FIRST_ROW To LEDGER_LAST_ROW, 1 To LEDGER_WIDTH)
    ReDim kinds(LEDGER_FIRST_ROW To LEDGER_LAST_ROW, 1 To LEDGER_WIDTH)
    EngineLedger_PathInputs n, savedFacts, amounts, selections
    RowKinds LEDGER_FIRST_ROW, kinds
    OpeningRow LEDGER_FIRST_ROW, grid
    SharedRow LEDGER_FIRST_ROW, grid
    For k = 1 To n
        r = LEDGER_FIRST_ROW + k
        RowKinds r, kinds
        PostedAmounts r, k, savedFacts, amounts, grid
        AnnualAmounts r, k, grid
        SeniorDeduction r, k, grid
        InvestmentRow r, k, grid, kinds
        HealthRow r, k, grid, kinds
        CashRow r, k, grid, kinds
        SharedRow r, grid
        If grid(r, PROJECTION_TOTAL_PORTFOLIO) >= grid(r, PROJECTION_FI_TARGET) Then grid(r, PROJECTION_FI_REACHED_FLAG) = 1
        DecisionRows r - 1, k, grid, kinds
    Next k
    If n < EngineFacts_YearTotal() Then DecisionRows LEDGER_FIRST_ROW + n, n + 1, grid, kinds
End Sub

' Copy out what the yearly audit of a path needs.
' Rule: copy only written years, and carry the exact selection flag including an unpaid sub-cent amount.
' Source: record:the-year-opening-in-vba
Public Sub EngineLedger_PathInputs(ByVal n As Long, ByRef savedFacts() As Double, ByRef amounts() As Double, _
                                  ByRef selections() As Double)
    Dim k As Long
    Dim j As Long
    Dim value As Double
    Erase savedFacts
    Erase amounts
    Erase selections
    If n <> EngineKernel_Posted() Then Err.Raise ENGINE_ERROR, "EngineLedger", "Wrong posted prefix."
    ReDim savedFacts(0 To n, 1 To 56)
    ReDim amounts(0 To n, 1 To 96)
    ReDim selections(0 To n, 1 To 2)
    For k = 1 To n
        For j = 1 To 56
            savedFacts(k, j) = EngineFacts.mSavedCells(k, j)
        Next j
        For j = 1 To 96
            If Not EngineKernel_Entry(k, j, value) Then Err.Raise ENGINE_ERROR, "EngineLedger", "Missing annual amount."
            amounts(k, j) = value
        Next j
        If Not EngineKernel_Detail(k, FUNDING_DETAIL_SHORT, value) Then
            Err.Raise ENGINE_ERROR, "EngineLedger", "Missing shortfall flag."
        End If
        selections(k, 1) = value
        ' The audit uses the published real cut converted back to nominal dollars.
        selections(k, 2) = EngineKernel_Extra(k, 24) * EngineFacts.mFact(k, FACT_CPI)
    Next k
End Sub

' Work out the 40 yearly audit figures of one path.
' Rule: path-local amounts only. No dependency on the previous path or any worksheet.
' Source: record:the-year-opening-in-vba
' Python: native_bootstrap:_funding_year
Public Sub EngineLedger_AuditPath(ByVal n As Long, ByRef savedFacts() As Double, ByRef amounts() As Double, _
                                 ByRef selections() As Double, ByRef outputRows() As Double, _
                                 Optional ByRef unreconciledYear As Long = 0)
    Dim grid() As Double
    Dim k As Long
    Dim r As Long
    Dim cent As Double
    Erase outputRows
    unreconciledYear = 0
    If n < 0 Or n > LEDGER_LAST_ROW - LEDGER_FIRST_ROW Then Err.Raise ENGINE_ERROR, "EngineLedger", "Invalid prefix."
    If UBound(savedFacts, 1) <> n Or UBound(amounts, 1) <> n Or UBound(selections, 1) <> n Then
        Err.Raise ENGINE_ERROR, "EngineLedger", "Unmatched audit inputs."
    End If
    ReDim outputRows(0 To n, 1 To 40)
    ReDim grid(1 To 1, 1 To POLICY_AT)
    r = 1
    cent = 1
    cent = cent / 100
    For k = 1 To n
        PostedAmounts r, k, savedFacts, amounts, grid
        If Abs(grid(r, FLOW_AT + CASH_FLOW_CASH_RESIDUAL)) > cent Or Abs(grid(r, FLOW_AT + _
            CASH_FLOW_SPENDING_OBLIGATION_RECONCILIATION)) > cent Then
            unreconciledYear = grid(r, PROJECTION_CALENDAR_YEAR)
            Err.Raise ENGINE_ERROR, "EngineLedger", "Unreconciled audit row."
        End If
        outputRows(k, 1) = grid(r, PROJECTION_CALENDAR_YEAR)
        outputRows(k, 2) = grid(r, PROJECTION_PRIMARY_AGE)
        outputRows(k, 3) = grid(r, PROJECTION_INFLATION_INDEX)
        outputRows(k, 4) = grid(r, FLOW_AT + CASH_FLOW_CASH_INCOME)
        outputRows(k, 5) = PyMin(grid(r, FLOW_AT + CASH_FLOW_CASH_INCOME), grid(r, FLOW_AT + CASH_FLOW_TAX_PAID) _
            + grid(r, FLOW_AT + CASH_FLOW_SPENDING_PAID))
        outputRows(k, 6) = grid(r, PROJECTION_SPENDING) - selections(k, 2)
        outputRows(k, 7) = grid(r, PROJECTION_ONE_OFF_EXPENSES)
        outputRows(k, 8) = grid(r, PROJECTION_GROSS_HEALTHCARE_BEFORE_MARKETPLACE_CREDIT)
        outputRows(k, 9) = grid(r, FLOW_AT + CASH_FLOW_REQUIRED_SPENDING)
        outputRows(k, 10) = grid(r, FLOW_AT + CASH_FLOW_OPENING_TAX_PAYABLE) + grid(r, FLOW_AT + CASH_FLOW_CURRENT_TAX)
        outputRows(k, 11) = grid(r, CARE_AT + HEALTHCARE_HSA_QUALIFIED_HEALTHCARE)
        outputRows(k, 12) = grid(r, FLOW_AT + CASH_FLOW_HSA_PAID)
        outputRows(k, 13) = grid(r, FLOW_AT + CASH_FLOW_TAX_PAID)
        outputRows(k, 14) = grid(r, FLOW_AT + CASH_FLOW_SPENDING_PAID)
        outputRows(k, 15) = grid(r, FLOW_AT + CASH_FLOW_TAXABLE_AVAILABLE)
        outputRows(k, 16) = grid(r, FLOW_AT + CASH_FLOW_TRADITIONAL_AVAILABLE)
        outputRows(k, 17) = grid(r, FLOW_AT + CASH_FLOW_ROTH_AVAILABLE)
        outputRows(k, 18) = grid(r, PROJECTION_TAXABLE_WITHDRAWAL)
        outputRows(k, 19) = grid(r, PROJECTION_TRADITIONAL_WITHDRAWAL)
        outputRows(k, 20) = grid(r, PROJECTION_ROTH_WITHDRAWAL)
        outputRows(k, 21) = grid(r, PROJECTION_ROTH_CONVERSION)
        outputRows(k, 22) = grid(r, PROJECTION_ROTH_IRA_SAVINGS_FUNDED)
        outputRows(k, 23) = grid(r, PROJECTION_TAXABLE_SAVINGS_DEPOSITED)
        outputRows(k, 24) = grid(r, PROJECTION_TAXABLE_BALANCE)
        outputRows(k, 25) = grid(r, PROJECTION_TRADITIONAL_BALANCE)
        outputRows(k, 26) = grid(r, PROJECTION_ROTH_BALANCE)
        outputRows(k, 27) = grid(r, PROJECTION_HSA_BALANCE)
        outputRows(k, 28) = grid(r, PROJECTION_TOTAL_PORTFOLIO)
        outputRows(k, 29) = grid(r, FLOW_AT + CASH_FLOW_ENDING_TAX_PAYABLE)
        outputRows(k, 30) = grid(r, FLOW_AT + CASH_FLOW_UNPAID_SPENDING)
        outputRows(k, 31) = grid(r, FLOW_AT + CASH_FLOW_NEWLY_UNPAID_SPENDING)
        outputRows(k, 32) = grid(r, FLOW_AT + CASH_FLOW_PRIOR_SPENDING_REPAID)
        outputRows(k, 33) = grid(r, FLOW_AT + CASH_FLOW_CUMULATIVE_NEWLY_UNPAID_SPENDING)
        outputRows(k, 34) = selections(k, 2)
        outputRows(k, 35) = grid(r, PROJECTION_SOCIAL_SECURITY)
        outputRows(k, 36) = grid(r, PROJECTION_GROSS_WAGES)
        outputRows(k, 37) = grid(r, FLOW_AT + CASH_FLOW_CASH_RESIDUAL)
        outputRows(k, 38) = grid(r, FLOW_AT + CASH_FLOW_CURRENT_TAX)
        outputRows(k, 39) = selections(k, 1)
        outputRows(k, 40) = grid(r, PROJECTION_ESSENTIAL_FUNDING_SHORTFALL) / grid(r, PROJECTION_INFLATION_INDEX)
    Next k
End Sub

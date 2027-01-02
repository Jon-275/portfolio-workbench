Attribute VB_Name = "EngineFacts"
Option Explicit

Private mPrepared As Boolean
Private mBasePrices As Boolean
' Public for the annual loop, which reads it with the module in front. Only this module writes it (port rule 25).
' EngineFacts_Reset erases it with mPrepared.
Public mSavedCells() As Double

' The facts of a plan: everything about a year that does not depend on its withdrawal, tax,
' balances or returns. Kernel code: it touches no sheet and no file. A port of
' tools/risk_engine/facts.py, procedure by procedure; each header names the function it ports.
'
' The facts are one Double grid, plan year by field, indexed by the constants of
' EngineFactFields: a whole number, a flag (0 or 1) and a code are whole values. The opening
' facts and the assumptions are one row each. Text is a code: household, filing status,
' phase and coverage. Arrays hold one path: the latest successful build, including any custom price path.
'
' Arithmetic follows the rules both engines share (docs/decisions/engine-architecture.md):
'   a price index is Compound(base, n): start at 1 and multiply by base n times, in order;
'   a total adds left to right from zero, as facts._total does;
'   Python's int() is EnginePlan_Whole (Fix), and a count is a Long only once proven whole;
'   max and min return the first argument on a tie (MaxOf, MinOf);
'   each expression keeps the order of its Python formula, including where a product is
'   divided (entered(38) * entered(40) / 12 and entered(38) * (entered(40) / 12) differ);
'   Python's "and" and "or" stop early, so an Inputs row is read only where Python reads it,
'   and a row Python never reads may be blank here as there.
'
' What is not ported: saved_rows (no fact), the portfolio returns of input_rows (rows 23
' and 24, which no fact reads) and scenario_inputs (the older-layout reader, which runs in Python).
' EngineFacts_PricePath supplies the end_age override for longevity stresses.
'
' Refused here and in Python with one reason each: an entered inflation rate or a rate of
' the Samples path that is not finite or not above -100%; a Samples path that is not one
' rate a plan year; an opening year before 2026; an account owner (Inputs row 97) that is
' not 1 or 2; an entered start age of required withdrawals (Inputs row 67) that is not a whole
' number from 72 to 120; and an entered coverage choice that is not a whole number from 0 to 4. One
' plus such a rate is positive. Each compounded price must also remain a normal Double.
'
' Refused in both, but worded differently: a blank, a text or a logical value where a number
' is read. Python names the Inputs row or the Tax_Tables cell; the kernel turns no number
' into text (port rule 16), so EnginePlan gives one reason for any row and one for any law
' cell. The same holds for a start age or a life-expectancy divisor of the law that makes no
' sense, for a contribution limit or its step, and for an exempt amount of the earnings test; the sheet reader names the cell before the kernel runs. Known difference: a direct Roth
' contribution cell that is blank is not refused here, where Python's table lookup stops with a
' KeyError.
'
' Confirmed payroll (the last section) ports tools/risk_engine/annual_payroll.py and the
' binding of AnnualModel._bind: a plan with a Payroll block must confirm every working year
' and no other, each receipt is checked as AnnualPay.from_quote checks it, with Python's
' reasons in Python's order, and a confirmed year has the PAY values of EngineFactFields.
' Amounts are whole cents below 10^15, so every sum of cents is exact and cents / 100 is the
' one correctly rounded division Python makes. A plan without the block has no confirmed
' payroll. An empty mapping (confirmed, for no year) has no block: Python refuses it for a
' plan with a working year, and here it cannot be told from no payroll.

Private Const BASE_YEAR As Long = 2026
Private Const FIRST_PUBLISHED_YEAR As Long = 2027
Private Const FIXED_POSTING_YEAR As Long = 2027
Private Const PROFILE_ROW As Long = 137
Private Const HISTORY_FIRST_STATUS_ROW As Long = 138
Private Const HISTORY_SECOND_STATUS_ROW As Long = 139
Private Const NEVER_ENROLLED As Long = 126
' With yearly healthcare budgets Medicare starts at this age (irmaa_history.MEDICARE_AGE).
Private Const MEDICARE_AGE As Long = 65
' The start age of required withdrawals: its Inputs row and range, and its rows on Tax_Tables (facts.START_AGE_COHORTS).
Private Const START_AGE_ROW As Long = 67
' The Social Security claim ages: their Inputs rows and range (input_order).
Private Const CLAIM_AGE_ROW As Long = 45
Private Const SPOUSE_CLAIM_AGE_ROW As Long = 147
' The yearly benefit of each person at that age, and the share of both together that a survivor receives.
Private Const BENEFIT_ROW As Long = 44
Private Const SPOUSE_BENEFIT_ROW As Long = 146
Private Const SURVIVOR_SHARE_ROW As Long = 55
' Which age each amount is for: the claim age, or full retirement age, where the plan applies the claim factor.
Private Const BASIS_ROW As Long = 148
Private Const SPOUSE_BASIS_ROW As Long = 149
Private Const AT_CLAIM_AGE As Long = 1
Private Const AT_FULL_RETIREMENT_AGE As Long = 2
' The claim factors, times 3,600, by claim age, and the full retirement age in months by birth year (facts.CLAIM_FACTOR_CELLS).
Private Const FIRST_FACTOR_ROW As Long = 476
Private Const FIRST_MONTHS_ROW As Long = 485
Private Const FIRST_BIRTH_YEAR As Long = 1957
Private Const LAST_BIRTH_YEAR As Long = 1960
Private Const FACTOR_REFUSAL As String = "The claim factors in Tax_Tables!B476:B484 must be numbers above 0, and the full " & _
    "retirement ages in Tax_Tables!B485:B488 at most 12 months below the last of them."
' The Social Security earnings test (42 USC 403(b) and (f)), for wages while a benefit claimed before full retirement age is paid:
' the birth months, the full retirement age of everyone it still reaches (20 CFR 404.409), the rows of the monthly exempt amounts
' of 2027 on Tax_Tables, for the years before that age and for the year of it, the step later ones are rounded to (42 USC
' 403(f)(8)(B)), and the dollars of excess wages for each dollar withheld, before that year and in it (403(f)(3)).
Private Const BIRTH_MONTH_ROW As Long = 150
Private Const SPOUSE_BIRTH_MONTH_ROW As Long = 151
Private Const MONTH_REFUSAL As String = _
    "Enter a birth month from 1 to 12 on Plan Inputs row 13. This run has wages in the year this person reaches 67, and they claim Social Security before it."
Private Const SPOUSE_MONTH_REFUSAL As String = _
    "Enter a birth month from 1 to 12 on Plan Inputs row 15. This run has wages in the year this person reaches 67, and they claim Social Security before it."
Private Const FULL_RETIREMENT_AGE As Long = 67
Private Const EXEMPT_BEFORE_ROW As Long = 498
Private Const EXEMPT_DURING_ROW As Long = 499
Public Const EXEMPT_BASE_YEAR As Long = 2027
Private Const EXEMPT_STEP As Double = 10
Private Const DOLLARS_BEFORE As Double = 2
Private Const DOLLARS_DURING As Double = 3
Private Const EXEMPT_REFUSAL As String = "An exempt amount of the earnings test on Tax_Tables must be a number above 0."
' The codes of how a person's benefit of a year stands, in the order the report writes them.
Private Const TIMING_NOT_CLAIMED As Long = 1
Private Const TIMING_PAID As Long = 2
Private Const TIMING_REDUCED As Long = 3
Private Const TIMING_WITHHELD As Long = 4
Private Const TIMING_ENDED As Long = 5
Private Const TIMING_NO_BENEFIT As Long = 6
Private Const YOUNGEST_CLAIM As Double = 62
Private Const OLDEST_CLAIM As Double = 70
Private Const YOUNGEST_START As Long = 72
Private Const OLDEST_START As Long = 120
Private Const FIRST_COHORT_ROW As Long = 521
Private Const UNSETTLED_COHORT_ROW As Long = 523
Private Const LAST_COHORT_ROW As Long = 524
Private Const START_STATUS_ROW As Long = 525
Private Const DIVISOR_72_ROW As Long = 535
' The yearly limits on saving, in their block on Tax_Tables: how many are in use, the row of each amount of 2027 and the
' row of the step its increases are rounded down to (facts.LIMIT_CELLS). They follow each other as in the facts grid. The
' first ones to STEPPED_TOTAL follow prices. The law does not index the last.
Private Const LIMIT_TOTAL As Long = 8
Private Const STEPPED_TOTAL As Long = 7
Private Const ADDITIONS_LIMIT As Long = 4
Private Const ROTH_THRESHOLD As Long = 5
Private Const HSA_SELF_ONLY_LIMIT As Long = 6
Private Const HSA_FAMILY_LIMIT As Long = 7
Private Const HSA_CATCH_UP_LIMIT As Long = 8
Public Const LIMITS_BASE_YEAR As Long = 2027
Private Const DEFERRAL_LIMIT_ROW As Long = 413
Private Const DEFERRAL_STEP_ROW As Long = 421
Private Const ADDITIONS_STEP_ROW As Long = 422
Private Const ROTH_STEP_ROW As Long = 423
Private Const HSA_STEP_ROW As Long = 424
Private Const CATCH_UP_AGE As Long = 50
Private Const LARGER_CATCH_UP_AGE As Long = 60
Private Const LARGER_CATCH_UP_END As Long = 64
Private Const HSA_CATCH_UP_AGE As Long = 55
Private Const LIMIT_REFUSAL As String = "A contribution limit and its step on Tax_Tables must be numbers above 0."
' The codes of how a person's saving stands to the limit, in the order the report writes them.
Private Const SAVING_NONE As Long = 1
Private Const SAVING_WITHIN As Long = 2
Private Const SAVING_ABOVE As Long = 3
Private Const SAVING_ROTH As Long = 4
' What is added to one of the three above when an estimate of last year's wages decided on it.
Private Const SAVING_ESTIMATED As Long = 3
' The codes of how a year's saving to the health savings account stands to its limit. The first three are those above.
Private Const HSA_COVERAGE_ASSUMED As Long = 2
Private Const HSA_AT_MEDICARE_AGE As Long = 6
Private Const HSA_AFTER_OWNER_DEATH As Long = 7
' The codes of the start age's basis, in the order the report writes them.
Private Const START_BASIS_LAW As Long = 1
Private Const START_BASIS_PROVISIONAL As Long = 2
Private Const START_BASIS_HYPOTHETICAL As Long = 3
Private Const COLUMN_A As Long = 1
Private Const COLUMN_B As Long = 2
Private Const COLUMN_C As Long = 3
Private Const COLUMN_D As Long = 4
Private Const COLUMN_H As Long = 8

' One plan year's cells, as facts._year_cells and facts._health name them by sheet and column.
Private Const P_STEP As Long = 1
Private Const P_YEAR As Long = 2
Private Const P_AGE As Long = 3
Private Const P_SPOUSE_AGE As Long = 4
Private Const P_PHASE As Long = 5
Private Const P_FILING As Long = 6
Private Const P_CPI As Long = 7
Private Const P_TAX_INDEX As Long = 8
Private Const P_WAGES As Long = 9
Private Const P_DEFERRAL As Long = 10
Private Const P_HSA As Long = 11
Private Const P_MATCH As Long = 12
Private Const P_SOCIAL_SECURITY As Long = 13
Private Const P_OTHER As Long = 14
Private Const P_EXEMPT As Long = 15
Private Const P_SPENDING As Long = 16
Private Const P_ONE_OFF As Long = 17
Private Const P_CARE As Long = 18
Private Const P_PRIMARY_WAGES As Long = 19
Private Const P_SPOUSE_WAGES As Long = 20
Private Const P_HOUSEHOLD As Long = 21
Private Const H_FIRST As Long = 22
Private Const H_SECOND As Long = 23
Private Const H_OWN As Long = 24
Private Const H_PARTNER As Long = 25
Private Const H_DENTAL As Long = 26
Private Const H_PARTNER_DENTAL As Long = 27
Private Const H_OUT_OF_POCKET As Long = 28
Private Const H_CARE As Long = 29
Private Const H_ACTUAL As Long = 30
Private Const H_BENCHMARK As Long = 31
Private Const H_GUIDELINE As Long = 32
Private Const H_PRIMARY_MEDICARE As Long = 33
Private Const H_SPOUSE_MEDICARE As Long = 34
Private Const H_QUALIFIED_BUDGET As Long = 35
Private Const H_QUALIFIED_CARE As Long = 36
Private Const P_EXCESS_PRIMARY As Long = 37
Private Const P_EXCESS_SPOUSE As Long = 38
Private Const P_SAVING_PRIMARY As Long = 39
Private Const P_SAVING_SPOUSE As Long = 40
Private Const P_UNMADE_PRIMARY As Long = 41
Private Const P_UNMADE_SPOUSE As Long = 42
Private Const P_EXCESS_HSA As Long = 43
Private Const P_SAVING_HSA As Long = 44
Private Const P_BENEFIT_INDEX_PRIMARY As Long = 45
Private Const P_BENEFIT_INDEX_SPOUSE As Long = 46
Private Const P_BENEFIT_PRIMARY As Long = 47
Private Const P_BENEFIT_SPOUSE As Long = 48
Private Const P_BENEFIT_TOTAL As Long = 49
Private Const P_WITHHELD_PRIMARY As Long = 50
Private Const P_WITHHELD_SPOUSE As Long = 51
Private Const P_RECEIVED_PRIMARY As Long = 52
Private Const P_RECEIVED_SPOUSE As Long = 53
Private Const P_WITHHELD_TOTAL As Long = 54
Private Const P_TIMING_PRIMARY As Long = 55
Private Const P_TIMING_SPOUSE As Long = 56
' The cells to here are kept for the report. The simple budget after them is not one of its columns.
Private Const SAVED_TOTAL As Long = 56
Private Const H_BUDGET As Long = 57

Private mYearTotal As Long
Private mYearOf() As Double
Private mAge() As Double
Private mSpouseAge() As Double
Private mHousehold() As Long
Private mPhase() As Long
Private mCpi() As Double
Private mTaxIndex() As Double
Private mPriorTaxIndex() As Double
Private mMedicalIndex() As Double
Private mBenefitIndex() As Double
' Each person's yearly benefit as entered, which age it is for, and the claim factor times 3,600, or 0 where none applies.
Private mQuoteAmount(1 To 2) As Double
Private mQuoteBasis(1 To 2) As Long
Private mQuoteNumerator(1 To 2) As Double
Private mClaimAge(1 To 2) As Double
Private mWageIndex() As Double
Private mDatingRate() As Double
Private mReturn(1 To 2, 1 To 4) As Double
Private mQualifiedYield(1 To 2) As Double
Private mInterestYield(1 To 2) As Double
Private mExemptYield(1 To 2) As Double
Private mOpening(1 To 22) As Double
Private mAssume(1 To 15) As Double
' Public for the annual loop, which reads it with the module in front. Only this module writes it (port rule 25).
' EngineFacts_Reset erases it with mPrepared.
Public mFact() As Double
Private mCell(1 To 57) As Double
Private mLimit() As Double
' The yearly exempt amounts of the earnings test by plan year: before the year of full retirement age, and in it.
Private mExempt() As Double
' What each person saves in the year whose cells were computed last, and what of the request is above the limit.
Private mSaved(1 To 2) As Double
Private mExcess(1 To 2) As Double
Private mMustBeRoth(1 To 2) As Boolean
Private mEstimated(1 To 2) As Boolean
' What the employer is asked to add for each person in that year but may not.
Private mUnmade(1 To 2) As Double
' What is saved to the health savings account in that year, what of the request stays in pay, why nothing may be saved (a code
' above, or 0) and whether the coverage is assumed.
Private mHsaSaved As Double
Private mHsaExcess As Double
Private mHsaStopped As Long
Private mHsaAssumed As Boolean
Private mStartAge As Double
Private mStartLaw As Double
Private mStartBasis As Double
Private mDivisor(72 To 120) As Double
Private mBudgetHeld As Boolean
Private mPayHeld() As Boolean
Private mPay() As Double
Private mIndexFailureYear As Long
Private mSmallestIndex As Double
Private mLargest As Double
Private mLargestReady As Boolean

' Stop with the engine's error number and a plain reason.
' In Python: the ValueError facts raises.
' Rule: a plan the facts cannot use stops the run with its reason, and no result changes.
' Source: record:run-states-and-invariants
Private Sub Refuse(ByVal reason As String)
    Err.Raise ENGINE_ERROR, "EngineFacts", reason
End Sub

' Port of Python's max(a, b): the first argument unless the second is strictly greater.
' Rule: on a tie the first argument is kept, as Python's max does.
' Source: record:vba-port-rules
Private Function MaxOf(ByVal a As Double, ByVal b As Double) As Double
    MaxOf = a
    If b > a Then MaxOf = b
End Function

' Port of Python's min(a, b): the first argument unless the second is strictly smaller.
' Rule: on a tie the first argument is kept, as Python's min does.
' Source: record:vba-port-rules
Private Function MinOf(ByVal a As Double, ByVal b As Double) As Double
    MinOf = a
    If b < a Then MinOf = b
End Function

' Twelve, the divisor of a monthly amount, built from a variable (port rule 10).
' In Python: the 12 of facts._year_cells.
' Rule: a divisor is built from a variable, because LibreOffice folds constant expressions.
' Source: record:vba-port-rules
Private Function MonthsInYear() As Double
    Dim months As Double
    months = 12
    MonthsInYear = months
End Function

' A truth value as Python's int() of it: 1 or 0.
' Rule: a truth value becomes a number by a test, so VBA's -1 for True never enters a sum.
' Source: record:vba-port-rules
Private Function OneIf(ByVal truth As Boolean) As Double
    OneIf = 0
    If truth Then OneIf = 1
End Function

' The largest finite double, built once from exact steps and kept; it makes no infinity, so
' Excel raises no overflow for it. In Python: sys.float_info.max, the bound of math.isfinite.
' Rule: the bound is built from exact steps, and no step produces infinity.
' Source: record:vba-port-rules
Private Function LargestNumber() As Double
    Dim k As Long
    Dim unit As Double
    If Not mLargestReady Then
        mLargest = 1
        For k = 1 To 1023
            mLargest = mLargest * 2
        Next k
        unit = 1
        For k = 1 To 52
            unit = unit / 2
        Next k
        mLargest = mLargest * (2 - unit)
        mLargestReady = True
    End If
    LargestNumber = mLargest
End Function

' True for a finite number: not infinity and not NaN. In Python: math.isfinite in facts._calendar.
' The test is two comparisons with the largest finite double. A NaN fails both comparisons.
' Rule: a number is tested before it is used, because no step may produce infinity.
' Source: record:vba-port-rules
Private Function IsFiniteNumber(ByVal x As Double) As Boolean
    Dim bound As Double
    bound = LargestNumber()
    IsFiniteNumber = (x >= -bound And x <= bound)
End Function

' Port of facts.compound: start at 1 and multiply by the factor n times, left to right; n < 0 is refused.
' Rule: a power is a repeated multiplication in the same order in both engines.
' Source: record:parity-contract, record:vba-port-rules
' Python: risk_engine.facts:compound
Public Function EngineFacts_Compound(ByVal factor As Double, ByVal n As Double) As Double
    Dim k As Long
    Dim times As Long
    Dim result As Double
    If n < 0 Then Refuse "A price index cannot be compounded a negative number of times."
    times = EnginePlan_Count(n)
    result = 1
    For k = 1 To times
        result = result * factor
    Next k
    EngineFacts_Compound = result
End Function

' Port of facts._phase: the code of a year's plan phase after the opening row.
' Rule: both engines put a year in the same phase: working, bridge, before Medicare or Medicare.
' Source: record:parity-contract
' Python: risk_engine.facts:_phase
Private Function Phase(ByVal age As Double, ByVal retirementAge As Double) As Long
    If age < retirementAge Then
        Phase = CODE_PHASE_WORKING
    ElseIf age < 60 Then
        Phase = CODE_PHASE_BRIDGE
    ElseIf age < 65 Then
        Phase = CODE_PHASE_PRE_MEDICARE
    Else
        Phase = CODE_PHASE_MEDICARE
    End If
End Function

' Whether an index can be used: at least the smallest normal double, and finite.
' Rule: normal binary64 indexes can be stored in Excel. Build the exact lower bound once.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.facts:_index
Private Function UsableIndex(ByVal value As Double) As Boolean
    Dim k As Long
    If mSmallestIndex = 0 Then
        mSmallestIndex = 1
        For k = 1 To 1022
            mSmallestIndex = mSmallestIndex * 0.5
        Next k
    End If
    If Not mLargestReady Then mLargest = LargestNumber()
    UsableIndex = (value >= mSmallestIndex And value <= mLargest)
End Function

' The year of the first index that cannot be used, or 0 when there is none.
' Rule: report an unrepresentable index before retiring a failed calendar, even before year one.
' Source: record:the-year-opening-in-vba
Public Function EngineFacts_IndexFailureYear() As Long
    EngineFacts_IndexFailureYear = mIndexFailureYear
End Function

' Return a claim age, or refuse it with the given reason.
' Rule: a Social Security claim age is a whole number from 62 to 70.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.facts:_claim_age
Private Function CheckedClaimAge(ByVal value As Double, ByVal reason As String) As Double
    If Not (value >= YOUNGEST_CLAIM And value <= OLDEST_CLAIM) Then Refuse reason
    If EnginePlan_Whole(value) <> value Then Refuse reason
    CheckedClaimAge = value
End Function

' Refuse a benefit amount or a survivor's share that is out of range.
' Rule: a yearly benefit is 0 or more and a survivor's share from 0 to 1. A Single plan reads no spouse row.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.facts:_check_benefits
Private Sub CheckBenefits(ByVal singleProfile As Boolean)
    If EnginePlan_Number(BENEFIT_ROW) < 0 Then Refuse "Inputs row 44 needs a yearly Social Security benefit of 0 or more."
    If singleProfile Then Exit Sub
    If EnginePlan_Number(SPOUSE_BENEFIT_ROW) < 0 Then Refuse "Inputs row 146 needs a yearly Social Security benefit of 0 or more."
    If Not (EnginePlan_Number(SURVIVOR_SHARE_ROW) >= 0 And EnginePlan_Number(SURVIVOR_SHARE_ROW) <= 1) Then
        Refuse "Inputs row 55 needs a survivor share of Social Security from 0 to 1."
    End If
End Sub

' The factor, times 3,600, of one birth year and claim age.
' Rule: the claim factor follows the birth year and the claim age. A figure of the block that cannot be used is refused.
' Source: table:social_security_claim_factors
' Python: risk_engine.facts:_claim_factor
Private Function ClaimFactor(ByVal birthYear As Double, ByVal claimAge As Double) As Double
    Dim numerators(62 To 70) As Double
    Dim months(FIRST_BIRTH_YEAR To LAST_BIRTH_YEAR) As Double
    Dim last As Double
    Dim own As Double
    Dim k As Long
    For k = 62 To 70
        numerators(k) = EnginePlan_Source(FIRST_FACTOR_ROW + k - 62, COLUMN_B)
    Next k
    For k = FIRST_BIRTH_YEAR To LAST_BIRTH_YEAR
        months(k) = EnginePlan_Source(FIRST_MONTHS_ROW + k - FIRST_BIRTH_YEAR, COLUMN_B)
    Next k
    last = months(LAST_BIRTH_YEAR)
    For k = 62 To 70
        If Not numerators(k) > 0 Then Refuse FACTOR_REFUSAL
    Next k
    For k = FIRST_BIRTH_YEAR To LAST_BIRTH_YEAR
        If Not (months(k) > 0 And last - months(k) >= 0 And last - months(k) <= 12) Then Refuse FACTOR_REFUSAL
    Next k
    own = EngineSocialSecurity_FullRetirementMonths(EnginePlan_Count(birthYear), months)
    ClaimFactor = EngineSocialSecurity_ClaimNumerator(EnginePlan_Count(claimAge), own, last, numerators)
End Function

' Read one person's yearly amount, its basis and the claim factor it needs.
' Rule: an amount needs its basis, and nothing is assumed for a blank. An amount at full retirement age is refused when the
' claim age is reached by the opening year, so a birth year that needs a factor is never before 1957, the first of the table.
' Source: table:social_security_claim_factors
' Python: risk_engine.facts:_quote
Private Sub QuoteBenefit(ByVal owner As Long, ByVal openingAge As Double, ByVal claimAge As Double)
    Dim amountRow As Long
    Dim basisRow As Long
    Dim basis As Double
    Dim unstated As Boolean
    Dim reason As String
    amountRow = BENEFIT_ROW
    basisRow = BASIS_ROW
    reason = "Inputs row 148 needs 1 or 2, for a benefit in row 44 at the claim age or at full retirement age."
    If owner = 2 Then
        amountRow = SPOUSE_BENEFIT_ROW
        basisRow = SPOUSE_BASIS_ROW
        reason = "Inputs row 149 needs 1 or 2, for a benefit in row 146 at the claim age or at full retirement age."
    End If
    mQuoteAmount(owner) = EnginePlan_Number(amountRow)
    mQuoteBasis(owner) = AT_CLAIM_AGE
    mQuoteNumerator(owner) = 0
    unstated = Not EnginePlan_Has(basisRow)
    If unstated And mQuoteAmount(owner) = 0 Then Exit Sub
    If Not unstated Then basis = EnginePlan_Number(basisRow)
    If Not (basis >= AT_CLAIM_AGE And basis <= AT_FULL_RETIREMENT_AGE) Then Refuse reason
    If EnginePlan_Whole(basis) <> basis Then Refuse reason
    If mQuoteAmount(owner) = 0 Or basis = AT_CLAIM_AGE Then Exit Sub
    If openingAge >= claimAge Then
        reason = "Inputs row 148 needs 1, and row 44 "
        If owner = 2 Then reason = "Inputs row 149 needs 1, and row 146 "
        Refuse reason & "the yearly amount before anything is withheld for wages, or the amount at the claim age if it is not claimed yet: " & _
            "the claim age is reached by the opening year."
    End If
    mQuoteBasis(owner) = AT_FULL_RETIREMENT_AGE
    mQuoteNumerator(owner) = ClaimFactor(mYearOf(0) - openingAge, claimAge)
End Sub

' The index of one person's benefit in a year.
' Rule: a benefit index is the highest price index from the person's claim year to now, or 0 while they have no benefit.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.facts:_benefit_index
Private Function BenefitIndex(ByVal before As Double, ByVal cpi As Double, ByVal started As Boolean) As Double
    BenefitIndex = 0
    If started Then BenefitIndex = MaxOf(before, cpi)
End Function

' Fill the year's two benefits before the earnings test, and their indexes.
' Rule: each person's own amount, times their own claim factor, on their own index. A survivor has the share of both amounts,
' each with its own factor, on the primary's index, and the spouse's benefit ends. This is before the earnings test.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.facts:_benefits
Private Sub BenefitCells(ByVal k As Long)
    mCell(P_BENEFIT_INDEX_PRIMARY) = mBenefitIndex(k, 1)
    mCell(P_BENEFIT_INDEX_SPOUSE) = mBenefitIndex(k, 2)
    mCell(P_BENEFIT_SPOUSE) = 0
    If mHousehold(k) = CODE_HOUSEHOLD_SURVIVOR Then
        mCell(P_BENEFIT_PRIMARY) = EngineSocialSecurity_SurvivorGross(EnginePlan_Number(SURVIVOR_SHARE_ROW), _
            EngineSocialSecurity_ClaimAmount(mQuoteAmount(1), mQuoteBasis(1), mQuoteNumerator(1)), _
            EngineSocialSecurity_ClaimAmount(mQuoteAmount(2), mQuoteBasis(2), mQuoteNumerator(2)), mBenefitIndex(k, 1))
        Exit Sub
    End If
    mCell(P_BENEFIT_PRIMARY) = EngineSocialSecurity_Gross(mQuoteAmount(1), mQuoteBasis(1), mQuoteNumerator(1), mBenefitIndex(k, 1))
    If mHousehold(k) = CODE_HOUSEHOLD_JOINT Then
        mCell(P_BENEFIT_SPOUSE) = EngineSocialSecurity_Gross(mQuoteAmount(2), mQuoteBasis(2), mQuoteNumerator(2), mBenefitIndex(k, 2))
    End If
End Sub

' Return one person's birth month, or refuse the plan when it is needed and missing.
' Rule: the earnings test needs the birth month in the year of full retirement age. Nothing is assumed for a blank.
' A longevity stress can reach that year when the plan as entered does not, so the message speaks of the run.
' Source: table:earnings_test_exempt
' Python: risk_engine.facts:_birth_month
Private Function MonthOfBirth(ByVal owner As Long) As Long
    Dim monthRow As Long
    Dim born As Double
    Dim reason As String
    monthRow = BIRTH_MONTH_ROW
    reason = MONTH_REFUSAL
    If owner = 2 Then
        monthRow = SPOUSE_BIRTH_MONTH_ROW
        reason = SPOUSE_MONTH_REFUSAL
    End If
    If Not EnginePlan_Has(monthRow) Then Refuse reason
    born = EnginePlan_Number(monthRow)
    If Not (born >= 1 And born <= 12) Then Refuse reason
    If EnginePlan_Whole(born) <> born Then Refuse reason
    MonthOfBirth = EnginePlan_Count(born)
End Function

' What the earnings test withholds from one person's benefit in a year.
' Rule: a person's own wages, before any saving, take from their own benefit. A survivor's benefit is the primary's. The birth
' month is looked at only in the year a person reaches full retirement age, and only when the test applies to them.
' Source: table:earnings_test_exempt
' Python: risk_engine.facts:_withheld
Private Function OwnerWithheld(ByVal owner As Long, ByVal k As Long, ByVal age As Double, ByVal benefit As Double, _
                               ByVal wages As Double) As Double
    Dim years As Long
    Dim claimedAt As Long
    Dim born As Long
    years = EnginePlan_Count(age)
    claimedAt = EnginePlan_Count(mClaimAge(owner))
    If Not EngineSocialSecurity_Tested(benefit, wages, years, claimedAt, FULL_RETIREMENT_AGE) Then Exit Function
    If years = FULL_RETIREMENT_AGE Then born = MonthOfBirth(owner)
    OwnerWithheld = EngineSocialSecurity_Withheld(benefit, wages, years, claimedAt, FULL_RETIREMENT_AGE, born, mExempt(k, 1), _
                                                  mExempt(k, 2), DOLLARS_BEFORE, DOLLARS_DURING)
End Function

' The code that says what happens to one person's benefit in a year.
' Rule: a benefit is paid, reduced or withheld in full from the claim on. A person with no amount has no benefit.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.facts:_timing
Private Function BenefitTiming(ByVal entitled As Double, ByVal claimed As Boolean, ByVal benefit As Double, _
                               ByVal withheld As Double) As Double
    If entitled = 0 Then
        BenefitTiming = TIMING_NO_BENEFIT
    ElseIf Not claimed Then
        BenefitTiming = TIMING_NOT_CLAIMED
    ElseIf withheld = 0 Then
        BenefitTiming = TIMING_PAID
    ElseIf withheld < benefit Then
        BenefitTiming = TIMING_REDUCED
    Else
        BenefitTiming = TIMING_WITHHELD
    End If
End Function

' Fill what is withheld and received of each benefit, the totals and the timing codes.
' Rule: the household receives each benefit less what the earnings test withholds from it. A spouse's own benefit ends when they die.
' Source: table:earnings_test_exempt
Private Sub ReceivedCells(ByVal k As Long, ByVal primaryWages As Double, ByVal spouseWages As Double)
    Dim entitled As Double
    mCell(P_WITHHELD_PRIMARY) = OwnerWithheld(1, k, mAge(k), mCell(P_BENEFIT_PRIMARY), primaryWages)
    mCell(P_WITHHELD_SPOUSE) = OwnerWithheld(2, k, mSpouseAge(k), mCell(P_BENEFIT_SPOUSE), spouseWages)
    mCell(P_RECEIVED_PRIMARY) = EngineSocialSecurity_Received(mCell(P_BENEFIT_PRIMARY), mCell(P_WITHHELD_PRIMARY))
    mCell(P_RECEIVED_SPOUSE) = EngineSocialSecurity_Received(mCell(P_BENEFIT_SPOUSE), mCell(P_WITHHELD_SPOUSE))
    mCell(P_SOCIAL_SECURITY) = mCell(P_RECEIVED_PRIMARY) + mCell(P_RECEIVED_SPOUSE)
    mCell(P_BENEFIT_TOTAL) = mCell(P_BENEFIT_PRIMARY) + mCell(P_BENEFIT_SPOUSE)
    mCell(P_WITHHELD_TOTAL) = mCell(P_WITHHELD_PRIMARY) + mCell(P_WITHHELD_SPOUSE)
    entitled = mQuoteAmount(1)
    mCell(P_TIMING_SPOUSE) = BenefitTiming(mQuoteAmount(2), mBenefitIndex(k, 2) > 0, mCell(P_BENEFIT_SPOUSE), mCell(P_WITHHELD_SPOUSE))
    If mHousehold(k) = CODE_HOUSEHOLD_SURVIVOR Then
        entitled = EnginePlan_Number(SURVIVOR_SHARE_ROW) * (mQuoteAmount(1) + mQuoteAmount(2))
        If mQuoteAmount(2) <> 0 Then mCell(P_TIMING_SPOUSE) = TIMING_ENDED
    End If
    mCell(P_TIMING_PRIMARY) = BenefitTiming(entitled, mBenefitIndex(k, 1) > 0, mCell(P_BENEFIT_PRIMARY), mCell(P_WITHHELD_PRIMARY))
End Sub

' Port of facts._calendar: every plan row's calendar and price indexes, the opening row first.
' On the entered rate every plan year has that rate; on the Samples path each has its own.
' Rule: the base plan uses the entered inflation rate for every year; a path brings its own.
' Source: doc:docs/model-methods.md#market-returns-and-inflation
' Python: risk_engine.facts:_calendar
Private Sub Calendar(ByVal onSamples As Boolean, ByVal customPath As Boolean, ByVal lastAge As Double, _
                     ByRef prices() As Double)
    Dim openingAge As Double
    Dim endingAge As Double
    Dim openingYear As Double
    Dim years As Double
    Dim baseRate As Double
    Dim medical As Double
    Dim singleProfile As Boolean
    Dim constant As Boolean
    Dim rateTotal As Long
    Dim rates() As Double
    Dim openingIndex As Double
    Dim indexYear As Double
    Dim issue As String
    Dim firstClaim As Double
    Dim spouseClaim As Double
    Dim datingRate As Double
    Dim cpi As Double
    Dim medicalIndex As Double
    Dim medicalRate As Double
    Dim rate As Double
    Dim stepAt As Long
    Dim k As Long
    openingAge = EnginePlan_Number(8)
    If customPath Then
        endingAge = lastAge
    Else
        endingAge = EnginePlan_Number(53)
    End If
    If openingAge < 0 Or openingAge > 125 Or endingAge < 0 Or endingAge > 125 Then
        Refuse "Projection ages must be whole numbers from 0 to 125."
    End If
    If EnginePlan_Whole(openingAge) <> openingAge Or EnginePlan_Whole(endingAge) <> endingAge Then
        Refuse "Projection ages must be whole numbers from 0 to 125."
    End If
    years = endingAge - openingAge
    If EnginePlan_Has(130) Then
        openingYear = EnginePlan_Whole(EnginePlan_Number(130))
    Else
        openingYear = BASE_YEAR
    End If
    baseRate = EnginePlan_Number(14)
    If Not IsFiniteNumber(baseRate) Then Refuse "The entered inflation rate must be finite and greater than -100%."
    If baseRate <= -1 Then Refuse "The entered inflation rate must be finite and greater than -100%."
    If EnginePlan_Has(132) Then
        medical = EnginePlan_Number(132)
    Else
        medical = baseRate
    End If
    singleProfile = EnginePlan_IsText(PROFILE_ROW, "Single")
    firstClaim = CheckedClaimAge(EnginePlan_Number(CLAIM_AGE_ROW), "Inputs row 45 needs a whole Social Security claim age from 62 to 70.")
    If Not singleProfile Then
        spouseClaim = CheckedClaimAge(EnginePlan_Number(SPOUSE_CLAIM_AGE_ROW), "Inputs row 147 needs a whole Social Security claim age from 62 to 70.")
    End If
    CheckBenefits singleProfile
    If customPath Then
        If years < 1 Then Refuse "The last age must be later than the opening age."
        If LBound(prices) <> 1 Then Refuse "Market prices must start at the first plan year."
        rateTotal = UBound(prices)
    ElseIf onSamples Then
        rateTotal = EnginePlan_SampleTotal()
    ElseIf years > 0 Then
        rateTotal = EnginePlan_Count(years)
    Else
        rateTotal = 0
    End If
    If rateTotal <> years Then Refuse "The inflation path must give one rate for each plan year."
    ReDim rates(0 To rateTotal)
    constant = True
    For k = 1 To rateTotal
        If customPath Then
            rates(k) = prices(k)
        ElseIf onSamples Then
            rates(k) = EnginePlan_Sample(k)
        Else
            rates(k) = baseRate
        End If
        If Not IsFiniteNumber(rates(k)) Then Refuse "Each inflation rate must be finite and greater than -100%."
        If rates(k) <= -1 Then Refuse "Each inflation rate must be finite and greater than -100%."
        If rates(k) <> rates(1) Then constant = False
    Next k
    If openingYear < BASE_YEAR Then Refuse "A price index cannot be compounded a negative number of times."
    indexYear = openingYear
    issue = "The opening tax index cannot be represented."
    On Error GoTo InvalidIndex
    openingIndex = EngineFacts_Compound(1 + baseRate, openingYear - BASE_YEAR)
    If Not UsableIndex(openingIndex) Then GoTo InvalidIndex
    On Error GoTo 0
    mYearTotal = rateTotal
    ReDim mYearOf(0 To rateTotal)
    ReDim mAge(0 To rateTotal)
    ReDim mSpouseAge(0 To rateTotal)
    ReDim mHousehold(0 To rateTotal)
    ReDim mPhase(0 To rateTotal)
    ReDim mCpi(0 To rateTotal)
    ReDim mTaxIndex(0 To rateTotal)
    ReDim mPriorTaxIndex(0 To rateTotal)
    ReDim mMedicalIndex(0 To rateTotal)
    ReDim mBenefitIndex(0 To rateTotal, 1 To 2)
    ReDim mWageIndex(0 To rateTotal)
    ReDim mDatingRate(0 To rateTotal)
    mYearOf(0) = openingYear
    mAge(0) = openingAge
    If singleProfile Then
        mSpouseAge(0) = 0
        mHousehold(0) = CODE_HOUSEHOLD_SINGLE
    Else
        mSpouseAge(0) = EnginePlan_Whole(EnginePlan_Number(9))
        mHousehold(0) = CODE_HOUSEHOLD_JOINT
    End If
    mClaimAge(1) = firstClaim
    mClaimAge(2) = spouseClaim
    mQuoteAmount(2) = 0
    QuoteBenefit 1, mAge(0), firstClaim
    If Not singleProfile Then QuoteBenefit 2, mSpouseAge(0), spouseClaim
    mPhase(0) = CODE_PHASE_START
    mCpi(0) = 1
    mTaxIndex(0) = openingIndex
    mPriorTaxIndex(0) = openingIndex
    mMedicalIndex(0) = 1
    ' A benefit in payment at the opening rises from the opening prices.
    If mAge(0) >= firstClaim Then mBenefitIndex(0, 1) = 1
    If Not singleProfile And mSpouseAge(0) >= spouseClaim Then mBenefitIndex(0, 2) = 1
    mWageIndex(0) = 1
    mDatingRate(0) = baseRate
    datingRate = baseRate
    If rateTotal > 0 Then
        If openingYear = BASE_YEAR Then datingRate = rates(1)
    End If
    cpi = 1
    medicalIndex = 1
    For stepAt = 1 To rateTotal
        rate = rates(stepAt)
        mAge(stepAt) = openingAge + stepAt
        mYearOf(stepAt) = openingYear + stepAt
        indexYear = mYearOf(stepAt)
        issue = "The CPI cannot be represented."
        On Error GoTo InvalidIndex
        If constant Then
            cpi = EngineFacts_Compound(1 + rate, stepAt)
        Else
            cpi = cpi * (1 + rate)
        End If
        If Not UsableIndex(cpi) Then GoTo InvalidIndex
        issue = "The medical price factor cannot be represented."
        If rate = baseRate Then
            medicalRate = medical
        Else
            medicalRate = (1 + medical) * (1 + rate) / (1 + baseRate) - 1
        End If
        If Not UsableIndex(1 + medicalRate) Then GoTo InvalidIndex
        issue = "The medical index cannot be represented."
        If constant Then
            medicalIndex = EngineFacts_Compound(1 + medicalRate, stepAt)
        Else
            medicalIndex = medicalIndex * (1 + medicalRate)
        End If
        If Not UsableIndex(medicalIndex) Then GoTo InvalidIndex
        issue = "The tax index cannot be represented."
        If constant And rate = baseRate Then
            mTaxIndex(stepAt) = EngineFacts_Compound(1 + baseRate, indexYear - BASE_YEAR)
        Else
            mTaxIndex(stepAt) = cpi * openingIndex
        End If
        If Not UsableIndex(mTaxIndex(stepAt)) Then GoTo InvalidIndex
        On Error GoTo 0
        If singleProfile Then
            mHousehold(stepAt) = CODE_HOUSEHOLD_SINGLE
            mSpouseAge(stepAt) = 0
        Else
            If mAge(stepAt) > EnginePlan_Number(54) Then
                mHousehold(stepAt) = CODE_HOUSEHOLD_SURVIVOR
            Else
                mHousehold(stepAt) = CODE_HOUSEHOLD_JOINT
            End If
            mSpouseAge(stepAt) = EnginePlan_Whole(EnginePlan_Number(9)) + stepAt
        End If
        mPhase(stepAt) = Phase(mAge(stepAt), EnginePlan_Number(10))
        mCpi(stepAt) = cpi
        mPriorTaxIndex(stepAt) = mTaxIndex(stepAt - 1)
        mMedicalIndex(stepAt) = medicalIndex
        mBenefitIndex(stepAt, 1) = BenefitIndex(mBenefitIndex(stepAt - 1, 1), cpi, mAge(stepAt) >= firstClaim)
        mBenefitIndex(stepAt, 2) = BenefitIndex(mBenefitIndex(stepAt - 1, 2), cpi, _
            mHousehold(stepAt) = CODE_HOUSEHOLD_JOINT And mSpouseAge(stepAt) >= spouseClaim)
        mWageIndex(stepAt) = 1
        If EnginePlan_Rule(RULE_REAL_WAGE_GROWTH) Then
            issue = "The wage index cannot be represented."
            On Error GoTo InvalidIndex
            mWageIndex(stepAt) = EngineFacts_Compound(1 + baseRate, stepAt)
            If Not UsableIndex(mWageIndex(stepAt)) Then GoTo InvalidIndex
            On Error GoTo 0
        End If
        mDatingRate(stepAt) = datingRate
    Next stepAt
    Exit Sub
InvalidIndex:
    On Error GoTo 0
    mIndexFailureYear = EnginePlan_Count(indexYear)
    Refuse issue
End Sub

' Port of facts._sum_product: add the products in sheet order from zero, as SUMPRODUCT does.
' Rule: the products are added from left to right, starting at 0, in both engines.
' Source: record:parity-contract, record:vba-port-rules
' Python: risk_engine.facts:_sum_product
Private Function SumProduct(ByVal weightRow As Long, ByVal amountRow As Long) As Double
    Dim c As Long
    Dim total As Double
    total = 0
    For c = 1 To EnginePlan_AssetTotal()
        total = total + EnginePlan_Mix(weightRow, c) * EnginePlan_Mix(amountRow, c)
    Next c
    SumProduct = total
End Function

' The taxable account's yield of Treasury interest: the interest yield over the marked assets alone.
' Rule: an asset that is not marked adds zero, so with every asset marked this is the interest yield.
' Source: doc:docs/model-methods.md#treasury-interest-and-state-tax
' Python: risk_engine.facts:state_exempt_yields
Private Function ExemptYield(ByVal weightRow As Long) As Double
    Dim c As Long
    Dim rate As Double
    Dim total As Double
    For c = 1 To EnginePlan_AssetTotal()
        rate = 0
        If EnginePlan_Mix(MIX_ROW_STATE_EXEMPT, c) <> 0 Then rate = EnginePlan_Mix(MIX_ROW_ORDINARY_YIELDS, c)
        total = total + EnginePlan_Mix(weightRow, c) * rate
    Next c
    ExemptYield = total
End Function

' Port of facts.input_rows: the account returns after the fee and the brokerage yields of
' each phase. The Mix block holds four working rows and then four retired rows, after the
' correlation rows; the first row of each phase is the taxable account.
' Rule: an account earns by the investment profile of the year's phase, working or retired.
' Source: doc:docs/model-methods.md#investment-mix-and-account-values
' Python: risk_engine.facts:input_rows
Private Sub InputRows()
    Dim fee As Double
    Dim phaseAt As Long
    Dim account As Long
    Dim weightRow As Long
    fee = 0
    If EnginePlan_Has(131) Then fee = EnginePlan_Number(131)
    weightRow = MIX_ROW_CORRELATION + EnginePlan_AssetTotal()
    For phaseAt = 1 To 2
        For account = 1 To MIX_ACCOUNT_TOTAL
            mReturn(phaseAt, account) = (1 + SumProduct(weightRow + account - 1, MIX_ROW_MEANS)) * (1 - fee) - 1
        Next account
        mQualifiedYield(phaseAt) = SumProduct(weightRow, MIX_ROW_QUALIFIED_YIELDS)
        mInterestYield(phaseAt) = SumProduct(weightRow, MIX_ROW_ORDINARY_YIELDS)
        mExemptYield(phaseAt) = ExemptYield(weightRow)
        weightRow = weightRow + MIX_ACCOUNT_TOTAL
    Next phaseAt
End Sub

' Port of facts._opening_cells and facts._opening_facts: the balances and carried amounts at
' the start of the first plan year.
' Rule: the household starts from the plan's opening facts, before any year is posted.
' Source: record:the-year-opening-in-vba
Private Sub OpeningPosition()
    Dim singleProfile As Boolean
    Dim share As Double
    Dim balance As Double
    Dim basis As Double
    Dim kind As Double
    Dim ira As Double
    Dim plan As Double
    Dim regular As Double
    singleProfile = (mHousehold(0) = CODE_HOUSEHOLD_SINGLE)
    share = 1
    If Not singleProfile Then share = EnginePlan_Number(90)
    balance = EnginePlan_Number(27)
    basis = EnginePlan_Number(30)
    kind = EnginePlan_Number(28)
    ira = 0
    plan = 0
    regular = 0
    If kind = 1 Then ira = balance
    If kind = 2 Then plan = balance
    If kind = 1 Then regular = basis
    mOpening(OPENING_YEAR) = mYearOf(0)
    mOpening(OPENING_TAXABLE) = EnginePlan_Number(25)
    mOpening(OPENING_BASIS) = EnginePlan_Number(51)
    mOpening(OPENING_TRADITIONAL) = EnginePlan_Number(26)
    mOpening(OPENING_HSA) = EnginePlan_Number(31)
    mOpening(OPENING_FEDERAL_LOSS) = EnginePlan_Number(127)
    mOpening(OPENING_STATE_LOSS) = EnginePlan_Number(128)
    mOpening(OPENING_FIRST_IRA_YEAR_PRIMARY) = EnginePlan_Whole(EnginePlan_Number(29))
    mOpening(OPENING_FIRST_IRA_YEAR_SPOUSE) = 0
    If Not singleProfile Then mOpening(OPENING_FIRST_IRA_YEAR_SPOUSE) = EnginePlan_Whole(EnginePlan_Number(92))
    mOpening(OPENING_REGULAR_PRIMARY) = regular * share
    mOpening(OPENING_REGULAR_SPOUSE) = regular * (1 - share)
    mOpening(OPENING_ROTH_IRA_PRIMARY) = ira * share
    mOpening(OPENING_ROTH_IRA_SPOUSE) = ira * (1 - share)
    mOpening(OPENING_ROTH_PLAN_PRIMARY) = plan * share
    mOpening(OPENING_ROTH_PLAN_SPOUSE) = plan * (1 - share)
    mOpening(OPENING_CONVERSIONS_PRIMARY) = 0
    mOpening(OPENING_CONVERSIONS_SPOUSE) = 0
    mOpening(OPENING_SEASONED_PRIMARY) = 0
    mOpening(OPENING_SEASONED_SPOUSE) = 0
    mOpening(OPENING_IRMAA_LOOKBACK_PRIOR_YEAR) = EnginePlan_Number(122)
    mOpening(OPENING_IRMAA_LOOKBACK_OPENING_YEAR) = EnginePlan_Number(123)
    mOpening(OPENING_TAX_PAYABLE) = 0
End Sub

' Port of facts.assumptions, with the plan length plan_facts gives it: the count of plan years.
' Rule: working and retired years each have the returns and yields of their own investment profile.
' Source: doc:docs/model-methods.md#investment-mix-and-account-values
' Python: risk_engine.facts:assumptions
Private Sub Assumptions()
    Dim account As Long
    For account = 1 To MIX_ACCOUNT_TOTAL
        mAssume(ASSUME_RETURNS_WORKING_TAXABLE + account - 1) = mReturn(1, account)
        mAssume(ASSUME_RETURNS_RETIRED_TAXABLE + account - 1) = mReturn(2, account)
    Next account
    mAssume(ASSUME_YIELDS_WORKING_QUALIFIED) = mQualifiedYield(1)
    mAssume(ASSUME_YIELDS_WORKING_INTEREST) = mInterestYield(1)
    mAssume(ASSUME_YIELDS_RETIRED_QUALIFIED) = mQualifiedYield(2)
    mAssume(ASSUME_YIELDS_RETIRED_INTEREST) = mInterestYield(2)
    mAssume(ASSUME_STATE_EXEMPT_YIELDS_WORKING) = mExemptYield(1)
    mAssume(ASSUME_STATE_EXEMPT_YIELDS_RETIRED) = mExemptYield(2)
    mAssume(ASSUME_YEARS) = mYearTotal
End Sub

' Port of facts._budget: the simple healthcare budget of a retired year before any surcharge, or the part an HSA may pay.
' Rule: a couple has the average of both people's budgets, and a survivor the entered survivor share.
' Source: doc:docs/model-methods.md#what-an-hsa-pays
' Python: risk_engine.facts:_budget
Private Function Budget(ByVal k As Long, ByVal qualified As Boolean) As Double
    Dim mix As Double
    If mHousehold(k) = CODE_HOUSEHOLD_SINGLE Then
        mix = PersonBudget(mAge(k), qualified)
    ElseIf mHousehold(k) = CODE_HOUSEHOLD_SURVIVOR Then
        mix = PersonBudget(mAge(k), qualified) * EnginePlan_Number(57)
    Else
        mix = (PersonBudget(mAge(k), qualified) + PersonBudget(mSpouseAge(k), qualified)) / 2
    End If
    Budget = mix * mMedicalIndex(k)
End Function

' Port of person() inside facts._budget: the budget before age 65 or from it, times the qualified share of the same age.
' Rule: the HSA may pay the share entered for the person's age, before 65 or from 65.
' Source: doc:docs/model-methods.md#what-an-hsa-pays
Private Function PersonBudget(ByVal years As Double, ByVal qualified As Boolean) As Double
    Dim budgetRow As Long
    Dim shareRow As Long
    budgetRow = 43
    shareRow = 145
    If years < 65 Then
        budgetRow = 42
        shareRow = 144
    End If
    PersonBudget = EnginePlan_Number(budgetRow)
    If qualified Then PersonBudget = PersonBudget * EnginePlan_Number(shareRow)
End Function

' Port of facts._care: the long-term care cost of a year inside the care window.
' Rule: one period of care is added, from the entered age, at the prices of the year.
' Source: doc:docs/input-reference.md#survivor-and-long-term-care
' Python: risk_engine.facts:_care
Private Function Care(ByVal k As Long) As Double
    Dim start As Double
    start = EnginePlan_Number(58)
    Care = 0
    If start <= mAge(k) Then
        If mAge(k) < start + EnginePlan_Number(60) Then Care = EnginePlan_Number(59) * mMedicalIndex(k)
    End If
End Function

' Port of coverage() inside facts._health: the code of a person's coverage for the year.
' Rule: the entered code counts only before Medicare, and an unknown code is refused.
' Source: doc:docs/input-reference.md#detailed-healthcare
Private Function Coverage(ByVal k As Long, ByVal detailed As Boolean, ByVal medicare As Double, _
                          ByVal choiceRow As Long) As Long
    Dim choice As Double
    If Not detailed Then
        Coverage = CODE_COVERAGE_LEGACY_BUDGET
    ElseIf mPhase(k) = CODE_PHASE_WORKING Then
        Coverage = CODE_COVERAGE_WORKING_BUDGET
    ElseIf medicare <> 0 Then
        Coverage = CODE_COVERAGE_MEDICARE
    Else
        choice = EnginePlan_Number(choiceRow)
        If choice <> EnginePlan_Whole(choice) Then Refuse "An entered coverage choice must be a whole number from 0 to 4."
        If choice = 0 Then
            Coverage = CODE_COVERAGE_NONE
        ElseIf choice = 1 Then
            Coverage = CODE_COVERAGE_MARKETPLACE
        ElseIf choice = 2 Then
            Coverage = CODE_COVERAGE_OTHER
        ElseIf choice = 3 Then
            Coverage = CODE_COVERAGE_COBRA
        ElseIf choice = 4 Then
            Coverage = CODE_COVERAGE_MARKETPLACE
        Else
            Refuse "An entered coverage choice must be a whole number from 0 to 4."
        End If
    End If
End Function

' Port of premium() inside facts._health: the Medicare parts, or the entered quote unless uncovered.
' Rule: on Medicare a person pays the two entered Medicare premiums, before it the entered premium.
' Source: doc:docs/input-reference.md#detailed-healthcare
Private Function Premium(ByVal k As Long, ByVal medicare As Double, ByVal partARow As Long, ByVal partBRow As Long, _
                         ByVal choiceRow As Long, ByVal quoteRow As Long) As Double
    Dim quote As Double
    If medicare <> 0 Then
        Premium = (EnginePlan_Number(partARow) + EnginePlan_Number(partBRow)) * mMedicalIndex(k)
    Else
        quote = 0
        If EnginePlan_Number(choiceRow) <> 0 Then quote = EnginePlan_Number(quoteRow)
        Premium = quote * mMedicalIndex(k)
    End If
End Function

' Port of facts._health: one year's Healthcare cells (coverage, premiums, Marketplace amounts,
' Medicare counts) and, with the simple budget, the budget and care cost (column P).
' Rule: the HSA pays at most the qualified cost, and in a working year that cost is 0.
' Source: record:kernel-base-audit-and-review-checks
' Python: risk_engine.facts:_health
Private Sub HealthCells(ByVal k As Long, ByVal careCost As Double)
    Dim detailed As Boolean
    Dim joint As Boolean
    Dim priced As Boolean
    Dim working As Boolean
    Dim primary As Double
    Dim spouse As Double
    Dim exchange As Double
    Dim partnerExchange As Double
    Dim own As Double
    Dim partner As Double
    Dim actual As Double
    Dim benchmark As Double
    Dim guideline As Double
    Dim quoteRow As Long
    Dim priceColumn As Long
    Dim budgetAmount As Double
    Dim index As Double
    index = mMedicalIndex(k)
    detailed = (EnginePlan_Number(101) = 1)
    joint = (mHousehold(k) = CODE_HOUSEHOLD_JOINT)
    working = (mPhase(k) = CODE_PHASE_WORKING)
    priced = detailed And Not working
    primary = 0
    If priced Then
        If EnginePlan_Number(104) < NEVER_ENROLLED Then
            If mAge(k) >= EnginePlan_Number(104) Then primary = 1
        End If
    End If
    spouse = 0
    If joint And priced Then
        If EnginePlan_Number(105) < NEVER_ENROLLED Then
            If mSpouseAge(k) >= EnginePlan_Number(105) Then spouse = 1
        End If
    End If
    mCell(H_FIRST) = Coverage(k, detailed, primary, 102)
    mCell(H_SECOND) = CODE_COVERAGE_NOT_COVERED
    If joint Then mCell(H_SECOND) = Coverage(k, detailed, spouse, 103)
    own = 0
    If priced Then own = Premium(k, primary, 108, 110, 102, 106)
    partner = 0
    If priced And joint Then partner = Premium(k, spouse, 109, 111, 103, 107)
    exchange = 0
    If mCell(H_FIRST) = CODE_COVERAGE_MARKETPLACE Then
        If EnginePlan_Number(116) = 1 Then
            If mAge(k) < 65 Then
                exchange = 1
            ElseIf EnginePlan_Number(102) = 4 Then
                exchange = 1
            End If
        End If
    End If
    partnerExchange = 0
    If joint And mCell(H_SECOND) = CODE_COVERAGE_MARKETPLACE Then
        If EnginePlan_Number(117) = 1 Then
            If mSpouseAge(k) < 65 Then
                If mSpouseAge(k) >= EnginePlan_Number(72) Then partnerExchange = 1
            ElseIf EnginePlan_Number(103) = 4 Then
                If mSpouseAge(k) >= EnginePlan_Number(72) Then partnerExchange = 1
            End If
        End If
    End If
    actual = 0
    If exchange <> 0 Then actual = own
    If partnerExchange <> 0 Then
        actual = actual + partner
    Else
        actual = actual + 0
    End If
    If exchange + partnerExchange = 2 Then
        quoteRow = 118
    ElseIf exchange <> 0 Then
        quoteRow = 119
    Else
        quoteRow = 120
    End If
    benchmark = 0
    If exchange <> 0 Or partnerExchange <> 0 Then benchmark = EnginePlan_Number(quoteRow)
    benchmark = benchmark * index
    guideline = 0
    If actual > 0 And benchmark > 0 Then
        priceColumn = COLUMN_B
        If joint Then priceColumn = COLUMN_C
        If mYearOf(k) <= EnginePlan_Law(214, COLUMN_A) Then
            guideline = EnginePlan_Law(214, priceColumn)
        Else
            guideline = EnginePlan_Law(215, priceColumn) * mPriorTaxIndex(k)
        End If
    End If
    mCell(H_OWN) = own
    mCell(H_PARTNER) = partner
    mCell(H_DENTAL) = 0
    If priced Then mCell(H_DENTAL) = EnginePlan_Number(112) * index
    mCell(H_PARTNER_DENTAL) = 0
    If priced And joint Then mCell(H_PARTNER_DENTAL) = EnginePlan_Number(113) * index
    mCell(H_OUT_OF_POCKET) = 0
    If priced Then
        If joint Then
            mCell(H_OUT_OF_POCKET) = (EnginePlan_Number(114) + EnginePlan_Number(115)) * index
        Else
            mCell(H_OUT_OF_POCKET) = (EnginePlan_Number(114) + 0) * index
        End If
    End If
    mCell(H_CARE) = careCost
    mCell(H_ACTUAL) = actual
    mCell(H_BENCHMARK) = benchmark
    mCell(H_GUIDELINE) = guideline
    mCell(H_PRIMARY_MEDICARE) = primary
    mCell(H_SPOUSE_MEDICARE) = spouse
    mCell(H_QUALIFIED_BUDGET) = 0
    mCell(H_QUALIFIED_CARE) = 0
    If Not working Then
        If Not detailed Then mCell(H_QUALIFIED_BUDGET) = Budget(k, True)
        mCell(H_QUALIFIED_CARE) = careCost * EnginePlan_Number(124)
    End If
    mBudgetHeld = Not detailed
    mCell(H_BUDGET) = 0
    If Not detailed Then
        budgetAmount = Budget(k, False)
        If working Then
            mCell(H_BUDGET) = 0 + careCost
        Else
            mCell(H_BUDGET) = (budgetAmount + 0) + careCost
        End If
    End If
End Sub

' Fill each plan year's limits on saving.
' Rule: a limit is the amount of 2027 plus the whole steps prices since then give, and never below that of the year before.
' Source: table:contribution_limits
' Python: risk_engine.facts:saving_limits
Private Sub ContributionLimits()
    Dim published(1 To LIMIT_TOTAL) As Double
    Dim size(1 To STEPPED_TOTAL) As Double
    Dim before(1 To LIMIT_TOTAL) As Double
    Dim factor As Double
    Dim steps As Double
    Dim stepRow As Long
    Dim k As Long
    Dim j As Long
    Dim largest As Double
    Dim nextLimit As Double
    largest = LargestNumber()
    For j = 1 To LIMIT_TOTAL
        published(j) = EnginePlan_Source(DEFERRAL_LIMIT_ROW + j - 1, COLUMN_C)
        If Not published(j) > 0 Then Refuse LIMIT_REFUSAL
        before(j) = published(j)
    Next j
    For j = 1 To STEPPED_TOTAL
        stepRow = DEFERRAL_STEP_ROW
        If j = ADDITIONS_LIMIT Then stepRow = ADDITIONS_STEP_ROW
        If j = ROTH_THRESHOLD Then stepRow = ROTH_STEP_ROW
        If j > ROTH_THRESHOLD Then stepRow = HSA_STEP_ROW
        size(j) = EnginePlan_Source(stepRow, COLUMN_B)
        If Not size(j) > 0 Then Refuse LIMIT_REFUSAL
    Next j
    If mYearTotal < 1 Then Exit Sub
    ReDim mLimit(1 To mYearTotal, 1 To LIMIT_TOTAL)
    For k = 1 To mYearTotal
        On Error GoTo InvalidLimit
        factor = mTaxIndex(k) / (1 + mDatingRate(k))
        mLimit(k, HSA_CATCH_UP_LIMIT) = published(HSA_CATCH_UP_LIMIT)
        For j = 1 To STEPPED_TOTAL
            steps = (published(j) * factor - published(j)) / size(j)
            If Not Abs(steps) <= largest Then GoTo InvalidLimit
            nextLimit = published(j) + size(j) * Int(steps)
            If nextLimit > before(j) Then before(j) = nextLimit
            mLimit(k, j) = before(j)
        Next j
        On Error GoTo 0
    Next k
    Exit Sub
InvalidLimit:
    On Error GoTo 0
    mIndexFailureYear = EnginePlan_Count(mYearOf(k))
    Refuse "The contribution limits cannot be represented."
End Sub

' Fill each plan year's two yearly exempt amounts of the earnings test.
' Rule: a monthly exempt amount of 2027 follows prices, is rounded to the nearest 10 dollars and never falls. A year has twelve.
' Source: table:earnings_test_exempt
' Python: risk_engine.facts:earnings_exempt
Private Sub EarningsExempt()
    Dim published(1 To 2) As Double
    Dim monthly(1 To 2) As Double
    Dim baseIndex As Double
    Dim k As Long
    Dim j As Long
    Dim largest As Double
    largest = LargestNumber()
    published(1) = EnginePlan_Source(EXEMPT_BEFORE_ROW, COLUMN_B)
    published(2) = EnginePlan_Source(EXEMPT_DURING_ROW, COLUMN_B)
    For j = 1 To 2
        If Not published(j) > 0 Then Refuse EXEMPT_REFUSAL
        monthly(j) = published(j)
    Next j
    If mYearTotal < 1 Then Exit Sub
    ReDim mExempt(1 To mYearTotal, 1 To 2)
    For k = 1 To mYearTotal
        On Error GoTo InvalidExempt
        baseIndex = 1 + mDatingRate(k)
        For j = 1 To 2
            If Not 12 * (published(j) * mTaxIndex(k) / baseIndex) <= largest Then GoTo InvalidExempt
            monthly(j) = EngineSocialSecurity_MonthlyExempt(published(j), mTaxIndex(k), baseIndex, EXEMPT_STEP, monthly(j))
            mExempt(k, j) = 12 * monthly(j)
        Next j
        On Error GoTo 0
    Next k
    Exit Sub
InvalidExempt:
    On Error GoTo 0
    mIndexFailureYear = EnginePlan_Count(mYearOf(k))
    Refuse "The exempt amounts of the earnings test cannot be represented."
End Sub

' The catch-up one person may add in a year at their age.
' Rule: from 50 on a person may save more than the limit on deferrals, and the most in the years of 60 to 63.
' Source: table:contribution_limits
' Python: risk_engine.facts:_catch_up
Private Function OwnerCatchUp(ByVal k As Long, ByVal age As Double) As Double
    If age < CATCH_UP_AGE Then Exit Function
    If age >= LARGER_CATCH_UP_AGE And age < LARGER_CATCH_UP_END Then
        OwnerCatchUp = mLimit(k, 3)
    Else
        OwnerCatchUp = mLimit(k, 2)
    End If
End Function

' Work out what one person saves in a year, and what of the request is above the limit.
' Rule: a person saves the least of pay, request and limit with catch-up. What pay allows of a request above that is the excess.
' It stays in pay. The plan saves before tax only, so a catch-up that must be Roth, for wages above the threshold in the year
' before, is not made.
' Source: table:contribution_limits
' Python: risk_engine.facts:_owner_saving
Private Sub OwnerSaving(ByVal owner As Long, ByVal k As Long, ByVal age As Double, ByVal wages As Double, ByVal asked As Double)
    Dim estimate As Boolean
    Dim catchUpRoom As Double
    mMustBeRoth(owner) = False
    If age >= CATCH_UP_AGE Then mMustBeRoth(owner) = (PriorWages(owner, k, estimate) > mLimit(k, ROTH_THRESHOLD))
    mEstimated(owner) = estimate
    If Not mMustBeRoth(owner) Then catchUpRoom = OwnerCatchUp(k, age)
    mSaved(owner) = MaxOf(0, MinOf(MinOf(wages, asked), mLimit(k, 1) + catchUpRoom))
    mExcess(owner) = MinOf(MaxOf(0, wages), asked) - mSaved(owner)
End Sub

' The primary's part of an amount that the household shares.
' Rule: two earners split an amount as they split pay. One earner, and a survivor, has all of it.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.facts:_first_share
Private Function FirstShare(ByVal joint As Boolean, ByVal total As Double) As Double
    FirstShare = total
    If joint Then
        If EnginePlan_Number(11) <> 1 Then FirstShare = total * EnginePlan_Number(126)
    End If
End Function

' One person's wages in the opening year.
' Rule: the wages of the opening year from this employer decide on the catch-up of the first plan year. A blank entry takes the
' person's part of this year's salary, as an estimate. An entered 0 is 0.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.facts:first_year_prior_wages
Private Function FirstYearPriorWages(ByVal owner As Long, ByRef estimate As Boolean) As Double
    Dim wageRow As Long
    Dim first As Double
    wageRow = 152
    If owner = 2 Then wageRow = 153
    estimate = Not EnginePlan_Has(wageRow)
    If Not estimate Then
        FirstYearPriorWages = EnginePlan_Number(wageRow)
        Exit Function
    End If
    first = FirstShare(mHousehold(0) = CODE_HOUSEHOLD_JOINT, EnginePlan_Number(12))
    FirstYearPriorWages = first
    If owner = 2 Then FirstYearPriorWages = EnginePlan_Number(12) - first
End Function

' One person's wages in the year before plan year k.
' Rule: from the second plan year on the wages of the year before are the plan's own, shared as in that year.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.facts:_plan_years
Private Function PriorWages(ByVal owner As Long, ByVal k As Long, ByRef estimate As Boolean) As Double
    If k = 1 Then
        PriorWages = FirstYearPriorWages(owner, estimate)
    ElseIf owner = 1 Then
        PriorWages = mSavedCells(k - 1, P_PRIMARY_WAGES)
    Else
        PriorWages = mSavedCells(k - 1, P_SPOUSE_WAGES)
    End If
End Function

' Work out both people's saving in a year.
' Rule: each person has a limit of their own. Two earners split the request as they split pay; one earner, and a survivor, has all.
' Source: table:contribution_limits
' Python: risk_engine.facts:_savings
Private Sub OwnerSavings(ByVal k As Long, ByVal working As Boolean, ByVal joint As Boolean, ByVal primary As Double, _
                         ByVal partner As Double)
    Dim asked As Double
    Dim first As Double
    Erase mSaved
    Erase mExcess
    Erase mMustBeRoth
    Erase mEstimated
    If Not working Then Exit Sub
    asked = EnginePlan_Number(32) * mCpi(k)
    first = FirstShare(joint, asked)
    OwnerSaving 1, k, mAge(k), primary, first
    OwnerSaving 2, k, mSpouseAge(k), partner, asked - first
End Sub

' What the employer may not add for one person.
' Rule: a person's saving and the employer's money share one limit, or pay if that is less. A catch-up takes none of it.
' What the employer may not add is never pay.
' Source: table:contribution_limits
' Python: risk_engine.facts:_unmade
Private Function OwnerUnmade(ByVal owner As Long, ByVal k As Long, ByVal wages As Double, ByVal asked As Double) As Double
    Dim room As Double
    room = MaxOf(0, MinOf(mLimit(k, ADDITIONS_LIMIT), wages) - MinOf(mSaved(owner), mLimit(k, 1)))
    OwnerUnmade = asked - MinOf(asked, room)
End Function

' Work out what the employer may not add for each person in a year.
' Rule: the employer adds for each person. Two earners split what is asked for as they split pay.
' Source: table:contribution_limits
' Python: risk_engine.facts:_employer_unmade
Private Sub EmployerUnmade(ByVal k As Long, ByVal working As Boolean, ByVal joint As Boolean, ByVal primary As Double, _
                           ByVal partner As Double)
    Dim asked As Double
    Dim first As Double
    Erase mUnmade
    If Not working Then Exit Sub
    asked = EnginePlan_Number(33) * mCpi(k)
    first = FirstShare(joint, asked)
    mUnmade(1) = OwnerUnmade(1, k, primary, first)
    mUnmade(2) = OwnerUnmade(2, k, partner, asked - first)
End Sub

' The code that says how one person's saving stands to the limit.
' Rule: a person's saving is above the limit, by more than half a cent, within it, or there is none. Less than that is what the
' split of a request leaves in the last bits. The text says when the catch-up must be Roth, and when an estimate decided on it.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.facts:OwnerSaving.status
Private Function SavingStatus(ByVal owner As Long) As Double
    SavingStatus = SAVING_NONE
    If mSaved(owner) > 0 Then SavingStatus = SAVING_WITHIN
    If mExcess(owner) * 200 > 1 Then
        SavingStatus = SAVING_ABOVE
        If mMustBeRoth(owner) Then SavingStatus = SAVING_ROTH
    End If
    If mEstimated(owner) And SavingStatus <> SAVING_NONE Then SavingStatus = SavingStatus + SAVING_ESTIMATED
End Function

' Work out the year's HSA saving, and what of the request is above the limit.
' Rule: of the pay that 401(k) saving leaves, the owner of the health savings account saves at most the limit of the coverage, and
' more from 55 on. They save nothing in the year of Medicare age and after it. A survivor saves nothing to an account that came
' from the spouse. A blank coverage is an estimate: family while both live, self-only otherwise. An entered one is never changed.
' Source: table:contribution_limits
' Python: risk_engine.facts:_hsa_saving
Private Sub HsaSaving(ByVal k As Long, ByVal working As Boolean, ByVal joint As Boolean, ByVal payLeft As Double)
    Dim asked As Double
    Dim ownerFirst As Boolean
    Dim age As Double
    Dim medicareAge As Double
    Dim familyCoverage As Boolean
    Dim hsaRoom As Double
    If working Then asked = MinOf(MaxOf(0, payLeft), EnginePlan_Number(34) * mCpi(k))
    mHsaSaved = MinOf(asked, 0)
    mHsaExcess = MaxOf(asked - mHsaSaved, 0)
    mHsaStopped = 0
    mHsaAssumed = False
    ownerFirst = (EnginePlan_Number(121) = 1)
    If Not (ownerFirst Or joint) Then
        mHsaStopped = HSA_AFTER_OWNER_DEATH
        Exit Sub
    End If
    age = mSpouseAge(k)
    If ownerFirst Then age = mAge(k)
    If EnginePlan_Number(101) = 0 Then
        medicareAge = MEDICARE_AGE
    ElseIf ownerFirst Then
        medicareAge = EnginePlan_Number(104)
    Else
        medicareAge = EnginePlan_Number(105)
    End If
    If medicareAge <> NEVER_ENROLLED And age >= medicareAge Then
        mHsaStopped = HSA_AT_MEDICARE_AGE
        Exit Sub
    End If
    mHsaAssumed = Not EnginePlan_Has(143)
    familyCoverage = joint
    If Not mHsaAssumed Then familyCoverage = (EnginePlan_Number(143) = 2)
    hsaRoom = mLimit(k, HSA_SELF_ONLY_LIMIT)
    If familyCoverage Then hsaRoom = mLimit(k, HSA_FAMILY_LIMIT)
    If age >= HSA_CATCH_UP_AGE Then hsaRoom = hsaRoom + mLimit(k, HSA_CATCH_UP_LIMIT)
    mHsaSaved = MinOf(asked, hsaRoom)
    mHsaExcess = MaxOf(asked - mHsaSaved, 0)
End Sub

' The code that says how the year's HSA saving stands to the limit.
' Rule: half a cent or less is no saving and no excess. The text says why nothing may be saved, or that the coverage is assumed.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.facts:HsaSaving.status
Private Function HsaStatus() As Double
    HsaStatus = SAVING_NONE
    If mHsaSaved * 200 > 1 Then HsaStatus = SAVING_WITHIN
    If mHsaExcess * 200 > 1 Then HsaStatus = SAVING_ABOVE
    If HsaStatus = SAVING_NONE Then Exit Function
    If mHsaStopped > 0 Then
        HsaStatus = mHsaStopped
    ElseIf mHsaAssumed Then
        HsaStatus = HsaStatus + HSA_COVERAGE_ASSUMED
    End If
End Function

' Port of facts._year_cells: one plan year's cells, each in its workbook formula's order.
' Rule: the year's facts depend on nothing that this year's withdrawal decides.
' Source: record:engine-modules
' Python: risk_engine.facts:_year_cells
Private Sub YearCells(ByVal k As Long)
    Dim working As Boolean
    Dim survivor As Boolean
    Dim joint As Boolean
    Dim wages As Double
    Dim primary As Double
    Dim deferral As Double
    Dim fixed As Double
    Dim spending As Double
    Dim careCost As Double
    Dim cpi As Double
    Dim survivorShare As Double
    cpi = mCpi(k)
    working = (mPhase(k) = CODE_PHASE_WORKING)
    survivor = (mHousehold(k) = CODE_HOUSEHOLD_SURVIVOR)
    joint = (mHousehold(k) = CODE_HOUSEHOLD_JOINT)
    wages = 0
    If working Then wages = EnginePlan_Number(12) * mWageIndex(k) * EngineFacts_Compound(1 + EnginePlan_Number(13), k)
    If Not joint Then
        primary = wages
    ElseIf EnginePlan_Number(11) = 1 Then
        primary = wages
    Else
        primary = wages * EnginePlan_Number(126)
    End If
    OwnerSavings k, working, joint, primary, wages - primary
    EmployerUnmade k, working, joint, primary, wages - primary
    ' The household's saving is its request less what is above the limits: the request bit for bit where no limit binds.
    deferral = 0
    If working Then deferral = MinOf(MaxOf(0, wages), EnginePlan_Number(32) * cpi) - (mExcess(1) + mExcess(2))
    HsaSaving k, working, joint, wages - deferral
    If mYearOf(k) < EnginePlan_Number(39) Then
        fixed = EnginePlan_Number(38)
    ElseIf mYearOf(k) = EnginePlan_Number(39) Then
        fixed = EnginePlan_Number(38) * EnginePlan_Number(40) / MonthsInYear()
    Else
        fixed = 0
    End If
    survivorShare = 1
    If survivor Then survivorShare = EnginePlan_Number(56)
    If working Then
        spending = (MaxOf(0, EnginePlan_Number(36) - EnginePlan_Number(38)) * cpi + fixed) * survivorShare
    Else
        spending = (MaxOf(0, EnginePlan_Number(37) - EnginePlan_Number(38)) * cpi + fixed) * survivorShare
    End If
    careCost = Care(k)
    mCell(P_STEP) = k
    mCell(P_YEAR) = mYearOf(k)
    mCell(P_AGE) = mAge(k)
    mCell(P_SPOUSE_AGE) = mSpouseAge(k)
    mCell(P_PHASE) = mPhase(k)
    mCell(P_FILING) = CODE_FILING_STATUS_SINGLE
    If joint Then mCell(P_FILING) = CODE_FILING_STATUS_MFJ
    mCell(P_CPI) = cpi
    mCell(P_TAX_INDEX) = mTaxIndex(k)
    mCell(P_WAGES) = wages
    mCell(P_DEFERRAL) = deferral
    mCell(P_HSA) = mHsaSaved
    mCell(P_MATCH) = 0
    If working Then mCell(P_MATCH) = MaxOf(EnginePlan_Number(33) * cpi - (mUnmade(1) + mUnmade(2)), 0)
    BenefitCells k
    ReceivedCells k, primary, wages - primary
    mCell(P_OTHER) = 0
    If EnginePlan_Number(87) <= mAge(k) Then
        If mAge(k) <= EnginePlan_Number(88) Then mCell(P_OTHER) = EnginePlan_Number(52) * cpi
    End If
    mCell(P_EXEMPT) = EnginePlan_Number(46) * cpi
    mCell(P_SPENDING) = spending
    mCell(P_ONE_OFF) = EnginePlan_OneOff(mYearOf(k)) * cpi
    mCell(P_CARE) = careCost
    mCell(P_PRIMARY_WAGES) = primary
    mCell(P_SPOUSE_WAGES) = wages - primary
    mCell(P_HOUSEHOLD) = mHousehold(k)
    mCell(P_EXCESS_PRIMARY) = mExcess(1)
    mCell(P_EXCESS_SPOUSE) = mExcess(2)
    mCell(P_SAVING_PRIMARY) = SavingStatus(1)
    mCell(P_SAVING_SPOUSE) = SavingStatus(2)
    mCell(P_UNMADE_PRIMARY) = mUnmade(1)
    mCell(P_UNMADE_SPOUSE) = mUnmade(2)
    mCell(P_EXCESS_HSA) = mHsaExcess
    mCell(P_SAVING_HSA) = HsaStatus()
    HealthCells k, careCost
End Sub

' Port of irmaa_history.projected_return_status, as "== 'Single'": True when the lookback
' return two years before the premium year is a single return. The first two years read the
' dated returns (rows 138 and 139); a later year follows the household.
' Rule: the surcharge tests the income and filing status of the return two years earlier.
' Source: law:medicare.surcharge.lookback_years
Private Function ProjectedSingle(ByVal stepAt As Long) As Boolean
    If stepAt < 1 Then Refuse "A plan year comes after the opening row."
    If stepAt = 1 Then
        ProjectedSingle = EnginePlan_IsText(HISTORY_FIRST_STATUS_ROW, "Single")
    ElseIf stepAt = 2 Then
        ProjectedSingle = EnginePlan_IsText(HISTORY_SECOND_STATUS_ROW, "Single")
    ElseIf EnginePlan_IsText(PROFILE_ROW, "Single") Then
        ProjectedSingle = True
    Else
        ProjectedSingle = (EnginePlan_Whole(EnginePlan_Number(8)) + (stepAt - 2) > EnginePlan_Whole(EnginePlan_Number(54)))
    End If
End Function

' Port of irmaa_history.older_return_status, as "== 'Single'": for a layout without the dated
' returns, no status in a year when nobody has Medicare, and otherwise the household's.
' Rule: the surcharge tests the return two years earlier, so the household of that year sets the status.
' Source: law:medicare.surcharge.lookback_years
Private Function OlderSingle(ByVal stepAt As Long, ByVal covered As Boolean) As Boolean
    If Not covered Then
        OlderSingle = False
    ElseIf EnginePlan_IsText(PROFILE_ROW, "Single") Then
        OlderSingle = True
    Else
        OlderSingle = (EnginePlan_Whole(EnginePlan_Number(8)) + stepAt - 2 > EnginePlan_Whole(EnginePlan_Number(54)))
    End If
End Function

' Refuse a plan that lacks a return the Medicare surcharge has to test.
' Rule: with someone on Medicare in plan year 1 or 2, the return that year tests needs an income of 0 or more and a filing
' status, a joint one for two people. Nothing missing is estimated or read as 0.
' Source: table:medicare_surcharge
' Python: risk_engine.facts:_check_returns
Private Sub CheckReturn(ByVal stepAt As Long, ByVal covered As Double)
    Dim complete As Boolean
    If stepAt > 2 Or covered = 0 Then Exit Sub
    If EnginePlan_Has(121 + stepAt) Then complete = (EnginePlan_Number(121 + stepAt) >= 0)
    If complete And EnginePlan_Rule(RULE_DATED_HISTORY) Then
        complete = EnginePlan_IsText(HISTORY_FIRST_STATUS_ROW + stepAt - 1, "MFJ")
        If covered = 1 And Not complete Then complete = EnginePlan_IsText(HISTORY_FIRST_STATUS_ROW + stepAt - 1, "Single")
    End If
    If complete Then Exit Sub
    If stepAt = 1 Then Refuse "Someone has Medicare in plan year 1. Enter the income and the filing status of " & _
        "the return before the opening year (Inputs rows 122 and 138)."
    Refuse "Someone has Medicare in plan year 2. Enter the income and the filing status of " & _
        "the opening-year return (Inputs rows 123 and 139)."
End Sub

' Who owns the traditional account: 1 for the primary, 2 for the spouse.
' Rule: the age of the account's owner decides the withdrawal, so another owner code is refused.
' Source: table:rmd_start_age
' Python: risk_engine.facts:_owner
Private Function AccountOwner() As Long
    Dim owner As Double
    owner = EnginePlan_Number(97)
    If owner = 1 Then
        AccountOwner = 1
    ElseIf owner = 2 Then
        AccountOwner = 2
    Else
        Refuse "The account owner must be the primary or the spouse."
    End If
End Function

' Return a start age, or refuse it with the given reason.
' Rule: a start age is a whole number from 72 to 120.
' Source: table:rmd_start_age
' Python: risk_engine.facts:_start_age
Private Function WholeStartAge(ByVal value As Double, ByVal reason As String) As Double
    If Not (value >= YOUNGEST_START And value <= OLDEST_START) Then Refuse reason
    If EnginePlan_Whole(value) <> value Then Refuse reason
    WholeStartAge = value
End Function

' The last birth year of one row of the start-age table, checked against the row above it.
' Rule: each range of birth years is whole and starts the year after the one above it ends. The last one has no end.
' Source: table:rmd_start_age
' Python: risk_engine.facts:_last_birth_year
Private Function LastBirthYear(ByVal r As Long, ByVal before As Double) As Double
    Dim last As Double
    Dim usable As Boolean
    usable = True
    If r > FIRST_COHORT_ROW Then usable = (EnginePlan_Source(r, COLUMN_B) = before + 1)
    If r < LAST_COHORT_ROW Then
        last = EnginePlan_Source(r, COLUMN_C)
        If EnginePlan_Whole(last) <> last Then usable = False
        If r > FIRST_COHORT_ROW And last <= before Then usable = False
    End If
    If Not usable Then
        Refuse "The birth years on Tax_Tables!B521:C524 must be whole, and each range must start the year after the one above it ends."
    End If
    LastBirthYear = last
End Function

' Find the age at which required withdrawals start, by law and as used.
' Rule: required withdrawals start at the age the law gives the owner's birth year; an entered age replaces it.
' Source: table:rmd_start_age
' Python: risk_engine.facts:rmd_start
Private Sub WithdrawalStart()
    Dim birth As Double
    Dim openedIn As Double
    Dim age As Double
    Dim status As Double
    Dim found As Long
    Dim last As Double
    Dim r As Long
    Dim holds As Boolean
    openedIn = BASE_YEAR
    If EnginePlan_Has(130) Then openedIn = EnginePlan_Whole(EnginePlan_Number(130))
    birth = openedIn - EnginePlan_Whole(EnginePlan_Number(7 + AccountOwner()))
    found = 0
    For r = FIRST_COHORT_ROW To LAST_COHORT_ROW
        last = LastBirthYear(r, last)
        holds = True
        If r < LAST_COHORT_ROW Then holds = (birth <= last)
        age = WholeStartAge(EnginePlan_Source(r, COLUMN_D), "A start age on Tax_Tables!D521:D524 must be a whole age from 72 to 120.")
        If holds And found = 0 Then
            found = r
            mStartLaw = age
        End If
    Next r
    status = EnginePlan_Source(START_STATUS_ROW, COLUMN_B)
    If status <> 0 And status <> 1 Then Refuse "Tax_Tables!B525 needs 0 for law or 1 for provisional."
    mStartAge = mStartLaw
    If EnginePlan_Has(START_AGE_ROW) Then
        mStartAge = WholeStartAge(EnginePlan_Number(START_AGE_ROW), "Inputs row 67 needs a whole age from 72 to 120.")
    End If
    mStartBasis = START_BASIS_LAW
    If found = UNSETTLED_COHORT_ROW And status = 1 Then mStartBasis = START_BASIS_PROVISIONAL
    If mStartAge <> mStartLaw Then mStartBasis = START_BASIS_HYPOTHETICAL
End Sub

' Load the life-expectancy divisor of each age.
' Rule: the Uniform Lifetime divisors for ages 72 to 120: B535, then B99 to B131, then H99 to H113, each above 0.
' Source: table:uniform_lifetime
' Python: risk_engine.facts:rmd_divisors
Private Sub WithdrawalDivisors()
    Dim age As Long
    mDivisor(YOUNGEST_START) = EnginePlan_Source(DIVISOR_72_ROW, COLUMN_B)
    For age = 73 To 105
        mDivisor(age) = EnginePlan_Law(26 + age, COLUMN_B)
    Next age
    For age = 106 To OLDEST_START
        mDivisor(age) = EnginePlan_Law(age - 7, COLUMN_H)
    Next age
    For age = YOUNGEST_START To OLDEST_START
        If Not (mDivisor(age) > 0) Then Refuse "A life-expectancy divisor on Tax_Tables must be a number above 0."
    Next age
End Sub

' Hand over the start age of required withdrawals: by law, as used, and how the two relate.
' Rule: every plan row shows the age used, the age the law gives, and how the two relate.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.facts:_start_cells
Public Sub EngineFacts_StartAge(ByRef lawAge As Double, ByRef usedAge As Double, ByRef basis As Double)
    If Not mPrepared Then Refuse "Rebuild projection inputs."
    lawAge = mStartLaw
    usedAge = mStartAge
    basis = mStartBasis
End Sub

' Port of facts._year_facts: one plan year's facts from its cells, with the arithmetic of the
' v1.7.0 engine's period, into row k of the facts grid.
' Rule: the year's facts come from its cells by the same arithmetic in both engines.
' Source: record:parity-contract
Private Sub YearFacts(ByVal k As Long)
    Dim working As Boolean
    Dim survivor As Boolean
    Dim hasSpouse As Boolean
    Dim primaryOnly As Boolean
    Dim singleFiler As Boolean
    Dim surcharge As Boolean
    Dim irmaaSingle As Boolean
    Dim retired As Long
    Dim j As Long
    Dim owner As Double
    Dim ownerAge As Double
    Dim hsaOwnerAge As Double
    Dim age As Double
    Dim spouseAge As Double
    Dim fixedFactor As Double
    Dim fixed As Double
    Dim cashIncome As Double
    Dim medicareCount As Double
    Dim medical As Double
    Dim qualified As Double
    Dim legacy As Double
    Dim divisorValue As Double
    Dim seppOwnerAge As Double
    Dim sepp As Boolean
    Dim limit As Double
    Dim catchup As Double
    Dim low As Double
    Dim high As Double
    Dim present As Double
    Dim factor As Double
    Dim startRow As Long
    Dim core As Double
    Dim flexible As Double
    Dim account As Long
    age = mCell(P_AGE)
    spouseAge = mCell(P_SPOUSE_AGE)
    owner = AccountOwner()
    ownerAge = age
    If owner = 2 Then ownerAge = spouseAge
    working = (mCell(P_PHASE) = CODE_PHASE_WORKING)
    singleFiler = (mCell(P_FILING) = CODE_FILING_STATUS_SINGLE)
    primaryOnly = EnginePlan_IsText(PROFILE_ROW, "Single")
    survivor = False
    If Not primaryOnly And mCell(P_STEP) > 0 Then survivor = (age > EnginePlan_Number(54))
    hasSpouse = Not (primaryOnly Or survivor)
    retired = 1
    If working Then retired = 0
    For account = 1 To MIX_ACCOUNT_TOTAL
        mFact(k, FACT_BASELINE_TAXABLE + account - 1) = mReturn(retired + 1, account)
    Next account
    If mCell(P_YEAR) < EnginePlan_Number(39) Then
        fixedFactor = 1
    ElseIf mCell(P_YEAR) = EnginePlan_Number(39) Then
        fixedFactor = EnginePlan_Number(40) / MonthsInYear()
    Else
        fixedFactor = 0
    End If
    fixed = EnginePlan_Number(38) * fixedFactor
    If survivor Then
        fixed = fixed * EnginePlan_Number(56)
    Else
        fixed = fixed * 1
    End If
    cashIncome = mCell(P_WAGES) - mCell(P_DEFERRAL) - mCell(P_HSA) + mCell(P_SOCIAL_SECURITY) + _
        mCell(P_OTHER) * EnginePlan_Number(86) + mCell(P_EXEMPT) * EnginePlan_Number(89)
    ' When a spouse who owned the health savings account dies, it is the survivor's from the next year (26 USC 223(f)(8)(A)).
    hsaOwnerAge = age
    If EnginePlan_Number(121) = 2 And hasSpouse Then hsaOwnerAge = spouseAge
    surcharge = False
    If Not working Then surcharge = (hsaOwnerAge >= 65)
    qualified = 0
    If EnginePlan_Number(101) = 1 Then
        medicareCount = mCell(H_PRIMARY_MEDICARE) + mCell(H_SPOUSE_MEDICARE)
        medical = 0
        medical = medical + mCell(H_OWN)
        medical = medical + mCell(H_PARTNER)
        medical = medical + mCell(H_DENTAL)
        medical = medical + mCell(H_PARTNER_DENTAL)
        medical = medical + mCell(H_OUT_OF_POCKET)
        medical = medical + mCell(H_CARE)
        If Not working Then
            qualified = mCell(H_DENTAL) + mCell(H_PARTNER_DENTAL) + mCell(H_QUALIFIED_CARE)
            If mCell(H_FIRST) = CODE_COVERAGE_COBRA Then
                qualified = qualified + mCell(H_OWN)
            Else
                qualified = qualified + 0
            End If
            If mCell(H_SECOND) = CODE_COVERAGE_COBRA Then
                qualified = qualified + mCell(H_PARTNER)
            Else
                qualified = qualified + 0
            End If
            If surcharge Then
                qualified = qualified + (mCell(H_PRIMARY_MEDICARE) * EnginePlan_Number(108) + _
                    mCell(H_SPOUSE_MEDICARE) * EnginePlan_Number(109)) * mMedicalIndex(k)
            End If
        End If
        legacy = 0
    Else
        medicareCount = 0
        ' With yearly budgets everyone alive has Medicare from 65 on in a retired year.
        legacy = OneIf(Not working) * (OneIf(age >= MEDICARE_AGE) + OneIf(hasSpouse And spouseAge >= MEDICARE_AGE))
        If working Then
            medical = mCell(P_CARE)
        Else
            If Not mBudgetHeld Then Refuse "The simple healthcare budget was not computed."
            medical = mCell(H_BUDGET)
        End If
        ' The order of the terms is that of the budget and care cost, so with every share at 100% the two are the same number.
        qualified = mCell(H_QUALIFIED_BUDGET) + mCell(H_QUALIFIED_CARE)
    End If
    If EnginePlan_Rule(RULE_DATED_HISTORY) Then
        irmaaSingle = ProjectedSingle(k)
    Else
        irmaaSingle = OlderSingle(k, medicareCount + legacy > 0)
    End If
    CheckReturn k, medicareCount + legacy
    divisorValue = 0
    If ownerAge >= mStartAge Then divisorValue = mDivisor(EnginePlan_Count(MinOf(ownerAge, OLDEST_START)))
    seppOwnerAge = EnginePlan_Whole(EnginePlan_Number(7 + owner)) + _
        MaxOf(1, EnginePlan_Whole(EnginePlan_Number(10)) - EnginePlan_Whole(EnginePlan_Number(8)))
    sepp = False
    If EnginePlan_Number(68) = 1 And Not working Then
        If seppOwnerAge < 60 Then sepp = (ownerAge < MaxOf(60, seppOwnerAge + 5))
    End If
    present = 0
    low = 0
    high = 0
    If EnginePlan_LawHas(254, COLUMN_B) Then
        present = 1
        If mCell(P_YEAR) >= FIRST_PUBLISHED_YEAR Then
            startRow = 260
            If singleFiler Then startRow = 262
            factor = mCell(P_TAX_INDEX) / (1 + mDatingRate(k))
            limit = EnginePlan_Law(254, COLUMN_B) * factor
            catchup = EnginePlan_Law(255, COLUMN_B) * factor
        Else
            startRow = 256
            If singleFiler Then startRow = 258
            factor = mCell(P_TAX_INDEX)
            limit = EnginePlan_Law(61, COLUMN_B) * factor
            catchup = EnginePlan_Law(62, COLUMN_B) * factor
        End If
        low = EnginePlan_Law(startRow, COLUMN_B) * factor
        high = EnginePlan_Law(startRow + 1, COLUMN_B) * factor
    Else
        limit = EnginePlan_Law(61, COLUMN_B) * mCell(P_CPI)
        catchup = EnginePlan_Law(62, COLUMN_B) * mCell(P_CPI)
    End If
    core = mCell(P_SPENDING)
    flexible = MaxOf(0, core - fixed)
    mFact(k, FACT_YEAR) = mCell(P_YEAR)
    mFact(k, FACT_STEP) = mCell(P_STEP)
    mFact(k, FACT_HOUSEHOLD) = mCell(P_HOUSEHOLD)
    mFact(k, FACT_AGE) = age
    mFact(k, FACT_SPOUSE_AGE) = spouseAge
    mFact(k, FACT_OWNER_AGE) = ownerAge
    mFact(k, FACT_WORKING) = OneIf(working)
    mFact(k, FACT_FILING_STATUS) = mCell(P_FILING)
    mFact(k, FACT_SURVIVOR) = OneIf(survivor)
    mFact(k, FACT_HAS_SPOUSE) = OneIf(hasSpouse)
    mFact(k, FACT_CPI) = mCell(P_CPI)
    mFact(k, FACT_TAX_INDEX) = mCell(P_TAX_INDEX)
    mFact(k, FACT_MEDICAL_INDEX) = mMedicalIndex(k)
    mFact(k, FACT_WAGES) = mCell(P_WAGES)
    mFact(k, FACT_PRIMARY_WAGES) = mCell(P_PRIMARY_WAGES)
    mFact(k, FACT_SPOUSE_WAGES) = mCell(P_SPOUSE_WAGES)
    mFact(k, FACT_DEFERRAL) = mCell(P_DEFERRAL)
    mFact(k, FACT_HSA_CONTRIBUTION) = mCell(P_HSA)
    mFact(k, FACT_MATCH) = mCell(P_MATCH)
    mFact(k, FACT_SOCIAL_SECURITY) = mCell(P_SOCIAL_SECURITY)
    mFact(k, FACT_OTHER_INCOME) = mCell(P_OTHER)
    mFact(k, FACT_EXEMPT) = mCell(P_EXEMPT)
    mFact(k, FACT_CASH_INCOME) = cashIncome
    mFact(k, FACT_CORE_SPENDING) = core
    mFact(k, FACT_FIXED_SPENDING) = core - flexible
    mFact(k, FACT_FLEXIBLE_BASE) = flexible
    mFact(k, FACT_ONE_OFF) = mCell(P_ONE_OFF)
    mFact(k, FACT_MEDICAL) = medical
    mFact(k, FACT_QUALIFIED_MEDICAL) = qualified
    mFact(k, FACT_LONG_TERM_CARE) = mCell(H_CARE)
    mFact(k, FACT_MEDICARE_COUNT) = medicareCount
    mFact(k, FACT_SURCHARGE_QUALIFIES) = OneIf(surcharge)
    mFact(k, FACT_LEGACY_IRMAA_COUNT) = legacy
    mFact(k, FACT_IRMAA_SINGLE) = OneIf(irmaaSingle)
    mFact(k, FACT_ACA_ACTUAL) = mCell(H_ACTUAL)
    mFact(k, FACT_ACA_BENCHMARK) = mCell(H_BENCHMARK)
    mFact(k, FACT_ACA_GUIDELINE) = mCell(H_GUIDELINE)
    mFact(k, FACT_ROTH_TARGET) = 0
    If working Then mFact(k, FACT_ROTH_TARGET) = EnginePlan_Number(35) * mCell(P_CPI)
    If age >= 50 Then
        mFact(k, FACT_SAVINGS_CAPACITY_PRIMARY) = limit + catchup
    Else
        mFact(k, FACT_SAVINGS_CAPACITY_PRIMARY) = limit + 0
    End If
    mFact(k, FACT_SAVINGS_CAPACITY_SPOUSE) = 0
    If hasSpouse Then
        If spouseAge >= 50 Then
            mFact(k, FACT_SAVINGS_CAPACITY_SPOUSE) = limit + catchup
        Else
            mFact(k, FACT_SAVINGS_CAPACITY_SPOUSE) = limit + 0
        End If
    End If
    mFact(k, FACT_ROTH_PHASEOUT_PRESENT) = present
    mFact(k, FACT_ROTH_PHASEOUT_LOW) = low
    mFact(k, FACT_ROTH_PHASEOUT_HIGH) = high
    mFact(k, FACT_SAVINGS_SHARE) = 1
    If hasSpouse Then mFact(k, FACT_SAVINGS_SHARE) = EnginePlan_Number(91)
    mFact(k, FACT_RMD_DIVISOR) = divisorValue
    mFact(k, FACT_SEPP_WINDOW) = OneIf(sepp)
    mFact(k, FACT_DATING_RATE) = mDatingRate(k)
    mFact(k, FACT_DEFERRAL_BY_OWNER_PRIMARY) = mSaved(1)
    mFact(k, FACT_DEFERRAL_BY_OWNER_SPOUSE) = mSaved(2)
    mFact(k, FACT_PRIMARY_HSA_CONTRIBUTION) = mCell(P_HSA)
    If EnginePlan_Number(121) = 2 And hasSpouse Then mFact(k, FACT_PRIMARY_HSA_CONTRIBUTION) = 0
    mFact(k, FACT_BENEFIT_BY_OWNER_PRIMARY) = mCell(P_RECEIVED_PRIMARY)
    mFact(k, FACT_BENEFIT_BY_OWNER_SPOUSE) = mCell(P_RECEIVED_SPOUSE)
    For j = 1 To LIMIT_TOTAL
        mFact(k, FACT_CONTRIBUTION_LIMITS_DEFERRAL + j - 1) = mLimit(k, j)
    Next j
    mFact(k, FACT_EARNINGS_TEST_EXEMPT_BEFORE) = mExempt(k, 1)
    mFact(k, FACT_EARNINGS_TEST_EXEMPT_DURING) = mExempt(k, 2)
End Sub

' Port of facts.plan_facts: every year's facts at full precision. With onSamples False every
' plan year has the entered inflation rate; with it True each has its rate in the Samples
' block. The 38 computed law cells are put in place first (EnginePolicy_LawCells).
' Rule: both engines build the same facts by the same arithmetic, in the same order.
' Source: record:parity-contract
' Python: risk_engine.facts:plan_facts
Public Sub EngineFacts_Build(ByVal onSamples As Boolean)
    Dim unused(0 To 0) As Double
    PrepareFacts onSamples, False, 0, unused
End Sub

' Build the facts for given yearly prices and a given last age.
' Rule: an in-memory path replaces both prices and the end age without modifying the plan or Samples.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.market:priced_model
Public Sub EngineFacts_PricePath(ByVal lastAge As Double, ByRef prices() As Double)
    PrepareFacts False, True, lastAge, prices
End Sub

' Build every year's facts, after everything that rests on the old ones is dropped.
' Rule: a new calendar invalidates every older quote and annual result, including when the build fails.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.facts:plan_facts
Private Sub PrepareFacts(ByVal onSamples As Boolean, ByVal customPath As Boolean, ByVal lastAge As Double, _
                         ByRef prices() As Double)
    Dim k As Long
    Dim j As Long
    EngineFacts_Reset
    EnginePolicy_LawCells
    Calendar onSamples, customPath, lastAge, prices
    InputRows
    Assumptions
    WithdrawalStart
    WithdrawalDivisors
    ContributionLimits
    EarningsExempt
    OpeningPosition
    If mYearTotal > 0 Then ReDim mFact(1 To mYearTotal, 1 To FACT_TOTAL)
    ReDim mSavedCells(0 To mYearTotal, 1 To SAVED_TOTAL)
    For k = 1 To mYearTotal
        YearCells k
        For j = 1 To SAVED_TOTAL
            mSavedCells(k, j) = mCell(j)
        Next j
        YearFacts k
    Next k
    BindPayroll
    mBasePrices = Not onSamples And Not customPath
    mPrepared = True
End Sub

' Whether the facts rest on the entered inflation rate.
' Rule: neither sample prices nor a market tape can supply a base comparison.
' Source: record:the-year-opening-in-vba
Public Function EngineFacts_BasePrices() As Boolean
    EngineFacts_BasePrices = mPrepared And mBasePrices
End Function

' How many plan years the facts hold.
' In Python: len(PlanFacts.years) of facts.plan_facts.
' Rule: facts are read only from a complete build on the current inputs.
' Source: record:written-rows-close-the-display-boundary
Public Function EngineFacts_YearTotal() As Long
    If Not mPrepared Then Refuse "Rebuild projection inputs."
    EngineFacts_YearTotal = mYearTotal
End Function

' One fact of plan year k (1 to EngineFacts_YearTotal) by its place, FACT_YEAR to the last limit.
' In Python: the fields of facts.YearFacts, as engine_fixture.expected_facts writes them.
' Rule: facts are read only from a complete build, and a year outside it is refused.
' Source: record:written-rows-close-the-display-boundary
Public Function EngineFacts_Year(ByVal k As Long, ByVal place As Long) As Double
    If Not mPrepared Then Refuse "Rebuild projection inputs."
    If k < 1 Or k > mYearTotal Then Refuse "No such plan year."
    EngineFacts_Year = mFact(k, place)
End Function

' One opening fact by its place, OPENING_YEAR to OPENING_TAX_PAYABLE.
' In Python: the fields of facts.OpeningFacts.
' Rule: facts are read only from a complete build on the current inputs.
' Source: record:written-rows-close-the-display-boundary
Public Function EngineFacts_Opening(ByVal place As Long) As Double
    If Not mPrepared Then Refuse "Rebuild projection inputs."
    EngineFacts_Opening = mOpening(place)
End Function

' One assumption by its place, ASSUME_RETURNS_WORKING_TAXABLE to ASSUME_YEARS.
' In Python: the fields of facts.Assumptions.
' Rule: facts are read only from a complete build on the current inputs.
' Source: record:written-rows-close-the-display-boundary
Public Function EngineFacts_Assume(ByVal place As Long) As Double
    If Not mPrepared Then Refuse "Rebuild projection inputs."
    EngineFacts_Assume = mAssume(place)
End Function

' ---- Confirmed payroll: tools/risk_engine/annual_payroll.py ----

' Whole cents as dollars: one division by 100, as each amount of AnnualPay.from_quote is made.
' Rule: a whole number of cents becomes dollars by one correctly rounded division.
' Source: record:exact-cents-in-vba
Private Function Dollars(ByVal cents As Double) As Double
    Dollars = cents / 100
End Function

' Port of annual_payroll._cents for a wage below WAGE_LIMIT: Decimal(str(x)) rounded half up
' at two places. str(x) is the shortest decimal text that reads back as x, so it is at or past a
' half-cent bound (2c + 1) / 200 exactly when x is at or past the double nearest that bound: the
' bound has at most 15 digits, so it is the shortest text of its own double, and the shortest
' text rises with x. The cents are therefore the first c whose upper bound is above |x|. The
' search starts one below Int(|x| * 100), which the product's rounding cannot push past the
' answer. A negative wage rounds away from zero, and a zero result is the plain zero, as int() gives.
' Rule: wages are rounded to the cent half up on their shortest decimal text, as Python rounds them.
' Source: record:confirmed-payroll-results-k-3p
' Python: risk_engine.annual_payroll:_cents
Private Function WageCents(ByVal x As Double) As Double
    Dim size As Double
    Dim c As Double
    size = Abs(x)
    c = MaxOf(0, Int(size * 100) - 1)
    Do While size >= (2 * c + 1) / 200
        c = c + 1
    Loop
    If x < 0 Then
        If c > 0 Then c = -c
    End If
    WageCents = c
End Function

' The payroll column of one owner: the primary's, or the spouse's PAYROLL_OWNER_COLUMNS further on.
' In Python: the attribute of quote.primary or quote.spouse.
' Rule: the spouse's cells of the Payroll block are never read from the primary's columns.
' Source: record:confirmed-payroll-results-k-3p
Private Function OwnerColumn(ByVal owner As Long, ByVal primaryColumn As Long) As Long
    OwnerColumn = primaryColumn
    If owner = 2 Then OwnerColumn = primaryColumn + PAYROLL_OWNER_COLUMNS
End Function

' One whole amount of one owner's receipt in payroll row r.
' In Python: an int attribute of a PayrollEarnerQuote or of its workplace or hsa quote.
' Rule: a receipt's amount is read in whole cents from the column of its own person.
' Source: record:confirmed-payroll-results-k-3p
Private Function OwnerCents(ByVal r As Long, ByVal owner As Long, ByVal primaryColumn As Long) As Double
    OwnerCents = EnginePlan_PayrollWhole(r, OwnerColumn(owner, primaryColumn))
End Function

' Whether one owner of payroll row r has a workplace plan, or a health savings account.
' In Python: "earner.workplace is not None" and "earner.hsa is not None".
' Rule: a person without a plan or an account has no amount there, so this is read first.
' Source: record:confirmed-payroll-results-k-3p
Private Function OwnerHas(ByVal r As Long, ByVal owner As Long, ByVal primaryColumn As Long) As Boolean
    OwnerHas = EnginePlan_PayrollFlag(r, OwnerColumn(owner, primaryColumn))
End Function

' Port of AnnualPay.from_quote: check the receipt in payroll row r against plan year k, then
' compute the year's payroll values. Each refusal has Python's reason and comes in Python's order.
' Rule: a receipt must match the year's date, state, filing status, ages and wages, or it is refused.
' Source: record:confirmed-payroll-results-k-3p
' Python: risk_engine.annual_payroll:AnnualPay.from_quote
Private Sub YearPay(ByVal k As Long, ByVal r As Long)
    Dim california As Boolean
    Dim joint As Boolean
    Dim hasFixed As Boolean
    Dim unverified As Boolean
    Dim owners As Long
    Dim owner As Long
    Dim quoteYear As Double
    Dim limit As Double
    Dim wage(1 To 2) As Double
    Dim observed(1 To 2) As Double
    Dim federal As Double
    Dim ordinary As Double
    Dim stateWages As Double
    Dim payroll As Double
    Dim sdi As Double
    Dim traditional As Double
    Dim match As Double
    Dim hsa As Double
    california = EnginePlan_PayrollIsText(r, PAYROLL_COLUMN_STATE, "CA")
    If Not california Then
        If Not EnginePlan_PayrollIsText(r, PAYROLL_COLUMN_STATE, "FL") Then
            If Not EnginePlan_PayrollIsText(r, PAYROLL_COLUMN_STATE, "KS") Then
                If Not EnginePlan_PayrollIsText(r, PAYROLL_COLUMN_STATE, "TX") Then
                    Refuse "The annual payroll adapter requires a reviewed state."
                End If
            End If
        End If
    End If
    joint = (mFact(k, FACT_FILING_STATUS) = CODE_FILING_STATUS_MFJ)
    quoteYear = EnginePlan_PayrollWhole(r, PAYROLL_COLUMN_QUOTE_YEAR)
    If quoteYear <> mFact(k, FACT_YEAR) Then Refuse "Payroll must match the annual return year, filing status and state."
    If joint Then
        If Not EnginePlan_PayrollIsText(r, PAYROLL_COLUMN_FILING_STATUS, "MFJ") Then
            Refuse "Payroll must match the annual return year, filing status and state."
        End If
    ElseIf Not EnginePlan_PayrollIsText(r, PAYROLL_COLUMN_FILING_STATUS, "Single") Then
        Refuse "Payroll must match the annual return year, filing status and state."
    End If
    If EnginePlan_PayrollHas(r, PAYROLL_COLUMN_PRIMARY_CALIFORNIA_WAGES) <> california Then
        Refuse "Payroll must match the annual return year, filing status and state."
    End If
    owners = 1
    If EnginePlan_PayrollFlag(r, PAYROLL_COLUMN_SPOUSE) Then owners = 2
    If (owners = 2) <> joint Then Refuse "Payroll must match the confirmed year-end ages for each active owner."
    For owner = 1 To owners
        If Not EnginePlan_PayrollHas(r, OwnerColumn(owner, PAYROLL_COLUMN_PRIMARY_AGE)) Then
            Refuse "Payroll must match the confirmed year-end ages for each active owner."
        End If
    Next owner
    If OwnerCents(r, 1, PAYROLL_COLUMN_PRIMARY_AGE) <> mFact(k, FACT_AGE) Then
        Refuse "Payroll must match the confirmed year-end ages for each active owner."
    End If
    If joint Then
        If OwnerCents(r, 2, PAYROLL_COLUMN_PRIMARY_AGE) <> mFact(k, FACT_SPOUSE_AGE) Then
            Refuse "Payroll must match the confirmed year-end ages for each active owner."
        End If
    End If
    wage(1) = mFact(k, FACT_PRIMARY_WAGES)
    wage(2) = mFact(k, FACT_SPOUSE_WAGES)
    limit = 1000000
    limit = limit * 1000000
    observed(2) = 0
    For owner = 1 To 2
        If Not (Abs(wage(owner)) < limit) Then
            Refuse "Payroll cannot be matched with projected wages of a trillion dollars or more."
        End If
        If owner <= owners Then observed(owner) = OwnerCents(r, owner, PAYROLL_COLUMN_PRIMARY_GROSS)
    Next owner
    If observed(1) <> WageCents(wage(1)) Then Refuse "Payroll must match the projected wages for each earner."
    If observed(2) <> WageCents(wage(2)) Then Refuse "Payroll must match the projected wages for each earner."
    hasFixed = False
    unverified = (quoteYear <> FIXED_POSTING_YEAR Or california)
    For owner = 1 To owners
        If OwnerHas(r, owner, PAYROLL_COLUMN_PRIMARY_WORKPLACE) Then
            If OwnerCents(r, owner, PAYROLL_COLUMN_PRIMARY_COMMITTED) <> 0 Then
                Refuse "Payroll must classify existing committed contributions before posting them."
            End If
            If EnginePlan_PayrollHas(r, OwnerColumn(owner, PAYROLL_COLUMN_PRIMARY_FIXED_EMPLOYER)) Then hasFixed = True
            If OwnerCents(r, owner, PAYROLL_COLUMN_PRIMARY_ROTH) <> 0 Then unverified = True
        End If
        If OwnerHas(r, owner, PAYROLL_COLUMN_PRIMARY_HSA) Then unverified = True
    Next owner
    If hasFixed And unverified Then Refuse "Confirmed fixed employer deposits require a verified annual posting."
    federal = 0
    stateWages = 0
    traditional = 0
    match = 0
    hsa = 0
    For owner = 1 To owners
        federal = federal + OwnerCents(r, owner, PAYROLL_COLUMN_PRIMARY_FEDERAL_WAGES)
        If california Then
            If EnginePlan_PayrollHas(r, OwnerColumn(owner, PAYROLL_COLUMN_PRIMARY_CALIFORNIA_WAGES)) Then
                stateWages = stateWages + OwnerCents(r, owner, PAYROLL_COLUMN_PRIMARY_CALIFORNIA_WAGES)
            End If
        End If
        If OwnerHas(r, owner, PAYROLL_COLUMN_PRIMARY_WORKPLACE) Then
            traditional = traditional + OwnerCents(r, owner, PAYROLL_COLUMN_PRIMARY_TRADITIONAL)
            match = match + OwnerCents(r, owner, PAYROLL_COLUMN_PRIMARY_MATCH)
            mPay(k, PAY_WORKPLACE_ROTH_PRIMARY + owner - 1) = Dollars(OwnerCents(r, owner, PAYROLL_COLUMN_PRIMARY_ROTH))
            If hasFixed Then
                If EnginePlan_PayrollHas(r, OwnerColumn(owner, PAYROLL_COLUMN_PRIMARY_FIXED_EMPLOYER)) Then
                    mPay(k, PAY_FIXED_EMPLOYER_CENTS_BY_OWNER_PRIMARY + owner - 1) = _
                        OwnerCents(r, owner, PAYROLL_COLUMN_PRIMARY_FIXED_EMPLOYER)
                End If
            End If
        End If
        If OwnerHas(r, owner, PAYROLL_COLUMN_PRIMARY_HSA) Then
            hsa = hsa + OwnerCents(r, owner, PAYROLL_COLUMN_PRIMARY_HSA_DEPOSIT)
        End If
    Next owner
    ordinary = federal - EnginePlan_PayrollWhole(r, PAYROLL_COLUMN_DIRECT_HSA)
    payroll = EnginePlan_PayrollWhole(r, PAYROLL_COLUMN_SOCIAL_SECURITY) + EnginePlan_PayrollWhole(r, PAYROLL_COLUMN_MEDICARE) _
        + EnginePlan_PayrollWhole(r, PAYROLL_COLUMN_ADDITIONAL_MEDICARE)
    sdi = EnginePlan_PayrollWhole(r, PAYROLL_COLUMN_SDI)
    mPay(k, PAY_PRE_TAX_CASH) = Dollars(EnginePlan_PayrollWhole(r, PAYROLL_COLUMN_NET_CASH) + payroll + sdi)
    mPay(k, PAY_FEDERAL_INCOME) = Dollars(ordinary)
    mPay(k, PAY_FEDERAL_COMPENSATION) = Dollars(federal)
    If california Then mPay(k, PAY_CALIFORNIA_ADDBACK) = Dollars(stateWages - ordinary)
    mPay(k, PAY_FEDERAL_PAYROLL_TAX) = Dollars(payroll)
    mPay(k, PAY_SDI) = Dollars(sdi)
    mPay(k, PAY_TRADITIONAL_DEFERRAL) = Dollars(traditional)
    mPay(k, PAY_EMPLOYER_MATCH) = Dollars(match)
    mPay(k, PAY_HSA_DEPOSIT) = Dollars(hsa)
    mPay(k, PAY_FIXED_EMPLOYER_CENTS_BY_OWNER_PRESENT) = OneIf(hasFixed)
    mPayHeld(k) = True
End Sub

' Port of the payroll part of AnnualModel._bind: with a Payroll block, every working year has
' its row and every row its working year, then each receipt is bound in year order.
' Rule: with confirmed payroll, each working year has exactly one receipt and no other year has any.
' Source: record:confirmed-payroll-results-k-3p
Private Sub BindPayroll()
    Dim k As Long
    Dim r As Long
    Dim total As Long
    Dim bound As Long
    Erase mPayHeld
    Erase mPay
    If mYearTotal < 1 Then
        If EnginePlan_PayrollTotal() > 0 Then Refuse "Confirm dated payroll for every working year."
        Exit Sub
    End If
    ReDim mPayHeld(1 To mYearTotal)
    ReDim mPay(1 To mYearTotal, 1 To PAY_TOTAL)
    total = EnginePlan_PayrollTotal()
    If total = 0 Then Exit Sub
    bound = 0
    For k = 1 To mYearTotal
        If mFact(k, FACT_WORKING) = 1 Then
            bound = bound + 1
            If bound > total Then Refuse "Confirm dated payroll for every working year."
            If EnginePlan_PayrollWhole(bound, PAYROLL_COLUMN_YEAR) <> mFact(k, FACT_YEAR) Then
                Refuse "Confirm dated payroll for every working year."
            End If
        End If
    Next k
    If bound <> total Then Refuse "Confirm dated payroll for every working year."
    r = 0
    For k = 1 To mYearTotal
        If mFact(k, FACT_WORKING) = 1 Then
            r = r + 1
            YearPay k, r
        End If
    Next k
End Sub

' True when plan year k has confirmed payroll.
' In Python: "year in AnnualModel.confirmed_payroll", the test of AnnualModel._payroll_for_period.
' Rule: payroll values exist only in confirmed years, which are the working years.
' Source: record:confirmed-payroll-results-k-3p
Public Function EngineFacts_PayConfirmed(ByVal k As Long) As Boolean
    If Not mPrepared Then Refuse "Rebuild projection inputs."
    If k < 1 Or k > mYearTotal Then Refuse "No such plan year."
    EngineFacts_PayConfirmed = mPayHeld(k)
End Function

' One payroll value of a confirmed plan year k by its place, PAY_PRE_TAX_CASH to PAY_FIXED_EMPLOYER_CENTS_BY_OWNER_SPOUSE.
' In Python: the fields of annual_payroll.AnnualPay, as engine_fixture.payroll_values writes them. The fixed
' employer deposits are a present flag and one amount an owner, zero for an owner with none.
' Rule: payroll values exist only in confirmed years; any other year is refused.
' Source: record:confirmed-payroll-results-k-3p
Public Function EngineFacts_Pay(ByVal k As Long, ByVal place As Long) As Double
    If Not EngineFacts_PayConfirmed(k) Then Refuse "The plan year has no confirmed payroll."
    EngineFacts_Pay = mPay(k, place)
End Function

' Drop the facts and all pricing that rests on them.
' Rule: an input edit or failed rebuild also retires all dependent pricing and saved rows.
' Source: record:the-year-opening-in-vba
Public Sub EngineFacts_Reset()
    mIndexFailureYear = 0
    mPrepared = False
    mBasePrices = False
    Erase mFact
    Erase mSavedCells
    EnginePolicy_Reset
End Sub

' Whether a complete set of facts is loaded.
' Rule: only a complete build on current inputs can feed the next stage, including an empty horizon.
' Source: record:the-year-opening-in-vba
Public Function EngineFacts_Ready() As Boolean
    EngineFacts_Ready = mPrepared
End Function

' One kept cell of plan year k.
' Rule: keep each year's entered and priced cells before constructing the next year.
' Source: record:the-year-opening-in-vba
Public Function EngineFacts_Saved(ByVal k As Long, ByVal j As Long) As Double
    If Not mPrepared Or k < 1 Or k > mYearTotal Or j < 1 Or j > SAVED_TOTAL Then
        Err.Raise ENGINE_ERROR, "EngineFacts", "No saved fact cell."
    End If
    EngineFacts_Saved = mSavedCells(k, j)
End Function

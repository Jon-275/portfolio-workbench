Attribute VB_Name = "EngineStatePolicy"
Option Explicit

Private mPrepared As Boolean

' The state part of each year's tax policy, from the entered inputs: the state policy the
' workbook names, the year's own facts and the law cells. Kernel code: it touches no sheet and
' no file. Python: risk_engine.tax.TaxTables.for_year (the state part, the Kansas candidate's
' checks and the bracket rates and bases that follow from the floors) and the year's state
' schedules (risk_engine.state_schedules.year_schedules).
'
' States: no policy selected (the facts mode: EnginePolicy prices the federal part alone); a
' policy selected (EngineStatePolicy_Select) and the state law constants set
' (EngineStatePolicy_SetLaw); every year priced (EngineStatePolicy_Build) with a status each:
' PS_PRICED, or the first reason Python's for_year raises for that year. A refused year keeps
' no values that are read.
'
' Invariants: each value is the one for_year builds, by hex; every policy for_year knows has a
' code, and only the workbook catalog's (codes 1 to SP_ADMITTED_LAST) are admitted from a
' workbook (EngineStatePolicy_Admitted); amounts that are not whole numbers in binary arrive
' through the exact transport as the state law vector (port rules 10 to 12), never as literals.
'
' Values are kept for one path: the facts EngineFacts_Build last computed.

Private Const POLICY_FAULT As Long = 20811

' The state policies for_year prices, by code. 1 to 7 are the workbook catalog
' (state_policy.TABLE_POLICIES and ca-individual-v1); 8 and 9 no workbook input reaches. The Missouri
' owner preview is not one: TaxTables refuses it, and the annual model prices its federal part on
' Florida's policy and its state tax by the at-par quote, which EngineQuote refuses as NeedsReview.
Public Const SP_NONE As Long = 0
Public Const SP_FLORIDA As Long = 1
Public Const SP_TEXAS As Long = 2
Public Const SP_CALIFORNIA As Long = 3
Public Const SP_CALIFORNIA_V1 As Long = 4
Public Const SP_KANSAS As Long = 5
Public Const SP_OREGON As Long = 6
Public Const SP_MISSOURI As Long = 7
Public Const SP_KANSAS_CANDIDATE As Long = 8
Public Const SP_KANSAS_PLANNING As Long = 9
Public Const SP_ADMITTED_LAST As Long = 7

' The state kind of a year, as the quote facts name it (STATE_KIND); 5 is the Kansas candidate.
Public Const SK_NONE As Long = 0
Public Const SK_CALIFORNIA As Long = 1
Public Const SK_KANSAS As Long = 2
Public Const SK_OREGON As Long = 3
Public Const SK_MISSOURI As Long = 4
Public Const SK_KANSAS_CANDIDATE As Long = 5

' A year's status: priced, or the reason for_year refuses it (tests/engine_policy_fixture.STATUS).
Public Const PS_PRICED As Long = 0
Public Const PS_KANSAS_ONLY_2027 As Long = 1
Public Const PS_KANSAS_YEAR_RANGE As Long = 2
Public Const PS_KANSAS_UNPUBLISHED As Long = 3
Public Const PS_KANSAS_NOT_FINITE As Long = 4
Public Const PS_KANSAS_FIRST_PROJECTION As Long = 5
Public Const PS_KANSAS_AGES As Long = 6
Public Const PS_LAW_MISSING As Long = 7
Public Const PS_FLOORS As Long = 8

' The places of a year's state policy values (tests/parity_fields.STATE_POLICY_FIELDS); a run of
' values is named by its first place.
Public Const SPV_ORDINARY_RATE_1 As Long = 1
Public Const SPV_ORDINARY_BASE_1 As Long = 8
Public Const SPV_GAINS_RATE_1 As Long = 15
Public Const SPV_GAINS_BASE_1 As Long = 18
Public Const SPV_STATE_KIND As Long = 21
Public Const SPV_CA_DEDUCTION As Long = 22
Public Const SPV_CA_FLOOR_1 As Long = 23
Public Const SPV_CA_RATE_1 As Long = 32
Public Const SPV_CA_BASE_1 As Long = 41
Public Const SPV_CA_SURTAX_THRESHOLD As Long = 50
Public Const SPV_CA_SURTAX_RATE As Long = 51
Public Const SPV_CA_CREDIT As Long = 52
Public Const SPV_CA_CREDIT_COUNT As Long = 53
Public Const SPV_CA_CREDIT_THRESHOLD As Long = 54
Public Const SPV_CA_CREDIT_REDUCTION As Long = 55
Public Const SPV_CA_CREDIT_STEP As Long = 56
Public Const SPV_CA_HAS_SDI_RATE As Long = 57
Public Const SPV_CA_SDI_RATE As Long = 58
Public Const SPV_CA_POLICY_V1 As Long = 59
Public Const SPV_CA_STEPS_REVIEW As Long = 60
Public Const SPV_STATE_YEAR As Long = 61
Public Const SPV_STATE_FIRST_YEAR As Long = 62
Public Const SPV_STATE_JOINT As Long = 63
Public Const SPV_STATE_PRIMARY_AGE As Long = 64
Public Const SPV_STATE_SPOUSE_AGE As Long = 65
Public Const SPV_STATE_TAX_INDEX As Long = 66
Public Const SPV_STATE_INFLATION As Long = 67
Public Const SPV_STATE_FEDERAL_DEDUCTION As Long = 68
Public Const SPV_STATE_WAGE_BASE As Long = 69
Public Const SPV_KS_DEDUCTION As Long = 70
Public Const SPV_KS_EXEMPTION As Long = 71
Public Const SPV_OR_DEDUCTION As Long = 72
Public Const SPV_MO_PENSION_CAP As Long = 73
Public Const SPV_MO_PENSION_LIMIT As Long = 74
Public Const SPV_MO_DEDUCTION_CAP As Long = 75
Public Const SPV_KS_TAX_YEAR As Long = 76
Public Const SPV_KS_SOURCE_YEAR As Long = 77
Public Const SPV_KS_PROJECTED As Long = 78
Public Const SPV_SCHEDULE_COUNT As Long = 79
Public Const SPV_TOTAL As Long = 79

' The places of the state law vector (tests/engine_policy_fixture.STATE_LAW); a run is named by its first place.
Public Const SL_CA_THRESHOLD_GROWTH As Long = 1
Public Const SL_CA_INCOME_YEAR As Long = 2
Public Const SL_CA_SDI_YEAR As Long = 3
Public Const SL_KS_SINGLE_DEDUCTION As Long = 4
Public Const SL_KS_JOINT_DEDUCTION As Long = 8
Public Const SL_KS_LOWER_RATE As Long = 12
Public Const SL_KS_UPPER_RATE As Long = 13
Public Const SL_KS_FIRST_YEAR As Long = 14
Public Const SL_KS_CONFIRMED_LAST As Long = 15
Public Const SL_KS_LAST_YEAR As Long = 16
Public Const SL_KS_AGE As Long = 17
Public Const SL_OR_FIRST_YEAR As Long = 18
Public Const SL_OR_SINGLE_DEDUCTION As Long = 19
Public Const SL_OR_JOINT_DEDUCTION As Long = 20
Public Const SL_OR_EXEMPTION_CREDIT As Long = 21
Public Const SL_OR_CAP_STEP_1 As Long = 22
Public Const SL_OR_CAP_TIER_1 As Long = 28
Public Const SL_OR_SINGLE_AGE_ADDITION As Long = 33
Public Const SL_OR_JOINT_AGE_ADDITION As Long = 34
Public Const SL_OR_EXEMPTION_LIMIT As Long = 35
Public Const SL_OR_LOWER_RATE As Long = 36
Public Const SL_OR_STEP_1 As Long = 37
Public Const SL_OR_AGE As Long = 40
Public Const SL_OR_SINGLE_FLOOR_1 As Long = 41
Public Const SL_OR_SINGLE_TOP As Long = 43
Public Const SL_OR_DEDUCTION_MULTIPLE As Long = 44
Public Const SL_OR_BRACKET_MULTIPLE As Long = 45
Public Const SL_OR_INDEX_GUARD As Long = 46
Public Const SL_OR_CHART_RATE_1 As Long = 47
Public Const SL_OR_CHART_ROUNDED As Long = 51
Public Const SL_MO_FIRST_YEAR As Long = 52
Public Const SL_MO_TIER_BOUND_1 As Long = 53
Public Const SL_MO_TIER_RATE_1 As Long = 57
Public Const SL_MO_BOUND_1 As Long = 62
Public Const SL_MO_BASE_1 As Long = 69
Public Const SL_MO_RATE_1 As Long = 77
Public Const SL_MO_PENSION_CAP As Long = 85
Public Const SL_MO_PENSION_SINGLE_LIMIT As Long = 86
Public Const SL_MO_PENSION_COMBINED_LIMIT As Long = 87
Public Const SL_MO_DEDUCTION_CAP_SINGLE As Long = 88
Public Const SL_MO_DEDUCTION_CAP_JOINT As Long = 89
Public Const SL_ISCLOSE_RELATIVE As Long = 90
Public Const SL_TOTAL As Long = 90

' Rule codes of the state schedules: their places in schedule_rules.RULES (EngineQuote holds every code).
Private Const COLUMN_B As Long = 2
Private Const COLUMN_C As Long = 3
Private Const COLUMN_D As Long = 4
Private Const COLUMN_E As Long = 5
Private Const OWNER_LEFT_CODE As Long = 1
Private Const OWNER_RIGHT_CODE As Long = 2
' The second California schedule uses a fixed record above CA_DENSE_KNOTS.

Private mCode As Long
Private mLaw(1 To 90) As Double
Private mLawSet As Boolean
Private mYearTotal As Long
' Public for the annual loop, which reads it with the module in front. Only this module writes it (port rule 25).
' EngineStatePolicy_Reset erases it, and mRows below, with mPrepared.
Public mValue() As Double
Private mCaBase() As Long
Private mStatus() As Long
Public mRows() As Double
Private mRowTotal As Long

' Stop with an internal fault: a use out of order. Never a refusal of a year.
' Rule: a use out of order is a fault of the program, so it stops the run and changes no result.
' Source: record:run-states-and-invariants
Private Sub Fault(ByVal reason As String)
    Err.Raise POLICY_FAULT, "EngineStatePolicy", reason
End Sub

' Whether a number is finite: infinity and not-a-number fail x - x = 0.
' Rule: a number is tested before it is used, because no step may produce infinity.
' Source: record:vba-port-rules
Private Function IsFiniteNumber(ByVal x As Double) As Boolean
    IsFiniteNumber = (x - x = 0)
End Function

' Python's max(a, b): b only when it is larger, so a tie returns the first argument.
' Rule: on a tie the first argument is kept, as Python's max does.
' Source: record:vba-port-rules
Private Function MaxOf(ByVal a As Double, ByVal b As Double) As Double
    If b > a Then
        MaxOf = b
    Else
        MaxOf = a
    End If
End Function

' Python's min(a, b): b only when it is smaller, so a tie returns the first argument.
' Rule: on a tie the first argument is kept, as Python's min does.
' Source: record:vba-port-rules
Private Function MinOf(ByVal a As Double, ByVal b As Double) As Double
    If b < a Then
        MinOf = b
    Else
        MinOf = a
    End If
End Function

' Port of tax._whole_dollars: floor(amount + 0.5), halves up; never Round.
' Rule: a half dollar rounds up, by Int, which rounds toward minus infinity as math.floor does.
' Source: record:vba-port-rules
' Python: risk_engine.tax:_whole_dollars
Private Function WholeDollars(ByVal amount As Double) As Double
    WholeDollars = Int(amount + 0.5)
End Function

' Port of oregon_shared_quote._floor: floor((value + INDEX_GUARD) / multiple) * multiple.
' Rule: an indexed amount rounds down to its multiple after a guard of 1e-9 dollars is added.
' Source: record:oregon-indexing-basis-unit-or-1
Private Function FloorMultiple(ByVal value As Double, ByVal multiple As Double) As Double
    FloorMultiple = Int((value + mLaw(SL_OR_INDEX_GUARD)) / multiple) * multiple
End Function

' Port of oregon_shared_quote._nearest: floor(value + INDEX_GUARD + 0.5), a half up.
' Rule: the credit rounds to the nearest dollar, a half up, after a guard of 1e-9 dollars.
' Source: record:oregon-indexing-basis-unit-or-1
Private Function NearestDollar(ByVal value As Double) As Double
    NearestDollar = Int(value + mLaw(SL_OR_INDEX_GUARD) + 0.5)
End Function

' One of Oregon's Single bracket floors for a year (oregon_shared_quote.amounts): the 2026 floor times the
' index, never below the 2026 floor, rounded down to 50 and stopped at the unindexed top floor.
' Rule: a floor never falls below 2026, rounds down to 50 dollars and stops at 125,000 a filer.
' Source: record:oregon-indexing-basis-unit-or-1, law:or.chart.upper_bounds.mfj
Private Function OregonFloor(ByVal index As Double, ByVal which As Long) As Double
    OregonFloor = MinOf(FloorMultiple(mLaw(SL_OR_SINGLE_FLOOR_1 + which - 1) * MaxOf(1, index), _
        mLaw(SL_OR_BRACKET_MULTIPLE)), mLaw(SL_OR_SINGLE_TOP))
End Function

' Port of math.isclose(a, b, rel_tol) with no absolute tolerance, in CPython's order.
' Rule: a comparison that Python makes is made the same way, in the same order.
' Source: record:parity-contract
Private Function IsClose(ByVal a As Double, ByVal b As Double) As Boolean
    Dim diff As Double
    If a = b Then
        IsClose = True
        Exit Function
    End If
    If Not IsFiniteNumber(a) Or Not IsFiniteNumber(b) Then
        IsClose = False
        Exit Function
    End If
    diff = Abs(b - a)
    IsClose = (diff <= Abs(mLaw(SL_ISCLOSE_RELATIVE) * b)) Or (diff <= Abs(mLaw(SL_ISCLOSE_RELATIVE) * a))
End Function

' Port of state_policy._resolve_policy over every policy for_year prices: the code of a
' jurisdiction and version, or a refusal. In Python: tests/engine_policy_fixture.POLICIES.
' Rule: a state and version that no policy has is refused, never priced as another state.
' Source: record:written-rows-close-the-display-boundary
Public Function EngineStatePolicy_Resolve(ByVal jurisdiction As String, ByVal version As String) As Long
    Dim code As Long
    code = SP_NONE
    If jurisdiction = "FL" And version = "fl-individual-v1" Then code = SP_FLORIDA
    If jurisdiction = "TX" And version = "tx-individual-v1" Then code = SP_TEXAS
    If jurisdiction = "CA" And version = "ca-individual-v2" Then code = SP_CALIFORNIA
    If jurisdiction = "CA" And version = "ca-individual-v1" Then code = SP_CALIFORNIA_V1
    If jurisdiction = "KS" And version = "ks-individual-v1" Then code = SP_KANSAS
    If jurisdiction = "OR" And version = "or-individual-v1" Then code = SP_OREGON
    If jurisdiction = "MO" And version = "mo-individual-v1" Then code = SP_MISSOURI
    If jurisdiction = "KS" And version = "ks-individual-2027-candidate-v1" Then code = SP_KANSAS_CANDIDATE
    If jurisdiction = "KS" And version = "ks-individual-2027-nominal-v1" Then code = SP_KANSAS_PLANNING
    If code = SP_NONE Then Err.Raise ENGINE_ERROR, "EngineStatePolicy", "Unsupported state tax policy."
    EngineStatePolicy_Resolve = code
End Function

' Whether a workbook can name this policy: the catalog state_policy.resolve_table_state_policy reads.
' The Kansas candidate and the Kansas nominal planning policy are priced here for policy parity, but
' no workbook input reaches them (the K-4a reachability proof).
' Rule: a workbook run accepts only the catalog of six states.
' Source: record:written-rows-close-the-display-boundary
Public Function EngineStatePolicy_Admitted(ByVal code As Long) As Boolean
    EngineStatePolicy_Admitted = (code >= SP_FLORIDA And code <= SP_ADMITTED_LAST)
End Function

' Select the plan's state policy before its federal policy is priced: the Kansas candidate sets
' the federal factor of its confirmed years to 1 (EnginePolicy_SelectKansas).
' Rule: another policy retires the facts and every price built on them.
' Source: record:written-rows-close-the-display-boundary
Public Sub EngineStatePolicy_Select(ByVal code As Long)
    EngineMarket_InputsChanged
    EngineFacts_Reset
    If code < SP_NONE Or code > SP_KANSAS_PLANNING Then Fault "No such state policy."
    mCode = code
    If code = SP_KANSAS_CANDIDATE Then
        EnginePolicy_SelectKansas 1
    ElseIf code = SP_KANSAS_PLANNING Then
        EnginePolicy_SelectKansas 2
    Else
        EnginePolicy_SelectKansas 0
    End If
End Sub

' Set the state law constants from the exact transport, in STATE_LAW order.
' Rule: all 90 policy values are set before the facts are built.
' Source: record:written-rows-close-the-display-boundary
Public Sub EngineStatePolicy_SetLaw(ByRef values() As Double, ByVal total As Long)
    Dim k As Long
    EngineMarket_InputsChanged
    EngineStatePolicy_Reset
    mLawSet = False
    If total <> SL_TOTAL Then Fault "The state law vector does not hold its 90 numbers."
    If LBound(values) > 1 Or UBound(values) < SL_TOTAL Then Fault "Incomplete state law constants."
    For k = 1 To SL_TOTAL
        mLaw(k) = values(k)
    Next k
    mLawSet = True
End Sub

' Keep the first reason a year is refused.
' Rule: the first reason stands, because Python stops at the first.
' Source: record:parity-contract
Private Sub Refuse(ByVal k As Long, ByVal code As Long)
    If mStatus(k) = PS_PRICED Then mStatus(k) = code
End Sub

' One law cell for year k: the number, or zero with the year refused when the cell holds none.
' In Python: the num helper of TaxTables.for_year ("Tax_Tables!cell needs a finite numeric value").
' Rule: law is data in Tax_Tables; a blank cell refuses the year and is not a figure of 0.
' Source: record:engine-modules
Private Function LawCell(ByVal k As Long, ByVal r As Long, ByVal c As Long) As Double
    If EnginePlan.mLawHeld(r, c) Then
        LawCell = EnginePlan.mLaw(r, c)
    Else
        Refuse k, PS_LAW_MISSING
        LawCell = 0
    End If
End Function

' Port of _Brackets.from_slopes: the rates and bases of a chart from its floors and the rate steps of
' column D, starting at row firstRow, read first as for_year reads them. The floors must start at zero and ascend.
' Rule: a band's base is the tax of the bands below it, so a band is read from its floor.
' Source: record:s3-one-state-form
Private Sub FromSlopes(ByVal k As Long, ByVal floorPlace As Long, ByVal length As Long, ByVal firstRow As Long, _
                       ByVal ratePlace As Long, ByVal basePlace As Long, ByVal fromPolicy As Boolean)
    Dim j As Long
    Dim floorValues(1 To 9) As Double
    Dim slopes(1 To 9) As Double
    Dim rate As Double
    Dim running As Double
    For j = 1 To length
        If fromPolicy Then
            floorValues(j) = EnginePolicy.mPolicy(k, floorPlace + j - 1)
        Else
            floorValues(j) = mValue(k, floorPlace + j - 1)
        End If
        If EnginePlan.mLawHeld(firstRow + j - 1, COLUMN_D) Then
            slopes(j) = EnginePlan.mLaw(firstRow + j - 1, COLUMN_D)
        Else
            slopes(j) = LawCell(k, firstRow + j - 1, COLUMN_D)
        End If
    Next j
    If floorValues(1) <> 0 Then Refuse k, PS_FLOORS
    For j = 2 To length
        If floorValues(j - 1) > floorValues(j) Then Refuse k, PS_FLOORS
    Next j
    rate = slopes(1)
    running = 0
    mValue(k, ratePlace) = rate
    mValue(k, basePlace) = running
    For j = 2 To length
        running = running + (floorValues(j) - floorValues(j - 1)) * rate
        rate = rate + slopes(j)
        mValue(k, ratePlace + j - 1) = rate
        mValue(k, basePlace + j - 1) = running
    Next j
End Sub

' Pick the single filer's row or the joint row.
' Rule: each filing status has its own row of the state's one table on Tax_Tables.
' Source: doc:docs/model-methods.md#tax-rates-and-healthcare-credits
Private Function RowFor(ByVal singleFiler As Boolean, ByVal singleRow As Long, ByVal jointRow As Long) As Long
    If singleFiler Then
        RowFor = singleRow
    Else
        RowFor = jointRow
    End If
End Function

' The Kansas candidate's checks of for_year, in its order. Returns False when the year is refused.
' Rule: 2026 and 2027 are confirmed schedules; from 2028 the 2027 amounts are held as a forecast.
' Source: doc:docs/development/model-contracts.md#kansas-funding-estimates
Private Function KansasYear(ByVal k As Long, ByVal calendarYear As Double, ByVal published As Boolean, _
                            ByVal inflation As Double, ByVal taxIndex As Double, ByVal age As Double, _
                            ByVal spouseAge As Double, ByVal singleFiler As Boolean) As Boolean
    Dim projected As Boolean
    Dim confirmed As Double
    KansasYear = False
    If mCode = SP_KANSAS_CANDIDATE And calendarYear <> mLaw(SL_KS_CONFIRMED_LAST) Then
        Refuse k, PS_KANSAS_ONLY_2027
        Exit Function
    End If
    If calendarYear < mLaw(SL_KS_FIRST_YEAR) Or calendarYear > mLaw(SL_KS_LAST_YEAR) Then
        Refuse k, PS_KANSAS_YEAR_RANGE
        Exit Function
    End If
    projected = (calendarYear > mLaw(SL_KS_CONFIRMED_LAST))
    If Not published Then
        Refuse k, PS_KANSAS_UNPUBLISHED
        Exit Function
    End If
    If Not IsFiniteNumber(inflation) Or inflation <= -1 Or Not IsFiniteNumber(taxIndex) Or taxIndex <= 0 Then
        Refuse k, PS_KANSAS_NOT_FINITE
        Exit Function
    End If
    If Not projected Then
        If calendarYear = mLaw(SL_KS_FIRST_YEAR) Then
            confirmed = 1
        Else
            confirmed = 1 + inflation
        End If
        If Not IsClose(taxIndex, confirmed) Then
            Refuse k, PS_KANSAS_FIRST_PROJECTION
            Exit Function
        End If
    End If
    If age < 0 Or spouseAge < 0 Or (singleFiler And spouseAge <> 0) Then
        Refuse k, PS_KANSAS_AGES
        Exit Function
    End If
    mValue(k, SPV_STATE_KIND) = SK_KANSAS_CANDIDATE
    mValue(k, SPV_KS_TAX_YEAR) = calendarYear
    If projected Then
        mValue(k, SPV_KS_SOURCE_YEAR) = mLaw(SL_KS_CONFIRMED_LAST)
        mValue(k, SPV_KS_PROJECTED) = 1
    Else
        mValue(k, SPV_KS_SOURCE_YEAR) = calendarYear
    End If
    KansasYear = True
End Function

' One amount of the California table: the published row from the income year, else the older row,
' times the factor. In Python: the ca helper of TaxTables.for_year.
' Rule: the published row of the year is used once it exists, and an older row is an estimate.
' Source: doc:docs/model-methods.md#tax-rates-and-healthcare-credits
Private Function CaAmount(ByVal k As Long, ByVal oldRow As Long, ByVal newRow As Long, ByVal caPublished As Boolean, _
                          ByVal factor As Double) As Double
    If caPublished Then
        CaAmount = LawCell(k, newRow, COLUMN_B) * factor
    Else
        CaAmount = LawCell(k, oldRow, COLUMN_B) * factor
    End If
End Function

' Port of the CaliforniaQuote that for_year builds, and of california_schedules' NeedsReview test.
' Rule: the exemption thresholds carry the announced 3.4% index, rounded to the nearest dollar.
' Source: doc:docs/development/model-contracts.md#california-exemption-credit-steps
Private Sub CaliforniaPolicy(ByVal k As Long, ByVal calendarYear As Double, ByVal published As Boolean, _
                       ByVal taxIndex As Double, ByVal singleFiler As Boolean)
    Dim caPublished As Boolean
    Dim sdiPublished As Boolean
    Dim threshold As Double
    Dim credit As Double
    Dim c As Long
    Dim firstRow As Long
    Dim j As Long
    caPublished = published And calendarYear >= mLaw(SL_CA_INCOME_YEAR)
    mCaBase(k) = 2025
    If caPublished Then mCaBase(k) = 2026
    sdiPublished = published And calendarYear >= mLaw(SL_CA_SDI_YEAR) And EnginePlan_LawHas(251, COLUMN_B)
    mValue(k, SPV_STATE_KIND) = SK_CALIFORNIA
    mValue(k, SPV_CA_HAS_SDI_RATE) = 1
    If sdiPublished Then
        mValue(k, SPV_CA_SDI_RATE) = LawCell(k, 251, COLUMN_B)
    Else
        mValue(k, SPV_CA_SDI_RATE) = LawCell(k, 46, COLUMN_B)
    End If
    threshold = LawCell(k, RowFor(singleFiler, 193, 192), COLUMN_B)
    If caPublished Then threshold = WholeDollars(threshold * mLaw(SL_CA_THRESHOLD_GROWTH))
    If singleFiler Then
        mValue(k, SPV_CA_DEDUCTION) = CaAmount(k, 178, 242, caPublished, taxIndex)
    Else
        mValue(k, SPV_CA_DEDUCTION) = CaAmount(k, 42, 241, caPublished, taxIndex)
    End If
    c = COLUMN_C
    If caPublished Then c = COLUMN_E
    firstRow = RowFor(singleFiler, 160, 30)
    For j = 0 To 8
        mValue(k, SPV_CA_FLOOR_1 + j) = LawCell(k, firstRow + j, c) * taxIndex
    Next j
    FromSlopes k, SPV_CA_FLOOR_1, 9, firstRow, SPV_CA_RATE_1, SPV_CA_BASE_1, False
    mValue(k, SPV_CA_SURTAX_THRESHOLD) = LawCell(k, 45, COLUMN_B)
    mValue(k, SPV_CA_SURTAX_RATE) = LawCell(k, 44, COLUMN_B)
    credit = CaAmount(k, 179, 244, caPublished, taxIndex)
    threshold = threshold * taxIndex
    If mCode = SP_CALIFORNIA_V1 Then
        mValue(k, SPV_CA_POLICY_V1) = 1
    Else
        credit = WholeDollars(credit)
        threshold = WholeDollars(threshold)
    End If
    mValue(k, SPV_CA_CREDIT) = credit
    mValue(k, SPV_CA_CREDIT_THRESHOLD) = threshold
    If singleFiler Then
        mValue(k, SPV_CA_CREDIT_COUNT) = 1 + EnginePolicy.mPolicy(k, POLICY_SENIOR_DEDUCTION_COUNT)
    Else
        mValue(k, SPV_CA_CREDIT_COUNT) = 2 + EnginePolicy.mPolicy(k, POLICY_SENIOR_DEDUCTION_COUNT)
    End If
    mValue(k, SPV_CA_CREDIT_REDUCTION) = LawCell(k, 195, COLUMN_B)
    mValue(k, SPV_CA_CREDIT_STEP) = LawCell(k, 194, COLUMN_B)
    If mCode <> SP_CALIFORNIA_V1 Then
        If threshold <> Int(threshold) Or mValue(k, SPV_CA_CREDIT_STEP) <> Int(mValue(k, SPV_CA_CREDIT_STEP)) Or _
           mValue(k, SPV_CA_CREDIT_STEP) <= 0 Or mValue(k, SPV_CA_CREDIT_REDUCTION) < 0 Then
            mValue(k, SPV_CA_STEPS_REVIEW) = 1
        End If
    End If
End Sub

' Set the state facts of one year for Kansas, Oregon or Missouri. The tax index scales Oregon's deduction here, and
' Missouri's chart when it is read.
' Port of the SharedStateQuote that for_year builds, with the facts the quote reads beside it, and of
' state_schedules._oregon_deduction.
' Rule: Kansas amounts and Missouri's pension and federal tax deduction limits stay fixed in dollars.
' Source: doc:docs/model-methods.md#tax-rates-and-healthcare-credits, law:or.standard_deduction.mfj, law:or.age_or_blind_increase.mfj
Private Sub SharedState(ByVal k As Long, ByVal calendarYear As Double, ByVal inflation As Double, ByVal taxIndex As Double, _
                   ByVal age As Double, ByVal spouseAge As Double, ByVal singleFiler As Boolean)
    Dim amounts As Long
    Dim aged As Double
    Dim deduction As Double
    If mCode = SP_KANSAS Then
        mValue(k, SPV_STATE_KIND) = SK_KANSAS
        mValue(k, SPV_STATE_FIRST_YEAR) = mLaw(SL_KS_FIRST_YEAR)
    ElseIf mCode = SP_OREGON Then
        mValue(k, SPV_STATE_KIND) = SK_OREGON
        mValue(k, SPV_STATE_FIRST_YEAR) = mLaw(SL_OR_FIRST_YEAR)
    Else
        mValue(k, SPV_STATE_KIND) = SK_MISSOURI
        mValue(k, SPV_STATE_FIRST_YEAR) = mLaw(SL_MO_FIRST_YEAR)
    End If
    mValue(k, SPV_STATE_YEAR) = calendarYear
    If Not singleFiler Then mValue(k, SPV_STATE_JOINT) = 1
    mValue(k, SPV_STATE_PRIMARY_AGE) = age
    mValue(k, SPV_STATE_SPOUSE_AGE) = spouseAge
    mValue(k, SPV_STATE_TAX_INDEX) = taxIndex
    mValue(k, SPV_STATE_INFLATION) = inflation
    mValue(k, SPV_STATE_FEDERAL_DEDUCTION) = EnginePolicy.mPolicy(k, POLICY_FEDERAL_DEDUCTION)
    mValue(k, SPV_STATE_WAGE_BASE) = EnginePolicy.mPolicy(k, POLICY_PAYROLL_WAGE_CAP)
    amounts = SL_KS_SINGLE_DEDUCTION
    If Not singleFiler Then amounts = SL_KS_JOINT_DEDUCTION
    aged = 0
    If age >= mLaw(SL_KS_AGE) Then aged = 1
    If Not singleFiler And spouseAge >= mLaw(SL_KS_AGE) Then aged = aged + 1
    mValue(k, SPV_KS_DEDUCTION) = mLaw(amounts) + mLaw(amounts + 1) * aged
    mValue(k, SPV_KS_EXEMPTION) = mLaw(amounts + 2)
    mValue(k, SPV_MO_PENSION_CAP) = mLaw(SL_MO_PENSION_CAP)
    If singleFiler Then
        mValue(k, SPV_MO_PENSION_LIMIT) = mLaw(SL_MO_PENSION_SINGLE_LIMIT)
        mValue(k, SPV_MO_DEDUCTION_CAP) = mLaw(SL_MO_DEDUCTION_CAP_SINGLE)
    Else
        mValue(k, SPV_MO_PENSION_LIMIT) = mLaw(SL_MO_PENSION_COMBINED_LIMIT)
        mValue(k, SPV_MO_DEDUCTION_CAP) = mLaw(SL_MO_DEDUCTION_CAP_JOINT)
    End If
    If mCode = SP_OREGON Then
        aged = 0
        If age >= mLaw(SL_OR_AGE) Then aged = 1
        If Not singleFiler And spouseAge >= mLaw(SL_OR_AGE) Then aged = aged + 1
        If singleFiler Then
            deduction = FloorMultiple(mLaw(SL_OR_SINGLE_DEDUCTION) * taxIndex, mLaw(SL_OR_DEDUCTION_MULTIPLE)) + _
                mLaw(SL_OR_SINGLE_AGE_ADDITION) * aged
        Else
            deduction = FloorMultiple(mLaw(SL_OR_JOINT_DEDUCTION) * taxIndex, mLaw(SL_OR_DEDUCTION_MULTIPLE)) + _
                mLaw(SL_OR_JOINT_AGE_ADDITION) * aged
        End If
        mValue(k, SPV_OR_DEDUCTION) = deduction
    End If
End Sub

' Port of TaxTables.for_year, the state part and the bracket rates and bases, for plan year k.
' Rule: the state selected for the plan decides the state tax of every year.
' Source: doc:docs/model-methods.md#tax-rates-and-healthcare-credits
Private Sub YearState(ByVal k As Long)
    Dim singleFiler As Boolean
    Dim published As Boolean
    Dim calendarYear As Double
    Dim inflation As Double
    Dim taxIndex As Double
    Dim age As Double
    Dim spouseAge As Double
    Dim j As Long
    For j = 1 To SPV_TOTAL
        mValue(k, j) = 0
    Next j
    mStatus(k) = PS_PRICED
    calendarYear = EngineFacts.mFact(k, FACT_YEAR)
    inflation = EngineFacts.mFact(k, FACT_DATING_RATE)
    taxIndex = EngineFacts.mFact(k, FACT_TAX_INDEX)
    age = EngineFacts.mFact(k, FACT_AGE)
    spouseAge = EngineFacts.mFact(k, FACT_SPOUSE_AGE)
    singleFiler = (EngineFacts.mFact(k, FACT_FILING_STATUS) = CODE_FILING_STATUS_SINGLE)
    published = (LawCell(k, 219, COLUMN_B) = 1)
    If mCode = SP_KANSAS_CANDIDATE Or mCode = SP_KANSAS_PLANNING Then
        If Not KansasYear(k, calendarYear, published, inflation, taxIndex, age, spouseAge, singleFiler) Then Exit Sub
    End If
    If mCode = SP_CALIFORNIA Or mCode = SP_CALIFORNIA_V1 Then
        CaliforniaPolicy k, calendarYear, published, taxIndex, singleFiler
    ElseIf mCode = SP_KANSAS Or mCode = SP_OREGON Or mCode = SP_MISSOURI Then
        SharedState k, calendarYear, inflation, taxIndex, age, spouseAge, singleFiler
    ElseIf mValue(k, SPV_STATE_KIND) = SK_KANSAS_CANDIDATE Then
        If Not singleFiler Then mValue(k, SPV_STATE_JOINT) = 1
        mValue(k, SPV_STATE_PRIMARY_AGE) = age
        mValue(k, SPV_STATE_SPOUSE_AGE) = spouseAge
    End If
    FromSlopes k, POLICY_ORDINARY_FLOOR_1, 7, RowFor(singleFiler, 144, 6), SPV_ORDINARY_RATE_1, SPV_ORDINARY_BASE_1, True
    FromSlopes k, POLICY_GAINS_FLOOR_1, 3, RowFor(singleFiler, 154, 17), SPV_GAINS_RATE_1, SPV_GAINS_BASE_1, True
    mValue(k, SPV_SCHEDULE_COUNT) = ScheduleTotal(k)
End Sub

' How many schedules the year's state tax reads (state_schedules.year_schedules).
' Rule: every state is priced through its schedules, so the quote must know how many to load.
' Source: record:s3-one-state-form
Private Function ScheduleTotal(ByVal k As Long) As Long
    Select Case mValue(k, SPV_STATE_KIND)
        Case SK_CALIFORNIA
            If mValue(k, SPV_CA_POLICY_V1) <> 0 Or mValue(k, SPV_CA_STEPS_REVIEW) <> 0 Then
                ScheduleTotal = 1
            Else
                ScheduleTotal = 2
            End If
        Case SK_KANSAS, SK_KANSAS_CANDIDATE
            ScheduleTotal = 1
        Case SK_OREGON
            ScheduleTotal = 3
        Case SK_MISSOURI
            ScheduleTotal = 4
        Case Else
            ScheduleTotal = 0
    End Select
End Function

' Price every plan year of the facts EngineFacts_Build last computed, after EnginePolicy_Build.
' In Python: TaxTables.for_year for every year of facts.plan_facts.
' Rule: every year of tax policy is bound before any year is funded.
' Source: record:written-rows-close-the-display-boundary
Public Sub EngineStatePolicy_Build()
    Dim k As Long
    EngineStatePolicy_Reset
    If Not mLawSet Then Fault "The state law constants are not set."
    mYearTotal = EngineFacts_YearTotal()
    If mYearTotal < 1 Then
        mPrepared = EnginePolicy_Ready()
        Exit Sub
    End If
    ReDim mValue(1 To mYearTotal, 1 To SPV_TOTAL)
    ReDim mCaBase(1 To mYearTotal)
    ReDim mStatus(1 To mYearTotal)
    For k = 1 To mYearTotal
        YearState k
    Next k
    mPrepared = EnginePolicy_Ready()
End Sub

' The status of plan year k: PS_PRICED or the first reason for_year refuses it.
' Rule: a year refused here wins over a later review, because policy is bound first.
' Source: record:written-rows-close-the-display-boundary
Public Function EngineStatePolicy_Status(ByVal k As Long) As Long
    If k < 1 Or k > mYearTotal Then Fault "No such plan year."
    EngineStatePolicy_Status = mStatus(k)
End Function

' One state policy value of plan year k by its place, SPV_ORDINARY_RATE_1 to SPV_SCHEDULE_COUNT.
' Rule: a year outside the build has no value, and asking for one is a fault.
' Source: record:run-states-and-invariants
Public Function EngineStatePolicy_Value(ByVal k As Long, ByVal place As Long) As Double
    If k < 1 Or k > mYearTotal Then Fault "No such plan year."
    EngineStatePolicy_Value = mValue(k, place)
End Function

' Append one number to the rows of the schedule being written.
' Rule: a schedule travels as numbers in one fixed order, so nothing is parsed from text.
' Source: record:parity-contract
Private Sub AddRow(ByVal x As Double)
    mRowTotal = mRowTotal + 1
    If mRowTotal > UBound(mRows) Then Fault "A schedule holds more numbers than its rows."
    mRows(mRowTotal) = x
End Sub

' Begin a schedule's rows: its rule code and its knot count.
' Rule: a schedule has a rule, its knots, one piece more than knots, and an owner for each knot.
' Source: record:schedule-format
Private Sub BeginRows(ByVal rule As Long, ByVal knots As Long)
    ' Rule and count, knots, intercepts, slopes, owners, anchor flag and optional anchors.
    ReDim mRows(1 To 5 * knots + 6)
    mRowTotal = 0
    AddRow rule
    AddRow knots
End Sub

' Port of state_schedules._chart, written as engine_quote_fixture._schedule_rows writes a schedule:
' the floors above the first as knots, each band's base and rate, every knot owned as ``owner`` says (the
' band above unless a chart's rounded bases jump there), and the floors as anchors.
' Rule: a band is read from its floor, as base + rate * (amount - floor).
' Source: record:s3-one-state-form
' Python: risk_engine.state_schedules:_chart
Private Sub ChartRows(ByVal rule As Long, ByVal length As Long, ByRef floorValues() As Double, ByRef rates() As Double, _
                      ByRef bases() As Double, ByVal owner As Long)
    Dim j As Long
    BeginRows rule, length - 1
    For j = 2 To length
        mRowTotal = mRowTotal + 1
        mRows(mRowTotal) = floorValues(j)
    Next j
    For j = 1 To length
        mRowTotal = mRowTotal + 1
        mRows(mRowTotal) = bases(j)
    Next j
    For j = 1 To length
        mRowTotal = mRowTotal + 1
        mRows(mRowTotal) = rates(j)
    Next j
    For j = 2 To length
        mRowTotal = mRowTotal + 1
        mRows(mRowTotal) = owner
    Next j
    AddRow 1
    For j = 1 To length
        mRowTotal = mRowTotal + 1
        mRows(mRowTotal) = floorValues(j)
    Next j
End Sub

' The California chart and, for ca-individual-v2 with whole-dollar steps, its credit staircase.
' Rule: the credit falls in steps, each starting 0.50 dollars after a whole interval.
' Source: record:jump-sources
' Python: risk_engine.state_schedules:california_schedules
Private Sub CaliforniaRows(ByVal k As Long, ByVal s As Long)
    Dim floorValues(1 To 9) As Double
    Dim rates(1 To 9) As Double
    Dim bases(1 To 9) As Double
    Dim j As Long
    Dim steps As Double
    Dim stepCount As Long
    Dim credit As Double
    Dim reduction As Double
    Dim first As Double
    Dim interval As Double
    Dim height As Double
    Dim stepNumber As Long
    If s = 1 Then
        For j = 1 To 9
            floorValues(j) = mValue(k, SPV_CA_FLOOR_1 + j - 1)
            rates(j) = mValue(k, SPV_CA_RATE_1 + j - 1)
            bases(j) = mValue(k, SPV_CA_BASE_1 + j - 1)
        Next j
        ChartRows RULE_CALIFORNIA_CHART, 9, floorValues, rates, bases, OWNER_RIGHT_CODE
        Exit Sub
    End If
    first = mValue(k, SPV_CA_CREDIT_THRESHOLD)
    interval = mValue(k, SPV_CA_CREDIT_STEP)
    reduction = mValue(k, SPV_CA_CREDIT_REDUCTION)
    credit = mValue(k, SPV_CA_CREDIT)
    steps = EngineSchedule_CaCount(first, interval, credit, reduction, mValue(k, SPV_CA_CREDIT_COUNT))
    If steps > CA_DENSE_KNOTS Then
        ReDim mRows(1 To 8)
        mRowTotal = 0
        AddRow RULE_CALIFORNIA_EXEMPTION_STEPS
        AddRow -1
        AddRow steps
        AddRow first
        AddRow interval
        AddRow credit
        AddRow reduction
        AddRow mValue(k, SPV_CA_CREDIT_COUNT)
        Exit Sub
    End If
    stepCount = CLng(steps)
    BeginRows RULE_CALIFORNIA_EXEMPTION_STEPS, stepCount
    For stepNumber = 0 To stepCount - 1
        mRowTotal = mRowTotal + 1
        mRows(mRowTotal) = first + stepNumber * interval + 0.5
    Next stepNumber
    For stepNumber = 0 To stepCount
        mRowTotal = mRowTotal + 1
        height = credit - reduction * stepNumber
        If Not height > 0 Then height = 0
        mRows(mRowTotal) = mValue(k, SPV_CA_CREDIT_COUNT) * height
    Next stepNumber
    For stepNumber = 0 To stepCount
        mRowTotal = mRowTotal + 1
        mRows(mRowTotal) = 0
    Next stepNumber
    For stepNumber = 1 To stepCount
        mRowTotal = mRowTotal + 1
        mRows(mRowTotal) = OWNER_RIGHT_CODE
    Next stepNumber
    AddRow 0
End Sub

' The Kansas chart on Kansas AGI: zero to the deduction and exemption, then two rates.
' Rule: Kansas has no jump: the chart is one continuous line with two rates.
' Source: record:jump-sources
' Python: risk_engine.state_schedules:kansas_schedules
Private Sub KansasRows(ByVal k As Long)
    Dim amounts As Long
    Dim aged As Double
    Dim start As Double
    Dim band As Double
    amounts = SL_KS_SINGLE_DEDUCTION
    If mValue(k, SPV_STATE_JOINT) <> 0 Then amounts = SL_KS_JOINT_DEDUCTION
    aged = 0
    If mValue(k, SPV_STATE_PRIMARY_AGE) >= mLaw(SL_KS_AGE) Then aged = 1
    If mValue(k, SPV_STATE_JOINT) <> 0 And mValue(k, SPV_STATE_SPOUSE_AGE) >= mLaw(SL_KS_AGE) Then aged = aged + 1
    start = mLaw(amounts) + mLaw(amounts + 1) * aged + mLaw(amounts + 2)
    band = start + mLaw(amounts + 3)
    BeginRows RULE_KANSAS_CHART, 2
    AddRow start
    AddRow band
    AddRow 0
    AddRow 0
    AddRow mLaw(amounts + 3) * mLaw(SL_KS_LOWER_RATE)
    AddRow 0
    AddRow mLaw(SL_KS_LOWER_RATE)
    AddRow mLaw(SL_KS_UPPER_RATE)
    AddRow OWNER_LEFT_CODE
    AddRow OWNER_LEFT_CODE
    AddRow 1
    AddRow 0
    AddRow start
    AddRow band
End Sub

' Oregon's subtraction cap by AGI tier, its chart and its exemption credit by AGI, from the year's indexed
' amounts (oregon_shared_quote.amounts). With the chart rounded (CHART_ROUNDED) its bases are the whole
' dollars the return prints (oregon_shared_quote.chart_bases) and the band below owns each floor.
' Rule: the caps, the credit and the lower chart floors follow the tax index; the income limits and top floor stay fixed.
' Source: record:oregon-chart-bases-unit-or-2, record:oregon-indexing-basis-unit-or-1, law:or.chart.upper_bounds.mfj, law:or.chart.base_tax.mfj, law:or.chart.rates, law:or.exemption_credit, law:or.federal_tax_subtraction.cap.first_tier
' Python: risk_engine.state_schedules:oregon_schedules
Private Sub OregonRows(ByVal k As Long, ByVal s As Long)
    Dim index As Double
    Dim filers As Double
    Dim floorValues(1 To 4) As Double
    Dim singleFloors(1 To 4) As Double
    Dim rates(1 To 4) As Double
    Dim bases(1 To 4) As Double
    Dim j As Long
    Dim credit As Double
    Dim owner As Long
    index = mValue(k, SPV_STATE_TAX_INDEX)
    filers = 1
    If mValue(k, SPV_STATE_JOINT) <> 0 Then filers = 2
    If s = 1 Then
        BeginRows RULE_OREGON_CAP_TIER, 5
        For j = 0 To 4
            mRowTotal = mRowTotal + 1
            mRows(mRowTotal) = mLaw(SL_OR_CAP_TIER_1 + j) * filers
        Next j
        For j = 0 To 5
            mRowTotal = mRowTotal + 1
            mRows(mRowTotal) = FloorMultiple(mLaw(SL_OR_CAP_STEP_1 + j) * index, mLaw(SL_OR_BRACKET_MULTIPLE))
        Next j
        For j = 0 To 5
            mRowTotal = mRowTotal + 1
            mRows(mRowTotal) = 0
        Next j
        For j = 0 To 4
            mRowTotal = mRowTotal + 1
            mRows(mRowTotal) = OWNER_RIGHT_CODE
        Next j
        AddRow 0
    ElseIf s = 2 Then
        singleFloors(1) = 0
        singleFloors(2) = OregonFloor(index, 1)
        singleFloors(3) = OregonFloor(index, 2)
        singleFloors(4) = mLaw(SL_OR_SINGLE_TOP)
        floorValues(1) = 0
        floorValues(2) = singleFloors(2) * filers
        floorValues(3) = singleFloors(3) * filers
        floorValues(4) = singleFloors(4) * filers
        rates(1) = mLaw(SL_OR_LOWER_RATE)
        bases(1) = 0
        For j = 2 To 4
            bases(j) = bases(j - 1) + (floorValues(j) - floorValues(j - 1)) * rates(j - 1)
            rates(j) = rates(j - 1) + mLaw(SL_OR_STEP_1 + j - 2)
        Next j
        owner = OWNER_RIGHT_CODE
        If mLaw(SL_OR_CHART_ROUNDED) <> 0 Then
            owner = OWNER_LEFT_CODE
            For j = 2 To 4
                bases(j) = bases(j - 1) + NearestDollar(filers * mLaw(SL_OR_CHART_RATE_1 + j - 2) * (singleFloors(j) - singleFloors(j - 1)))
            Next j
        End If
        ChartRows RULE_OREGON_CHART, 4, floorValues, rates, bases, owner
    Else
        credit = NearestDollar(mLaw(SL_OR_EXEMPTION_CREDIT) * index) * filers
        BeginRows RULE_OREGON_EXEMPTION_CUTOFF, 1
        AddRow mLaw(SL_OR_EXEMPTION_LIMIT) * filers
        AddRow credit
        AddRow 0
        AddRow 0
        AddRow 0
        AddRow OWNER_LEFT_CODE
        AddRow 0
    End If
End Sub

' Missouri's deduction rate by AGI tier, the owner share and each owner's chart.
' Rule: the federal tax deduction tiers, the whole-percent owner share and the chart each jump.
' Source: record:jump-sources
' Python: risk_engine.state_schedules:missouri_schedules
Private Sub MissouriRows(ByVal s As Long)
    Dim j As Long
    Dim rule As Long
    If s = 1 Then
        BeginRows RULE_MISSOURI_FEDERAL_DEDUCTION_TIER, 4
        For j = 0 To 3
            mRowTotal = mRowTotal + 1
            mRows(mRowTotal) = mLaw(SL_MO_TIER_BOUND_1 + j)
        Next j
        For j = 0 To 4
            mRowTotal = mRowTotal + 1
            mRows(mRowTotal) = mLaw(SL_MO_TIER_RATE_1 + j)
        Next j
        For j = 0 To 4
            mRowTotal = mRowTotal + 1
            mRows(mRowTotal) = 0
        Next j
        For j = 0 To 3
            mRowTotal = mRowTotal + 1
            mRows(mRowTotal) = OWNER_LEFT_CODE
        Next j
        AddRow 0
    ElseIf s = 2 Then
        BeginRows RULE_MISSOURI_OWNER_SHARE, 100
        For j = 0 To 99
            mRowTotal = mRowTotal + 1
            mRows(mRowTotal) = (2 * j + 1) / 200
        Next j
        For j = 0 To 100
            mRowTotal = mRowTotal + 1
            mRows(mRowTotal) = j
        Next j
        For j = 0 To 100
            mRowTotal = mRowTotal + 1
            mRows(mRowTotal) = 0
        Next j
        For j = 0 To 99
            mRowTotal = mRowTotal + 1
            mRows(mRowTotal) = OWNER_RIGHT_CODE
        Next j
        AddRow 0
    Else
        rule = RULE_MISSOURI_CHART_PRIMARY
        If s = 4 Then rule = RULE_MISSOURI_CHART_SPOUSE
        BeginRows rule, 7
        For j = 0 To 6
            mRowTotal = mRowTotal + 1
            mRows(mRowTotal) = mLaw(SL_MO_BOUND_1 + j)
        Next j
        For j = 0 To 7
            mRowTotal = mRowTotal + 1
            mRows(mRowTotal) = mLaw(SL_MO_BASE_1 + j)
        Next j
        For j = 0 To 7
            mRowTotal = mRowTotal + 1
            mRows(mRowTotal) = mLaw(SL_MO_RATE_1 + j)
        Next j
        For j = 0 To 6
            mRowTotal = mRowTotal + 1
            mRows(mRowTotal) = OWNER_LEFT_CODE
        Next j
        AddRow 1
        AddRow 0
        For j = 0 To 6
            mRowTotal = mRowTotal + 1
            mRows(mRowTotal) = mLaw(SL_MO_BOUND_1 + j)
        Next j
    End If
End Sub

' Write schedule s (1 to the year's schedule count) of plan year k as the quote facts carry it; return
' how many numbers it holds (EngineStatePolicy_Row reads them).
' Rule: each rule that depends on the draw is declared once, as a schedule.
' Source: record:schedule-format
Public Function EngineStatePolicy_Schedule(ByVal k As Long, ByVal s As Long) As Long
    ' Reject access to the preceding schedule if validation stops before the new rows are built.
    mRowTotal = 0
    If k < 1 Or k > mYearTotal Then Fault "No such plan year."
    If s < 1 Or s > mValue(k, SPV_SCHEDULE_COUNT) Then Fault "No such schedule."
    Select Case mValue(k, SPV_STATE_KIND)
        Case SK_CALIFORNIA
            CaliforniaRows k, s
        Case SK_KANSAS, SK_KANSAS_CANDIDATE
            KansasRows k
        Case SK_OREGON
            OregonRows k, s
        Case Else
            MissouriRows s
    End Select
    EngineStatePolicy_Schedule = mRowTotal
End Function

' One number of the schedule EngineStatePolicy_Schedule last wrote, 1 to its count.
' Rule: only the numbers of the last written schedule can be read.
' Source: record:schedule-format
Public Function EngineStatePolicy_Row(ByVal place As Long) As Double
    If place < 1 Or place > mRowTotal Then Fault "No such number in the schedule."
    EngineStatePolicy_Row = mRows(place)
End Function

' The source year of the California figures that plan year k uses.
' Rule: the California source year applies only to California income policy.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.tax:TaxTables.base_year
Public Function EngineStatePolicy_CaBase(ByVal k As Long) As Long
    If EngineStatePolicy_Status(k) <> PS_PRICED Then Fault "Missing state pricing."
    If mValue(k, SPV_STATE_KIND) <> SK_CALIFORNIA Then Fault "No California source year."
    EngineStatePolicy_CaBase = mCaBase(k)
End Function

' Drop the state policy and everything the kernel built on it.
' Rule: an input edit or failed rebuild also retires all dependent pricing and saved rows.
' Source: record:the-year-opening-in-vba
Public Sub EngineStatePolicy_Reset()
    mPrepared = False
    mYearTotal = 0
    mRowTotal = 0
    Erase mValue
    Erase mRows
    EngineKernel_Invalidate
End Sub

' Whether the state policy of every plan year is built.
' Rule: only a complete build on current inputs can feed the next stage, including an empty horizon.
' Source: record:the-year-opening-in-vba
Public Function EngineStatePolicy_Ready() As Boolean
    EngineStatePolicy_Ready = mPrepared
End Function

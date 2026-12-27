Attribute VB_Name = "EnginePolicy"
Option Explicit

Private mPrepared As Boolean

' The tax table's 44 computed cells and each year's federal policy values. Kernel code: it
' touches no sheet and no file.
'
' EnginePolicy_LawCells ports facts.law_cells: each bracket table's rate steps (column D)
' and the six yearly sums of the older 2026 Medicare surcharge table (column E), computed from
' the literals beside them and put in place in the plan's law cells. No rule reads those sums,
' but a blank among their literals still stops the plan. EnginePolicy_Build ports the federal part
' of risk_engine.tax.TaxTables.for_year as tests/engine_fixture.federal_policy reads it:
' the indexed and literal scalars, the count of senior deductions, the floors of the
' ordinary and capital gains brackets and the six premium contribution bands. The state
' part, and the bracket rates and bases that follow from the floors, are EngineStatePolicy's
' (K-4a). The Kansas candidate's own federal factor is applied here once EngineStatePolicy
' selects that policy (EnginePolicy_SelectKansas): its confirmed years take a factor of 1.
' The facts mode selects no state policy, as the blocks carry none.
'
' EnginePolicy_Build also gives each year its Medicare surcharge table, as facts.surcharge_table does: the figures of
' 2027 in the law blocks, forecast for the years around it. A place in it is that of its field in the policy row.
' Each year also has the deduction for people aged 65 or over, as tax.SeniorDeductionLaw does. Its figures are not indexed.
'
' Values are kept for one path: the facts of the path EngineFacts_Build last computed.

Private Const COLUMN_A As Long = 1
Private Const COLUMN_B As Long = 2
Private Const COLUMN_C As Long = 3
Private Const COLUMN_D As Long = 4
Private Const COLUMN_E As Long = 5
Private Const BASE_YEAR As Long = 2026
Private Const FIRST_PUBLISHED_YEAR As Long = 2027
' The Medicare surcharge block of Tax_Tables: the first row of the Single floors, of each part's add-ons and of the
' law's minimum floors, and the row of the rounding. The five floors of one kind of return follow each other.
Private Const SURCHARGE_FLOOR_ROW As Long = 441
Private Const SURCHARGE_PART_B_ROW As Long = 451
Private Const SURCHARGE_PART_D_ROW As Long = 456
Private Const SURCHARGE_MINIMUM_ROW As Long = 461
Private Const SURCHARGE_STEP_ROW As Long = 465
Private Const SURCHARGE_TIERS As Long = 5
Private Const SURCHARGE_BASE_YEAR As Long = 2027
Public Const SURCHARGE_TOTAL As Long = 16
Private Const SURCHARGE_REFUSAL As String = _
    "Medicare surcharge figures on Tax_Tables need rising floors, amounts of 0 or more, and minimum floors and a rounding above 0."

' The deduction for people aged 65 or over: the block's first row (the amount for one person, then the rate, the start of a
' Single and of a Joint return, and the first and the last tax year), and a year's places in the order of the policy row.
Private Const SENIOR_ROW As Long = 507
Private Const SENIOR_FIGURES As Long = 6
Public Const SENIOR_AMOUNT As Long = 1
Public Const SENIOR_START_SINGLE As Long = 2
Public Const SENIOR_START_JOINT As Long = 3
Public Const SENIOR_RATE As Long = 4
Public Const SENIOR_PEOPLE As Long = 5
Public Const SENIOR_TOTAL As Long = 5

Private mLawCell(1 To 44) As Double
Private mKansas As Long
Private mYearTotal As Long
Private mSourceYear() As Long
' Public for the annual loop, which reads it with the module in front. Only this module writes it (port rule 25).
' EnginePolicy_Reset erases it, and mSurcharge below, with mPrepared.
Public mPolicy() As Double
Private mFloor(1 To SURCHARGE_TIERS) As Double
Private mMinimum(1 To SURCHARGE_TIERS) As Double
Private mYearly(1 To SURCHARGE_TIERS) As Double
Private mStep As Double
Public mSurcharge() As Double
Private mSeniorLaw(1 To SENIOR_FIGURES) As Double
Private mSenior() As Double

' Stop with the engine's error number and a plain reason.
' In Python: the ValueError TaxTables.for_year raises.
' Rule: law the engine cannot use stops the run with its reason, and no result changes.
' Source: record:run-states-and-invariants
Private Sub Refuse(ByVal reason As String)
    Err.Raise ENGINE_ERROR, "EnginePolicy", reason
End Sub

' One bracket table's rate steps: the first rate, then each rate less the one before (facts.law_cells).
' Rule: a rate step is a rate less the one below it, taken in one fixed order in both engines.
' Source: record:facts-results-k-3
Private Sub RateSteps(ByVal firstRow As Long, ByVal length As Long, ByRef place As Long)
    Dim r As Long
    Dim rate As Double
    Dim prior As Double
    For r = firstRow To firstRow + length - 1
        rate = EnginePlan_Law(r, COLUMN_B)
        If r = firstRow Then
            mLawCell(place) = rate
        Else
            mLawCell(place) = rate - prior
        End If
        EnginePlan_SetLaw r, COLUMN_D, mLawCell(place)
        prior = rate
        place = place + 1
    Next r
End Sub

' Port of facts.law_cells: compute the 44 formula cells in registry order and put each in place.
' Rule: both engines compute these cells, so a blank or a text in what they read stops the plan.
' Source: record:the-cp4-gate-record
' Python: risk_engine.facts:law_cells
Public Sub EnginePolicy_LawCells()
    Dim place As Long
    Dim r As Long
    place = 1
    RateSteps 6, 7, place
    RateSteps 17, 3, place
    RateSteps 30, 9, place
    RateSteps 144, 7, place
    RateSteps 154, 3, place
    RateSteps 160, 9, place
    For r = 89 To 94
        mLawCell(place) = (EnginePlan_Law(r, COLUMN_C) + EnginePlan_Law(r, COLUMN_D)) * 12
        EnginePlan_SetLaw r, COLUMN_E, mLawCell(place)
        place = place + 1
    Next r
    If place - 1 <> LAW_TOTAL Then Refuse "The law cells do not number 44."
End Sub

' One computed law cell by its registry place, LAW_D6 to LAW_E94.
' In Python: facts.law_cells, the computed cells.
' Rule: the computed law cells are compared with those that the Python engine computes.
' Source: record:facts-results-k-3
Public Function EnginePolicy_Law(ByVal place As Long) As Double
    EnginePolicy_Law = mLawCell(place)
End Function

' The floors of one bracket table, the literals of column C (or E when published) times the factor,
' each with its rate step read as a number; they must start at zero and ascend (_Brackets.from_slopes).
' Rule: a chart starts at zero and its floors ascend, or the policy is refused.
' Source: record:schedule-format, record:engine-modules
Private Sub Floors(ByVal k As Long, ByVal firstRow As Long, ByVal length As Long, ByVal published As Boolean, _
                   ByVal factor As Double, ByVal firstField As Long)
    Dim r As Long
    Dim c As Long
    Dim slope As Double
    c = COLUMN_C
    If published Then c = COLUMN_E
    For r = firstRow To firstRow + length - 1
        ' Both cells must hold numbers: EnginePlan_Law refuses the one that does not.
        If Not (EnginePlan.mLawHeld(r, c) And EnginePlan.mLawHeld(r, COLUMN_D)) Then slope = EnginePlan_Law(r, c) + EnginePlan_Law(r, COLUMN_D)
        mPolicy(k, firstField + r - firstRow) = EnginePlan.mLaw(r, c) * factor
    Next r
    If mPolicy(k, firstField) <> 0 Then Refuse "Tax bracket floors must start at zero and ascend."
    For r = firstField + 1 To firstField + length - 1
        If mPolicy(k, r - 1) > mPolicy(k, r) Then Refuse "Tax bracket floors must start at zero and ascend."
    Next r
End Sub

' An amount the table publishes for the year: the published row from 2027, else the older row,
' times the federal factor (the fed helper of TaxTables.for_year).
' Rule: the published figure is used from its year on, and later years are indexed from it.
' Source: record:engine-modules, doc:docs/model-methods.md#tax-rates-and-healthcare-credits
Private Function Indexed(ByVal oldRow As Long, ByVal newRow As Long, ByVal published As Boolean, _
                         ByVal factor As Double) As Double
    If published Then
        Indexed = EnginePlan_Law(newRow, COLUMN_B) * factor
    Else
        Indexed = EnginePlan_Law(oldRow, COLUMN_B) * factor
    End If
End Function

' One literal of column B (the b helper of TaxTables.for_year).
' Rule: law is data in Tax_Tables, and a blank there stops the run.
' Source: record:engine-modules
Private Function Literal(ByVal r As Long) As Double
    Literal = EnginePlan_Law(r, COLUMN_B)
End Function

' Pick the single filer's row or the joint row.
' In Python: the single or joint choice inside TaxTables.for_year.
' Rule: each filing status has its own row of the law on Tax_Tables.
' Source: record:engine-modules
Private Function RowFor(ByVal singleFiler As Boolean, ByVal singleRow As Long, ByVal jointRow As Long) As Long
    If singleFiler Then
        RowFor = singleRow
    Else
        RowFor = jointRow
    End If
End Function

' The policy amounts the law fixes in dollars or as rates, the same in every year of one filing status.
' Rule: a year of the prior year's filing status takes that year's amounts; any other year reads the law cells.
' Source: record:the-year-opening-in-vba
Private Sub FixedAmounts(ByVal k As Long, ByVal singleFiler As Boolean)
    If k > 1 Then
        If EngineFacts.mFact(k - 1, FACT_FILING_STATUS) = EngineFacts.mFact(k, FACT_FILING_STATUS) Then
            mPolicy(k, POLICY_LOSS_LIMIT) = mPolicy(k - 1, POLICY_LOSS_LIMIT)
            mPolicy(k, POLICY_SS_LOW) = mPolicy(k - 1, POLICY_SS_LOW)
            mPolicy(k, POLICY_SS_HIGH) = mPolicy(k - 1, POLICY_SS_HIGH)
            mPolicy(k, POLICY_SS_LOW_RATE) = mPolicy(k - 1, POLICY_SS_LOW_RATE)
            mPolicy(k, POLICY_SS_HIGH_RATE) = mPolicy(k - 1, POLICY_SS_HIGH_RATE)
            mPolicy(k, POLICY_NIIT_RATE) = mPolicy(k - 1, POLICY_NIIT_RATE)
            mPolicy(k, POLICY_NIIT_THRESHOLD) = mPolicy(k - 1, POLICY_NIIT_THRESHOLD)
            mPolicy(k, POLICY_AMT_PHASEOUT_RATE) = mPolicy(k - 1, POLICY_AMT_PHASEOUT_RATE)
            mPolicy(k, POLICY_AMT_RATE) = mPolicy(k - 1, POLICY_AMT_RATE)
            mPolicy(k, POLICY_AMT_UPPER_RATE) = mPolicy(k - 1, POLICY_AMT_UPPER_RATE)
            mPolicy(k, POLICY_PAYROLL_SS_RATE) = mPolicy(k - 1, POLICY_PAYROLL_SS_RATE)
            mPolicy(k, POLICY_PAYROLL_MEDICARE_RATE) = mPolicy(k - 1, POLICY_PAYROLL_MEDICARE_RATE)
            mPolicy(k, POLICY_PAYROLL_ADD_MEDICARE_RATE) = mPolicy(k - 1, POLICY_PAYROLL_ADD_MEDICARE_RATE)
            mPolicy(k, POLICY_PAYROLL_ADD_MEDICARE_THRESHOLD) = mPolicy(k - 1, POLICY_PAYROLL_ADD_MEDICARE_THRESHOLD)
            Exit Sub
        End If
    End If
    mPolicy(k, POLICY_LOSS_LIMIT) = Literal(190)
    mPolicy(k, POLICY_SS_LOW) = Literal(RowFor(singleFiler, 176, 135))
    mPolicy(k, POLICY_SS_HIGH) = Literal(RowFor(singleFiler, 177, 136))
    mPolicy(k, POLICY_SS_LOW_RATE) = Literal(137)
    mPolicy(k, POLICY_SS_HIGH_RATE) = Literal(138)
    mPolicy(k, POLICY_NIIT_RATE) = Literal(74)
    mPolicy(k, POLICY_NIIT_THRESHOLD) = Literal(RowFor(singleFiler, 173, 75))
    mPolicy(k, POLICY_AMT_PHASEOUT_RATE) = Literal(82)
    mPolicy(k, POLICY_AMT_RATE) = Literal(83)
    mPolicy(k, POLICY_AMT_UPPER_RATE) = Literal(84)
    mPolicy(k, POLICY_PAYROLL_SS_RATE) = Literal(50)
    mPolicy(k, POLICY_PAYROLL_MEDICARE_RATE) = Literal(52)
    mPolicy(k, POLICY_PAYROLL_ADD_MEDICARE_RATE) = Literal(53)
    mPolicy(k, POLICY_PAYROLL_ADD_MEDICARE_THRESHOLD) = Literal(RowFor(singleFiler, 191, 54))
End Sub

' The six premium-credit bands of the year: start, end, low and high share.
' Rule: a year that reads the same rows as the prior year takes that year's bands.
' Source: record:the-year-opening-in-vba
Private Sub CreditBands(ByVal k As Long, ByVal first As Long)
    Dim band As Long
    Dim j As Long
    If k > 1 Then
        If (EngineFacts.mFact(k - 1, FACT_YEAR) >= FIRST_PUBLISHED_YEAR) = (EngineFacts.mFact(k, FACT_YEAR) >= FIRST_PUBLISHED_YEAR) Then
            For j = POLICY_ACA_BAND_1_START To POLICY_ACA_BAND_1_START + 23
                mPolicy(k, j) = mPolicy(k - 1, j)
            Next j
            Exit Sub
        End If
    End If
    j = POLICY_ACA_BAND_1_START
    For band = 0 To 5
        mPolicy(k, j) = EnginePlan_Law(first + band, COLUMN_A)
        mPolicy(k, j + 1) = EnginePlan_Law(first + band, COLUMN_B)
        mPolicy(k, j + 2) = EnginePlan_Law(first + band, COLUMN_C)
        mPolicy(k, j + 3) = EnginePlan_Law(first + band, COLUMN_D)
        j = j + 4
    Next band
End Sub

' Port of TaxTables.for_year, federal part, for plan year k: priced from the year's own facts.
' Rule: indexed law follows the inflation of the path; an amount fixed in dollars, such as the loss limit, does not.
' Source: record:engine-modules, law:fed.capital_loss_limit
' Python: risk_engine.tax:TaxTables.for_year
Private Sub YearPolicy(ByVal k As Long)
    Dim singleFiler As Boolean
    Dim published As Boolean
    Dim factor As Double
    Dim seniors As Double
    Dim calendarYear As Double
    Dim age As Double
    Dim spouseAge As Double
    Dim taxIndex As Double
    Dim inflation As Double
    Dim first As Long
    calendarYear = EngineFacts.mFact(k, FACT_YEAR)
    inflation = EngineFacts.mFact(k, FACT_DATING_RATE)
    taxIndex = EngineFacts.mFact(k, FACT_TAX_INDEX)
    age = EngineFacts.mFact(k, FACT_AGE)
    spouseAge = EngineFacts.mFact(k, FACT_SPOUSE_AGE)
    singleFiler = (EngineFacts.mFact(k, FACT_FILING_STATUS) = CODE_FILING_STATUS_SINGLE)
    published = False
    If Literal(219) = 1 Then
        If calendarYear >= FIRST_PUBLISHED_YEAR Then published = True
    End If
    mSourceYear(k) = BASE_YEAR
    If published Then
        mSourceYear(k) = FIRST_PUBLISHED_YEAR
        factor = taxIndex / (1 + inflation)
    Else
        factor = taxIndex
    End If
    If mKansas <> 0 Then
        If calendarYear = BASE_YEAR Or calendarYear = FIRST_PUBLISHED_YEAR Then factor = 1
    End If
    seniors = 0
    If age >= 65 Then seniors = 1
    If Not singleFiler Then
        If spouseAge >= 65 Then seniors = seniors + 1
    End If
    If singleFiler Then
        mPolicy(k, POLICY_FEDERAL_DEDUCTION) = Indexed(171, 232, published, factor) + _
            seniors * Indexed(172, 234, published, factor)
    Else
        mPolicy(k, POLICY_FEDERAL_DEDUCTION) = Indexed(23, 231, published, factor) + _
            seniors * Indexed(24, 233, published, factor)
    End If
    FixedAmounts k, singleFiler
    If singleFiler Then
        mPolicy(k, POLICY_AMT_EXEMPTION) = Indexed(174, 236, published, factor)
        mPolicy(k, POLICY_AMT_PHASEOUT) = Indexed(175, 238, published, factor)
    Else
        mPolicy(k, POLICY_AMT_EXEMPTION) = Indexed(80, 235, published, factor)
        mPolicy(k, POLICY_AMT_PHASEOUT) = Indexed(81, 237, published, factor)
    End If
    mPolicy(k, POLICY_AMT_THRESHOLD) = Indexed(85, 239, published, factor)
    mPolicy(k, POLICY_PAYROLL_WAGE_CAP) = Indexed(51, 240, published, factor)
    mPolicy(k, POLICY_SENIOR_DEDUCTION_COUNT) = seniors
    Floors k, RowFor(singleFiler, 144, 6), 7, published, factor, POLICY_ORDINARY_FLOOR_1
    Floors k, RowFor(singleFiler, 154, 17), 3, published, factor, POLICY_GAINS_FLOOR_1
    first = 204
    If calendarYear >= FIRST_PUBLISHED_YEAR Then first = 221
    CreditBands k, first
End Sub

' Select the Kansas candidate (1) or its nominal planning policy (2), or neither (0): a confirmed
' Kansas year (2026 or 2027) then prices the federal amounts at a factor of 1.
' In Python: "fed_factor = 1.0" of TaxTables.for_year when the Kansas year is not projected.
' Rule: 2026 and 2027 are confirmed Kansas years; from 2028 the Kansas amounts are a forecast.
' Source: doc:docs/development/model-contracts.md#kansas-funding-estimates
Public Sub EnginePolicy_SelectKansas(ByVal kansas As Long)
    EngineMarket_InputsChanged
    EnginePolicy_Reset
    mKansas = kansas
End Sub

' Read the surcharge figures of 2027. A person in a tier pays its Part B and its Part D add-on in each of 12 months.
' Rule: the Medicare surcharge has one table, that of 2027. A missing figure is refused, and so is a floor that is not above
' 0 and the floor before it, an amount below 0, and a minimum floor or a rounding that is not above 0.
' Source: table:medicare_surcharge
' Python: risk_engine.facts:surcharge_law
Private Sub ReadSurcharge()
    Dim j As Long
    Dim before As Double
    Dim partB As Double
    Dim partD As Double
    Dim usable As Boolean
    mStep = EnginePlan_Source(SURCHARGE_STEP_ROW, COLUMN_B)
    usable = mStep > 0
    For j = 1 To SURCHARGE_TIERS
        mFloor(j) = EnginePlan_Source(SURCHARGE_FLOOR_ROW + j - 1, COLUMN_C)
        partB = EnginePlan_Source(SURCHARGE_PART_B_ROW + j - 1, COLUMN_C)
        partD = EnginePlan_Source(SURCHARGE_PART_D_ROW + j - 1, COLUMN_C)
        If mFloor(j) <= before Or partB < 0 Or partD < 0 Then usable = False
        If j < SURCHARGE_TIERS Then
            mMinimum(j) = EnginePlan_Source(SURCHARGE_MINIMUM_ROW + j - 1, COLUMN_B)
            If mMinimum(j) <= 0 Then usable = False
        End If
        mYearly(j) = (partB + partD) * 12
        before = mFloor(j)
    Next j
    If Not usable Then Refuse SURCHARGE_REFUSAL
End Sub

' Round one income floor of the Medicare surcharge as the law says.
' Rule: a floor is rounded to the cent and then to the nearest thousand, a half up both times.
' Source: table:medicare_surcharge
' Python: risk_engine.facts:surcharge_table
Private Function RoundedFloor(ByVal value As Double) As Double
    RoundedFloor = Int((Int(value * 100 + 0.5) + 50 * mStep) / (100 * mStep)) * mStep
End Function

' The surcharge table of plan year k: five Single floors, five Joint floors, five yearly amounts and the base year.
' Rule: floors 1 to 4 follow prices but not below the law's minimum, floor 5 never falls, and the amounts are not rounded.
' A Joint floor is twice the rounded Single one, and one and a half times it for floor 5.
' Source: table:medicare_surcharge
' Python: risk_engine.facts:surcharge_table
Private Sub SurchargeTable(ByVal k As Long)
    Dim factor As Double
    Dim lowest As Double
    Dim j As Long
    factor = EngineFacts.mFact(k, FACT_TAX_INDEX) / (1 + EngineFacts.mFact(k, FACT_DATING_RATE))
    For j = 1 To SURCHARGE_TIERS
        If j < SURCHARGE_TIERS Then
            lowest = mFloor(j) * factor
            If mMinimum(j) > lowest Then lowest = mMinimum(j)
            mSurcharge(k, j) = RoundedFloor(lowest)
            mSurcharge(k, SURCHARGE_TIERS + j) = mSurcharge(k, j) * 2
        Else
            mSurcharge(k, j) = RoundedFloor(mFloor(j) * PyMax(1, factor))
            mSurcharge(k, SURCHARGE_TIERS + j) = mSurcharge(k, j) * 1.5
        End If
        mSurcharge(k, 2 * SURCHARGE_TIERS + j) = mYearly(j) * factor
    Next j
    mSurcharge(k, SURCHARGE_TOTAL) = SURCHARGE_BASE_YEAR
End Sub

' Read the deduction for people aged 65 or over: four figures above 0, then its first and last tax year.
' Rule: a figure that is missing or cannot be used is refused before any year is priced.
' Source: table:senior_deduction
' Python: risk_engine.facts:senior_law
Private Sub ReadSenior()
    Dim j As Long
    For j = 1 To SENIOR_FIGURES
        mSeniorLaw(j) = EnginePlan_Source(SENIOR_ROW + j - 1, COLUMN_B)
        If j <= 4 Then
            If Not mSeniorLaw(j) > 0 Then Refuse "A figure of the senior deduction on Tax_Tables must be a number above 0."
        ElseIf Fix(mSeniorLaw(j)) <> mSeniorLaw(j) Then
            Refuse "A year of the senior deduction on Tax_Tables must be a whole year."
        End If
    Next j
    If mSeniorLaw(6) < mSeniorLaw(5) Then Refuse "Tax_Tables!B512 needs a year that is not before Tax_Tables!B511."
End Sub

' The deduction of plan year k: its figures in the tax years that have it, and 0 in every other.
' Rule: each person of 65 or over on the return counts, from 2025 to 2028 only, and no figure follows prices.
' Source: table:senior_deduction
' Python: risk_engine.tax:SeniorDeductionLaw.of_return
Private Sub SeniorYear(ByVal k As Long)
    If EngineFacts.mFact(k, FACT_YEAR) < mSeniorLaw(5) Or EngineFacts.mFact(k, FACT_YEAR) > mSeniorLaw(6) Then Exit Sub
    mSenior(k, SENIOR_AMOUNT) = mSeniorLaw(1)
    mSenior(k, SENIOR_RATE) = mSeniorLaw(2)
    mSenior(k, SENIOR_START_SINGLE) = mSeniorLaw(3)
    mSenior(k, SENIOR_START_JOINT) = mSeniorLaw(4)
    mSenior(k, SENIOR_PEOPLE) = mPolicy(k, POLICY_SENIOR_DEDUCTION_COUNT)
End Sub

' Price every plan year of the facts EngineFacts_Build last computed.
' In Python: engine_fixture.federal_policy for every year of facts.plan_facts.
' Rule: every year of tax policy is bound before any year is funded.
' Source: record:written-rows-close-the-display-boundary
Public Sub EnginePolicy_Build()
    Dim k As Long
    EnginePolicy_Reset
    mYearTotal = EngineFacts_YearTotal()
    If mYearTotal < 1 Then
        mPrepared = EngineFacts_Ready()
        Exit Sub
    End If
    ReDim mSourceYear(1 To mYearTotal)
    ReDim mPolicy(1 To mYearTotal, 1 To POLICY_TOTAL)
    ReDim mSurcharge(1 To mYearTotal, 1 To SURCHARGE_TOTAL)
    ReDim mSenior(1 To mYearTotal, 1 To SENIOR_TOTAL)
    ReadSenior
    ReadSurcharge
    For k = 1 To mYearTotal
        YearPolicy k
        SurchargeTable k
        SeniorYear k
    Next k
    mPrepared = EngineFacts_Ready()
End Sub

' One federal policy value of plan year k by its place, POLICY_FEDERAL_DEDUCTION to POLICY_ACA_BAND_6_HIGH.
' In Python: engine_fixture.federal_policy, one value.
' Rule: a year outside the build has no policy, and asking for one is refused.
' Source: record:written-rows-close-the-display-boundary
Public Function EnginePolicy_Value(ByVal k As Long, ByVal place As Long) As Double
    If k < 1 Or k > mYearTotal Then Refuse "No such plan year."
    EnginePolicy_Value = mPolicy(k, place)
End Function

' One figure of the surcharge table of plan year k: Single floors 1 to 5, Joint 6 to 10, amounts 11 to 15, the base year 16.
' In Python: risk_engine.facts:SurchargeTable
' Rule: the year's surcharge table is read as it was priced, independent of later plan edits.
' Source: table:medicare_surcharge
Public Function EnginePolicy_Surcharge(ByVal k As Long, ByVal place As Long) As Double
    If k < 1 Or k > mYearTotal Then Refuse "No such plan year."
    EnginePolicy_Surcharge = mSurcharge(k, place)
End Function

' One figure of the deduction for people aged 65 or over in plan year k, SENIOR_AMOUNT to SENIOR_PEOPLE.
' In Python: risk_engine.tax:SeniorDeductionLaw
' Rule: the year's deduction is read as it was priced, independent of later plan edits.
' Source: table:senior_deduction
Public Function EnginePolicy_Senior(ByVal k As Long, ByVal place As Long) As Double
    If k < 1 Or k > mYearTotal Then Refuse "No such plan year."
    EnginePolicy_Senior = mSenior(k, place)
End Function

' The tier of an income in plan year k: the number of floors 1 to 4 it is above, and one more when it reaches floor 5.
' Rule: an income at floors 1 to 4 stays in the lower tier, and one at floor 5 is in the top tier.
' Source: table:medicare_surcharge
' Python: risk_engine.facts:SurchargeTable.tier
Public Function EnginePolicy_SurchargeTier(ByVal k As Long, ByVal income As Double, ByVal singleFiler As Boolean) As Long
    Dim first As Long
    Dim j As Long
    Dim tier As Long
    If Not singleFiler Then first = SURCHARGE_TIERS
    For j = 1 To SURCHARGE_TIERS - 1
        If income > mSurcharge(k, first + j) Then tier = tier + 1
    Next j
    If income >= mSurcharge(k, first + SURCHARGE_TIERS) Then tier = tier + 1
    EnginePolicy_SurchargeTier = tier
End Function

' A person's yearly surcharge in a tier of plan year k; tier 0 has none.
' In Python: risk_engine.facts:SurchargeTable
' Rule: each covered person pays the amount of the household's tier.
' Source: table:medicare_surcharge
Public Function EnginePolicy_SurchargeAmount(ByVal k As Long, ByVal tier As Long) As Double
    If tier > 0 Then EnginePolicy_SurchargeAmount = mSurcharge(k, 2 * SURCHARGE_TIERS + tier)
End Function

' The source year of the federal figures that plan year k uses.
' Rule: report the federal source year chosen at pricing, independent of later plan edits.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.tax:TaxTables.base_year
Public Function EnginePolicy_BaseYear(ByVal k As Long) As Long
    If k < 1 Or k > mYearTotal Then Err.Raise ENGINE_ERROR, "EnginePolicy", "Invalid policy year."
    EnginePolicy_BaseYear = mSourceYear(k)
End Function

' Drop the federal policy and everything built on it.
' Rule: an input edit or failed rebuild also retires all dependent pricing and saved rows.
' Source: record:the-year-opening-in-vba
Public Sub EnginePolicy_Reset()
    mPrepared = False
    mYearTotal = 0
    Erase mPolicy
    Erase mSurcharge
    EngineStatePolicy_Reset
End Sub

' Whether the federal policy of every plan year is built.
' Rule: only a complete build on current inputs can feed the next stage, including an empty horizon.
' Source: record:the-year-opening-in-vba
Public Function EnginePolicy_Ready() As Boolean
    EnginePolicy_Ready = mPrepared
End Function

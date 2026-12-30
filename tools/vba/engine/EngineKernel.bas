Attribute VB_Name = "EngineKernel"
Option Explicit

Private mBaseline As Boolean
Private mQuestions() As Double
Private mActive() As Double
Private mScenario As Long
Private mPosted As Long
Private mReview As Boolean
Private mAvailable As Boolean
Private mPolicies() As Double
Private mDetail() As Double
Private mExtras() As Double
Private mEntries() As Double
Private mPresent() As Boolean
Private mCloses() As Double
Private mDeposits() As Double

' The following synthetic helpers exist so the Runner, the Writer and the
' sheet reader can be proven before the real kernel arrives: every value it returns is a
' whole number built from the loaded inputs, so a test knows every cell in advance.
' tests/engine_fixture_workbook.py holds the same arithmetic in Python.

' The seed: each plan number rounded down, a true flag as one, added in block order.
' Rule: the stub reads every kind of cell, so a changed kind can change its result.
' Source: record:the-context-marks-each-kind-of-cell, record:the-engine-skeleton
Public Function EngineKernel_Seed() As Double
    Dim total As Double
    Dim r As Long
    Dim c As Long
    Dim held As Long
    For r = 1 To EngineInputs_RowTotal(ENGINE_BLOCK_PLAN)
        For c = 1 To EngineInputs_ColumnTotal(ENGINE_BLOCK_PLAN)
            held = EngineInputs_Kind(ENGINE_BLOCK_PLAN, r, c)
            If held = ENGINE_CELL_NUMBER Then
                total = total + Int(EngineInputs_Number(ENGINE_BLOCK_PLAN, r, c))
            ElseIf held = ENGINE_CELL_FLAG Then
                If EngineInputs_Flag(ENGINE_BLOCK_PLAN, r, c) Then total = total + 1
            End If
        Next c
    Next r
    EngineKernel_Seed = total
End Function

' A whole number from one input cell, between the limits. Anything else is refused.
' Rule: a number that is not whole or not in range is refused, never rounded into range.
' Source: record:the-engine-skeleton
Private Function WholeInput(ByVal blockIndex As Long, ByVal r As Long, ByVal lowest As Long, _
                            ByVal highest As Long, ByVal reason As String) As Long
    Dim x As Double
    Dim allowed As Boolean
    If EngineInputs_Kind(blockIndex, r, 1) = ENGINE_CELL_NUMBER Then
        x = EngineInputs_Number(blockIndex, r, 1)
        If x >= lowest Then
            If x <= highest Then allowed = (x = Int(x))
        End If
    End If
    If Not allowed Then Err.Raise ENGINE_ERROR, "EngineKernel", reason
    WholeInput = CLng(x)
End Function

' How many market paths the inputs ask for, at most the capacity of the result area.
' Rule: a batch that does not fit the result area is refused before it starts.
' Source: record:the-engine-skeleton
Public Function EngineKernel_PathTotal(ByVal capacity As Long) As Long
    EngineKernel_PathTotal = WholeInput(ENGINE_BLOCK_MARKET, 1, 1, capacity, _
                                        "Enter a whole number of market paths that fits the result area.")
End Function

' The path the inputs ask to view, among the paths of the batch.
' Rule: a view is refused without a batch, and only a path of the batch can be viewed.
' Source: record:the-run-state-cases
Public Function EngineKernel_ViewPath(ByVal pathTotal As Long) As Long
    EngineKernel_ViewPath = WholeInput(ENGINE_BLOCK_VIEW, 1, 1, pathTotal, _
                                       "Enter the number of a calculated market path to view.")
End Function

' Fill one ledger for one path (the base plan is path 0) with known whole numbers.
' Rule: the skeleton tests its run control over a stub that writes known numbers.
' Source: record:the-engine-skeleton
Public Sub EngineKernel_FillLedger(ByVal ledgerIndex As Long, ByVal pathIndex As Long, ByVal rowTotal As Long, _
                                   ByVal columnTotal As Long, ByRef grid() As Double)
    Dim origin As Double
    Dim r As Long
    Dim c As Long
    origin = EngineKernel_Seed() + CDbl(ledgerIndex) * 100000# + CDbl(pathIndex) * 1000#
    ReDim grid(1 To rowTotal, 1 To columnTotal)
    For r = 1 To rowTotal
        For c = 1 To columnTotal
            grid(r, c) = origin + CDbl(r) * 10# + CDbl(c)
        Next c
    Next r
End Sub

' Run one market path and return how it ended. The summary holds the path number, its
' ending figure, how it ended and the size of the batch. The stub has no rule that can
' fail, so a path needs review only when the caller names it.
' Rule: a path that needs review leaves the batch incomplete; it is not a failure.
' Source: record:run-states-and-invariants
Public Function EngineKernel_RunPath(ByVal pathIndex As Long, ByVal pathTotal As Long, ByVal reviewPath As Long, _
                                     ByRef summary() As Double) As Long
    Dim ended As Long
    ended = ENGINE_PATH_POSTED
    If pathIndex = reviewPath Then ended = ENGINE_PATH_REVIEW
    ReDim summary(1 To ENGINE_PATH_FIELDS)
    summary(1) = pathIndex
    summary(2) = EngineKernel_Seed() + EngineInputs_Number(ENGINE_BLOCK_MARKET, 2, 1) + CDbl(pathIndex) * 7#
    summary(3) = ended
    summary(4) = pathTotal
    EngineKernel_RunPath = ended
End Function

' Run every plan year of one path and keep the posted years.
' Rule: one continuous path under the prepared plan facts, without a spending cut. A review retains only
' earlier posted years. Refusal, fault or an interrupted run cannot expose a partial answer.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.annual:AnnualModel.run
Public Function EngineKernel_Project(ByVal years As Long, ByVal supplied As Boolean, ByRef rates() As Double, _
                                     Optional ByRef activePeriod As Long = 0) As Long
    Dim unused(0 To 0) As Double
    activePeriod = 0
    EngineKernel_Project = ProjectRows(years, supplied, rates, False, unused, 0, 0, 0, 0, activePeriod)
End Function

' Refuse market settings that were made for another investment mix.
' Rule: an exported setting must use the loaded household's asset model and fee-adjusted account returns.
' Source: record:the-year-opening-in-vba
Private Sub RequireMatchingPortfolio(ByRef settings() As Double)
    Dim place As Long
    Dim mixIndex As Long
    Dim asset As Long
    Dim n As Long
    Dim j As Long
    n = EnginePlan_AssetTotal()
    place = PS_STRESS_COUNT + PATH_RETURN_STRESSES + 1
    If settings(place) <> n Then Err.Raise ENGINE_ERROR, "EngineKernel", "Wrong market asset count."
    For mixIndex = MIX_ROW_MEANS To MIX_FIXED_ROWS + n
        If mixIndex <> MIX_ROW_ORDINARY_YIELDS And mixIndex <> MIX_ROW_QUALIFIED_YIELDS Then
            For asset = 1 To n
                place = place + 1
                If settings(place) <> EnginePlan_Mix(mixIndex, asset) Then
                    Err.Raise ENGINE_ERROR, "EngineKernel", "The market mix does not match the loaded plan."
                End If
            Next asset
        End If
        If mixIndex = MIX_ROW_VOLATILITIES Then
            For asset = 1 To n
                place = place + 1
                If settings(place) <> EnginePlan_EarlyLoss(asset) Then
                    Err.Raise ENGINE_ERROR, "EngineKernel", "The market mix does not match the loaded plan."
                End If
            Next asset
        End If
    Next mixIndex
    For j = ASSUME_RETURNS_WORKING_TAXABLE To ASSUME_RETURNS_RETIRED_HSA
        place = place + 1
        If settings(place) <> EngineFacts_Assume(j) Then
            Err.Raise ENGINE_ERROR, "EngineKernel", "The market returns do not match the loaded plan."
        End If
    Next j
End Sub

' Run one market scenario of the loaded plan.
' Rule: one scenario from the loaded household, with no reuse of prices or a fixed result.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.market:run_path
Public Function EngineKernel_Scenario(ByVal code As Long, ByRef settings() As Double, _
                                      ByVal trigger As Double, ByVal cutRate As Double, _
                                      ByVal flexibleShare As Double, Optional ByRef activePeriod As Long = 0) As Long
    Dim planned() As Double
    Dim rates() As Double
    Dim baselineEnd As Long
    activePeriod = 0
    PrepareScenario code, settings, False, planned, rates, baselineEnd, activePeriod
    If baselineEnd <> 0 Then
        EngineKernel_Scenario = baselineEnd
        Exit Function
    End If
    EngineKernel_Scenario = EngineKernel_Market(EnginePaths_Years(), rates, EnginePaths_Flexible(), planned, _
                                                trigger, cutRate, flexibleShare, EnginePaths_MedicalFloor(), activePeriod)
    If EngineKernel_Scenario = 0 Then mScenario = code
End Function

' Set up one scenario: run the plan at entered prices, then price the path.
' Rule: the entered-price plan supplies guardrail thresholds before the path is priced.
' Source: record:the-year-opening-in-vba
' Python: native_bootstrap:planned_openings
Private Sub PrepareScenario(ByVal code As Long, ByRef settings() As Double, ByVal pairRun As Boolean, _
                            ByRef planned() As Double, ByRef rates() As Double, ByRef baselineEnd As Long, _
                            Optional ByRef activePeriod As Long = 0)
    baselineEnd = 0
    EngineFacts_Reset
    EnginePaths_Reset
    If LBound(settings) <> 1 Then Err.Raise ENGINE_ERROR, "EngineKernel", "Invalid market settings."
    EnginePaths_Setup settings, UBound(settings)
    If settings(PS_OPENING) <> EnginePlan_Number(8) Or settings(PS_LAST) <> EnginePlan_Number(53) _
            Or settings(PS_RETIREMENT) <> EnginePlan_Number(10) Or settings(PS_INFLATION) <> EnginePlan_Number(14) Then
        Err.Raise ENGINE_ERROR, "EngineKernel", "The market calendar does not match the loaded plan."
    End If
    EngineFacts_Build False
    RequireMatchingPortfolio settings
    EnginePaths_Spec code
    If pairRun Or EnginePaths_Flexible() Then
        baselineEnd = EngineKernel_Planned(planned, activePeriod)
        If baselineEnd <> 0 Then Exit Sub
    Else
        ReDim planned(1 To EnginePaths_Years())
    End If
    PriceScenario rates
End Sub

' Run the plan at entered prices and keep each year's opening investments.
' Rule: keep the nominal investment balance before each year of the entered-price plan.
' Source: record:the-year-opening-in-vba
' Python: native_bootstrap:planned_openings
Public Function EngineKernel_Planned(ByRef planned() As Double, ByRef activePeriod As Long) As Long
    Dim years As Long
    Dim k As Long
    Dim prior As Double
    Dim unused(0 To 0) As Double
    activePeriod = 0
    EngineKernel_Invalidate
    Erase planned
    years = EngineFacts_YearTotal()
    If years < 1 Or years > 125 Then Err.Raise ENGINE_ERROR, "EngineKernel", "Wrong baseline horizon."
    EnginePolicy_Build
    EngineStatePolicy_Build
    EngineYear_Start
    ReDim planned(1 To years)
    planned(1) = InvestedOpening()
    EngineKernel_Planned = EngineKernel_Project(years, False, unused, activePeriod)
    If EngineKernel_Planned <> 0 Then Exit Function
    For k = 2 To years
        If Not EngineKernel_Entry(k - 1, 30, prior) Then
            EngineKernel_Invalidate
            Err.Raise ENGINE_ERROR, "EngineKernel", "Missing planned opening."
        End If
        planned(k) = prior
    Next k
    EngineKernel_Invalidate
    activePeriod = 0
End Function

' Build the facts and both tax policies for the prices of one path.
' Rule: price the generated inflation path and both tax schedules together with the four annual returns.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.market:priced_model
Private Sub PriceScenario(ByRef rates() As Double)
    Dim years As Long
    Dim k As Long
    Dim j As Long
    Dim prices() As Double
    years = EnginePaths_Years()
    If years < 1 Or years > 125 Then Err.Raise ENGINE_ERROR, "EngineKernel", "Wrong market horizon."
    ReDim prices(1 To years)
    ReDim rates(0 To years, 1 To 4)
    For k = 1 To years
        prices(k) = EnginePaths_Inflation(k)
        For j = 1 To 4
            rates(k, j) = EnginePaths_Return(k, j)
        Next j
    Next k
    EngineFacts_PricePath EnginePaths_EndAge(), prices
    EnginePolicy_Build
    EngineStatePolicy_Build
End Sub

' Run one leg of a batch: a fixed path, or the flexible path beside it.
' Rule: only the paired flexible leg can use its fixed path's returns, prices and two policy schedules.
' Source: record:the-year-opening-in-vba
' Python: native_bootstrap:build_captures
Public Function EngineKernel_BatchLeg(ByVal code As Long, ByVal pending As Long, ByRef settings() As Double, _
        ByRef planned() As Double, ByRef rates() As Double, ByRef guard() As Double, ByRef activePeriod As Long) As Long
    Dim flexible As Boolean
    Dim medicalFloor As Double
    activePeriod = 0
    EngineKernel_Invalidate
    If pending = 0 Then
        EnginePaths_Setup settings, UBound(settings)
        EnginePaths_Spec code
        If code > PATH_FLEXIBLE And code <= PATH_FLEXIBLE + PATH_PAIRS_LIMIT Then
            Err.Raise ENGINE_ERROR, "EngineKernel", "Missing fixed path."
        End If
        PriceScenario rates
        flexible = EnginePaths_Flexible()
        medicalFloor = EnginePaths_MedicalFloor()
    Else
        If pending < 1 Or pending > settings(PS_PAIRS) Or code <> pending + PATH_FLEXIBLE Then
            Err.Raise ENGINE_ERROR, "EngineKernel", "Mismatched flexible path."
        End If
        flexible = True
    End If
    EngineKernel_BatchLeg = EngineKernel_Market(EngineFacts_YearTotal(), rates, flexible, planned, _
                                                guard(1), guard(2), guard(3), medicalFloor, activePeriod)
    If EngineKernel_BatchLeg = ENGINE_PATH_POSTED Then mScenario = code
End Function

' Run one market path with its spending guardrail and medical reserve.
' Rule: each market path takes its own controls and prices, never a previous path's reserve.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.market:run_path
Public Function EngineKernel_Market(ByVal years As Long, ByRef rates() As Double, ByVal flexible As Boolean, _
                                    ByRef planned() As Double, ByVal trigger As Double, ByVal cutRate As Double, _
                                    ByVal flexibleShare As Double, ByVal medicalFloor As Double, _
                                    Optional ByRef activePeriod As Long = 0) As Long
    activePeriod = 0
    EngineKernel_Invalidate
    If years < 1 Or years > 125 Then Err.Raise ENGINE_ERROR, "EngineKernel", "Wrong market horizon."
    If Not EngineMath_Finite(medicalFloor) Or medicalFloor < 0 Then
        Err.Raise ENGINE_ERROR, "EngineKernel", "The medical reserve must be a nonnegative annual amount."
    End If
    If Not UnitFraction(trigger) Or Not UnitFraction(cutRate) Or Not UnitFraction(flexibleShare) Then
        Err.Raise ENGINE_ERROR, "EngineKernel", "Guardrail trigger, cut and flexible share must be between 0 and 1"
    End If
    If flexible Then
        If LBound(planned) <> 1 Or UBound(planned) <> years Then
            Err.Raise ENGINE_ERROR, "EngineKernel", "Guardrail requires a reconciled opening balance for each year."
        End If
    End If
    EngineKernel_Market = ProjectRows(years, True, rates, flexible, planned, trigger, cutRate, flexibleShare, medicalFloor, activePeriod)
End Function

' Whether a number is from 0 to 1.
' Rule: all three guardrail settings are fractions.
' Source: record:the-year-opening-in-vba
Private Function UnitFraction(ByVal amount As Double) As Boolean
    UnitFraction = EngineMath_Finite(amount) And amount >= 0 And amount <= 1
End Function

' What all accounts hold together at the start of the year.
' Rule: the opening investment balance is computed before posting or applying this year's returns.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.annual:AnnualModel.run
Private Function InvestedOpening() As Double
    Dim roth(1 To 4) As Double
    Dim j As Long
    For j = 1 To 4
        roth(j) = EngineYear.mState(YS_ROTH_1 + j - 1)
    Next j
    InvestedOpening = EngineYear.mState(YS_TAXABLE) + EngineYear.mState(YS_TRADITIONAL) + _
                      EngineMath_Sum(roth, 1, 4) + EngineYear.mState(YS_HSA)
End Function

' The year's spending cut under the guardrail, or an error for amounts it cannot use.
' Rule: validate even a working year. Equality to the trigger does not cut spending.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.paths:Guardrail.reduction
Private Function MarketReduction(ByVal k As Long, ByVal planned As Double, ByVal trigger As Double, _
                                 ByVal cutRate As Double, ByVal flexibleShare As Double) As Double
    Dim valid As Boolean
    MarketReduction = OpeningCut(k, InvestedOpening(), planned, trigger, cutRate, flexibleShare, valid)
    If Not valid Then
        Err.Raise ENGINE_ERROR, "EngineKernel", "Guardrail balances and living spending must be finite and nonnegative"
    End If
End Function

' The spending cut that one opening balance calls for.
' Rule: a failed preview requires the normal flexible run to report its own first error.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.paths:Guardrail.reduction
Private Function OpeningCut(ByVal k As Long, ByVal actual As Double, ByVal planned As Double, _
                            ByVal trigger As Double, ByVal cutRate As Double, ByVal flexibleShare As Double, _
                            ByRef valid As Boolean) As Double
    Dim living As Double
    valid = False
    living = EngineFacts.mFact(k, FACT_FLEXIBLE_BASE)
    If Not EngineMath_Finite(actual) Or Not EngineMath_Finite(planned) Or Not EngineMath_Finite(living) _
            Or actual < 0 Or planned < 0 Or living < 0 Then
        Exit Function
    End If
    valid = True
    If EngineFacts.mFact(k, FACT_WORKING) = 0 And actual < trigger * planned Then
        OpeningCut = living * flexibleShare * cutRate
    End If
End Function

' Run the years of one path in order and keep each posted year.
' Rule: every fixed, flexible or reserve path posts the same annual transactions and checks.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.annual:AnnualModel.run
Private Function ProjectRows(ByVal years As Long, ByVal supplied As Boolean, ByRef rates() As Double, _
                             ByVal flexible As Boolean, ByRef planned() As Double, ByVal trigger As Double, _
                             ByVal cutRate As Double, ByVal flexibleShare As Double, ByVal medicalFloor As Double, _
                             Optional ByRef activePeriod As Long = 0) As Long
    Dim reduction As Double
    Dim k As Long
    Dim j As Long
    Dim ended As Long
    Dim value As Double
    EngineYear_Start
    If Not EngineStatePolicy_Ready() Then Err.Raise ENGINE_ERROR, "EngineKernel", "Rebuild projection inputs."
    If years <> EngineFacts_YearTotal() Then Err.Raise ENGINE_ERROR, "EngineKernel", "Wrong projection horizon."
    If supplied Then
        ' Index zero reserves an empty tape for an opening-only plan.
        If LBound(rates, 1) <> 0 Or UBound(rates, 1) <> years Or LBound(rates, 2) <> 1 Or UBound(rates, 2) <> 4 Then
            Err.Raise ENGINE_ERROR, "EngineKernel", "A path needs four rates per year."
        End If
    End If
    ' AnnualModel binds every tax year before opening the first funding question.
    For k = 1 To years
        If EngineStatePolicy_Status(k) <> PS_PRICED Then
            Err.Raise ENGINE_ERROR, "EngineKernel", "The state policy does not price the year."
        End If
    Next k
    ReDim mPolicies(0 To years, 1 To YEAR_POLICY_SENIOR_DEDUCTION_QUALIFIED_COUNT)
    ReDim mExtras(0 To years, 1 To 26)
    ReDim mDetail(0 To years, 1 To FUNDING_DETAIL_REVIEW_DETAIL)
    ReDim mEntries(0 To years, 1 To ANNUAL_TOTAL)
    ReDim mPresent(0 To years, 1 To ANNUAL_TOTAL)
    ReDim mCloses(0 To years, 1 To YS_TOTAL)
    ReDim mDeposits(0 To 2 * years)
    For k = 1 To years
        activePeriod = k
        ' The annual loop reads the year's stores directly, so their owners are asked here, once a year.
        If Not (EngineFacts_Ready() And EnginePolicy_Ready() And EngineStatePolicy_Ready()) Then
            Err.Raise ENGINE_ERROR, "EngineKernel", "Rebuild projection inputs."
        End If
        If supplied Then
            If flexible Then
                EngineYear_Cancel
                reduction = MarketReduction(k, planned(k), trigger, cutRate, flexibleShare)
            End If
            EngineYear_OpenRates k, rates(k, 1), rates(k, 2), rates(k, 3), rates(k, 4), flexible, reduction, medicalFloor
        Else
            EngineYear_Open k
        End If
        ended = EngineYear_Select()
        If ended <> 0 Then
            ProjectRows = ended
            If ended = 1 Then
                mDetail(k, FUNDING_DETAIL_YEAR) = EngineFacts.mFact(k, FACT_YEAR)
                mDetail(k, FUNDING_DETAIL_STATUS) = 3
                If EngineWalk_ReviewConvert() Then mDetail(k, FUNDING_DETAIL_CONVERSION_PASS) = 1
                mDetail(k, FUNDING_DETAIL_REVIEW_RULE) = EngineFunding_Code()
                mDetail(k, FUNDING_DETAIL_REVIEW_PIECE) = EngineWalk_ReviewPiece()
                mDetail(k, FUNDING_DETAIL_REVIEW_DETAIL) = EngineWalk_ReviewDetail()
                mReview = True
                mAvailable = True
            End If
            Exit Function
        End If
        If Not supplied And EngineFacts_BasePrices() Then SaveOpening k, years
        If flexible Then mExtras(k, 24) = reduction / EngineFacts.mFact(k, FACT_CPI)
        mExtras(k, 18) = EngineYear.mOpened(YO_SEASONED_1)
        mExtras(k, 19) = EngineYear.mOpened(YO_SEASONED_2)
        mExtras(k, 25) = EngineYear.mOpened(YO_SURCHARGE_TIER)
        mExtras(k, 26) = EngineYear.mOpened(YO_SURCHARGE_INCOME)
        For j = 1 To 4
            mExtras(k, 19 + j) = EngineYear_Rate(k, j)
        Next j
        EngineSettle_Post k
        For j = QO_ORDINARY_BEFORE_SS To QO_CALIFORNIA_EXEMPTION_CREDIT
            mExtras(k, j - QO_ORDINARY_BEFORE_SS + 1) = EngineQuote.mOut(j)
        Next j
        EngineSettle_CopyYear k, mEntries, mPresent
        For j = 1 To YS_TOTAL
            mCloses(k, j) = EngineYear.mState(j)
        Next j
        mDeposits(2 * k - 1) = EngineYear_History(2 * k - 1)
        mDeposits(2 * k) = EngineYear_History(2 * k)
        CaptureDetail k
        EngineLedger_PolicyRow k, mPolicies
        mPosted = k
        activePeriod = 0
    Next k
    mBaseline = Not supplied And EngineFacts_BasePrices()
    mAvailable = True
End Function

' Copy the first amounts of years 1 to n, all of which must be present.
' Rule: a missing amount stops the run; nothing is filled in for it.
' Source: record:the-year-opening-in-vba
Public Sub EngineKernel_CopyAmounts(ByVal n As Long, ByVal last As Long, ByRef amounts() As Double)
    Dim k As Long
    Dim j As Long
    If n > EngineKernel_Posted() Or last > ANNUAL_TOTAL Then Err.Raise ENGINE_ERROR, "EngineKernel", "Invalid projection entry."
    For k = 1 To n
        For j = 1 To last
            If Not mPresent(k, j) Then Err.Raise ENGINE_ERROR, "EngineKernel", "Missing annual amount."
            amounts(k, j) = mEntries(k, j)
        Next j
    Next k
End Sub

' How many years the last projection posted.
' Rule: read only the posted prefix of a complete or review path.
' Source: record:the-year-opening-in-vba
Public Function EngineKernel_Posted() As Long
    If Not mAvailable Then Err.Raise ENGINE_ERROR, "EngineKernel", "No completed projection."
    EngineKernel_Posted = mPosted
End Function

' Read one annual figure of a posted year; False when it has none.
' Rule: optional entries remain distinct from present values of zero.
' Source: record:the-year-opening-in-vba
Public Function EngineKernel_Entry(ByVal k As Long, ByVal j As Long, ByRef value As Double) As Boolean
    If k < 1 Or k > EngineKernel_Posted() Or j < 1 Or j > ANNUAL_TOTAL Then
        Err.Raise ENGINE_ERROR, "EngineKernel", "Invalid projection entry."
    End If
    If Not mPresent(k, j) Then Exit Function
    value = mEntries(k, j)
    EngineKernel_Entry = True
End Function

' One closing balance of a posted year, or one conversion made up to it.
' Rule: carry only conversions posted through the requested year.
' Source: record:the-year-opening-in-vba
Public Function EngineKernel_Close(ByVal k As Long, ByVal j As Long) As Double
    If k < 1 Or k > EngineKernel_Posted() Then Err.Raise ENGINE_ERROR, "EngineKernel", "Invalid closing position."
    If j < 1 Or j > YS_TOTAL + 2 * k Then
        Err.Raise ENGINE_ERROR, "EngineKernel", "Invalid closing position."
    End If
    If j > YS_TOTAL Then
        EngineKernel_Close = mDeposits(j - YS_TOTAL)
    Else
        EngineKernel_Close = mCloses(k, j)
    End If
End Function

' Keep how the year was funded, beside its posted figures.
' Rule: detail follows a successful posting. Counters include the allowance and any earlier conversion pass.
' Source: record:the-walk-in-vba
' Python: risk_engine.ledger_view:_funding_row
Private Sub CaptureDetail(ByVal k As Long)
    Dim kind As Long
    Dim gap As Double
    Dim cent As Double
    Dim j As Long
    Dim funded As Boolean
    kind = EngineFunding_LegalKind()
    funded = EngineFunding_Funded()
    If Not mPresent(k, 11) Then Err.Raise ENGINE_ERROR, "EngineKernel", "Missing nominal shortfall."
    gap = mEntries(k, 11)
    cent = 1
    cent = cent / 100
    mDetail(k, 1) = EngineFacts.mFact(k, FACT_YEAR)
    mDetail(k, 2) = EngineFacts.mFact(k, FACT_AGE)
    mDetail(k, 3) = 1
    If Not funded Then mDetail(k, 3) = 2
    mDetail(k, 4) = EngineFunding_Selected()
    mDetail(k, 5) = EngineFunding_Posted(1)
    mDetail(k, 6) = EngineFunding_Posted(2)
    mDetail(k, 7) = kind
    If kind = 1 Then mDetail(k, 8) = 1
    If kind = 4 Then mDetail(k, 9) = 1
    If kind = 3 Then mDetail(k, 10) = 1
    mDetail(k, 11) = EngineFunding_Passes()
    If EngineFunding_Convert() Then mDetail(k, 12) = 1
    If gap >= cent Or (Not funded And gap > 0) Then mDetail(k, 13) = 1
    If Not funded And gap > 0 And gap < cent Then
        mDetail(k, 14) = 2
        If EngineFunding_Counter(6, False) > 0 Then mDetail(k, 14) = 1
    End If
    EngineFunding_CopyCounters k, mDetail
End Sub

' Read one funding detail of a year; False when it has none.
' Rule: a posted row has no review fields and no shortfall reason outside an unfunded sub-cent gap.
' Source: record:the-walk-in-vba
' Python: risk_engine.ledger_view:_funding_row
Public Function EngineKernel_Detail(ByVal k As Long, ByVal j As Long, ByRef value As Double) As Boolean
    Dim posted As Long
    posted = EngineKernel_Posted()
    If k < 1 Or j < 1 Or j > FUNDING_DETAIL_REVIEW_DETAIL Then
        Err.Raise ENGINE_ERROR, "EngineKernel", "Invalid funding detail."
    End If
    If k > posted Then
        If Not mReview Or k <> posted + 1 Then Err.Raise ENGINE_ERROR, "EngineKernel", "Invalid funding detail."
        Select Case j
            Case FUNDING_DETAIL_YEAR, FUNDING_DETAIL_STATUS, FUNDING_DETAIL_CONVERSION_PASS, _
                 FUNDING_DETAIL_REVIEW_RULE, FUNDING_DETAIL_REVIEW_PIECE, FUNDING_DETAIL_REVIEW_DETAIL
                EngineKernel_Detail = True
            Case Else
                Exit Function
        End Select
    Else
        If j > FUNDING_DETAIL_CENT_SEARCHES_SETTLED_PASS Then Exit Function
        If j = FUNDING_DETAIL_SHORTFALL_REASON And mDetail(k, FUNDING_DETAIL_SHORTFALL_REASON) = 0 Then Exit Function
    End If
    value = mDetail(k, j)
    EngineKernel_Detail = True
End Function

' Drop the last projection and everything read from it.
' Rule: replacing the inputs, pricing or initial state retires the preceding projection.
' Source: record:the-year-opening-in-vba
Public Sub EngineKernel_Invalidate()
    mBaseline = False
    Erase mQuestions
    Erase mActive
    mScenario = 0
    EngineYear_Cancel
    mAvailable = False
    mPosted = 0
    mReview = False
End Sub

' Read one tax policy figure of a posted year; False when it has none.
' Rule: California-only years are absent outside that jurisdiction, and a staged field no rule writes yet is absent
' everywhere. State code zero is present, and so is the divisor of a year with no required withdrawal, zero.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.ledger_view:_policy_row
Public Function EngineKernel_Policy(ByVal k As Long, ByVal j As Long, ByRef value As Double) As Boolean
    If k < 1 Or k > EngineKernel_Posted() Or j < 1 Or j > YEAR_POLICY_SENIOR_DEDUCTION_QUALIFIED_COUNT Then
        Err.Raise ENGINE_ERROR, "EngineKernel", "Invalid policy entry."
    End If
    Select Case j
        Case YEAR_POLICY_CA_DEDUCTION_BASE_YEAR To YEAR_POLICY_CA_CREDIT_THRESHOLD_BASE_YEAR
            If mPolicies(k, YEAR_POLICY_STATE_KIND) <> SK_CALIFORNIA Then Exit Function
        Case 1 To YEAR_POLICY_CA_DEDUCTION_BASE_YEAR - 1, YEAR_POLICY_DEFERRAL_LIMIT To YEAR_POLICY_HSA_CATCH_UP_LIMIT, _
             YEAR_POLICY_CONTRIBUTION_LIMITS_BASE_YEAR, YEAR_POLICY_SURCHARGE_FLOOR_SINGLE_1 To YEAR_POLICY_SURCHARGE_BASE_YEAR, _
             YEAR_POLICY_EARNINGS_TEST_EXEMPT_BELOW_FRA To YEAR_POLICY_EARNINGS_TEST_BASE_YEAR, _
             YEAR_POLICY_RMD_DIVISOR To YEAR_POLICY_SENIOR_DEDUCTION_QUALIFIED_COUNT
        Case Else
            Exit Function
    End Select
    value = mPolicies(k, j)
    EngineKernel_Policy = True
End Function

' One of the 26 further annual figures of a posted year.
' Rule: the selected tax components, matured amounts before withdrawal and rates belong to that posted row.
' Source: record:the-year-opening-in-vba
Public Function EngineKernel_Extra(ByVal k As Long, ByVal j As Long) As Double
    If k < 1 Or k > EngineKernel_Posted() Or j < 1 Or j > 26 Then
        Err.Raise ENGINE_ERROR, "EngineKernel", "Invalid annual detail."
    End If
    EngineKernel_Extra = mExtras(k, j)
End Function

' Fill the first unpaid year of a trial into its summary.
' Rule: write the first unpaid year at that year's prices, even when a later shortfall is larger.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.report:_first_shortfall
Private Sub TrialGap(ByVal k As Long, ByRef audit() As Double, ByRef fields() As Double)
    Dim indexAtGap As Double
    indexAtGap = audit(k, 3)
    fields(5) = audit(k, 2)
    fields(11) = audit(k, 1)
    fields(12) = indexAtGap
    fields(13) = audit(k, 40)
    fields(14) = audit(k, 30) / indexAtGap
    fields(15) = audit(k, 29) / indexAtGap
    fields(16) = audit(k, 9) / indexAtGap
    fields(17) = audit(k, 10) / indexAtGap
    fields(18) = audit(k, 4) / indexAtGap
    fields(19) = audit(k, 5) / indexAtGap
    fields(20) = audit(k, 12) / indexAtGap
    fields(21) = audit(k, 11) / indexAtGap
    fields(22) = audit(k, 15) / indexAtGap
    fields(23) = audit(k, 18) / indexAtGap
    fields(24) = audit(k, 16) / indexAtGap
    fields(25) = audit(k, 19) / indexAtGap
    fields(26) = audit(k, 17) / indexAtGap
    fields(27) = audit(k, 20) / indexAtGap
    fields(32) = fields(13) * indexAtGap
End Sub

' Summarize the last market scenario in the 285 fields of a trial.
' Rule: include an opening and up to 125 annual balances in each series. The caller owns context and time.
' Source: record:the-year-opening-in-vba
' Python: native_bootstrap:_trial_row
Public Sub EngineKernel_Trial(ByRef fields() As Double, ByRef present() As Boolean, Optional ByRef unreconciledYear As Long = 0)
    Dim audit() As Double
    unreconciledYear = 0
    CaptureTrial fields, present, audit, unreconciledYear
End Sub

' Check the path and make the trial's summary from the same run.
' Rule: capture the annual audit once so summary and annual outputs belong to the same run.
' Source: record:the-year-opening-in-vba
' Python: native_bootstrap:_trial_row
Private Sub CaptureTrial(ByRef fields() As Double, ByRef present() As Boolean, ByRef audit() As Double, _
                         Optional ByRef unreconciledYear As Long = 0)
    Dim n As Long
    Dim k As Long
    Dim j As Long
    Dim gapAt As Long
    Dim roth(1 To 4) As Double
    Dim cuts() As Double
    Dim savedFacts() As Double
    Dim amounts() As Double
    Dim selections() As Double
    Erase fields
    Erase present
    n = EngineKernel_Posted()
    If mScenario = 0 Or mReview Or n < 1 Or n > 125 Or n <> EngineFacts_YearTotal() Then
        Err.Raise ENGINE_ERROR, "EngineKernel", "A trial needs one complete market scenario."
    End If
    EngineLedger_PathInputs n, savedFacts, amounts, selections
    EngineLedger_AuditPath n, savedFacts, amounts, selections, audit, unreconciledYear
    ReDim fields(1 To 285)
    ReDim present(1 To 285)
    ReDim cuts(1 To n)
    fields(1) = mScenario
    fields(3) = 1
    fields(4) = 1
    For j = 1 To 4
        roth(j) = EngineFacts_Opening(OPENING_ROTH_IRA_PRIMARY + j - 1)
    Next j
    fields(34) = EngineFacts_Opening(OPENING_TAXABLE) + EngineFacts_Opening(OPENING_TRADITIONAL) + _
                 EngineMath_Sum(roth, 1, 4) + EngineFacts_Opening(OPENING_HSA)
    fields(160) = fields(34)
    For k = 1 To n
        fields(34 + k) = audit(k, 28) / audit(k, 3)
        fields(160 + k) = audit(k, 28)
        If gapAt = 0 And audit(k, 39) <> 0 Then gapAt = k
        If k = 1 Or audit(k, 40) > fields(6) Then fields(6) = audit(k, 40)
        cuts(k) = EngineKernel_Extra(k, 24)
        If cuts(k) > 0 Then fields(9) = fields(9) + 1
    Next k
    If gapAt > 0 Then
        fields(4) = 0
        TrialGap gapAt, audit, fields
    End If
    fields(7) = fields(34 + n)
    fields(8) = fields(160 + n)
    fields(10) = EngineMath_Sum(cuts, 1, n)
    fields(29) = audit(n, 29) / audit(n, 3)
    fields(30) = audit(n, 30) / audit(n, 3)
    fields(31) = audit(n, 3)
    fields(33) = audit(n, 2)
    For j = 1 To 33
        Select Case j
            Case 2, 28
                present(j) = False
            Case 5, 11 To 27, 32
                present(j) = (gapAt > 0)
            Case Else
                present(j) = True
        End Select
    Next j
    For k = 0 To n
        present(34 + k) = True
        present(160 + k) = True
    Next k
End Sub

' Fill the annual rows of the scenario that the user views.
' Rule: a view reports annual postings only. Its first opening is the entered balance, then the prior nominal close.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.annual:AnnualModel.run
Public Sub EngineKernel_ViewRows(ByVal code As Long, ByRef fields() As Double, ByRef present() As Boolean, _
                                ByRef grid() As Double, ByRef badYear As Long)
    Dim audit() As Double
    Dim k As Long
    Erase fields
    Erase present
    Erase grid
    badYear = 0
    If code <> mScenario Then Err.Raise ENGINE_ERROR, "EngineKernel", "Wrong view scenario."
    CaptureTrial fields, present, audit, badYear
    ReDim grid(1 To UBound(audit, 1), 1 To 8)
    For k = 1 To UBound(audit, 1)
        ' Generated by test_market_view.assignments from the Python annual field list.
        grid(k, 1) = audit(k, 2)
        grid(k, 2) = audit(k, 1)
        grid(k, 3) = fields(160 + k - 1)
        grid(k, 4) = fields(34 + k)
        grid(k, 5) = fields(160 + k)
        grid(k, 6) = audit(k, 40)
        grid(k, 7) = EngineKernel_Extra(k, 24)
        grid(k, 8) = audit(k, 39)
    Next k
End Sub

' Whether the flexible path would cut nothing, so the fixed result can stand for it.
' Rule: a fixed result may be reused only when every opening passes the live zero-cut test.
' Source: record:the-year-opening-in-vba
Public Function EngineKernel_NoPairCuts(ByRef fields() As Double, ByRef planned() As Double, ByVal trigger As Double, _
                            ByVal cutRate As Double, ByVal flexibleShare As Double) As Boolean
    Dim k As Long
    Dim cut As Double
    Dim valid As Boolean
    ' The sign of a zero product survives into the audit. Recompute ambiguous zeros.
    If cutRate = 0 Or flexibleShare = 0 Then Exit Function
    For k = 1 To UBound(planned)
        If EngineFacts.mFact(k, FACT_CORE_SPENDING) = 0 Or EngineFacts.mFact(k, FACT_FLEXIBLE_BASE) = 0 Then Exit Function
        cut = OpeningCut(k, fields(160 + k - 1), planned(k), trigger, cutRate, flexibleShare, valid)
        If Not valid Or cut <> 0 Then Exit Function
    Next k
    EngineKernel_NoPairCuts = True
End Function

' Copy one leg's summary and annual figures into the pair's results.
' Rule: keep the two records and their presence masks separate from the kernel's working arrays.
' Source: record:the-year-opening-in-vba
Private Sub KeepLeg(ByVal leg As Long, ByRef fields() As Double, ByRef present() As Boolean, ByRef audit() As Double, _
                    ByRef results() As Double, ByRef flags() As Boolean, ByRef details() As Double)
    Dim k As Long
    Dim j As Long
    For j = 1 To 285
        results(leg, j) = fields(j)
        flags(leg, j) = present(j)
    Next j
    For k = 1 To UBound(audit, 1)
        For j = 1 To 40
            details(leg, k, j) = audit(k, j)
        Next j
    Next k
End Sub

' Run the fixed and the flexible path of one random tape.
' Rule: one random tape per pair. Erase all outputs on an incomplete pair and identify the failing leg.
' Source: record:the-year-opening-in-vba
' Python: native_bootstrap:build_captures
Public Function EngineKernel_Pair(ByVal code As Long, ByRef settings() As Double, ByVal trigger As Double, _
        ByVal cutRate As Double, ByVal flexibleShare As Double, ByVal allowReuse As Boolean, _
        ByRef results() As Double, ByRef flags() As Boolean, ByRef details() As Double, _
        ByRef reused As Boolean, ByRef leg As Long, ByRef review() As Double) As Long
    Dim planned() As Double
    Dim rates() As Double
    Dim fields() As Double
    Dim present() As Boolean
    Dim audit() As Double
    Dim years As Long
    Dim ended As Long
    Dim failure As Long
    Dim reviewYear As Long
    Dim j As Long
    Dim reason As String
    On Error GoTo Failed
    leg = 1
    Erase review
    reused = False
    Erase results
    Erase flags
    Erase details
    EngineFacts_Reset
    EnginePaths_Reset
    If code < 1 Or code > PATH_PAIRS_LIMIT Then Err.Raise ENGINE_ERROR, "EngineKernel", "Expected a fixed random trial."
    PrepareScenario code, settings, True, planned, rates, ended
    If ended <> 0 Then GoTo Incomplete
    years = EnginePaths_Years()
    ended = EngineKernel_Market(years, rates, False, planned, trigger, cutRate, flexibleShare, 0)
    If ended <> 0 Then GoTo Incomplete
    mScenario = code
    CaptureTrial fields, present, audit
    ReDim results(1 To 2, 1 To 285)
    ReDim flags(1 To 2, 1 To 285)
    ReDim details(1 To 2, 1 To years, 1 To 40)
    KeepLeg 1, fields, present, audit, results, flags, details
    leg = 2
    If allowReuse Then reused = EngineKernel_NoPairCuts(fields, planned, trigger, cutRate, flexibleShare)
    If reused Then
        fields(1) = code + PATH_FLEXIBLE
    Else
        ended = EngineKernel_Market(years, rates, True, planned, trigger, cutRate, flexibleShare, 0)
        If ended <> 0 Then GoTo Incomplete
        mScenario = code + PATH_FLEXIBLE
        CaptureTrial fields, present, audit
    End If
    KeepLeg 2, fields, present, audit, results, flags, details
    EngineFacts_Reset
    EnginePaths_Reset
    leg = 0
    Exit Function
Failed:
    failure = Err.Number
    reason = Err.Description
    Resume Incomplete
Incomplete:
    Erase results
    Erase flags
    Erase details
    reused = False
    If failure = 0 And ended = ENGINE_PATH_REVIEW Then
        reviewYear = mPosted + 1
        ReDim review(1 To FUNDING_DETAIL_REVIEW_DETAIL)
        For j = 1 To FUNDING_DETAIL_REVIEW_DETAIL
            review(j) = mDetail(reviewYear, j)
        Next j
    Else
        Erase review
    End If
    On Error GoTo 0
    EngineFacts_Reset
    EnginePaths_Reset
    If failure <> 0 Then Err.Raise failure, "EngineKernel", reason
    EngineKernel_Pair = ended
End Function

' The place of a percentile in a sorted list.
' Rule: round a zero-based percentile index half up, then convert to a one-based position.
' Source: record:how-the-vba-engine-is-checked-decision-a9
' Python: risk_engine.report:_representative_trials
Private Function RankPosition(ByVal percentile As Long, ByVal fixedCount As Long) As Long
    Dim numerator As Long
    Dim rankDivisor As Long
    numerator = CLng(CDbl(percentile) * (fixedCount - 1) + 50)
    rankDivisor = 100
    RankPosition = 1 + numerator \ rankDivisor
End Function

' Whether trial a comes before trial b in the ranking.
' Rule: missing first failures sort last. Equal gaps leave the trial ID as the final key.
' Source: record:how-the-vba-engine-is-checked-decision-a9
' Python: risk_engine.report:_representative_trials
Private Function RankBefore(ByVal a As Long, ByVal b As Long, ByRef keys() As Double) As Boolean
    Dim j As Long
    For j = 1 To 4
        If keys(a, j) <> keys(b, j) Then
            RankBefore = (keys(a, j) < keys(b, j))
            Exit Function
        End If
    Next j
    RankBefore = (a < b)
End Function

' Sort the fixed trials and name the ones at the reported percentiles.
' Rule: only the completed fixed rows participate. Return trial IDs, never physical row numbers.
' Source: record:how-the-vba-engine-is-checked-decision-a9
' Python: risk_engine.report:_representative_trials
Public Sub EngineKernel_Rank(ByRef data() As Double, ByRef present() As Boolean, ByVal fixedCount As Long, ByRef rankedCodes() As Long)
    Dim keys() As Double
    Dim used() As Boolean
    Dim ids() As Long
    Dim k As Long
    Dim j As Long
    Dim code As Long
    Dim age As Double
    Dim largest As Double
    Dim maximumEnding As Double
    Dim low As Long
    Dim high As Long
    Dim pivot As Long
    Dim rankDivisor As Long
    Erase rankedCodes
    If fixedCount < 1 Or fixedCount > PATH_PAIRS_LIMIT Then Err.Raise ENGINE_ERROR, "EngineKernel", "Wrong fixed path count."
    If LBound(data, 1) <> 1 Or LBound(data, 2) <> 1 Or UBound(data, 1) < fixedCount Or UBound(data, 2) < 7 Then
        Err.Raise ENGINE_ERROR, "EngineKernel", "Incomplete fixed path values."
    End If
    If LBound(present, 1) <> 1 Or LBound(present, 2) <> 1 Or UBound(present, 1) < fixedCount Or UBound(present, 2) < 7 Then
        Err.Raise ENGINE_ERROR, "EngineKernel", "Incomplete fixed path flags."
    End If
    ReDim keys(1 To fixedCount, 1 To 4)
    ReDim used(1 To fixedCount)
    ReDim ids(1 To fixedCount)
    rankDivisor = 2
    largest = EngineMath_LargestDouble()
    maximumEnding = largest / 100
    For k = 1 To fixedCount
        If Not present(k, 1) Or Not present(k, 3) Or Not present(k, 4) Or Not present(k, 6) Or Not present(k, 7) Then
            Err.Raise ENGINE_ERROR, "EngineKernel", "Missing fixed path result."
        End If
        If data(k, 3) <> 1 Or Not (data(k, 1) >= 1 And data(k, 1) <= fixedCount) Then
            Err.Raise ENGINE_ERROR, "EngineKernel", "Expected a completed fixed trial."
        End If
        If Int(data(k, 1)) <> data(k, 1) Then Err.Raise ENGINE_ERROR, "EngineKernel", "Fractional trial ID."
        code = CLng(data(k, 1))
        If used(code) Then Err.Raise ENGINE_ERROR, "EngineKernel", "Invalid fixed trial ID."
        used(code) = True
        If Not (data(k, 7) >= 0 And data(k, 7) <= maximumEnding And data(k, 6) >= 0 And data(k, 6) <= largest) Then
            Err.Raise ENGINE_ERROR, "EngineKernel", "Invalid ending or unpaid amount."
        End If
        keys(code, 1) = Int(data(k, 7) * 100 + 0.5)
        If present(k, 5) Then
            age = data(k, 5)
            If data(k, 4) <> 0 Or Not (age >= 1 And age <= 125) Then
                Err.Raise ENGINE_ERROR, "EngineKernel", "Invalid first shortfall age."
            End If
            If Int(age) <> age Then Err.Raise ENGINE_ERROR, "EngineKernel", "Fractional first shortfall age."
            keys(code, 3) = age
        Else
            If data(k, 4) <> 1 Then Err.Raise ENGINE_ERROR, "EngineKernel", "Missing first shortfall age."
            keys(code, 2) = 1
        End If
        keys(code, 4) = -data(k, 6)
        low = 1
        high = k
        Do While low < high
            pivot = (low + high) \ rankDivisor
            If RankBefore(code, ids(pivot), keys) Then
                high = pivot
            Else
                low = pivot + 1
            End If
        Loop
        For j = k To low + 1 Step -1
            ids(j) = ids(j - 1)
        Next j
        ids(low) = code
    Next k
    ReDim rankedCodes(1 To 3)
    rankedCodes(1) = ids(RankPosition(10, fixedCount))
    rankedCodes(2) = ids(RankPosition(50, fixedCount))
    rankedCodes(3) = ids(RankPosition(90, fixedCount))
End Sub

' Fill the annual ledger of a ranked trial.
' Rule: row zero holds the opening balances and no cash flow. Only the first 38 columns are funding amounts.
' Source: record:the-year-opening-in-vba
' Python: native_bootstrap:_opening_year
Private Sub RankedRows(ByVal openingAge As Double, ByRef audit() As Double, ByRef original() As Double, _
                       ByRef results() As Double, ByRef badYear As Long)
    Dim roth(1 To 4) As Double
    Dim k As Long
    Dim j As Long
    Dim n As Long
    n = UBound(audit, 1)
    ReDim results(0 To n, 1 To 38)
    For j = 1 To 4
        roth(j) = EngineFacts_Opening(OPENING_ROTH_IRA_PRIMARY + j - 1)
    Next j
    results(0, 1) = EngineFacts_Opening(OPENING_YEAR)
    results(0, 2) = EnginePlan_Whole(openingAge)
    results(0, 3) = 1
    results(0, 24) = EngineFacts_Opening(OPENING_TAXABLE)
    results(0, 25) = EngineFacts_Opening(OPENING_TRADITIONAL)
    results(0, 26) = EngineMath_Sum(roth, 1, 4)
    results(0, 27) = EngineFacts_Opening(OPENING_HSA)
    results(0, 28) = results(0, 24) + results(0, 25) + results(0, 26) + results(0, 27)
    If results(0, 28) <> original(34) Or results(0, 28) <> original(160) Then
        badYear = results(0, 1)
        Err.Raise ENGINE_ERROR, "EngineKernel", "The ranked opening changed."
    End If
    For k = 1 To n
        If audit(k, 28) <> original(160 + k) Or (k = n And audit(k, 28) <> original(8)) Then
            badYear = audit(k, 1)
            Err.Raise ENGINE_ERROR, "EngineKernel", "The ranked closing changed."
        End If
        For j = 1 To 38
            results(k, j) = audit(k, j)
        Next j
    Next k
End Sub

' Run a ranked trial again, check it against the batch and return its ledger.
' Rule: every rank requires a new fixed audit, including repeats. Reject drift before returning its ledger.
' Source: record:how-the-vba-engine-is-checked-decision-a9
' Python: native_bootstrap:build_captures
Public Function EngineKernel_RankedAudit(ByVal code As Long, ByRef settings() As Double, ByVal trigger As Double, _
        ByVal cutRate As Double, ByVal flexibleShare As Double, ByRef original() As Double, ByRef flags() As Boolean, _
        ByRef results() As Double, ByRef badYear As Long, ByRef whyCode As Long, ByRef review() As Double) As Long
    Dim fields() As Double
    Dim present() As Boolean
    Dim audit() As Double
    Dim ended As Long
    Dim failure As Long
    Dim reason As String
    Dim j As Long
    Dim unreconciledYear As Long
    Dim activePeriod As Long
    On Error GoTo Failed
    Erase results
    Erase review
    badYear = 0
    whyCode = 0
    EngineFacts_Reset
    EnginePaths_Reset
    If code < 1 Or code > PATH_PAIRS_LIMIT Or code > settings(PS_PAIRS) Then
        Err.Raise ENGINE_ERROR, "EngineKernel", "Rank outside the fixed population."
    End If
    If LBound(original) <> 1 Or UBound(original) <> 285 Or LBound(flags) <> 1 Or UBound(flags) <> 285 Then
        Err.Raise ENGINE_ERROR, "EngineKernel", "Incomplete ranked record."
    End If
    If Not flags(1) Or Not flags(3) Or original(1) <> code Or original(3) <> 1 Then
        Err.Raise ENGINE_ERROR, "EngineKernel", "Expected the completed fixed record."
    End If
    ended = EngineKernel_Scenario(code, settings, trigger, cutRate, flexibleShare, activePeriod)
    If ended <> 0 Then
        badYear = EngineFacts_Year(mPosted + 1, FACT_YEAR)
        whyCode = EngineFunding_Code()
        If ended = ENGINE_PATH_REVIEW Then
            ReDim review(1 To FUNDING_DETAIL_REVIEW_DETAIL)
            For j = 1 To FUNDING_DETAIL_REVIEW_DETAIL
                review(j) = mDetail(mPosted + 1, j)
            Next j
        End If
        GoTo AuditDone
    End If
    CaptureTrial fields, present, audit, unreconciledYear
    RankedRows settings(PS_OPENING), audit, original, results, badYear
    For j = 1 To 285
        If flags(j) <> present(j) Or (present(j) And fields(j) <> original(j)) Then
            Err.Raise ENGINE_ERROR, "EngineKernel", "The ranked record changed."
        End If
    Next j
    GoTo AuditDone
Failed:
    failure = Err.Number
    reason = Err.Description
    Resume AuditDone
AuditDone:
    On Error GoTo 0
    If failure <> 0 Or ended <> 0 Then Erase results
    If failure <> 0 Then
        Erase review
        whyCode = 0
        If unreconciledYear <> 0 Then
            badYear = unreconciledYear
            reason = "Unreconciled ranked funding year."
        ElseIf activePeriod > 0 And EngineFacts_Ready() Then
            badYear = EngineFacts_Year(activePeriod, FACT_YEAR)
        ElseIf badYear = 0 Then
            badYear = EngineFacts_IndexFailureYear()
        End If
    End If
    EngineFacts_Reset
    EnginePaths_Reset
    If failure <> 0 Then Err.Raise failure, "EngineKernel", reason
    EngineKernel_RankedAudit = ended
End Function

' Keep the year's opening and its choices for the conversion comparison.
' Rule: freeze the question the base actually asked, before its settlement changes account balances.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.conversion:opening_of
Private Sub SaveOpening(ByVal k As Long, ByVal years As Long)
    Dim j As Long
    Dim total As Long
    If EngineYear_Layers() <> 4 Then Err.Raise ENGINE_ERROR, "EngineKernel", "Wrong Roth access layer count."
    total = EngineYear_VectorTotal()
    If k = 1 Then
        ReDim mQuestions(1 To years, 0 To total)
        ReDim mActive(1 To years, 1 To CV_ACTIVE_TOTAL)
    ElseIf total > UBound(mQuestions, 2) Then
        ReDim Preserve mQuestions(1 To years, 0 To total)
    End If
    mQuestions(k, 0) = total
    For j = 1 To total
        mQuestions(k, j) = EngineYear.mVector(j)
    Next j
    mActive(k, CV_YEAR) = EngineFacts.mFact(k, FACT_YEAR)
    mActive(k, CV_AGE) = EngineFacts.mFact(k, FACT_AGE)
    mActive(k, CV_WORKING) = EngineFacts.mFact(k, FACT_WORKING)
    mActive(k, CV_SEPP) = EngineYear.mOpened(YO_SEPP)
    mActive(k, CV_GROSS) = EngineYear.mOpened(YO_HEALTHCARE)
    If EngineFunding_Funded() Then mActive(k, CV_PAID) = 1
    mActive(k, CV_CONVERTED) = EngineQuote.mOut(QO_CONVERSION)
    mActive(k, CV_TAX) = EngineQuote.mOut(QO_TOTAL_TAX)
    mActive(k, CV_CREDIT) = EngineQuote.mOut(QO_PREMIUM_CREDIT)
    mActive(k, CV_MARGIN) = EngineQuote.mOut(QO_MARGIN)
    mActive(k, CV_PASSES) = EngineFunding_Passes()
    For j = 0 To 2
        mActive(k, CV_DRAW + j) = EngineQuote.mOut(QO_TAXABLE_DRAW + j)
    Next j
    For j = 1 To EngineYear_Layers()
        mActive(k, CV_PASSES + j) = EngineYear.mAccess(j)
    Next j
End Sub

' Hand over a copy of one year's kept opening.
' Rule: a complete baseline owns its openings. Callers get copies, never the mutable year workspace.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.conversion:opening_of
Public Sub EngineKernel_ConversionOpening(ByVal k As Long, ByRef question() As Double, ByRef active() As Double)
    Dim j As Long
    Erase question
    Erase active
    If Not mBaseline Or Not mAvailable Or mReview Or k < 0 Or k > mPosted Then
        Err.Raise ENGINE_ERROR, "EngineKernel", "No complete base opening."
    End If
    If k = 0 Then Exit Sub
    ReDim question(1 To EnginePlan_Count(mQuestions(k, 0)))
    ReDim active(1 To CV_ACTIVE_TOTAL)
    For j = 1 To UBound(question)
        question(j) = mQuestions(k, j)
    Next j
    For j = 1 To CV_ACTIVE_TOTAL
        active(j) = mActive(k, j)
    Next j
End Sub

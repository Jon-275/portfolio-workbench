Attribute VB_Name = "EngineSettle"
Option Explicit

' Baseline annual posting for a pooled household. Only a checked, fully posted
' funding answer may advance the path. Close into scratch values before commit.
Private Const SETTLE_FAULT As Long = 20734
Public EngineSettle_FaultYear As Long
Public EngineSettle_FaultGap As Double

Private mTolerance As Double
Private mAvailable As Double
Private mPaidTax As Double
Private mPaidSpending As Double
Private mShortfall As Double
Private mAdded As Double
Public Const ANNUAL_TOTAL As Long = 105
Private mAnnual(1 To ANNUAL_TOTAL) As Double
Private mHasPayroll As Boolean
Private mHasState As Boolean
Private mAvailableYear As Long
Private mBalanceChecks As Long

' Stop when an identity of the year is off by more than the tolerance.
' Rule: stop on a broken posting identity and retain its year and discrepancy.
' Source: record:the-year-opening-in-vba
Private Sub CheckGap(ByVal k As Long, ByVal identity As String, ByVal gap As Double, Optional ByVal exact As Boolean = False)
    If identity <> "S9" And identity <> "S11" Then mBalanceChecks = mBalanceChecks + 1
    If Not (Abs(gap) <= mTolerance) Or (exact And gap <> 0) Then
        EngineSettle_FaultYear = CLng(EngineFacts_Year(k, FACT_YEAR))
        EngineSettle_FaultGap = gap
        Err.Raise SETTLE_FAULT, "EngineSettle", identity
    End If
End Sub

' The largest gap that rounding can explain in this year.
' Rule: use four units in the last place of the largest operand, down to the smallest normal binade.
' Source: record:the-year-opening-in-vba
Private Function Tolerance(ByVal available As Double, ByVal due As Double) As Double
    Dim biggest As Double
    Dim capacity As Double
    Dim steps As Long
    Dim j As Long
    capacity = EngineYear_Vector(QF_TAXABLE_AVAILABLE) + EngineYear_Vector(QF_TRADITIONAL_AVAILABLE)
    capacity = capacity + EngineYear_Vector(QF_ROTH_AVAILABLE)
    biggest = PyMax(Abs(capacity), Abs(available))
    biggest = PyMax(biggest, Abs(due))
    biggest = PyMax(biggest, Abs(EngineYear_Vector(QF_TAXABLE_AVAILABLE)))
    biggest = PyMax(biggest, Abs(EngineYear_Vector(QF_OPENING_TRADITIONAL)))
    biggest = PyMax(biggest, Abs(EngineYear_Vector(QF_ROTH_AVAILABLE)))
    biggest = PyMax(biggest, Abs(EngineYear_Vector(QF_CASH_INCOME) + EngineQuote_Out(QO_PREMIUM_CREDIT)))
    biggest = PyMax(biggest, Abs(EngineYear_Vector(QF_REQUIRED_SPENDING)))
    Do While biggest < 1 And steps < 1022
        biggest = biggest * 2
        steps = steps + 1
    Loop
    Tolerance = 4 * EngineMath_Ulp(PyMax(1, biggest))
    For j = 1 To steps
        Tolerance = Tolerance * 0.5
    Next j
End Function

' Check each account's draw and their total.
' Rule: compare the paid draws to their individual access and the posted request.
' Source: record:the-year-opening-in-vba
Private Sub CheckDraws(ByVal k As Long, ByRef draws() As Double)
    Dim j As Long
    Dim requested As Double
    For j = 1 To 3
        CheckGap k, "S2", PyMin(0, draws(j))
        CheckGap k, "S2", PyMin(0, EngineYear_Vector(QF_TAXABLE_AVAILABLE + j - 1) - draws(j))
    Next j
    requested = PyMax(EngineFunding_Posted(1), EngineYear_Vector(QF_MANDATORY))
    CheckGap k, "S2", draws(1) + draws(2) + draws(3) - requested
End Sub

' Check the year's cash, cost basis and closing balances.
' Rule: the same cash, sold basis and quote must reconcile to the posted balances before commit.
' Source: record:the-year-opening-in-vba
Private Sub CheckBalance(ByVal k As Long, ByVal contribution As Double, ByVal deposit As Double, ByRef closing() As Double)
    Dim remaining As Double
    Dim sold As Double
    Dim held As Double
    Dim basis As Double
    Dim gain As Double
    Dim total As Double
    Dim j As Long
    remaining = mAvailable - mPaidTax - mPaidSpending
    CheckGap k, "S6", mAvailable - (mPaidTax + mPaidSpending + contribution + deposit + PyMin(0, remaining))
    basis = EngineYear_State(YS_BASIS)
    held = EngineYear_State(YS_TAXABLE) - basis
    sold = EngineQuote_Out(QO_BASIS_SOLD)
    gain = EngineQuote_Out(QO_REALIZED_GAIN)
    CheckGap k, "S7", PyMin(0, sold)
    CheckGap k, "S7", PyMin(0, basis - sold)
    CheckGap k, "S7", PyMin(0, gain - PyMin(0, held))
    CheckGap k, "S7", PyMin(0, PyMax(0, held) - gain)
    If closing(YS_TAXABLE) > 0 Then
        CheckGap k, "S7", closing(YS_BASIS) - (PyMax(0, basis - sold) + mAdded), True
        CheckGap k, "S7", mAdded - (deposit + (EngineQuote_Out(QO_DIVIDENDS) + EngineQuote_Out(QO_INTEREST))), True
    Else
        CheckGap k, "S7", closing(YS_BASIS), True
        CheckGap k, "S7", mAdded, True
    End If
    total = closing(YS_TAXABLE) + closing(YS_TRADITIONAL) + closing(YS_HSA)
    For j = 1 To 4
        total = total + closing(YS_ROTH_1 + j - 1)
    Next j
    If Not EngineMath_Finite(total) Or Not EngineMath_Finite(closing(YS_BASIS)) Or _
       Not EngineMath_Finite(EngineQuote_Out(QO_TOTAL_TAX)) Or Not EngineMath_Finite(mShortfall) Then
        CheckGap k, "S9", 1, True
    End If
    CheckGap k, "S11", mShortfall - (closing(YS_PAYABLE) + closing(YS_SPENDING_PAYABLE)), True
    If EngineFunding_Funded() Then
        CheckGap k, "S11", PyMax(0, mShortfall + EngineYear_Vector(QF_PAYING))
    Else
        CheckGap k, "S11", mShortfall + EngineQuote_Out(QO_MARGIN)
    End If
    CheckForced k, contribution + deposit
End Sub

' Check that the required withdrawal is counted once everywhere.
' Rule: the forced withdrawal is counted once: in the draw, in income, in cash, against the conversion room and in what is saved.
' Source: record:the-year-opening-in-vba
Private Sub CheckForced(ByVal k As Long, ByVal savedCash As Double)
    Dim forced As Double
    Dim draw As Double
    Dim conversion As Double
    Dim others As Double
    Dim income As Double
    Dim room As Double
    Dim ratio As Double
    forced = EngineYear_Vector(QF_MANDATORY)
    draw = EngineQuote_Out(QO_TRADITIONAL_DRAW)
    conversion = EngineQuote_Out(QO_CONVERSION)
    others = EngineQuote_Out(QO_TAXABLE_DRAW) + EngineQuote_Out(QO_ROTH_DRAW)
    CheckGap k, "S12a", PyMin(0, draw - forced)
    If EngineFunding_Posted(1) = 0 Then CheckGap k, "S12b", others + draw - forced
    CheckGap k, "S12c", PyMin(0, EngineYear_Vector(QF_OPENING_TRADITIONAL) - draw - conversion)
    income = EngineYear_Vector(QF_ORDINARY_INCOME) + draw + conversion + EngineQuote_Out(QO_INTEREST)
    CheckGap k, "S12d", EngineQuote_Out(QO_ORDINARY_BEFORE_SS) - income
    income = EngineYear_Vector(QF_CASH_INCOME) + EngineQuote_Out(QO_PREMIUM_CREDIT)
    CheckGap k, "S12e", mAvailable - (income + others + draw)
    ' The room is what the target and the deduction leave above the forced withdrawal and the other income.
    ratio = 85
    ratio = ratio / 100
    room = EnginePlan_Number(49) * EngineFacts_Year(k, FACT_CPI) + EngineYear_Vector(QF_FEDERAL_DEDUCTION)
    room = room - (forced + EngineFacts_Year(k, FACT_OTHER_INCOME) + EngineYear_Vector(QF_INVESTMENT_INTEREST) _
                   + ratio * EngineFacts_Year(k, FACT_SOCIAL_SECURITY))
    CheckGap k, "S12f", EngineYear_Vector(QF_HEADROOM) - PyMax(0, room)
    If EngineYear_Vector(QF_ORDER) = 2 Then
        room = PyMax(0, EngineYear_Vector(QF_HEADROOM) - (draw - forced))
        CheckGap k, "S12f", PyMin(0, room - conversion)
    End If
    income = income + forced + (others + (draw - forced))
    CheckGap k, "S12g", savedCash - PyMax(0, income - mPaidTax - mPaidSpending)
End Sub

' The most one owner may add to a Roth IRA at the year's income.
' Rule: apply the phased savings limit to each owner before splitting the deposit.
' Source: record:the-year-opening-in-vba
' Python: roth_contributions:reduced_limit
Private Function SavingsCapacity(ByVal k As Long, ByVal owner As Long, ByVal magi As Double) As Double
    Dim cap As Double
    Dim low As Double
    Dim high As Double
    Dim small As Double
    cap = EngineFacts_Year(k, FACT_SAVINGS_CAPACITY_PRIMARY + owner - 1)
    If cap <= 0 Then Exit Function
    If EngineFacts_Year(k, FACT_ROTH_PHASEOUT_PRESENT) = 0 Then
        SavingsCapacity = cap
        Exit Function
    End If
    low = EngineFacts_Year(k, FACT_ROTH_PHASEOUT_LOW)
    high = EngineFacts_Year(k, FACT_ROTH_PHASEOUT_HIGH)
    If magi >= high Then Exit Function
    If magi <= low Then
        SavingsCapacity = cap
    Else
        small = 1
        small = small / 1000000
        small = small / 1000000
        SavingsCapacity = PyMax(200, -Int(-(cap * (high - magi) / (high - low) / 10 - small)) * 10)
    End If
End Function

' Limit the available contribution by one owner's capacity without dividing by a negligible share.
' Rule: an owner's limit cannot reduce the available room when it exceeds that owner's share of the room.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.annual:AnnualModel._advance
Private Function LimitByShare(ByVal room As Double, ByVal capacity As Double, ByVal fraction As Double) As Double
    ' Both callers pass a positive fraction. Above the rounded product, the exact quotient exceeds room.
    ' Do not form it: Excel can overflow before PyMin sees it. On equality retain the original division.
    If fraction < 1 Then
        If capacity > room * fraction Then
            LimitByShare = room
            Exit Function
        End If
    End If
    LimitByShare = PyMin(room, capacity / fraction)
End Function

' How much of the cash left over goes into the Roth IRAs.
' Rule: only cash left after taxes and spending can fund voluntary IRA savings.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.annual:AnnualModel._advance
Private Function Savings(ByVal k As Long, ByVal residual As Double, ByVal share As Double) As Double
    Dim wages As Double
    Dim target As Double
    Dim room As Double
    Dim otherShare As Double
    Dim magi As Double
    magi = EngineQuote_Out(QO_AGI) - EngineQuote_Out(QO_CONVERSION)
    mAnnual(95) = SavingsCapacity(k, 1, magi)
    mAnnual(96) = SavingsCapacity(k, 2, magi)
    mAnnual(55) = 0
    If EngineFacts_Year(k, FACT_WORKING) = 0 Then Exit Function
    If EnginePlan_Number(98) <> 1 Then Exit Function
    If EngineFacts_PayConfirmed(k) Then
        wages = EngineFacts_Pay(k, PAY_FEDERAL_COMPENSATION)
    Else
        wages = EngineFacts_Year(k, FACT_WAGES) - EngineFacts_Year(k, FACT_DEFERRAL) _
                - EngineFacts_Year(k, FACT_HSA_CONTRIBUTION)
    End If
    target = EngineFacts_Year(k, FACT_ROTH_TARGET)
    room = PyMax(0, wages)
    If share > 0 Then
        room = LimitByShare(room, mAnnual(95), share)
    Else
        room = PyMin(room, target)
    End If
    If share < 1 Then
        otherShare = 1 - share
        room = LimitByShare(room, mAnnual(96), otherShare)
    Else
        room = PyMin(room, target)
    End If
    mAnnual(55) = room
    Savings = PyMin(PyMin(target, room), residual)
End Function

' Pay the year's taxes and spending, and return the cash left over.
' Rule: pay opening and current taxes, prior and current spending, then save any residual.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.annual:AnnualModel._advance
Private Function SettleCash(ByVal k As Long, ByVal currentRequired As Double, ByRef closing() As Double) As Double
    Dim draws(1 To 3) As Double
    Dim available As Double
    Dim due As Double
    Dim paidTax As Double
    Dim paidSpending As Double
    Dim remaining As Double
    Dim newly As Double
    Dim currentPaid As Double
    Dim prior As Double
    Dim hsaPaid As Double
    Dim j As Long
    For j = 1 To 3
        draws(j) = EngineQuote_Out(QO_TAXABLE_DRAW + j - 1)
    Next j
    available = EngineYear_Vector(QF_CASH_INCOME) + EngineQuote_Out(QO_PREMIUM_CREDIT)
    available = available + EngineMath_Sum(draws, 1, 3)
    due = closing(YS_PAYABLE) + EngineQuote_Out(QO_TOTAL_TAX)
    mTolerance = Tolerance(available, due)
    CheckDraws k, draws
    paidTax = PyMin(due, available)
    closing(YS_PAYABLE) = PyMax(0, due - paidTax)
    CheckGap k, "S4", paidTax + closing(YS_PAYABLE) - due
    CheckGap k, "S4", PyMin(0, available - paidTax)
    CheckGap k, "S4", PyMin(0, closing(YS_PAYABLE))
    CheckGap k, "S6", PyMin(0, paidTax - PyMin(0, due))
    prior = closing(YS_SPENDING_PAYABLE)
    hsaPaid = EngineYear_Vector(QF_HSA_PAID)
    due = EngineYear_Vector(QF_REQUIRED_SPENDING) - hsaPaid
    remaining = PyMax(0, available - paidTax)
    paidSpending = PyMin(due, remaining)
    closing(YS_SPENDING_PAYABLE) = PyMax(0, due - paidSpending)
    currentPaid = paidSpending - PyMin(prior, paidSpending)
    newly = PyMax(0, currentRequired - hsaPaid - currentPaid)
    closing(YS_CUMULATIVE_UNPAID) = closing(YS_CUMULATIVE_UNPAID) + newly
    CheckGap k, "S5", prior + newly - PyMin(prior, paidSpending) - closing(YS_SPENDING_PAYABLE)
    CheckGap k, "S5", paidSpending + closing(YS_SPENDING_PAYABLE) - due
    CheckGap k, "S6", PyMin(0, paidSpending - PyMin(0, due))
    mAnnual(59) = prior
    mAnnual(60) = PyMin(prior, paidSpending)
    mAnnual(61) = currentPaid
    mAnnual(62) = newly
    mAnnual(64) = prior + newly - mAnnual(60) - closing(YS_SPENDING_PAYABLE)
    mAvailable = available
    mPaidTax = paidTax
    mPaidSpending = paidSpending
    mShortfall = closing(YS_PAYABLE) + closing(YS_SPENDING_PAYABLE)
    SettleCash = PyMax(0, available - paidTax - paidSpending)
End Function

' Close the taxable account and its cost basis.
' Rule: only retained taxable assets and the deposit earn a return. Use the posted quote's basis and yields.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.quote:pooled_closing
Private Sub Brokerage(ByVal k As Long, ByVal deposit As Double, ByRef closing() As Double)
    Dim retained As Double
    mAdded = 0
    retained = closing(YS_TAXABLE) - EngineQuote_Out(QO_TAXABLE_DRAW)
    If retained < 0 Then CheckGap k, "S8", retained
    closing(YS_TAXABLE) = (PyMax(0, retained) + deposit) * (1 + EngineYear_Rate(k, 1))
    If closing(YS_TAXABLE) > 0 Then
        mAdded = deposit + (EngineQuote_Out(QO_DIVIDENDS) + EngineQuote_Out(QO_INTEREST))
        closing(YS_BASIS) = PyMax(0, closing(YS_BASIS) - EngineQuote_Out(QO_BASIS_SOLD)) + mAdded
    Else
        closing(YS_BASIS) = 0
    End If
End Sub

' Close the traditional account and the HSA, with the year's workplace saving.
' Rule: fixed-employer deposits arrive after growth. Other deferrals and matching arrive before growth.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.annual:AnnualModel._advance
Private Sub Deferred(ByVal k As Long, ByRef closing() As Double, ByRef saved() As Double)
    Dim fixed As Boolean
    Dim employer As Double
    Dim deferral As Double
    Dim hsa As Double
    Dim retained As Double
    Dim factor As Double
    Dim draw As Double
    Dim conversion As Double
    If EngineFacts_PayConfirmed(k) Then
        deferral = EngineFacts_Pay(k, PAY_TRADITIONAL_DEFERRAL)
        employer = EngineFacts_Pay(k, PAY_EMPLOYER_MATCH)
        hsa = EngineFacts_Pay(k, PAY_HSA_DEPOSIT)
        saved(3) = EngineFacts_Pay(k, PAY_WORKPLACE_ROTH_PRIMARY)
        saved(4) = EngineFacts_Pay(k, PAY_WORKPLACE_ROTH_SPOUSE)
        fixed = (EngineFacts_Pay(k, PAY_FIXED_EMPLOYER_CENTS_BY_OWNER_PRESENT) <> 0)
        If fixed Then
            employer = employer + (EngineFacts_Pay(k, PAY_FIXED_EMPLOYER_CENTS_BY_OWNER_PRIMARY) _
                       + EngineFacts_Pay(k, PAY_FIXED_EMPLOYER_CENTS_BY_OWNER_SPOUSE)) / 100
        End If
    Else
        deferral = EngineFacts_Year(k, FACT_DEFERRAL)
        employer = EngineFacts_Year(k, FACT_MATCH)
        hsa = EngineFacts_Year(k, FACT_HSA_CONTRIBUTION)
    End If
    mAnnual(99) = deferral
    mAnnual(100) = hsa
    mAnnual(101) = employer
    factor = 1 + EngineYear_Rate(k, 2)
    draw = EngineQuote_Out(QO_TRADITIONAL_DRAW)
    conversion = EngineQuote_Out(QO_CONVERSION)
    retained = closing(YS_TRADITIONAL) - draw - conversion
    If retained < 0 Then CheckGap k, "S8", retained
    If fixed Then
        closing(YS_TRADITIONAL) = PyMax(0, retained) * factor + deferral + employer
    Else
        retained = closing(YS_TRADITIONAL) + deferral + employer - draw - conversion
        closing(YS_TRADITIONAL) = PyMax(0, retained) * factor
    End If
    retained = closing(YS_HSA) + hsa - EngineYear_Vector(QF_HSA_PAID)
    If retained < 0 Then CheckGap k, "S8", retained
    closing(YS_HSA) = PyMax(0, retained) * (1 + EngineYear_Rate(k, 4))
End Sub

' Close the Roth accounts and update each owner's access history.
' Rule: draw each layer in order, then update each owner's contribution basis, seasoning and first years.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.annual:roth_layer_draws
Private Sub RothLayers(ByVal k As Long, ByRef closing() As Double, ByRef saved() As Double, ByRef converted() As Double)
    Dim j As Long
    Dim n As Long
    Dim year As Double
    Dim layers(1 To 4) As Double
    Dim used As Double
    Dim covered As Double
    Dim limit As Double
    Dim draw As Double
    Dim paid As Double
    Dim usedConversion As Double
    Dim retained As Double
    Dim regular As Double
    Dim factor As Double
    Dim conversion As Double
    year = EngineFacts_Year(k, FACT_YEAR)
    factor = 1 + EngineYear_Rate(k, 3)
    draw = EngineQuote_Out(QO_ROTH_DRAW)
    For j = 1 To 4
        n = j - 1
        limit = EngineYear_Access(j)
        covered = used + limit
        If draw >= covered Then
            paid = limit
        Else
            paid = PyMin(limit, PyMax(0, draw - used))
        End If
        CheckGap k, "S3", PyMin(0, paid)
        CheckGap k, "S3", PyMin(0, limit - paid)
        layers(j) = paid
        mAnnual(76 + j) = paid
        used = covered
        conversion = 0
        If j <= 2 Then
            conversion = converted(j)
            regular = closing(YS_REGULAR_1 + n)
            usedConversion = PyMax(0, paid - regular)
            closing(YS_REGULAR_1 + n) = PyMax(0, regular - paid) + saved(j)
            closing(YS_CONVERSIONS_1 + n) = PyMax(0, closing(YS_CONVERSIONS_1 + n) - usedConversion) + conversion
            closing(YS_SEASONED_1 + n) = PyMax(0, EngineYear_Opened(YO_SEASONED_1 + n) - usedConversion)
            If closing(YS_FIRST_IRA_YEAR_1 + n) = 0 And saved(j) + conversion > 0 Then
                closing(YS_FIRST_IRA_YEAR_1 + n) = year
            End If
        ElseIf closing(YS_WORKPLACE_YEARS) <> 0 And saved(j) <> 0 Then
            If closing(YS_WORKPLACE_YEAR_1_SET + 2 * (j - 3)) <> 0 Then
                If closing(YS_WORKPLACE_YEAR_1 + 2 * (j - 3)) = 0 Then
                    closing(YS_WORKPLACE_YEAR_1 + 2 * (j - 3)) = year
                End If
            End If
        End If
        retained = closing(YS_ROTH_1 + n) + saved(j) + conversion - paid
        If retained < 0 Then CheckGap k, "S8", retained
        closing(YS_ROTH_1 + n) = PyMax(0, retained) * factor
    Next j
    CheckGap k, "S3", EngineMath_FSum(layers, 1, 4) - draw
End Sub

' Post the selected request of the year.
' Rule: post the selected transaction once, preserving separate two-owner history and two lookback years.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.annual:AnnualModel._advance
Public Sub EngineSettle_Post(ByVal k As Long)
    Dim closing(1 To YS_TOTAL) As Double
    Dim converted(1 To 2) As Double
    Dim saved(1 To 4) As Double
    Dim currentRequired As Double
    Dim residual As Double
    Dim share As Double
    Dim contribution As Double
    Dim deposit As Double
    Dim j As Long
    EngineSettle_Reset
    currentRequired = EngineYear_BeginPost(k)
    For j = 1 To YS_TOTAL
        closing(j) = EngineYear_State(j)
    Next j
    residual = SettleCash(k, currentRequired, closing)
    share = EngineFacts_Year(k, FACT_SAVINGS_SHARE)
    contribution = Savings(k, residual, share)
    saved(1) = contribution * share
    saved(2) = contribution - saved(1)
    If EnginePlan_Number(97) = 1 Then
        converted(1) = EngineQuote_Out(QO_CONVERSION)
    Else
        converted(2) = EngineQuote_Out(QO_CONVERSION)
    End If
    deposit = PyMax(0, residual - contribution)
    Brokerage k, deposit, closing
    Deferred k, closing, saved
    RothLayers k, closing, saved, converted
    closing(YS_IRMAA_MAGI_1) = closing(YS_IRMAA_MAGI_2)
    closing(YS_IRMAA_MAGI_2) = EngineQuote_Out(QO_AGI) + EngineFacts_Year(k, FACT_EXEMPT)
    closing(YS_FEDERAL_LOSS) = EngineQuote_Out(QO_FEDERAL_LOSS)
    closing(YS_CA_LOSS) = EngineQuote_Out(QO_CA_LOSS)
    CheckBalance k, contribution, deposit, closing
    Snapshot k, closing, contribution, deposit, saved, converted
    EngineYear_Commit k, closing, converted
    mAvailableYear = k
End Sub

' Keep the posted year's figures for the reports.
' Rule: capture the checked annual result while the opening state and the selected quote are still available.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.annual:AnnualModel._advance
Private Sub Snapshot(ByVal k As Long, ByRef closing() As Double, ByVal contribution As Double, _
                     ByVal deposit As Double, ByRef saved() As Double, ByRef converted() As Double)
    Dim j As Long
    Dim kind As Long
    Dim held(1 To 4) As Double
    For j = 1 To 4
        held(j) = closing(YS_ROTH_1 + j - 1)
    Next j
    ' Projection, in annual field order. Capture the selected taxable sale only once.
    mAnnual(1) = contribution
    mAnnual(2) = EngineYear_Vector(QF_HSA_PAID)
    mAnnual(3) = EngineYear_Opened(YO_SEPP)
    mAnnual(4) = EngineYear_Opened(YO_RMD)
    mAnnual(5) = EngineYear_Vector(QF_MANDATORY)
    mAnnual(6) = EngineYear_Vector(QF_HEADROOM)
    mAnnual(7) = EngineQuote_Out(QO_TAXABLE_DRAW)
    mAnnual(8) = EngineQuote_Out(QO_TRADITIONAL_DRAW)
    mAnnual(9) = EngineYear_Vector(QF_ROTH_AVAILABLE)
    mAnnual(10) = EngineQuote_Out(QO_ROTH_DRAW)
    mAnnual(11) = mShortfall
    mAnnual(12) = EngineQuote_Out(QO_CONVERSION)
    mAnnual(13) = EngineQuote_Out(QO_INTEREST)
    mAnnual(14) = EngineQuote_Out(QO_REALIZED_GAIN)
    mAnnual(15) = EngineQuote_Out(QO_DIVIDENDS)
    mAnnual(16) = EngineQuote_Out(QO_TAXABLE_SS)
    mAnnual(17) = EngineQuote_Out(QO_AGI)
    mAnnual(18) = EngineYear_Vector(QF_FEDERAL_DEDUCTION)
    mAnnual(19) = EngineYear_Vector(QF_PAYROLL_TAX)
    mAnnual(20) = EngineYear_Vector(QF_SDI)
    mAnnual(21) = EngineQuote_Out(QO_TOTAL_TAX)
    mAnnual(22) = EngineYear_Opened(YO_SURCHARGE)
    mAnnual(23) = EngineYear_Opened(YO_HEALTHCARE)
    mAnnual(24) = deposit
    mAnnual(25) = closing(YS_TAXABLE)
    mAnnual(26) = closing(YS_BASIS)
    mAnnual(27) = closing(YS_TRADITIONAL)
    mAnnual(28) = EngineMath_Sum(held, 1, 4)
    mAnnual(29) = closing(YS_HSA)
    mAnnual(30) = mAnnual(25) + mAnnual(27) + mAnnual(28) + mAnnual(29)
    mAnnual(31) = mAnnual(30) - mAnnual(27) * EnginePlan_Number(61) - closing(YS_PAYABLE) - closing(YS_SPENDING_PAYABLE)
    mAnnual(32) = EngineQuote_Out(QO_ACA_MAGI)
    mAnnual(33) = mAnnual(30) / EngineFacts_Year(k, FACT_CPI)
    mAnnual(34) = closing(YS_FEDERAL_LOSS)
    mAnnual(35) = closing(YS_CA_LOSS)
    mAnnual(36) = EngineQuote_Out(QO_BASIS_SOLD)
    mAnnual(37) = mAdded
    ' Cash flow. Savings records the uncapped limit. SettleCash records repayment and reconciliation.
    mAnnual(38) = EngineYear_Vector(QF_CASH_INCOME) + EngineQuote_Out(QO_PREMIUM_CREDIT)
    mAnnual(39) = EngineYear_Vector(QF_REQUIRED_SPENDING)
    mAnnual(40) = mAnnual(2)
    mAnnual(41) = EngineYear_State(YS_PAYABLE)
    mAnnual(42) = EngineFacts_Year(k, FACT_ROTH_TARGET)
    mAnnual(43) = EngineYear_State(YS_TAXABLE)
    mAnnual(44) = EngineYear_Vector(QF_TRADITIONAL_AVAILABLE)
    mAnnual(45) = mAnnual(9)
    mAnnual(46) = mAnnual(21)
    mAnnual(47) = mPaidTax
    mAnnual(48) = closing(YS_PAYABLE)
    mAnnual(49) = mPaidSpending
    mAnnual(50) = closing(YS_SPENDING_PAYABLE)
    mAnnual(51) = contribution
    mAnnual(52) = mAnnual(42) - contribution
    mAnnual(53) = deposit
    mAnnual(54) = mShortfall
    mAnnual(56) = mAvailable
    mAnnual(57) = EngineYear_Vector(QF_CASH_INCOME)
    mAnnual(58) = EngineQuote_Out(QO_PREMIUM_CREDIT)
    mAnnual(63) = closing(YS_CUMULATIVE_UNPAID)
    ' Healthcare and Roth access. First IRA years precede any new deposit.
    mAnnual(65) = mAnnual(22)
    mAnnual(66) = mAnnual(23)
    mAnnual(67) = EngineYear_Opened(YO_QUALIFIED)
    mAnnual(68) = mAnnual(58)
    mAnnual(69) = mAnnual(32)
    mAnnual(70) = mAnnual(2)
    For j = 1 To 2
        mAnnual(70 + j) = EngineYear_State(YS_FIRST_IRA_YEAR_1 + j - 1)
        mAnnual(80 + j) = saved(j)
        mAnnual(82 + j) = converted(j)
        mAnnual(84 + j) = closing(YS_REGULAR_1 + j - 1)
        mAnnual(86 + j) = closing(YS_CONVERSIONS_1 + j - 1)
        mAnnual(88 + j) = closing(YS_SEASONED_1 + j - 1)
    Next j
    For j = 1 To 4
        mAnnual(72 + j) = EngineYear_Access(j)
        mAnnual(90 + j) = held(j)
    Next j
    mAnnual(97) = mAnnual(33)
    mAnnual(98) = mShortfall
    mHasPayroll = EngineFacts_PayConfirmed(k)
    kind = EngineQuote_StateKind()
    mHasState = (kind = SK_KANSAS Or kind = SK_OREGON Or kind = SK_MISSOURI)
    If mHasState Then
        mAnnual(102) = EngineQuote_Out(QO_CALIFORNIA_TAXABLE)
        mAnnual(103) = EngineQuote_Out(QO_STATE_INCOME_TAX)
        mAnnual(104) = EngineQuote_Out(QO_CALIFORNIA_AGI)
        mAnnual(105) = EngineQuote_Out(QO_CALIFORNIA_EXEMPTION_CREDIT)
    End If
End Sub

' Read one figure of the year just posted; False when it has none.
' Rule: a missing payroll or state amount is absent, even when its numerical default would be zero.
' Source: record:the-year-opening-in-vba
Public Function EngineSettle_Read(ByVal k As Long, ByVal place As Long, ByRef value As Double) As Boolean
    If k < 1 Or k <> mAvailableYear Or k <> EngineYear_State(YS_HISTORY) Then
        Err.Raise SETTLE_FAULT, "EngineSettle", "No checked annual result."
    End If
    If place < 1 Or place > ANNUAL_TOTAL Then Err.Raise SETTLE_FAULT, "EngineSettle", "Invalid field."
    If place > 101 Then
        If Not mHasState Then Exit Function
    ElseIf place > 98 Then
        If Not mHasPayroll Then Exit Function
    End If
    value = mAnnual(place)
    EngineSettle_Read = True
End Function

' How many balance checks the year just posted passed.
' Rule: count checks made by the most recent completed settlement.
' Source: record:the-year-opening-in-vba
Public Function EngineSettle_Checks() As Long
    If mAvailableYear > 0 Then EngineSettle_Checks = mBalanceChecks
End Function

' Forget the last posted year.
' Rule: a new run, state or opening invalidates the previous transaction.
' Source: record:the-year-opening-in-vba
Public Sub EngineSettle_Reset()
    mAvailableYear = 0
    mBalanceChecks = 0
    EngineSettle_FaultYear = 0
    EngineSettle_FaultGap = 0
End Sub

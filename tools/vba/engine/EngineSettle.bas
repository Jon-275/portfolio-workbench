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

' Rule: stop on a broken posting identity and retain its year and discrepancy.
' Source: record:the-year-opening-in-vba
Private Sub CheckGap(ByVal k As Long, ByVal identity As String, ByVal gap As Double, Optional ByVal exact As Boolean = False)
    If Not (Abs(gap) <= mTolerance) Or (exact And gap <> 0) Then
        EngineSettle_FaultYear = CLng(EngineFacts_Year(k, FACT_YEAR))
        EngineSettle_FaultGap = gap
        Err.Raise SETTLE_FAULT, "EngineSettle", identity
    End If
End Sub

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
End Sub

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

' Rule: only cash left after taxes and spending can fund voluntary IRA savings.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.annual:AnnualModel._advance
Private Function Savings(ByVal k As Long, ByVal residual As Double, ByVal share As Double) As Double
    Dim wages As Double
    Dim target As Double
    Dim room As Double
    Dim magi As Double
    If EngineFacts_Year(k, FACT_WORKING) = 0 Then Exit Function
    If EnginePlan_Number(98) <> 1 Then Exit Function
    If EngineFacts_PayConfirmed(k) Then
        wages = EngineFacts_Pay(k, PAY_FEDERAL_COMPENSATION)
    Else
        wages = EngineFacts_Year(k, FACT_WAGES) - EngineFacts_Year(k, FACT_DEFERRAL) _
                - EngineFacts_Year(k, FACT_HSA_CONTRIBUTION)
    End If
    magi = EngineQuote_Out(QO_AGI) - EngineQuote_Out(QO_CONVERSION)
    target = EngineFacts_Year(k, FACT_ROTH_TARGET)
    room = PyMin(target, PyMax(0, wages))
    If share > 0 Then room = PyMin(room, SavingsCapacity(k, 1, magi) / share)
    If share < 1 Then room = PyMin(room, SavingsCapacity(k, 2, magi) / (1 - share))
    Savings = PyMin(room, residual)
End Function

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
    mAvailable = available
    mPaidTax = paidTax
    mPaidSpending = paidSpending
    mShortfall = closing(YS_PAYABLE) + closing(YS_SPENDING_PAYABLE)
    SettleCash = PyMax(0, available - paidTax - paidSpending)
End Function

' Rule: only retained taxable assets and the deposit earn a return. Use the posted quote's basis and yields.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.quote:pooled_closing
Private Sub Brokerage(ByVal k As Long, ByVal deposit As Double, ByRef closing() As Double)
    Dim retained As Double
    mAdded = 0
    retained = closing(YS_TAXABLE) - EngineQuote_Out(QO_TAXABLE_DRAW)
    If retained < 0 Then CheckGap k, "S8", retained
    closing(YS_TAXABLE) = (PyMax(0, retained) + deposit) * (1 + EngineFacts_Year(k, FACT_BASELINE_TAXABLE))
    If closing(YS_TAXABLE) > 0 Then
        mAdded = deposit + (EngineQuote_Out(QO_DIVIDENDS) + EngineQuote_Out(QO_INTEREST))
        closing(YS_BASIS) = PyMax(0, closing(YS_BASIS) - EngineQuote_Out(QO_BASIS_SOLD)) + mAdded
    Else
        closing(YS_BASIS) = 0
    End If
End Sub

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
    factor = 1 + EngineFacts_Year(k, FACT_BASELINE_TRADITIONAL)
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
    closing(YS_HSA) = PyMax(0, retained) * (1 + EngineFacts_Year(k, FACT_BASELINE_HSA))
End Sub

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
    factor = 1 + EngineFacts_Year(k, FACT_BASELINE_ROTH)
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
    EngineSettle_FaultYear = 0
    EngineSettle_FaultGap = 0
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
    EngineYear_Commit k, closing, converted
End Sub

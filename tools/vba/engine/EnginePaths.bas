Attribute VB_Name = "EnginePaths"
Option Explicit

' Market paths (unit K-7a, design r3/design-k7.md): the return model (correlation factor, allocations, log
' parameters, _apply), the market path of a random code (returns and, when varied, inflation), the sequence
' stresses, the fixed stresses and the specification of any code of a run. No sheet, no file, no text: a kernel
' module. Arrays are sized for one path (port rule 23).
'
' States: none, then set up (EnginePaths_Setup: the run's settings checked in Python's order, the model built),
' then one code specified at a time (EnginePaths_Spec). A run sets up the same vector for every pair, so the last
' accepted vector is kept: the same numbers again make the model ready at once. A refused vector keeps nothing.
' Invariants (M6 to M9, M17 to M19):
' - A code's specification depends only on the setting, never on a result; a flexible code 1000 + i is code i's
'   path with the flexible flag, from the same stream (stream i), and 2101 + k is 2001 + k's.
' - Every code but 2203, 2204 and 2205 ends at the plan's last age; those end at max(last age, 100 / 105 / 105).
'   A path has one inflation rate and one set of four account returns for each of its years.
' - Every float sum Python takes with math.fsum is EngineMath_FSum; the host's Log, Sqr, Exp, Cos and Sin are
'   called only where Python calls log, sqrt, exp, cos and sin, on the same operands in the same order (M19).
'   log1p is the ruled shared form (EnginePaths_Log1p) and Python's (1 - p * p) ** .5 is Sqr (lead ruling 2026-12-17).
' - A refusal raises ENGINE_ERROR with Python's message, at the first check Python's path_specs would fail.
'
' Overflows ported exactly, each with Python's message at the check where Python first meets it: the variance
' ("Scaled asset volatility is too large"); the shared log1p form's product Log(u) * x past the largest double
' (basis 2 only), where Python's scale and shift become infinite and its first draw with z >= 0 gives NaN (an
' asset with infinite parameters, mInfinite); an asset's gross mean times its shock; and an account's scaled
' return (each "Account return exceeds the supported numeric range").
' Domain limit (named): the math.fsum of an account's mix over asset gross returns near the largest double, where
' Python raises OverflowError and the host its overflow error: both refuse, but the class can differ. No workbook
' check bounds an asset return above; the populations are far inside it.

' The places of the setting vector EnginePaths_Setup reads, as tests/engine_market_export.setting_vector writes it.
Public Const PS_PAIRS As Long = 1
Public Const PS_SEED As Long = 2
Public Const PS_VOLATILITY As Long = 3
Public Const PS_BASIS As Long = 4
Public Const PS_VARY As Long = 5
Public Const PS_DEVIATION As Long = 6
Public Const PS_PERSISTENCE As Long = 7
Public Const PS_LOWER As Long = 8
Public Const PS_UPPER As Long = 9
Public Const PS_INFLATION As Long = 10
Public Const PS_RETIREMENT As Long = 11
Public Const PS_OPENING As Long = 12
Public Const PS_LAST As Long = 13
Public Const PS_SHOCK_YEARS As Long = 14
Public Const PS_STRESS_COUNT As Long = 15
' The code bases of a run (market.path_specs) and the most pairs.
Public Const PATH_FLEXIBLE As Long = 1000
Public Const PATH_RETURN_STRESS As Long = 2001
Public Const PATH_FLEXIBLE_STRESS As Long = 2101
Public Const PATH_FIXED_STRESS As Long = 2201
Public Const PATH_RETURN_STRESSES As Long = 13
Public Const PATH_FIXED_STRESSES As Long = 7
Public Const PATH_PAIRS_LIMIT As Long = 1000
' The constants EnginePaths_Constant numbers, 1 to this.
Public Const PATH_CONSTANTS As Long = 9

' The module's own fault: a code that is not in the run, a constant it does not number, or no setup.
Private Const PATH_FAULT As Long = 20730
' The four accounts (taxable, traditional, Roth, HSA), the most assets the model holds and the assets one stream
' serves: a stream draws six normals a year, five for assets and the sixth for inflation.
Private Const ACCOUNTS As Long = 4
Private Const ASSET_LIMIT As Long = 10
Private Const STREAM_ASSETS As Long = 5
' Added to the seed modulo 2^32, 4,000 * 0x9E3779B9 moves a trial's four counters on by 4,000: the second stream,
' of assets 6 to 10. The 1,000 trials of the first stream end at counter 4,000.
Private Const SECOND_STREAM As Double = 583920288
Private Const TWO32 As Double = 4294967296#
Private Const AGE_LIMIT As Long = 125
' The longevity stresses' least last ages and the medical stresses' floors (market.FIXED_STRESSES).
Private Const LONG_LIFE As Long = 100
Private Const LONGER_LIFE As Long = 105
Private Const MEDICAL_FLOOR_LOW As Long = 18000
Private Const MEDICAL_FLOOR_HIGH As Long = 25000

Private mReady As Boolean
Private mSpecified As Boolean
' The setting. Ages are held as Doubles until the checks have placed them from 0 to 125.
Private mPairs As Long
Private mSeed As Double
Private mVolatility As Double
Private mBasis As Long
Private mVary As Boolean
Private mDeviation As Double
Private mPersistence As Double
Private mLower As Double
Private mUpper As Double
Private mInflation As Double
Private mRetirement As Double
Private mOpening As Double
Private mLast As Double
Private mShockYears As Double
Private mStresses(1 To PATH_RETURN_STRESSES) As Double
Private mPlanWorking(1 To ACCOUNTS) As Double
Private mPlanRetired(1 To ACCOUNTS) As Double
' The model: asset count, means and volatilities, the lower Cholesky factor, the normalised weights by phase
' (0 working, 1 retired), the assets' gross means, each account's gross profile return, and the log parameters.
Private mSize As Long
Private mMeans() As Double
Private mVols() As Double
' True for an asset the sequence stresses shock.
Private mEarlyLoss() As Boolean
Private mFactor() As Double
Private mWeights() As Double
Private mAssetGross() As Double
Private mProfileGross() As Double
Private mScale() As Double
Private mShift() As Double
' True for an asset whose log variance passes the largest double in the shared log1p form (basis 2): Python's scale
' is then infinity and its shift minus infinity, which no Double here holds.
Private mInfinite() As Boolean
' The scales of the overflow tests: 2^-600, 2^424 and 2^-400 (EnginePaths_Setup builds them by halving and doubling).
Private mDown As Double
Private mTop As Double
Private mFloor As Double
' The code specified last: its years, returns, inflation, last age, medical floor, flexible flag, and for a random
' code its words and normals by year.
Private mYears As Long
Private mReturns() As Double
Private mPrices() As Double
Private mEndAge As Double
Private mMedicalFloor As Double
Private mFlexible As Boolean
Private mDrawYears As Long
Private mWords() As Double
Private mNormals() As Double
' The last accepted setting vector and its length (0: none), and the terms of one mix.
Private mKept() As Double
Private mKeptLength As Long
Private mTerms(1 To ASSET_LIMIT) As Double

' Refuse the setting as Python's ValueError does, with Python's message.
' Rule: a refusal of the paths is the same refusal, with the same text, in both engines (test item 7).
' Source: record:vba-port-rules
Private Sub Refuse(ByVal reason As String)
    Err.Raise ENGINE_ERROR, "EnginePaths", reason
End Sub

' Stop with the module's own fault, which names the rule broken.
' Rule: a call outside the module's domain ends the run with a named fault, never a wrong answer.
' Source: record:vba-port-rules
Private Sub Fault(ByVal reason As String)
    Err.Raise PATH_FAULT, "EnginePaths", reason
End Sub

' A decimal constant as Python's literal gives it: a whole number over a power of ten, both held in variables and
' divided at run time, which is the nearest double to the decimal (port rules 10 and 11).
' Rule: a constant that is not exact in binary is built from whole numbers by one correctly rounded division.
' Source: record:vba-port-rules
Private Function DecimalOf(ByVal whole As Double, ByVal scaleOfTen As Double) As Double
    DecimalOf = whole / scaleOfTen
End Function

' One constant of the paths, for the check by hex: 1 the correlation tolerance 1e-12, 2 the allocation tolerance
' 0.001, 3 the 2205 return shift -0.02, 4 and 5 the inflation of 2201 and 2202 (0.04, 0.05), 6 SHORTFALL 0.01 (unit
' K-7b's funding-row check, pinned here), 7 math.pi, 8 and 9 the medical floors of 2206 and 2207.
' Rule: every constant is built at run time and pinned by hex against Python's literal (M18).
' Source: record:vba-port-rules
Public Function EnginePaths_Constant(ByVal which As Long) As Double
    If which = 1 Then
        EnginePaths_Constant = DecimalOf(1, 1000000000000#)
    ElseIf which = 2 Then
        EnginePaths_Constant = DecimalOf(1, 1000)
    ElseIf which = 3 Then
        EnginePaths_Constant = DecimalOf(-2, 100)
    ElseIf which = 4 Then
        EnginePaths_Constant = DecimalOf(4, 100)
    ElseIf which = 5 Then
        EnginePaths_Constant = DecimalOf(5, 100)
    ElseIf which = 6 Then
        EnginePaths_Constant = DecimalOf(1, 100)
    ElseIf which = 7 Then
        EnginePaths_Constant = EngineRandom_Pi()
    ElseIf which = 8 Then
        EnginePaths_Constant = MEDICAL_FLOOR_LOW
    ElseIf which = 9 Then
        EnginePaths_Constant = MEDICAL_FLOOR_HIGH
    Else
        Fault "PathDomain: no such constant."
    End If
End Function

' log1p(x) in the ruled shared form: u = 1 + x; x when u = 1, else Log(u) * x / (u - 1), left to right.
' Rule: both engines compute log1p by one shared form whose only host call is the logarithm (lead ruling 2026-12-17).
' Source: record:vba-port-rules
' Python: risk_engine.paths:ReturnModel._log_parameters
Public Function EnginePaths_Log1p(ByVal x As Double) As Double
    Dim u As Double
    u = 1 + x
    If u = 1 Then
        EnginePaths_Log1p = x
    Else
        EnginePaths_Log1p = Log(u) * x / (u - 1)
    End If
End Function

' Detect a product above the largest Double for finite nonnegative factors. Two factors of at least
' 2^600 overflow even before rounding. Otherwise scaling by 2^-600 leaves a finite product no larger
' than the larger factor. Compare at the scaled overflow boundary 2^424.
' Rule: never produce infinity (port rule 12); an overflow Python meets is found before it happens.
' Source: record:vba-port-rules
Private Function ProductOverflows(ByVal a As Double, ByVal b As Double) As Boolean
    If a <= 1 Or b <= 1 Then Exit Function
    If a * mDown >= 1 And b * mDown >= 1 Then
        ProductOverflows = True
        Exit Function
    End If
    ProductOverflows = ((a * mDown) * b >= mTop)
End Function

' Detect an overflowing quotient for finite a >= 0 and b > 0. Only b < 1 and a >= 2^-400 need
' checking. Both scaled operands are normal and exact, even for the smallest b. Reject a ratio
' above 2^424 before dividing, then compare the bounded rounded result at the same scale.
' Rule: never produce infinity (port rule 12); an overflow Python meets is found before it happens.
' Source: record:vba-port-rules
Private Function QuotientOverflows(ByVal a As Double, ByVal b As Double) As Boolean
    If b >= 1 Then Exit Function
    If a < mFloor Then Exit Function
    If a * mDown > b * mTop Then
        QuotientOverflows = True
        Exit Function
    End If
    QuotientOverflows = ((a * mDown) / b >= mTop)
End Function

' Python's isclose(value, expected, rel_tol=0, abs_tol=1e-12) for finite numbers: equal, or within the tolerance.
' Rule: the 1e-12 symmetry test is Python's isclose, nested so no infinity is compared (M18).
' Source: record:vba-port-rules
Private Function Close12(ByVal value As Double, ByVal expected As Double) As Boolean
    If value = expected Then
        Close12 = True
    Else
        Close12 = (Abs(expected - value) <= EnginePaths_Constant(1))
    End If
End Function

' Build the lower Cholesky factor of the correlation matrix into mFactor, refusing as Python does: each value
' between -1 and 1, symmetric with 1 on the diagonal within 1e-12, and positive semidefinite within 1e-12.
' Rule: the correlation factor is Python's, its residuals summed by EngineMath_FSum (M17).
' Source: record:vba-port-rules
' Python: risk_engine.paths:_correlation_factor
Private Sub CorrelationFactor(ByRef matrix() As Double)
    Dim i As Long
    Dim j As Long
    Dim k As Long
    Dim expected As Double
    Dim residual As Double
    Dim terms() As Double
    For i = 1 To mSize
        For j = 1 To mSize
            If Not (matrix(i, j) >= -1 And matrix(i, j) <= 1) Then Refuse "Asset correlations must be between -1 and 1"
            If i = j Then
                expected = 1
            Else
                expected = matrix(j, i)
            End If
            If Not Close12(matrix(i, j), expected) Then
                Refuse "Asset correlations must be symmetric with 1 on the diagonal"
            End If
        Next j
    Next i
    ReDim mFactor(1 To mSize, 1 To mSize)
    ReDim terms(1 To mSize)
    For i = 1 To mSize
        For j = 1 To i
            For k = 1 To j - 1
                terms(k) = mFactor(i, k) * mFactor(j, k)
            Next k
            residual = matrix(i, j) - EngineMath_FSum(terms, 1, j - 1)
            If i = j And residual >= -EnginePaths_Constant(1) Then
                If residual > 0 Then
                    mFactor(i, j) = Sqr(residual)
                Else
                    mFactor(i, j) = Sqr(0)
                End If
            ElseIf i > j And mFactor(j, j) <> 0 Then
                mFactor(i, j) = residual / mFactor(j, j)
            ElseIf i = j Then
                Refuse "Asset correlation matrix must be positive semidefinite"
            ElseIf Abs(residual) > EnginePaths_Constant(1) Then
                Refuse "Asset correlation matrix must be positive semidefinite"
            End If
        Next j
    Next i
End Sub

' Normalise the four account mixes of one phase (0 working, 1 retired) into mWeights, refusing as Python does.
' Rule: each mix holds a nonnegative weight for each asset and totals 100% within 0.001 by math.fsum (M17).
' Source: record:vba-port-rules
' Python: risk_engine.paths:_allocation
Private Sub Allocation(ByRef weights() As Double, ByVal mixPhase As Long, ByVal stage As String)
    Dim account As Long
    Dim asset As Long
    Dim mix() As Double
    Dim total As Double
    ReDim mix(1 To mSize)
    For account = 1 To ACCOUNTS
        For asset = 1 To mSize
            If weights(account, asset) < 0 Then
                Refuse stage & " allocation must contain a nonnegative weight for each asset"
            End If
            mix(asset) = weights(account, asset)
        Next asset
        total = EngineMath_FSum(mix, 1, mSize)
        If Abs(total - 1) >= EnginePaths_Constant(2) Then
            Refuse stage & " allocation weights must total 100% for each account"
        End If
        For asset = 1 To mSize
            mWeights(mixPhase, account, asset) = mix(asset) / total
        Next asset
    Next account
End Sub

' One account's return of a phase's mix over the given asset values: math.fsum of weight times value. A weight of
' zero adds nothing to an exact sum, so it is left out.
' Rule: a mix's return is math.fsum of its products, in asset order (M17).
' Source: record:vba-port-rules
' Python: risk_engine.paths:_mix_returns
Private Function MixReturn(ByVal mixPhase As Long, ByVal account As Long, ByRef values() As Double) As Double
    Dim asset As Long
    Dim used As Long
    For asset = 1 To mSize
        If mWeights(mixPhase, account, asset) <> 0 Then
            used = used + 1
            mTerms(used) = mWeights(mixPhase, account, asset) * values(asset)
        End If
    Next asset
    MixReturn = EngineMath_FSum(mTerms, 1, used)
End Function

' The log parameters (scale and shift) of each asset into mScale and mShift, refusing as Python does. Basis 1:
' log variance = log1p(v / (0.5 + Sqr(0.25 + v))), shift 0; basis 2: log variance = log1p(v), shift = -lv / 2;
' scale = Sqr(log variance). log1p is the ruled shared form.
' Rule: the normal scale is calibrated to each asset's simple-return SD, in the shared log1p form (M19).
' Source: record:vba-port-rules
' Python: risk_engine.paths:ReturnModel._log_parameters
Private Sub LogParameters()
    Dim asset As Long
    Dim relativeSd As Double
    Dim variance As Double
    Dim logVariance As Double
    Dim x As Double
    Dim u As Double
    If Not (mVolatility >= 0) Then Refuse "Volatility multiplier must be finite and nonnegative"
    If mBasis <> 1 And mBasis <> 2 Then Refuse "Return basis must be 1 (compound growth) or 2 (arithmetic mean)"
    ReDim mScale(1 To mSize)
    ReDim mShift(1 To mSize)
    ReDim mInfinite(1 To mSize)
    For asset = 1 To mSize
        If QuotientOverflows(mVols(asset), mAssetGross(asset)) Then Refuse "Scaled asset volatility is too large"
        relativeSd = mVols(asset) / mAssetGross(asset)
        If ProductOverflows(relativeSd, mVolatility) Then Refuse "Scaled asset volatility is too large"
        relativeSd = relativeSd * mVolatility
        If ProductOverflows(relativeSd, relativeSd) Then Refuse "Scaled asset volatility is too large"
        variance = relativeSd * relativeSd
        If mBasis = 1 Then
            x = variance / (0.5 + Sqr(0.25 + variance))
        Else
            x = variance
        End If
        ' The shared form's product Log(u) * x passes the largest double only for x above about 2.5E305 (basis 2):
        ' Python's log variance, scale and shift are then infinite, and it refuses at the first draw (MarketPath).
        u = 1 + x
        If u <> 1 Then mInfinite(asset) = ProductOverflows(Log(u), x)
        If Not mInfinite(asset) Then
            logVariance = EnginePaths_Log1p(x)
            If mBasis = 1 Then
                mShift(asset) = 0
            Else
                mShift(asset) = -logVariance / 2
            End If
            mScale(asset) = Sqr(logVariance)
        End If
    Next asset
End Sub

' Check an age is whole, as Python's market._age refuses one that is not.
' Rule: an age the run reads is a whole number (market._age).
' Source: record:vba-port-rules
' Python: risk_engine.market:_age
Private Function WholeAge(ByVal value As Double, ByVal reason As String) As Double
    If value <> Int(value) Then Refuse reason
    WholeAge = value
End Function

' Check a path's ages and base returns as Python's baseline_path does: the retirement age a whole number from 0
' to 125, the ages (firstAge to lastAge) consecutive whole numbers from 0 to 125, and the four base returns of
' each phase the path meets at least -100%.
' Rule: a path runs on consecutive ages within the model's range (paths.baseline_path).
' Source: record:vba-port-rules
' Python: risk_engine.paths:ReturnModel.baseline_path
Private Sub CheckBaseline(ByVal retirement As Double, ByVal firstAge As Double, ByVal lastAge As Double)
    Dim account As Long
    If retirement < 0 Or retirement > AGE_LIMIT Then Refuse "Retirement age must be a whole number from 0 to 125"
    If firstAge < 0 Or lastAge > AGE_LIMIT Then Refuse "Path ages must be consecutive whole numbers from 0 to 125"
    For account = 1 To ACCOUNTS
        If firstAge < mRetirement Then
            If Not (mPlanWorking(account) >= -1) Then
                Refuse "Baseline returns must include four rates of at least -100% per age"
            End If
        End If
        If lastAge >= mRetirement Then
            If Not (mPlanRetired(account) >= -1) Then
                Refuse "Baseline returns must include four rates of at least -100% per age"
            End If
        End If
    Next account
End Sub

' Retire the prior settings and path. The kept vector stays: only EnginePaths_Setup can make it ready again.
' Rule: invalidate both prior path and run before even checking the next vector's bounds.
' Source: record:vba-port-rules
Public Sub EnginePaths_Reset()
    mSpecified = False
    mReady = False
End Sub

' Set up a run from its setting vector, in Python's order of checks (market.path_specs, then the first random
' path's market_path): the pairs and stress count, the asset count, the return model (asset returns, volatilities, correlation,
' allocations), the entered rate and ages, then the log parameters, the base returns by age, the inflation
' assumptions (the entered variation only when varied, as Python passes its defaults otherwise) and the stream's
' years and seed. setting(1 To length) holds the places PS_ name, then the stress returns, then the asset count k,
' its k means, k volatilities, k early-loss flags (0 or 1), k x k correlations by row, 4 x k working and 4 x k
' retirement weights by account, and the plan's four working and four retired account returns. The numbers of the
' last accepted vector are kept: the same numbers again skip the checks and the build.
' Rule: a run is refused at the first check Python's path_specs fails, with its message (test item 7).
' Source: record:vba-port-rules
' Python: risk_engine.market:path_specs
Public Sub EnginePaths_Setup(ByRef setting() As Double, ByVal length As Long)
    Dim place As Long
    Dim stride As Double
    Dim allocationWidth As Double
    Dim k As Long
    Dim i As Long
    Dim j As Long
    Dim account As Long
    Dim matrix() As Double
    Dim work() As Double
    Dim retire() As Double
    Dim stream() As Long
    EnginePaths_Reset
    If LBound(setting) <> 1 Or UBound(setting) <> length Then Fault "PathDomain: invalid setting bounds."
    If mKeptLength = length Then
        For k = 1 To length
            If setting(k) <> mKept(k) Then Exit For
        Next k
        If k > length Then
            mReady = True
            Exit Sub
        End If
    End If
    mKeptLength = 0
    mDown = 1
    mFloor = 1
    mTop = 1
    For k = 1 To 600
        mDown = mDown * 0.5
    Next k
    For k = 1 To 400
        mFloor = mFloor * 0.5
    Next k
    For k = 1 To 424
        mTop = mTop * 2
    Next k
    If length < PS_STRESS_COUNT Then Fault "PathDomain: the setting is shorter than its fixed places."
    If Not (setting(PS_PAIRS) >= 1 And setting(PS_PAIRS) <= PATH_PAIRS_LIMIT) Then
        Refuse "Paired paths must be a whole number from 1 to 1,000."
    ElseIf setting(PS_PAIRS) <> Int(setting(PS_PAIRS)) Then
        Refuse "Paired paths must be a whole number from 1 to 1,000."
    End If
    mPairs = setting(PS_PAIRS)
    If setting(PS_STRESS_COUNT) <> PATH_RETURN_STRESSES Then Refuse "A run needs 13 stress returns."
    If length < PS_STRESS_COUNT + PATH_RETURN_STRESSES + 1 Then Fault "PathDomain: missing stress returns or asset count."
    place = PS_STRESS_COUNT
    For k = 1 To PATH_RETURN_STRESSES
        mStresses(k) = setting(place + k)
    Next k
    place = place + PATH_RETURN_STRESSES + 1
    If Not (setting(place) >= 1 And setting(place) <= ASSET_LIMIT) Then Refuse "A plan needs 1 to 10 assets."
    If setting(place) <> Fix(setting(place)) Then Fault "PathDomain: the asset count must be whole."
    mSize = setting(place)
    ' The stride is a whole number from one to ten. Keep index products in Double throughout.
    stride = mSize
    allocationWidth = ACCOUNTS * stride
    If length <> place + 3 * stride + stride * stride + 2 * allocationWidth + ACCOUNTS + ACCOUNTS Then
        Fault "PathDomain: the setting's length is not its asset count's."
    End If
    ReDim mMeans(1 To mSize)
    ReDim mVols(1 To mSize)
    ReDim mEarlyLoss(1 To mSize)
    ReDim mAssetGross(1 To mSize)
    ReDim matrix(1 To mSize, 1 To mSize)
    ReDim work(1 To ACCOUNTS, 1 To mSize)
    ReDim retire(1 To ACCOUNTS, 1 To mSize)
    For k = 1 To mSize
        mMeans(k) = setting(place + k)
        mVols(k) = setting(place + mSize + k)
        If setting(place + 2 * stride + k) <> 0 And setting(place + 2 * stride + k) <> 1 Then
            Fault "PathDomain: an early-loss flag must be 0 or 1."
        End If
        mEarlyLoss(k) = (setting(place + 2 * stride + k) = 1)
    Next k
    place = place + 3 * stride
    For i = 1 To mSize
        For j = 1 To mSize
            matrix(i, j) = setting(place + (i - 1) * stride + j)
        Next j
    Next i
    place = place + stride * stride
    For account = 1 To ACCOUNTS
        For k = 1 To mSize
            work(account, k) = setting(place + (account - 1) * stride + k)
            retire(account, k) = setting(place + allocationWidth + (account - 1) * stride + k)
        Next k
    Next account
    place = place + 2 * allocationWidth
    For account = 1 To ACCOUNTS
        mPlanWorking(account) = setting(place + account)
        mPlanRetired(account) = setting(place + ACCOUNTS + account)
    Next account
    ' ReturnModel.__init__: asset returns, volatilities, the factor, then the working and retirement allocations.
    For k = 1 To mSize
        If Not (mMeans(k) > -1) Then Refuse "Baseline asset returns must be finite and greater than -100%"
    Next k
    For k = 1 To mSize
        If Not (mVols(k) >= 0) Then Refuse "Asset volatility must be finite and nonnegative for each asset"
    Next k
    CorrelationFactor matrix
    ReDim mWeights(0 To 1, 1 To ACCOUNTS, 1 To mSize)
    Allocation work, 0, "Working"
    Allocation retire, 1, "Retirement"
    For k = 1 To mSize
        mAssetGross(k) = 1 + mMeans(k)
    Next k
    ' Python's _profile_returns (math.fsum of weight times mean) is never read on a path: every path passes the
    ' plan's own returns. It cannot refuse, so it is not built.
    ReDim mProfileGross(0 To 1, 1 To ACCOUNTS)
    For i = 0 To 1
        For account = 1 To ACCOUNTS
            mProfileGross(i, account) = MixReturn(i, account, mAssetGross)
        Next account
    Next i
    ' path_specs: the entered rate, the retirement age, the plan's ages (last, then opening).
    mInflation = setting(PS_INFLATION)
    mRetirement = WholeAge(setting(PS_RETIREMENT), "Inputs row 10 must hold a whole age.")
    mLast = WholeAge(setting(PS_LAST), "Inputs row 53 must hold a whole age.")
    mOpening = WholeAge(setting(PS_OPENING), "Inputs row 8 must hold a whole age.")
    If mOpening < 0 Or mOpening > AGE_LIMIT Or mLast < 0 Or mLast > AGE_LIMIT Then
        Refuse "Projection ages must be whole numbers from 0 to 125."
    End If
    If mLast < mOpening + 1 Then Refuse "The last age must be later than the opening age."
    mSeed = setting(PS_SEED)
    mVolatility = setting(PS_VOLATILITY)
    mBasis = 0
    If setting(PS_BASIS) = 1 Then mBasis = 1
    If setting(PS_BASIS) = 2 Then mBasis = 2
    mVary = (setting(PS_VARY) <> 0)
    mDeviation = setting(PS_DEVIATION)
    mPersistence = setting(PS_PERSISTENCE)
    mLower = setting(PS_LOWER)
    mUpper = setting(PS_UPPER)
    mShockYears = setting(PS_SHOCK_YEARS)
    ' The first random path's market_path: log parameters, base returns, inflation assumptions, then the stream.
    LogParameters
    CheckBaseline mRetirement, mOpening + 1, mLast
    If mInflation <= -1 Then Refuse "Review the inflation variation, persistence and bounds."
    If mVary Then
        If mDeviation < 0 Or Not (mPersistence >= 0 And mPersistence < 1) Or mLower <= -1 Or mLower > mUpper Then
            Refuse "Review the inflation variation, persistence and bounds."
        End If
        If Not (mLower <= mInflation And mInflation <= mUpper) Then
            Refuse "Expected inflation must be within its annual bounds."
        End If
    End If
    EngineRandom_CheckYears mLast - mOpening
    EngineRandom_SeedState mSeed, 1, stream
    ReDim mKept(1 To length)
    For k = 1 To length
        mKept(k) = setting(k)
    Next k
    mKeptLength = length
    mReady = True
End Sub

' The plan's base return of an account at an age: the retired rates from the retirement age, else the working.
' Rule: the base path is the plan's own returns by age (market.base_returns).
' Source: record:vba-port-rules
' Python: risk_engine.market:base_returns
Private Function BaseReturn(ByVal age As Double, ByVal account As Long) As Double
    If age >= mRetirement Then
        BaseReturn = mPlanRetired(account)
    Else
        BaseReturn = mPlanWorking(account)
    End If
End Function

' The four account returns of one year into mReturns(year): each account's gross under its phase's mix over the
' given asset gross returns, scaled by its change from the profile gross: the base rate when equal, else
' (value / expected) * (1 + rate) - 1, refused when that passes the largest double.
' Rule: a shock changes each account by the change in its mix, keeping overrides and the -100% floor (paths._apply).
' Source: record:vba-port-rules
' Python: risk_engine.paths:ReturnModel._apply
Private Sub Apply(ByVal year As Long, ByVal retired As Boolean, ByVal age As Double, ByRef assetGross() As Double)
    Dim mixPhase As Long
    Dim account As Long
    Dim value As Double
    Dim expected As Double
    Dim rate As Double
    mixPhase = 0
    If retired Then mixPhase = 1
    For account = 1 To ACCOUNTS
        value = MixReturn(mixPhase, account, assetGross)
        expected = mProfileGross(mixPhase, account)
        rate = BaseReturn(age, account)
        If value = expected Then
            mReturns(year, account) = rate
        Else
            If QuotientOverflows(value, expected) Then Refuse "Account return exceeds the supported numeric range"
            If ProductOverflows(value / expected, 1 + rate) Then
                Refuse "Account return exceeds the supported numeric range"
            End If
            mReturns(year, account) = (value / expected) * (1 + rate) - 1
        End If
    Next account
End Sub

' Size the specified path for a number of years from the year after the opening age.
' Rule: arrays are sized for one path (port rule 23).
' Source: record:vba-port-rules
Private Sub SizePath(ByVal years As Long)
    If years < 1 Then Fault "PathDomain: a path needs a year."
    If years > AGE_LIMIT Then Fault "PathDomain: a path cannot exceed 125 years."
    mYears = years
    mDrawYears = 0
    ReDim mReturns(1 To years, 1 To ACCOUNTS)
    ReDim mPrices(1 To years)
End Sub

' The market path of stream `trial` (1 to 1,000): six normals a year, and six more from the second stream when the
' plan has more than five assets (its first five serve assets 6 to 10, its sixth nobody), the correlated shocks by
' math.fsum over each factor row, each asset's gross mean * Exp(shift + scale * z), the year's account returns, and the inflation:
' an asset with infinite parameters gives 0 for z < 0 (Exp of minus infinity) and Python's NaN otherwise, and a
' gross past the largest double gives Python's infinity: both refused with _apply's message, as Python's _apply
' refuses that year;
' when varied, the first of upper and the first of lower and
' (inflation + persistence * (last - inflation)) + ((deviation * Sqr(1 - persistence * persistence)) * normal(5))
' as Python's min and max keep their first argument on a tie, else the entered rate. Sqr is the ruled shared form of
' Python's ** .5 (lead ruling 2026-12-17): on every persistence the export holds, the two agree by hex.
' Rule: returns and inflation of a random path are Python's, operation for operation (M8).
' Source: record:s4-generator
' Python: risk_engine.native_paths:NativeReturnModel.market_path
Private Sub MarketPath(ByVal trial As Long)
    Dim year As Long
    Dim age As Double
    Dim i As Long
    Dim j As Long
    Dim stream() As Long
    Dim normals() As Double
    Dim words() As Double
    Dim secondStream() As Long
    Dim secondSeed As Double
    Dim others() As Double
    Dim otherWords() As Double
    Dim lastDraw As Long
    Dim shocks(1 To ASSET_LIMIT) As Double
    Dim terms() As Double
    Dim gross() As Double
    Dim last As Double
    Dim drawn As Double
    Dim floored As Double
    Dim z As Double
    Dim shock As Double
    SizePath mLast - mOpening
    mDrawYears = mYears
    lastDraw = 5
    If mSize > STREAM_ASSETS Then lastDraw = 11
    ReDim mWords(1 To mYears, 0 To lastDraw)
    ReDim mNormals(1 To mYears, 0 To lastDraw)
    ReDim terms(1 To mSize)
    ReDim gross(1 To mSize)
    EngineRandom_SeedState mSeed, trial, stream
    If mSize > STREAM_ASSETS Then
        secondSeed = mSeed + SECOND_STREAM
        If secondSeed >= TWO32 Then secondSeed = secondSeed - TWO32
        EngineRandom_SeedState secondSeed, trial, secondStream
    End If
    last = mInflation
    For year = 1 To mYears
        age = mOpening + year
        EngineRandom_NormalYear stream, normals, words
        For j = 0 To 5
            mWords(year, j) = words(j)
            mNormals(year, j) = normals(j)
        Next j
        For j = 1 To STREAM_ASSETS
            shocks(j) = normals(j - 1)
        Next j
        If mSize > STREAM_ASSETS Then
            EngineRandom_NormalYear secondStream, others, otherWords
            For j = 0 To 5
                mWords(year, 6 + j) = otherWords(j)
                mNormals(year, 6 + j) = others(j)
            Next j
            For j = 1 To STREAM_ASSETS
                shocks(STREAM_ASSETS + j) = others(j - 1)
            Next j
        End If
        For i = 1 To mSize
            For j = 1 To i
                terms(j) = mFactor(i, j) * shocks(j)
            Next j
            z = EngineMath_FSum(terms, 1, i)
            If mInfinite(i) Then
                If Not (z < 0) Then Refuse "Account return exceeds the supported numeric range"
                gross(i) = 0
            Else
                shock = Exp(mShift(i) + mScale(i) * z)
                If ProductOverflows(mAssetGross(i), shock) Then Refuse "Account return exceeds the supported numeric range"
                gross(i) = mAssetGross(i) * shock
            End If
        Next i
        Apply year, (age >= mRetirement), age, gross
        If mVary Then
            drawn = (mInflation + mPersistence * (last - mInflation)) + _
                    ((mDeviation * Sqr(1 - mPersistence * mPersistence)) * normals(5))
            floored = mLower
            If drawn > mLower Then floored = drawn
            last = mUpper
            If floored < mUpper Then last = floored
        Else
            last = mInflation
        End If
        mPrices(year) = last
    Next year
End Sub

' The sequence stress of one equity return: the base returns, with the flagged assets' gross set to 1 + the return in
' the shock years from the first retired age (the later of the first plan age and the retirement age), refusing as
' Python does.
' Rule: a sequence stress shocks the flagged assets for the shock years from the first retired year (M8).
' Source: record:vba-port-rules
' Python: risk_engine.paths:ReturnModel.sequence_path
Private Sub SequencePath(ByVal equityReturn As Double)
    Dim year As Long
    Dim age As Double
    Dim account As Long
    Dim asset As Long
    Dim firstRetired As Double
    Dim same As Boolean
    Dim gross() As Double
    If mShockYears < 0 Or mShockYears <> Int(mShockYears) Then Refuse "Shock years must be a nonnegative integer"
    If Not (equityReturn >= -1) Then Refuse "Equity shock return must be finite and at least -100%"
    firstRetired = mOpening + 1
    If mRetirement > firstRetired Then firstRetired = mRetirement
    CheckBaseline firstRetired, mOpening + 1, mLast
    SizePath mLast - mOpening
    ReDim gross(1 To mSize)
    same = True
    For asset = 1 To mSize
        gross(asset) = mAssetGross(asset)
        If mEarlyLoss(asset) Then gross(asset) = 1 + equityReturn
        If gross(asset) <> mAssetGross(asset) Then same = False
    Next asset
    For year = 1 To mYears
        age = mOpening + year
        If mShockYears > 0 And Not same And age >= firstRetired And age < firstRetired + mShockYears Then
            Apply year, True, age, gross
        Else
            For account = 1 To ACCOUNTS
                mReturns(year, account) = BaseReturn(age, account)
            Next account
        End If
        mPrices(year) = mInflation
    Next year
End Sub

' A fixed stress (which = 1 to 7 for 2201 to 2207): its last age (the plan's, or 100 or 105 when later), its
' inflation (0.04, 0.05 or the entered rate), its base returns by age and, for 2205, every asset's mean shifted by
' -0.02 with a floor of -100%, applied to each year's mix (retired from the retirement age); 2206 and 2207 carry the
' medical floors.
' Rule: the seven fixed stresses of v1.7.0 (M9).
' Source: record:vba-port-rules
' Python: risk_engine.market:path_specs
Private Sub FixedStress(ByVal which As Long)
    Dim year As Long
    Dim age As Double
    Dim account As Long
    Dim asset As Long
    Dim lastAge As Double
    Dim shifted As Double
    Dim gross() As Double
    lastAge = mLast
    If which = 3 Then
        If LONG_LIFE > mLast Then lastAge = LONG_LIFE
    ElseIf which = 4 Or which = 5 Then
        If LONGER_LIFE > mLast Then lastAge = LONGER_LIFE
    End If
    If lastAge < mOpening + 1 Then Refuse "The last age must be later than the opening age."
    SizePath lastAge - mOpening
    mEndAge = lastAge
    If which = 6 Then mMedicalFloor = EnginePaths_Constant(8)
    If which = 7 Then mMedicalFloor = EnginePaths_Constant(9)
    ReDim gross(1 To mSize)
    For asset = 1 To mSize
        shifted = mMeans(asset) + EnginePaths_Constant(3)
        gross(asset) = 0
        If shifted > -1 Then gross(asset) = 1 + shifted
    Next asset
    For year = 1 To mYears
        age = mOpening + year
        If which = 5 Then
            Apply year, (age >= mRetirement), age, gross
        Else
            For account = 1 To ACCOUNTS
                mReturns(year, account) = BaseReturn(age, account)
            Next account
        End If
        If which = 1 Then
            mPrices(year) = EnginePaths_Constant(4)
        ElseIf which = 2 Or which = 5 Then
            mPrices(year) = EnginePaths_Constant(5)
        Else
            mPrices(year) = mInflation
        End If
    Next year
End Sub

' Specify one code of the run: 1 to n random, 1001 to 1000 + n their flexible pairs (stream i), 2001 to 2013 the
' sequence stresses, 2101 to 2113 their flexible pairs, 2201 to 2207 the fixed stresses. A code not in the run is
' the module's fault. The result is read with the EnginePaths_ accessors until the next call.
' Rule: any code of a run is specified from the setting alone, as market.path_specs gives it (M6, M9).
' Source: record:s4-generator
' Python: risk_engine.market:path_specs
Public Sub EnginePaths_Spec(ByVal code As Long)
    mSpecified = False
    If Not mReady Then Fault "PathDomain: the paths are not set up."
    mEndAge = mLast
    mMedicalFloor = 0
    mFlexible = False
    If code >= 1 And code <= mPairs Then
        MarketPath code
    ElseIf code > PATH_FLEXIBLE And code <= PATH_FLEXIBLE + mPairs Then
        MarketPath code - PATH_FLEXIBLE
        mFlexible = True
    ElseIf code >= PATH_RETURN_STRESS And code < PATH_RETURN_STRESS + PATH_RETURN_STRESSES Then
        SequencePath mStresses(code - PATH_RETURN_STRESS + 1)
    ElseIf code >= PATH_FLEXIBLE_STRESS And code < PATH_FLEXIBLE_STRESS + PATH_RETURN_STRESSES Then
        SequencePath mStresses(code - PATH_FLEXIBLE_STRESS + 1)
        mFlexible = True
    ElseIf code >= PATH_FIXED_STRESS And code < PATH_FIXED_STRESS + PATH_FIXED_STRESSES Then
        FixedStress code - PATH_FIXED_STRESS + 1
    Else
        Fault "PathDomain: the code is not in the run."
    End If
    mSpecified = True
End Sub

' The number of paths of the run: 2n + 33.
' Rule: a run has n fixed, n flexible and 33 stress paths (M3).
' Source: record:vba-port-rules
Public Function EnginePaths_Count() As Long
    If Not mReady Then Fault "PathDomain: the paths are not set up."
    EnginePaths_Count = mPairs + mPairs + PATH_RETURN_STRESSES + PATH_RETURN_STRESSES + PATH_FIXED_STRESSES
End Function

' The specified path's years.
' Rule: a path has one inflation rate and one set of returns for each year to its last age (M9).
' Source: record:vba-port-rules
Public Function EnginePaths_Years() As Long
    If Not mSpecified Then Fault "PathDomain: no completed path."
    EnginePaths_Years = mYears
End Function

' The specified path's return of an account (1 to 4) in a year (1 to its years).
' Rule: a path has one inflation rate and one set of returns for each year to its last age (M9).
' Source: record:vba-port-rules
Public Function EnginePaths_Return(ByVal year As Long, ByVal account As Long) As Double
    If Not mSpecified Then Fault "PathDomain: no completed path."
    If year < 1 Or year > mYears Then Fault "PathDomain: no such year."
    If account < 1 Or account > ACCOUNTS Then Fault "PathDomain: no such account."
    EnginePaths_Return = mReturns(year, account)
End Function

' The specified path's inflation rate in a year.
' Rule: a path has one inflation rate and one set of returns for each year to its last age (M9).
' Source: record:vba-port-rules
Public Function EnginePaths_Inflation(ByVal year As Long) As Double
    If Not mSpecified Then Fault "PathDomain: no completed path."
    If year < 1 Or year > mYears Then Fault "PathDomain: no such year."
    EnginePaths_Inflation = mPrices(year)
End Function

' The specified path's last age.
' Rule: only 2203, 2204 and 2205 end past the plan's last age (M9).
' Source: record:vba-port-rules
Public Function EnginePaths_EndAge() As Double
    If Not mSpecified Then Fault "PathDomain: no completed path."
    EnginePaths_EndAge = mEndAge
End Function

' The specified path's medical floor in today's dollars: 18,000 for 2206, 25,000 for 2207, else 0.
' Rule: only 2206 and 2207 hold a medical reserve.
' Source: record:vba-port-rules
Public Function EnginePaths_MedicalFloor() As Double
    If Not mSpecified Then Fault "PathDomain: no completed path."
    EnginePaths_MedicalFloor = mMedicalFloor
End Function

' True when the specified path is flexible (1001 to 1000 + n and 2101 to 2113).
' Rule: only flexible paths apply the guardrail.
' Source: record:vba-port-rules
Public Function EnginePaths_Flexible() As Boolean
    If Not mSpecified Then Fault "PathDomain: no completed path."
    EnginePaths_Flexible = mFlexible
End Function

' The years of draws of the specified path: its years for a random code, else 0.
' Rule: only the random codes draw from the generator.
' Source: record:s4-generator
Public Function EnginePaths_DrawYears() As Long
    If Not mSpecified Then Fault "PathDomain: no completed path."
    EnginePaths_DrawYears = mDrawYears
End Function

' The last draw of a random path's year: 5, or 11 with more than five assets.
' Rule: only assets past the fifth draw from the second stream.
' Source: record:s4-generator
Public Function EnginePaths_LastDraw() As Long
    If Not mSpecified Then Fault "PathDomain: no completed path."
    EnginePaths_LastDraw = 5
    If mSize > STREAM_ASSETS Then EnginePaths_LastDraw = 11
End Function

' One of the words a random path drew in a year, as a whole Double: 0 to 5 of the first stream, and with more than
' five assets 6 to 11 of the second.
' Rule: a year takes six words of each stream in draw order (M7).
' Source: record:s4-generator
Public Function EnginePaths_Word(ByVal year As Long, ByVal which As Long) As Double
    If Not mSpecified Then Fault "PathDomain: no completed path."
    If year < 1 Or year > mDrawYears Or which < 0 Or which > EnginePaths_LastDraw() Then Fault "PathDomain: no such draw."
    EnginePaths_Word = mWords(year, which)
End Function

' One of the normal shocks of a random path's year, numbered as its words are.
' Rule: six independent normal shocks of each stream a year, in stable column order (M8).
' Source: record:s4-generator
Public Function EnginePaths_Normal(ByVal year As Long, ByVal which As Long) As Double
    If Not mSpecified Then Fault "PathDomain: no completed path."
    If year < 1 Or year > mDrawYears Or which < 0 Or which > EnginePaths_LastDraw() Then Fault "PathDomain: no such draw."
    EnginePaths_Normal = mNormals(year, which)
End Function

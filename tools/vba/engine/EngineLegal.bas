Attribute VB_Name = "EngineLegal"
Option Explicit

' The legal requests of one walk pass and their exact cents (unit K-5a2, design sections 4 and 2.1a):
' the forced distribution M, whole dollars of the total draw in (M, C], and the listed points
' (exhaustion points and the cents beside each real jump). The cents are found in Double arithmetic
' that equals Python's Fraction arithmetic bit for bit: an exact product by 100 (Dekker's TwoProduct)
' and an exact sign of a sum of four doubles (Shewchuk's expansion). No sheet, no file, no text.
'
' Domain: a knot at or above 0 (negative zero included) and 100 times it at most 2^53; a near of at
' least 2^-20; the forced distribution at or above 0, and it and capacity below 2^47; a lookup below
' 2^47. Outside it a procedure ends with the named fault LegalDomain, never an answer. The walk refuses
' a capacity past 2^53 cents (RefuseLarge) before it lists anything, so a walk never reaches the fault.

' A value outside a procedure's domain: an internal fault, never a refusal of a request.
Private Const LEGAL_FAULT As Long = 20724
' The allocation facts refused, as Python's exhaustion refuses them with a ValueError.
Private Const LEGAL_REFUSED As Long = 20725
Private Const MIDPOINT_DIVISOR As Long = 2
' Four additional exhaustion points must fit in a Long after all physical access layers.
Public Const LEGAL_LAYER_LIMIT As Long = 2147483643
' Veltkamp's split factor, 2^27 + 1, for the exact product.
Private Const SPLIT_FACTOR As Double = 134217729

Private mBuilt As Boolean
Private mSmall As Double
Private mNearFloor As Double
Private mCloseBranch As Double
Private mShortcut As Double
Private mLarge As Double
Private mCentLimit As Double
Private mClose As Double
Private mMandatory As Double
Private mCapacity As Double
' The listed points, 1 to mCount, and the size of EngineLegal_Point, held in its own variable (in LibreOffice an array whose
' own UBound sizes it loses what is written to it; ParityCodec_ReadLines).
' Public for the annual loop, which reads it with the module in front. Only this module writes it (port rule 25).
Public mPoints() As Double
Public mCount As Long
Private mRoom As Long

' Stop with an internal fault that names the rule broken.
' Rule: a value outside a procedure's domain ends the run with a named fault, never a wrong answer.
' Source: record:exact-cents-in-vba
Private Sub Fault(ByVal reason As String)
    Err.Raise LEGAL_FAULT, "EngineLegal", "LegalDomain: " & reason
End Sub

' 2^k for a whole k, by exact doubling or halving (port rule 11 forbids long literals).
' Rule: a constant that is not a short whole number is built from whole numbers by exact steps.
' Source: record:vba-port-rules
Private Function PowerOfTwo(ByVal k As Long) As Double
    Dim value As Double
    Dim j As Long
    value = 1
    For j = 1 To k
        value = value * 2
    Next j
    For j = 1 To -k
        value = value * 0.5
    Next j
    PowerOfTwo = value
End Function

' Build the powers of two the module compares with, once.
' Rule: the small branch 2^-8, the near floor 2^-20, the closeness branch 2^20, the shortcuts 2^40 and 2^47
' and the cent limit 2^53 are exact doubles (design 4.4, 4.8).
' Source: record:exact-cents-in-vba
Private Sub Built()
    If mBuilt Then Exit Sub
    mSmall = PowerOfTwo(-8)
    mNearFloor = PowerOfTwo(-20)
    mCloseBranch = PowerOfTwo(20)
    mShortcut = PowerOfTwo(40)
    mLarge = PowerOfTwo(47)
    mCentLimit = PowerOfTwo(53)
    mBuilt = True
End Sub

' Set the transported constant of the exhaustion points: the closeness of the Roth layers' sum (1e-9).
' Rule: a decimal constant arrives through the exact transport (port rule 10).
' Source: record:vba-port-rules, record:exact-cents-in-vba
Public Sub EngineLegal_SetConstants(ByVal closeness As Double)
    EngineMarket_InputsChanged
    EngineKernel_Invalidate
    Built
    mClose = closeness
End Sub

' One constant of the module, for the start-of-run check by hex: 1 the small branch, 2 the near floor,
' 3 the closeness branch, 4 the RefuseLarge shortcut, 5 the domain bound 2^47, 6 the cent limit, 7 closeness.
' Rule: every constant of the exact cents is checked against Python's by hex before it is used.
' Source: record:exact-cents-in-vba
Public Function EngineLegal_Constant(ByVal which As Long) As Double
    Built
    If which = 1 Then
        EngineLegal_Constant = mSmall
    ElseIf which = 2 Then
        EngineLegal_Constant = mNearFloor
    ElseIf which = 3 Then
        EngineLegal_Constant = mCloseBranch
    ElseIf which = 4 Then
        EngineLegal_Constant = mShortcut
    ElseIf which = 5 Then
        EngineLegal_Constant = mLarge
    ElseIf which = 6 Then
        EngineLegal_Constant = mCentLimit
    ElseIf which = 7 Then
        EngineLegal_Constant = mClose
    Else
        Fault "no such constant."
    End If
End Function

' The double product p = x * y and its exact error e, so that x * y = p + e exactly (Dekker 1971; Ogita, Rump and
' Oishi 2005, Algorithm 3.3, with Veltkamp's split). Exact for doubles whose product neither underflows nor overflows.
' Rule: 100 times a knot is held exactly as two doubles (design 4.4, Lemma A).
' Source: record:exact-cents-in-vba
Public Sub EngineLegal_TwoProduct(ByVal x As Double, ByVal y As Double, ByRef p As Double, ByRef e As Double)
    Dim c As Double
    Dim x1 As Double
    Dim x2 As Double
    Dim y1 As Double
    Dim y2 As Double
    p = x * y
    c = SPLIT_FACTOR * x
    x1 = c - (c - x)
    x2 = x - x1
    c = SPLIT_FACTOR * y
    y1 = c - (c - y)
    y2 = y - y1
    e = x2 * y2 - (((p - x1 * y1) - x2 * y1) - x1 * y2)
End Sub

' The exact sum a + b as the double s and its error t (Knuth's TwoSum), for sums that do not overflow.
' Rule: the sign of a sum of doubles is found exactly (design 4.3).
' Source: record:exact-cents-in-vba
Private Sub TwoSum(ByVal a As Double, ByVal b As Double, ByRef s As Double, ByRef t As Double)
    Dim v As Double
    s = a + b
    v = s - a
    t = (a - (s - v)) + (b - v)
End Sub

' The exact sign of a + b + c + d: 1, 0 or -1. Shewchuk's GROW-EXPANSION (1997, Theorems 6 and 10) adds the terms
' into a nonoverlapping expansion whose components rise in magnitude, so its sign is its last nonzero component's.
' Rule: the distance test of a knot to its cent is decided exactly (design 4.4, Lemma E).
' Source: record:exact-cents-in-vba
Public Function EngineLegal_SumSign(ByVal a As Double, ByVal b As Double, ByVal c As Double, _
                                    ByVal d As Double) As Long
    Dim parts(1 To 4) As Double
    Dim terms(1 To 4) As Double
    Dim used As Long
    Dim k As Long
    Dim j As Long
    Dim q As Double
    Dim s As Double
    Dim h As Double
    terms(2) = b
    terms(3) = c
    terms(4) = d
    parts(1) = a
    used = 1
    For k = 2 To 4
        q = terms(k)
        For j = 1 To used
            TwoSum q, parts(j), s, h
            parts(j) = h
            q = s
        Next j
        used = used + 1
        parts(used) = q
    Next k
    EngineLegal_SumSign = 0
    For k = used To 1 Step -1
        If parts(k) > 0 Then
            EngineLegal_SumSign = 1
            Exit Function
        ElseIf parts(k) < 0 Then
            EngineLegal_SumSign = -1
            Exit Function
        End If
    Next k
End Function

' 100 * at as p + e exactly, for a knot at of at least 2^-8; a knot at or above 2^47, or with 100 * at above 2^53
' exactly (p above 2^53, or p = 2^53 and e above 0: the RefuseLarge rule), is outside the domain. A knot at p = 2^53
' and e above 0 would give a floor of 2^53 and a cent above it, 2^53 + 1, that no double holds.
' Rule: whole cents are exact only up to 2^53 (design 4.4, the domain); the walk refuses such a capacity first.
' Source: record:exact-cents-in-vba
Private Sub Hundredths(ByVal at As Double, ByRef p As Double, ByRef e As Double)
    If at >= mLarge Then Fault "a knot at or above 2^47 dollars."
    EngineLegal_TwoProduct at, 100, p, e
    If p > mCentLimit Then Fault "a knot past 2^53 cents."
    If p = mCentLimit Then
        If e > 0 Then Fault "a knot past 2^53 cents."
    End If
End Sub

' The whole cent (in hundredths, a whole Double) a knot sits on: the nearest cent, ties to even, when cent / 100 lies
' in [low, high] and the knot is within near of k / 100 exactly; found is False for Python's None.
' Rule: a knot within the reprice threshold of a whole cent k/100, compared exactly, is on it (I13).
' Source: record:the-walk-as-built-p-5, record:exact-cents-in-vba
' Python: risk_engine.funding_direct:cent_of
Public Function EngineLegal_CentOf(ByVal at As Double, ByVal near As Double, ByVal low As Double, _
                                   ByVal high As Double, ByRef found As Boolean) As Double
    Dim p As Double
    Dim e As Double
    Dim n As Double
    Dim d As Double
    Dim cent As Double
    Dim c As Double
    Dim g As Double
    Dim pn As Double
    Dim en As Double
    Dim sign As Long
    Built
    found = False
    EngineLegal_CentOf = 0
    If at < 0 Then Fault "a knot below 0."
    If near < mNearFloor Then Fault "a near below 2^-20."
    If at < mSmall Then
        If low <= 0 And 0 <= high Then
            If at <= near Then found = True
        End If
        Exit Function
    End If
    Hundredths at, p, e
    n = Int(p)
    d = (p - n) - 0.5
    If d < -e Then
        cent = n
    ElseIf d > -e Then
        cent = n + 1
    ElseIf n - 2 * Int(n / 2) = 0 Then
        cent = n
    Else
        cent = n + 1
    End If
    c = cent / 100
    If Not (low <= c And c <= high) Then Exit Function
    g = p - cent
    EngineLegal_TwoProduct near, 100, pn, en
    If g > 0 Then
        sign = EngineLegal_SumSign(g, e, -pn, -en)
    ElseIf g < 0 Then
        sign = EngineLegal_SumSign(-g, -e, -pn, -en)
    Else
        sign = EngineLegal_SumSign(Abs(e), 0, -pn, -en)
    End If
    If sign <= 0 Then
        found = True
        EngineLegal_CentOf = cent
    End If
End Function

' floor(100 * at) exactly, as a whole Double, for a knot in the domain.
' Rule: a knot between cents lies between the cent below it and the cent above it (I13).
' Source: record:exact-cents-in-vba
Public Function EngineLegal_FloorHundredths(ByVal at As Double) As Double
    Dim p As Double
    Dim e As Double
    Dim n As Double
    Built
    If at < 0 Then Fault "a knot below 0."
    If at < mSmall Then
        EngineLegal_FloorHundredths = 0
        Exit Function
    End If
    Hundredths at, p, e
    n = Int(p)
    If n = p Then
        If e < 0 Then n = n - 1
    End If
    EngineLegal_FloorHundredths = n
End Function

' The two whole cents either side of a jump at at: with a cent, the owning side decides; without one, the cents
' below and above the knot. Each is one correctly rounded division of a whole Double by 100, as Python's int / int.
' Rule: the two listed cents are the last cent before the jump and the first after it (I13).
' Source: record:the-walk-as-built-p-5, record:exact-cents-in-vba
' Python: risk_engine.funding_direct:edge_pair
Public Sub EngineLegal_EdgePair(ByVal at As Double, ByVal leftOwns As Boolean, ByVal cent As Double, _
                                ByVal hasCent As Boolean, ByRef below As Double, ByRef above As Double)
    Dim n As Double
    Built
    If Not hasCent Then
        n = EngineLegal_FloorHundredths(at)
        below = n / 100
        above = (n + 1) / 100
        Exit Sub
    End If
    If cent < 0 Then Fault "a cent below 0."
    If cent >= mCentLimit Then Fault "a cent at or past 2^53."
    If cent <> Int(cent) Then Fault "a cent that is not whole."
    If leftOwns Then
        below = cent / 100
        above = (cent + 1) / 100
    Else
        below = (cent - 1) / 100
        above = cent / 100
    End If
End Sub

' Whether a capacity passes 2^53 whole cents (100 * C > 2^53 exactly). Below 2^40 nothing is refused and no product
' is formed (no subnormal error term); at or above 2^47, 100 * C passes 2^53 and no product is formed (no overflow).
' Rule: a year whose capacity passes 2^53 cents is refused before anything is priced (DrawAboveCentLimit).
' Source: record:the-walk-as-built-p-5, record:exact-cents-in-vba
' Python: risk_engine.funding_direct:refuse_large
Public Function EngineLegal_RefuseLarge(ByVal capacity As Double) As Boolean
    Dim p As Double
    Dim e As Double
    Built
    EngineLegal_RefuseLarge = False
    If capacity < mShortcut Then Exit Function
    If capacity >= mLarge Then
        EngineLegal_RefuseLarge = True
        Exit Function
    End If
    EngineLegal_TwoProduct capacity, 100, p, e
    If p > mCentLimit Then
        EngineLegal_RefuseLarge = True
    ElseIf p = mCentLimit Then
        If e > 0 Then EngineLegal_RefuseLarge = True
    End If
End Function

' Start a pass's legal set: the forced distribution M, capacity C and no listed point.
' In Python: funding_direct.Legal.
' Rule: the legal requests are M, whole dollars in (M, C] and the listed points (design 2.1).
' Source: record:legal-requests-and-the-selection-rule
Public Sub EngineLegal_Reset(ByVal mandatory As Double, ByVal capacity As Double)
    Built
    If mandatory < 0 Then Fault "a forced distribution below 0."
    If mandatory >= mLarge Then Fault "a forced distribution at or above 2^47."
    If capacity >= mLarge Then Fault "a capacity at or above 2^47."
    mMandatory = mandatory
    mCapacity = capacity
    mCount = 0
    mRoom = 16
    ReDim mPoints(1 To mRoom)
End Sub

' A lookup's draw must lie below 2^47, where whole dollars and their neighbours are exact.
' Rule: the lookups equal Python's for draws below 2^52 (design 4.5).
' Source: record:exact-cents-in-vba
Private Sub RequireDrawLimit(ByVal x As Double)
    If Abs(x) >= mLarge Then Fault "a lookup at or above 2^47."
End Sub

' How many listed points lie below x: Python's bisect_left of the sorted points.
' Rule: the listed points are searched as Python's bisect searches them.
' Source: record:legal-requests-and-the-selection-rule
Private Function CountBelow(ByVal x As Double) As Long
    Dim low As Long
    Dim high As Long
    Dim middle As Long
    low = 0
    high = mCount
    Do While low < high
        middle = low + (high - low) \ MIDPOINT_DIVISOR
        If mPoints(middle + 1) < x Then
            low = middle + 1
        Else
            high = middle
        End If
    Loop
    CountBelow = low
End Function

' How many listed points lie at or below x: Python's bisect_left of the points at nextafter(x, inf).
' Rule: "strictly above x" is "at or above nextafter(x)", with no subnormal formed (design 4.5).
' Source: record:exact-cents-in-vba
Private Function CountAtOrBelow(ByVal x As Double) As Long
    Dim low As Long
    Dim high As Long
    Dim middle As Long
    low = 0
    high = mCount
    Do While low < high
        middle = low + (high - low) \ MIDPOINT_DIVISOR
        If x < mPoints(middle + 1) Then
            high = middle
        Else
            low = middle + 1
        End If
    Loop
    CountAtOrBelow = low
End Function

' List one exhaustion point or edge cent inside [M, C], in order; a point equal to one listed (-0.0 and 0.0 are
' equal) keeps the first; a point outside [M, C] is not a request.
' Rule: the listed points are sorted, each once, the first of equal points kept (design 2.1a).
' Source: record:legal-requests-and-the-selection-rule
' Python: risk_engine.funding_direct:Legal.add
Public Sub EngineLegal_Add(ByVal point As Double)
    Dim index As Long
    Dim k As Long
    If mMandatory <= point And point <= mCapacity Then
        index = CountBelow(point)
        If index < mCount Then
            If mPoints(index + 1) = point Then Exit Sub
        End If
        If mCount = mRoom Then
            mRoom = 2 * mRoom
            ReDim Preserve mPoints(1 To mRoom)
        End If
        For k = mCount To index + 1 Step -1
            mPoints(k + 1) = mPoints(k)
        Next k
        mPoints(index + 1) = point
        mCount = mCount + 1
    End If
End Sub

' The number of listed points.
' Rule: the legal set is read only through its procedures.
' Source: record:legal-requests-and-the-selection-rule
Public Function EngineLegal_PointCount() As Long
    EngineLegal_PointCount = mCount
End Function

' Listed point k, 1 to EngineLegal_PointCount, ascending.
' Rule: the legal set is read only through its procedures.
' Source: record:legal-requests-and-the-selection-rule
Public Function EngineLegal_Point(ByVal k As Long) As Double
    EngineLegal_Point = mPoints(k)
End Function

' The first legal request at or above x; found is False above capacity.
' Rule: M below it; else the least of capacity, the next whole dollar and the next listed point (port rule 13 on ties).
' Source: record:legal-requests-and-the-selection-rule
' Python: risk_engine.funding_direct:next_legal_request
Public Function EngineLegal_Next(ByVal x As Double, ByRef found As Boolean) As Double
    Dim best As Double
    Dim dollar As Double
    Dim index As Long
    RequireDrawLimit x
    found = True
    If x <= mMandatory Then
        EngineLegal_Next = mMandatory
        Exit Function
    End If
    If x > mCapacity Then
        found = False
        EngineLegal_Next = 0
        Exit Function
    End If
    best = mCapacity
    dollar = -Int(-x)
    If dollar <= mCapacity Then best = PyMin(best, dollar)
    index = CountBelow(x)
    If index < mCount Then best = PyMin(best, mPoints(index + 1))
    EngineLegal_Next = best
End Function

' The largest legal request below r; found is False at or below M.
' Rule: the largest of M, the whole dollar below r and the last listed point below r (port rule 13 on ties).
' Source: record:legal-requests-and-the-selection-rule
' Python: risk_engine.funding_direct:legal_below
Public Function EngineLegal_Below(ByVal r As Double, ByRef found As Boolean) As Double
    Dim best As Double
    Dim dollar As Double
    Dim index As Long
    RequireDrawLimit r
    found = True
    If r <= mMandatory Then
        found = False
        EngineLegal_Below = 0
        Exit Function
    End If
    best = mMandatory
    dollar = -Int(-r) - 1
    If dollar > mMandatory Then best = PyMax(best, dollar)
    index = CountBelow(r)
    If index >= 1 Then best = PyMax(best, mPoints(index))
    EngineLegal_Below = best
End Function

' The first legal request strictly above x, Python's next_legal_request(nextafter(x, inf)) with no subnormal formed:
' M when x < M; none when x >= C; else the least of C, the dollar Int(x) + 1 and the first listed point above x.
' Rule: "strictly above" is an exact lookup, never x plus a small number (design 4.5).
' Source: record:exact-cents-in-vba
Public Function EngineLegal_NextAbove(ByVal x As Double, ByRef found As Boolean) As Double
    Dim best As Double
    Dim dollar As Double
    Dim index As Long
    RequireDrawLimit x
    found = True
    If x < mMandatory Then
        EngineLegal_NextAbove = mMandatory
        Exit Function
    End If
    If x >= mCapacity Then
        found = False
        EngineLegal_NextAbove = 0
        Exit Function
    End If
    best = mCapacity
    dollar = Int(x) + 1
    If dollar <= mCapacity Then best = PyMin(best, dollar)
    index = CountAtOrBelow(x)
    If index < mCount Then best = PyMin(best, mPoints(index + 1))
    EngineLegal_NextAbove = best
End Function

' The largest legal request at or below z, Python's legal_below(nextafter(z, inf)) with no subnormal formed:
' none when z < M; else the largest of M, the dollar Int(z) when above M and the last listed point at or below z.
' Rule: "at or below" is an exact lookup, never z plus a small number (design 4.5).
' Source: record:exact-cents-in-vba
Public Function EngineLegal_AtOrBelow(ByVal z As Double, ByRef found As Boolean) As Double
    Dim best As Double
    Dim dollar As Double
    Dim index As Long
    RequireDrawLimit z
    found = True
    If z < mMandatory Then
        found = False
        EngineLegal_AtOrBelow = 0
        Exit Function
    End If
    best = mMandatory
    dollar = Int(z)
    If dollar > mMandatory Then best = PyMax(best, dollar)
    index = CountAtOrBelow(z)
    If index >= 1 Then best = PyMax(best, mPoints(index))
    EngineLegal_AtOrBelow = best
End Function

' The number of listed points at or below x: Python's bisect_left(points, nextafter(x, inf)), the index of the first
' listed point above x.
' Rule: "strictly above" is an exact lookup (design 4.5).
' Source: record:exact-cents-in-vba
Public Function EngineLegal_FirstAbove(ByVal x As Double) As Long
    RequireDrawLimit x
    EngineLegal_FirstAbove = CountAtOrBelow(x)
End Function

' The draws at which the brokerage, the traditional account, each Roth access layer, the Roth account and all
' capacity are used up, ascending (equal draws keep that order), into points(1 To the count returned). Refused
' (LEGAL_REFUSED) as Python refuses: takeover draws that do not ascend from M >= 0 to capacity, a negative layer,
' or layers whose running sum is off the Roth access by more than max(1e-9, 8 ulp(C)). Each layer ends at
' min(C, traditional_high + its running sum), held at capacity. The account names are not returned. Domain: a
' capacity that is not infinite; an infinite one ends with UlpDomain (20723) from EngineMath_Ulp, where Python
' answers (the walk cannot reach it: RefuseLarge refuses a capacity of 2^47 or more first).
' Rule: every exhaustion point is a legal request at its exact amount (design 2.1).
' Source: record:legal-requests-and-the-selection-rule, record:exact-cents-in-vba
' Python: risk_engine.allocation:exhaustion
Public Function EngineLegal_Exhaustion(ByVal mandatory As Double, ByVal brokerLow As Double, _
                                       ByVal brokerHigh As Double, ByVal traditional As Double, _
                                       ByVal traditionalHigh As Double, ByVal capacity As Double, _
                                       ByVal roth As Double, ByRef limits() As Double, ByVal layers As Long, _
                                       ByRef points() As Double) As Long
    Dim through() As Double
    Dim closeness As Double
    Dim point As Double
    Dim total As Long
    Dim k As Long
    Dim j As Long
    Built
    If mClose = 0 Then Fault "the closeness constant is not set."
    If Not (0 <= mandatory And mandatory <= brokerLow And brokerLow <= brokerHigh _
            And brokerHigh <= traditionalHigh And traditionalHigh <= capacity) Then
        Err.Raise LEGAL_REFUSED, "EngineLegal", "The takeover draws must ascend from M of 0 or more to capacity."
    End If
    If capacity < mCloseBranch Then
        closeness = mClose
    Else
        closeness = PyMax(mClose, 8 * EngineMath_Ulp(capacity))
    End If
    If layers < 0 Or layers > LEGAL_LAYER_LIMIT Then Err.Raise LEGAL_REFUSED, "EngineLegal", "Invalid Roth layer count."
    If layers > 0 Then
        If LBound(limits) <> 1 Or UBound(limits) < layers Then Err.Raise LEGAL_REFUSED, "EngineLegal", "Missing Roth layer."
        EngineMath_Accumulate limits, 1, layers, through
        For k = 1 To layers
            If limits(k) < 0 Then Err.Raise LEGAL_REFUSED, "EngineLegal", "A Roth access layer is negative."
        Next k
        If Abs(through(layers) - roth) > closeness Then
            Err.Raise LEGAL_REFUSED, "EngineLegal", "The Roth access layers do not add up to the Roth access."
        End If
    End If
    total = layers + 4
    ReDim points(1 To total)
    points(1) = brokerHigh
    If brokerLow >= traditional Then
        points(2) = brokerLow
    Else
        points(2) = traditionalHigh
    End If
    For k = 1 To layers
        points(2 + k) = PyMin(capacity, traditionalHigh + through(k))
    Next k
    points(total - 1) = capacity
    points(total) = capacity
    For k = 2 To total
        point = points(k)
        j = k - 1
        Do While j >= 1
            If Not (points(j) > point) Then Exit Do
            points(j + 1) = points(j)
            j = j - 1
        Loop
        points(j + 1) = point
    Next k
    EngineLegal_Exhaustion = total
End Function

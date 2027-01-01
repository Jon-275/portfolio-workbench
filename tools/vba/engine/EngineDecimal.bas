Attribute VB_Name = "EngineDecimal"
Option Explicit

' The Missouri owner percent, read as the return reads it. Python: missouri_tax._primary_income_percent:
' each owner amount is taken as the exact value of its shortest decimal text (Python's repr),
' and the percent is floor(100 x owner / (owner + spouse) + 1/2), held to 0 through 100, with
' 0 for a combined amount of zero.
'
' The shortest decimal text is found by free-format digit generation (Steele and White, Burger
' and Dybvig) on exact whole numbers: the digits stop as soon as the decimal reads back to the
' same double under round-half-even, and the last digit is the nearer one, the even one on an
' exact tie, as Python's repr chooses. The whole numbers are held in registers of base 10^7
' limbs kept in Doubles: every limb product and carry stays below 2^53, so all of it is exact.
'
' The register arithmetic stays exact. A register that would outgrow its limbs stops the kernel.
' A separate binary estimate can decide a share only when its error cannot change the integer.

Private Const DECIMAL_FAULT As Long = 20722
Private Const PARITY_DIVISOR As Long = 2
Private Const LIMB_BASE As Double = 10000000
Private Const LIMB_LIMIT As Long = 200
Private Const REGISTERS As Long = 16

Private Const R_R As Long = 1
Private Const R_S As Long = 2
Private Const R_MP As Long = 3
Private Const R_MM As Long = 4
Private Const R_T As Long = 5
Private Const R_OWNER As Long = 6
Private Const R_SPOUSE As Long = 7
Private Const R_C As Long = 8
Private Const R_U As Long = 9
Private Const R_D As Long = 10
Private Const R_W As Long = 11
Private Const R_DIGITS As Long = 12

Private mLimb(1 To 16, 0 To 199) As Double
Private mLength(1 To 16) As Long

' Stop with an internal fault: a whole number outgrew its register.
' Rule: a register that is too small is a fault of the program, so it stops the run.
' Source: record:run-states-and-invariants
Private Sub Fault(ByVal reason As String)
    Err.Raise DECIMAL_FAULT, "EngineDecimal", reason
End Sub

' Two to the power n, for n from 0 to 1100, by doubling: exact.
' Rule: a power is a repeated multiplication, and every power of two here is exact.
' Source: record:vba-port-rules
Private Function Pow2(ByVal n As Long) As Double
    Dim k As Long
    Dim x As Double
    x = 1
    For k = 1 To n
        x = x * 2
    Next k
    Pow2 = x
End Function

' Set a register to zero.
' Rule: the number zero has no limbs, so nothing of the last value is left.
' Source: record:vba-port-rules
Private Sub BZero(ByVal r As Long)
    mLength(r) = 0
End Sub

' Set a register to a whole number from 0 to 2^53.
' Rule: a limb stays below 10^7, so no product of two parts reaches 2^53.
' Source: record:vba-port-rules
Private Sub BWhole(ByVal r As Long, ByVal x As Double)
    Dim q As Double
    Dim rest As Double
    mLength(r) = 0
    Do While x > 0
        q = Int(x / LIMB_BASE)
        rest = x - q * LIMB_BASE
        If rest < 0 Then
            q = q - 1
            rest = rest + LIMB_BASE
        ElseIf rest >= LIMB_BASE Then
            q = q + 1
            rest = rest - LIMB_BASE
        End If
        If mLength(r) >= LIMB_LIMIT Then Fault "A whole number outgrew its register."
        mLimb(r, mLength(r)) = rest
        mLength(r) = mLength(r) + 1
        x = q
    Loop
End Sub

' Copy register a into register r.
' Rule: a comparison works on a copy, because the amount is needed again.
' Source: record:vba-port-rules
Private Sub BCopy(ByVal r As Long, ByVal a As Long)
    Dim k As Long
    For k = 0 To mLength(a) - 1
        mLimb(r, k) = mLimb(a, k)
    Next k
    mLength(r) = mLength(a)
End Sub

' Multiply a register in place by a whole number from 0 to 2^20.
' Rule: a limb times a factor, with its carry, stays below 2^53, so it is exact.
' Source: record:vba-port-rules
Private Sub BMulSmall(ByVal r As Long, ByVal factor As Double)
    Dim k As Long
    Dim carry As Double
    Dim t As Double
    Dim q As Double
    If factor = 0 Then
        mLength(r) = 0
        Exit Sub
    End If
    carry = 0
    For k = 0 To mLength(r) - 1
        t = mLimb(r, k) * factor + carry
        q = Int(t / LIMB_BASE)
        mLimb(r, k) = t - q * LIMB_BASE
        If mLimb(r, k) < 0 Then
            q = q - 1
            mLimb(r, k) = mLimb(r, k) + LIMB_BASE
        ElseIf mLimb(r, k) >= LIMB_BASE Then
            q = q + 1
            mLimb(r, k) = mLimb(r, k) - LIMB_BASE
        End If
        carry = q
    Next k
    Do While carry > 0
        If mLength(r) >= LIMB_LIMIT Then Fault "A whole number outgrew its register."
        q = Int(carry / LIMB_BASE)
        mLimb(r, mLength(r)) = carry - q * LIMB_BASE
        mLength(r) = mLength(r) + 1
        carry = q
    Loop
End Sub

' Multiply a register in place by two to the power n.
' Rule: a power is a repeated multiplication, in steps small enough to stay exact.
' Source: record:vba-port-rules
Private Sub BMulPow2(ByVal r As Long, ByVal n As Long)
    Do While n >= 20
        BMulSmall r, 1048576
        n = n - 20
    Loop
    If n > 0 Then BMulSmall r, Pow2(n)
End Sub

' Multiply a register in place by ten to the power n.
' Rule: a power is a repeated multiplication, in steps small enough to stay exact.
' Source: record:vba-port-rules
Private Sub BMulPow10(ByVal r As Long, ByVal n As Long)
    Do While n >= 6
        BMulSmall r, 1000000
        n = n - 6
    Loop
    Do While n > 0
        BMulSmall r, 10
        n = n - 1
    Loop
End Sub

' Add register b to register r in place.
' Rule: the carry moves whole limbs, so the sum is exact.
' Source: record:vba-port-rules
Private Sub BAddTo(ByVal r As Long, ByVal b As Long)
    Dim k As Long
    Dim carry As Double
    Dim t As Double
    Dim size As Long
    size = mLength(r)
    If mLength(b) > size Then size = mLength(b)
    For k = mLength(r) To size - 1
        mLimb(r, k) = 0
    Next k
    carry = 0
    For k = 0 To size - 1
        t = mLimb(r, k) + carry
        If k < mLength(b) Then t = t + mLimb(b, k)
        If t >= LIMB_BASE Then
            mLimb(r, k) = t - LIMB_BASE
            carry = 1
        Else
            mLimb(r, k) = t
            carry = 0
        End If
    Next k
    mLength(r) = size
    If carry > 0 Then
        If size >= LIMB_LIMIT Then Fault "A whole number outgrew its register."
        mLimb(r, size) = carry
        mLength(r) = size + 1
    End If
End Sub

' Subtract register b from register r in place; r is at least b.
' Rule: the borrow moves whole limbs, so the difference is exact.
' Source: record:vba-port-rules
Private Sub BSubFrom(ByVal r As Long, ByVal b As Long)
    Dim k As Long
    Dim borrow As Double
    Dim t As Double
    borrow = 0
    For k = 0 To mLength(r) - 1
        t = mLimb(r, k) - borrow
        If k < mLength(b) Then t = t - mLimb(b, k)
        If t < 0 Then
            mLimb(r, k) = t + LIMB_BASE
            borrow = 1
        Else
            mLimb(r, k) = t
            borrow = 0
        End If
    Next k
    If borrow <> 0 Then Fault "A subtraction of whole numbers went below zero."
    Do While mLength(r) > 0
        If mLimb(r, mLength(r) - 1) <> 0 Then Exit Do
        mLength(r) = mLength(r) - 1
    Loop
End Sub

' Compare two registers: -1, 0 or 1.
' Rule: two amounts are compared exactly, never through a rounded Double.
' Source: record:s3-one-state-form
Private Function BCmp(ByVal a As Long, ByVal b As Long) As Long
    Dim k As Long
    Dim la As Long
    Dim lb As Long
    la = mLength(a)
    Do While la > 0
        If mLimb(a, la - 1) <> 0 Then Exit Do
        la = la - 1
    Loop
    lb = mLength(b)
    Do While lb > 0
        If mLimb(b, lb - 1) <> 0 Then Exit Do
        lb = lb - 1
    Loop
    If la <> lb Then
        If la > lb Then BCmp = 1 Else BCmp = -1
        Exit Function
    End If
    For k = la - 1 To 0 Step -1
        If mLimb(a, k) <> mLimb(b, k) Then
            If mLimb(a, k) > mLimb(b, k) Then BCmp = 1 Else BCmp = -1
            Exit Function
        End If
    Next k
    BCmp = 0
End Function

' Whether a register is zero.
' Rule: a zero amount is known exactly, never by closeness.
' Source: record:s3-one-state-form
Private Function BIsZero(ByVal r As Long) As Boolean
    Dim k As Long
    For k = 0 To mLength(r) - 1
        If mLimb(r, k) <> 0 Then Exit Function
    Next k
    BIsZero = True
End Function

' Whether R + M+ reaches S, inclusively when the boundary reads back (an even mantissa).
' Rule: the shortest decimal is the first one that still reads back as the same number.
' Source: record:s3-one-state-form
Private Function HighReached(ByVal inclusive As Boolean) As Boolean
    Dim c As Long
    BCopy R_T, R_R
    BAddTo R_T, R_MP
    c = BCmp(R_T, R_S)
    HighReached = (c > 0 Or (inclusive And c = 0))
End Function

' The shortest decimal that reads back to x > 0, as its digits (into register target) and the
' power of ten of its last digit. In Python: repr(x).
' Rule: the kernel makes no text, so it finds the digits of the shortest decimal by exact arithmetic.
' Source: record:vba-port-rules, record:s3-one-state-form
Private Function Shortest(ByVal x As Double, ByVal target As Long) As Long
    Dim m As Double
    Dim e As Long
    Dim two52 As Double
    Dim even As Boolean
    Dim k As Long
    Dim n As Long
    Dim digit As Double
    Dim low As Boolean
    Dim high As Boolean
    Dim c As Long
    two52 = Pow2(52)
    m = x
    e = 0
    Do While m < two52
        m = m * 2
        e = e - 1
    Loop
    Do While m >= two52 * 2
        m = m / 2
        e = e + 1
    Loop
    Do While e < -1074
        m = m / 2
        e = e + 1
    Loop
    even = (Int(m / 2) * 2 = m)
    If e >= 0 Then
        If m <> two52 Then
            BWhole R_R, m
            BMulPow2 R_R, e + 1
            BWhole R_S, 2
            BWhole R_MP, 1
            BMulPow2 R_MP, e
            BCopy R_MM, R_MP
        Else
            BWhole R_R, m
            BMulPow2 R_R, e + 2
            BWhole R_S, 4
            BWhole R_MP, 1
            BMulPow2 R_MP, e + 1
            BWhole R_MM, 1
            BMulPow2 R_MM, e
        End If
    ElseIf e = -1074 Or m <> two52 Then
        BWhole R_R, m
        BMulPow2 R_R, 1
        BWhole R_S, 1
        BMulPow2 R_S, 1 - e
        BWhole R_MP, 1
        BWhole R_MM, 1
    Else
        BWhole R_R, m
        BMulPow2 R_R, 2
        BWhole R_S, 1
        BMulPow2 R_S, 2 - e
        BWhole R_MP, 2
        BWhole R_MM, 1
    End If
    k = 0
    Do While HighReached(even)
        BMulSmall R_S, 10
        k = k + 1
    Loop
    Do
        BCopy R_T, R_R
        BAddTo R_T, R_MP
        BMulSmall R_T, 10
        c = BCmp(R_T, R_S)
        If c > 0 Or (even And c = 0) Then Exit Do
        BMulSmall R_R, 10
        BMulSmall R_MP, 10
        BMulSmall R_MM, 10
        k = k - 1
    Loop
    BZero target
    n = 0
    Do
        BMulSmall R_R, 10
        BMulSmall R_MP, 10
        BMulSmall R_MM, 10
        digit = 0
        Do While BCmp(R_R, R_S) >= 0
            BSubFrom R_R, R_S
            digit = digit + 1
        Loop
        n = n + 1
        c = BCmp(R_R, R_MM)
        low = (c < 0 Or (even And c = 0))
        high = HighReached(even)
        If low And high Then
            BCopy R_T, R_R
            BMulSmall R_T, 2
            c = BCmp(R_T, R_S)
            If c > 0 Or (c = 0 And Int(digit / 2) * 2 <> digit) Then digit = digit + 1
        ElseIf high Then
            digit = digit + 1
        End If
        BMulSmall target, 10
        BWhole R_W, digit
        BAddTo target, R_W
        If low Or high Then Exit Do
        If n > 40 Then Fault "The shortest decimal ran past forty digits."
    Loop
    Shortest = k - n
End Function

' The shortest decimal of x > 0, as Python's repr gives it: its digits as one whole number, held in
' base 10^7 limbs that EngineDecimal_DigitLimb reads (their count goes to limbs), and the power of
' ten of the last digit, returned. In Python: repr(x).
' Rule: the Missouri share reads an amount as its shortest decimal text does.
' Source: record:s3-one-state-form
Public Function EngineDecimal_Shortest(ByVal x As Double, ByRef limbs As Long) As Long
    EngineDecimal_Shortest = Shortest(x, R_DIGITS)
    limbs = mLength(R_DIGITS)
End Function

' Limb k of the digits the last EngineDecimal_Shortest found, the lowest first (k from 0): a whole
' number below 10^7.
' Rule: the digits leave this module as whole numbers, never as text.
' Source: record:vba-port-rules
Public Function EngineDecimal_DigitLimb(ByVal k As Long) As Double
    EngineDecimal_DigitLimb = mLimb(R_DIGITS, k)
End Function

' Read an amount as the exact value of its shortest decimal: digits into register target, the
' power of ten returned, and the sign (-1, 0 or 1) in sign.
' Rule: the Missouri share reads an amount as its shortest decimal text does.
' Source: record:s3-one-state-form
Private Function ReadAmount(ByVal x As Double, ByVal target As Long, ByRef sign As Long) As Long
    If x = 0 Then
        BZero target
        sign = 0
        ReadAmount = 0
        Exit Function
    End If
    If x > 0 Then
        sign = 1
        ReadAmount = Shortest(x, target)
    Else
        sign = -1
        ReadAmount = Shortest(-x, target)
    End If
End Function

' Add two signed whole numbers: (a, sa) + (b, sb) into register r; return the sign of the sum.
' Rule: the owners' amounts can have either sign, and their sum is exact.
' Source: record:s3-one-state-form
Private Function SignedAdd(ByVal r As Long, ByVal a As Long, ByVal sa As Long, ByVal b As Long, ByVal sb As Long) As Long
    Dim c As Long
    If sa = 0 Then
        BCopy r, b
        SignedAdd = sb
        Exit Function
    End If
    If sb = 0 Then
        BCopy r, a
        SignedAdd = sa
        Exit Function
    End If
    If sa = sb Then
        BCopy r, a
        BAddTo r, b
        SignedAdd = sa
        Exit Function
    End If
    c = BCmp(a, b)
    If c = 0 Then
        BZero r
        SignedAdd = 0
    ElseIf c > 0 Then
        BCopy r, a
        BSubFrom r, b
        SignedAdd = sa
    Else
        BCopy r, b
        BSubFrom r, a
        SignedAdd = sb
    End If
End Function

' Whether k times register d exceeds register n.
' Rule: the percent is found by an exact comparison, so a half percent is never missed.
' Source: record:s3-one-state-form
Private Function TimesAbove(ByVal k As Long, ByVal d As Long, ByVal n As Long) As Boolean
    BCopy R_W, d
    BMulSmall R_W, CDbl(k)
    TimesAbove = (BCmp(R_W, n) > 0)
End Function

' The whole part of x and the digits after the point of its shortest decimal, seven to a group; 8 <= x < 2^53.
' The digit rule is that of Shortest. The rest, the unit and the half gap stay whole numbers below 2^53: x of 8 or more
' has at most 49 bits after the point, and halving the unit while the rest is multiplied by 5 multiplies by 10.
' Rule: the digits stop as soon as the decimal reads back to x; the last one is the nearer, the even one on a tie.
' Source: record:s3-one-state-form
Private Function ShortDigits(ByVal x As Double, ByRef groups() As Double) As Double
    Dim whole As Double
    Dim rest As Double
    Dim unit As Double
    Dim gap As Double
    Dim place As Double
    Dim digit As Double
    Dim m As Double
    Dim even As Boolean
    Dim low As Boolean
    Dim high As Boolean
    Dim g As Long
    Dim two52 As Double
    whole = Int(x)
    ShortDigits = whole
    If x = whole Then Exit Function
    two52 = 67108864
    two52 = two52 * two52
    m = x
    unit = 2
    Do While m < two52
        m = m * 2
        unit = unit * 2
    Loop
    even = (Int(m / 2) * 2 = m)
    rest = (x - whole) * unit
    gap = 1
    For g = 1 To 3
        place = LIMB_BASE
        Do While place > 1
            place = place / 10
            rest = rest * 5
            gap = gap * 5
            unit = unit / 2
            digit = Int(rest / unit)
            rest = rest - digit * unit
            low = (rest < gap Or (even And rest = gap))
            high = (rest + gap > unit Or (even And rest + gap = unit))
            If low And high Then
                If rest * 2 > unit Or (rest * 2 = unit And Int(digit / 2) * 2 <> digit) Then digit = digit + 1
            ElseIf high Then
                digit = digit + 1
            End If
            groups(g) = groups(g) + digit * place
            If low Or high Then Exit Function
        Loop
    Next g
    Fault "The shortest decimal ran past its digits."
End Function

' Whether the owner's share is at least p and a half percent, exactly, for amounts of 8 to 10^9 near that share.
' Rule: share >= (2p + 1) / 200 is (199 - 2p) x owner >= (2p + 1) x spouse; each group of digits is compared as a whole
' number and its carry goes to the group before it, so the sign of the whole part decides.
' Source: record:s3-one-state-form
Private Function AtLeastHalf(ByVal owner As Double, ByVal spouse As Double, ByVal p As Double) As Boolean
    Dim ownerDigits(1 To 3) As Double
    Dim spouseDigits(1 To 3) As Double
    Dim difference As Double
    Dim carry As Double
    Dim g As Long
    difference = (199 - 2 * p) * ShortDigits(owner, ownerDigits) - (2 * p + 1) * ShortDigits(spouse, spouseDigits)
    For g = 3 To 1 Step -1
        carry = Int(((199 - 2 * p) * ownerDigits(g) - (2 * p + 1) * spouseDigits(g) + carry) / LIMB_BASE)
    Next g
    AtLeastHalf = (difference + carry >= 0)
End Function

' The primary owner's whole percent of a joint Missouri return.
' Rule: the owner share is a whole percent, a half up, read from the shortest decimals.
' Source: record:s3-one-state-form
' Python: risk_engine.missouri_tax:_primary_income_percent
Public Function EngineDecimal_OwnerPercent(ByVal owner As Double, ByVal spouse As Double) As Long
    Dim ownerSign As Long
    Dim spouseSign As Long
    Dim ownerPower As Long
    Dim spousePower As Long
    Dim common As Long
    Dim combinedSign As Long
    Dim sumSign As Long
    Dim estimate As Double
    Dim quarterOwner As Double
    Dim quarterSum As Double
    Dim ratio As Double
    Dim p As Long
    Dim boundUnit As Double
    Dim boundLow As Double
    Dim boundHigh As Double
    Dim boundGuard As Double
    Dim boundRest As Double
    ' Nonnegative normal amounts or zero, with no cancellation. Even after shortest-decimal
    ' conversion the error in percentage points is below 7E-14 (see engine-architecture.md).
    ' Keep a 2E-9 margin to the nearer half. Else read both original amounts exactly below.
    boundUnit = 1
    boundLow = boundUnit / 1000000
    boundHigh = boundUnit * 1000000000
    boundHigh = boundHigh * 1000000
    boundGuard = boundUnit / 500000000
    ' An amount below a billionth of the other one, of either sign, moves the share by less than 2E-7 points from 100
    ' or from 0, so the whole percent is that one (a return whose other owner holds only a rounding remainder).
    boundRest = boundUnit / 1000000000
    If owner >= boundUnit And owner <= boundHigh And Abs(spouse) < owner * boundRest Then
        EngineDecimal_OwnerPercent = 100
        Exit Function
    End If
    If spouse >= boundUnit And spouse <= boundHigh And Abs(owner) < spouse * boundRest Then Exit Function
    If owner = 0 Or (owner >= boundLow And owner <= boundHigh) Then
        If spouse = 0 Or (spouse >= boundLow And spouse <= boundHigh) Then
            If owner + spouse > 0 Then
                ratio = (100 * owner) / (owner + spouse)
                p = CLng(Int(ratio + 0.5))
                If p >= 0 And p <= 100 Then
                    If Abs(ratio - CDbl(p)) < 0.5 - boundGuard Then
                        EngineDecimal_OwnerPercent = p
                        Exit Function
                    End If
                    If owner >= 8 And spouse >= 8 And owner <= boundUnit * 1000000000 And spouse <= boundUnit * 1000000000 Then
                        p = CLng(Int(ratio))
                        If AtLeastHalf(owner, spouse, CDbl(p)) Then p = p + 1
                        EngineDecimal_OwnerPercent = p
                        Exit Function
                    End If
                End If
            End If
        End If
    End If
    ' Amounts of opposite signs: the share is above 100 when the owner's is the larger one, else at or below 0. Shortest decimals
    ' keep the order of their doubles. Two zeros give 0.
    If (owner > 0 And spouse < 0) Or (owner < 0 And spouse > 0) Or (owner = 0 And spouse = 0) Then
        If Abs(owner) > Abs(spouse) Then EngineDecimal_OwnerPercent = 100
        Exit Function
    End If
    ownerPower = ReadAmount(owner, R_OWNER, ownerSign)
    spousePower = ReadAmount(spouse, R_SPOUSE, spouseSign)
    If ownerSign = 0 Then ownerPower = spousePower
    If spouseSign = 0 Then spousePower = ownerPower
    common = ownerPower
    If spousePower < common Then common = spousePower
    BMulPow10 R_OWNER, ownerPower - common
    BMulPow10 R_SPOUSE, spousePower - common
    combinedSign = SignedAdd(R_C, R_OWNER, ownerSign, R_SPOUSE, spouseSign)
    If combinedSign = 0 Then
        EngineDecimal_OwnerPercent = 0
        Exit Function
    End If
    ' percent = floor(N / D) with N = sign(C) x (200 O + C) and D = 2 |C|.
    BCopy R_T, R_OWNER
    BMulSmall R_T, 200
    sumSign = SignedAdd(R_U, R_T, ownerSign, R_C, combinedSign)
    If sumSign <> 0 And sumSign <> combinedSign Then
        EngineDecimal_OwnerPercent = 0
        Exit Function
    End If
    BCopy R_D, R_C
    BMulSmall R_D, 2
    If Not TimesAbove(100, R_D, R_U) Then
        EngineDecimal_OwnerPercent = 100
        Exit Function
    End If
    ' A first guess from the doubles, scaled down so no sum overflows; the exact steps below decide.
    estimate = 0
    quarterOwner = owner / 4
    quarterSum = quarterOwner + spouse / 4
    If quarterSum <> 0 Then
        ratio = quarterOwner / quarterSum
        If ratio > 1 Then
            estimate = 99
        ElseIf ratio > 0 Then
            estimate = Int(100 * ratio + 0.5)
        End If
    End If
    If estimate > 99 Then estimate = 99
    p = CLng(estimate)
    Do While p > 0 And TimesAbove(p, R_D, R_U)
        p = p - 1
    Loop
    Do While p < 99 And Not TimesAbove(p + 1, R_D, R_U)
        p = p + 1
    Loop
    EngineDecimal_OwnerPercent = p
End Function

' The first 15 digits of an amount, and the power of ten of the last one.
' Rule: produce 15 decimal digits of a nonnegative binary amount, with exact half-even rounding.
' Source: record:vba-port-rules
' Python: risk_engine.conversion:excel_round
Public Function EngineDecimal_Digits15(ByVal x As Double, ByRef exponent As Long) As Double
    Dim significandLimit As Double
    Dim shifts As Long
    Dim digit As Long
    Dim digits As Double
    Dim k As Long
    Dim relation As Long
    If Not (x >= 0 And x <= 1000000000000#) Then Fault "Amount outside the comparison range."
    exponent = 0
    If x = 0 Then Exit Function
    ' Doubling to a whole significand gives the exact ratio x = R/S, including tiny amounts.
    significandLimit = Pow2(52)
    Do While x < significandLimit
        x = x * 2
        shifts = shifts + 1
    Loop
    BWhole R_R, x
    BWhole R_S, 1
    BMulPow2 R_S, shifts
    Do While BCmp(R_R, R_S) < 0
        BMulSmall R_R, 10
        exponent = exponent - 1
    Loop
    Do
        BCopy R_T, R_S
        BMulSmall R_T, 10
        If BCmp(R_R, R_T) < 0 Then Exit Do
        BCopy R_S, R_T
        exponent = exponent + 1
    Loop
    For k = 1 To 15
        digit = 0
        Do While BCmp(R_R, R_S) >= 0
            BSubFrom R_R, R_S
            digit = digit + 1
        Loop
        digits = digits * 10 + digit
        If k < 15 Then BMulSmall R_R, 10
    Next k
    BMulSmall R_R, 2
    relation = BCmp(R_R, R_S)
    If relation > 0 Or (relation = 0 And digit Mod PARITY_DIVISOR = 1) Then digits = digits + 1
    exponent = exponent - 14
    If digits = 100000000000000# * 10 Then
        digits = 100000000000000#
        exponent = exponent + 1
    End If
    EngineDecimal_Digits15 = digits
End Function

' Round an amount to the cent from its first 15 digits.
' Rule: apply half-up or truncation to the rounded decimal, retaining the sign of a zero input.
' Source: record:vba-port-rules
' Python: risk_engine.conversion:excel_round
Public Function EngineDecimal_Cents15(ByVal x As Double, ByVal down As Boolean) As Double
    Dim exponent As Long
    Dim digits As Double
    Dim centUnit As Double
    Dim cents As Double
    If x = 0 Then
        EngineDecimal_Cents15 = x
        Exit Function
    End If
    digits = EngineDecimal_Digits15(x, exponent)
    If exponent < -17 Then Exit Function
    centUnit = 1
    Do While exponent < -2
        centUnit = centUnit * 10
        exponent = exponent + 1
    Loop
    ' digits < 2^50, so the division cannot round a fractional quotient up to an integer.
    cents = Int(digits / centUnit)
    If Not down And (digits - cents * centUnit) * 2 >= centUnit Then cents = cents + 1
    EngineDecimal_Cents15 = cents
End Function

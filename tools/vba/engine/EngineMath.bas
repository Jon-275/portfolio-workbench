Attribute VB_Name = "EngineMath"
Option Explicit

' Exact arithmetic primitives of the funding walk (unit K-5): the unit in the last place,
' CPython 3.12's compensated float sum and the plain running sum of itertools.accumulate; and of the
' market paths (unit K-7a, named edit): CPython 3.12's math.fsum.
' No sheet, no file, no text: a kernel module. Every constant is a whole number or a power
' of two built by exact doubling or halving (port rules 10 and 11).

' A value outside a procedure's domain: an internal fault, never a refusal of a request.
Private Const MATH_FAULT As Long = 20723
' The places of a double's significand after its leading bit: ulp(x) = 2^(e - 52).
Private Const SIGNIFICAND_BITS As Long = 52
' The largest exponent of a finite double.
Private Const TOP_EXPONENT As Long = 1023

' Stop with an internal fault that names the rule broken.
' Rule: a value outside a procedure's domain ends the run with a named fault, never a wrong answer.
' Source: record:vba-port-rules
Private Sub Fault(ByVal reason As String)
    Err.Raise MATH_FAULT, "EngineMath", reason
End Sub

' 2^-52, by 52 exact halvings (port rule 11 forbids its 16-digit literal).
' Rule: a constant that is not a short whole number is built from whole numbers by exact steps.
' Source: record:vba-port-rules
Private Function UnitRoundoff() As Double
    Dim unit As Double
    Dim k As Long
    unit = 1
    For k = 1 To SIGNIFICAND_BITS
        unit = unit * 0.5
    Next k
    UnitRoundoff = unit
End Function

' The largest finite double, (2 - 2^-52) * 2^1023, by exact doubling.
' Rule: a constant that is not a short whole number is built from whole numbers by exact steps.
' Source: record:vba-port-rules
Public Function EngineMath_LargestDouble() As Double
    Dim top As Double
    Dim k As Long
    top = 1
    For k = 1 To TOP_EXPONENT
        top = top * 2
    Next k
    EngineMath_LargestDouble = top * (2 - UnitRoundoff())
End Function

' Rule: a posting with a nonfinite balance may never advance a path.
' Source: record:the-year-opening-in-vba
Public Function EngineMath_Finite(ByVal value As Double) As Boolean
    EngineMath_Finite = (Abs(value) <= EngineMath_LargestDouble())
End Function

' The unit in the last place of x, for every finite x of at least 1: 2^(e - 52) when 2^e <= x < 2^(e+1),
' as Python's math.ulp. The power is found by doubling from 1 and testing p <= x / 2 before each
' doubling, so p never passes 2^1023 and no overflow can arise. Below 1, NaN or infinity: UlpDomain.
' Rule: the reprice threshold and the knot closeness scale with 8 ulp of the year (design 4.8).
' Source: record:search-tolerances, record:vba-port-rules
Public Function EngineMath_Ulp(ByVal x As Double) As Double
    Dim p As Double
    If Not (x >= 1) Then Fault "UlpDomain: Ulp needs a number of at least 1."
    If x > EngineMath_LargestDouble() Then Fault "UlpDomain: Ulp needs a finite number."
    p = 1
    Do While p <= x * 0.5
        p = p * 2
    Loop
    EngineMath_Ulp = p * UnitRoundoff()
End Function

' The sum of values(first) to values(last) as CPython 3.12's sum() adds a list of floats: Neumaier's
' compensated sum from 0.0, the compensation added at the end when not zero; an empty range sums to 0.
' Limits: the terms are floats (CPython adds a whole-number int term without compensation) and the sum
' does not overflow (CPython keeps inf where this gives NaN); plan money inputs are capped at $1e12.
' Rule: Python's sum() of floats is a compensated sum; the port writes the same one (port rule 13).
' Source: record:vba-port-rules
Public Function EngineMath_Sum(ByRef values() As Double, ByVal first As Long, ByVal last As Long) As Double
    Dim total As Double
    Dim carried As Double
    Dim t As Double
    Dim x As Double
    Dim k As Long
    total = 0
    carried = 0
    For k = first To last
        x = values(k)
        t = total + x
        If Abs(total) >= Abs(x) Then
            carried = carried + ((total - t) + x)
        Else
            carried = carried + ((x - t) + total)
        End If
        total = t
    Next k
    If carried <> 0 Then total = total + carried
    EngineMath_Sum = total
End Function

' The running sums of values(first) to values(last) into totals(first To last), as itertools.accumulate:
' the first total is the first term itself (so -0.0 stays -0.0), each next one the plain sum of the
' total before it and the term. An empty range leaves totals unchanged.
' Rule: Python's accumulate adds left to right with no compensation; the port does the same (port rule 13).
' Source: record:vba-port-rules
Public Sub EngineMath_Accumulate(ByRef values() As Double, ByVal first As Long, ByVal last As Long, _
                                 ByRef totals() As Double)
    Dim k As Long
    If last < first Then Exit Sub
    ReDim totals(first To last)
    totals(first) = values(first)
    For k = first + 1 To last
        totals(k) = totals(k - 1) + values(k)
    Next k
End Sub

' The sum of values(first) to values(last) as CPython 3.12's math.fsum: Shewchuk's exact partials, each
' term added through every partial with Fast2Sum on the larger magnitude, nonzero low parts kept and a
' nonzero high part appended; then the partials summed from the top until a sum is inexact, and the final
' round-half-even correction when the next partial has the low part's sign. An empty range, and a range of
' zeros only (signed zeros included), sums to 0, as CPython 3.12 gives fsum([-0.0]) == 0.0.
' Limit (named): an intermediate sum past the largest double. CPython raises OverflowError ("intermediate
' overflow in fsum") where the host raises its overflow error; both stop and no value is kept. The terms
' are finite (the host has no infinity or NaN). The final correction near the largest double is formed at
' half scale, so it never overflows where CPython's does not refuse.
' Rule: math.fsum is the correctly rounded sum; the port writes CPython's algorithm, not a plain sum (M17).
' Source: record:vba-port-rules
' Python: math:fsum
Public Function EngineMath_FSum(ByRef values() As Double, ByVal first As Long, ByVal last As Long) As Double
    Dim partials() As Double
    Dim n As Long
    Dim i As Long
    Dim j As Long
    Dim k As Long
    Dim x As Double
    Dim y As Double
    Dim t As Double
    Dim hi As Double
    Dim lo As Double
    Dim yr As Double
    Dim halfTop As Double
    EngineMath_FSum = 0
    If last < first Then Exit Function
    ReDim partials(0 To last - first + 1)
    n = 0
    For k = first To last
        x = values(k)
        i = 0
        For j = 0 To n - 1
            y = partials(j)
            If Abs(x) < Abs(y) Then
                t = x
                x = y
                y = t
            End If
            hi = x + y
            yr = hi - x
            lo = y - yr
            If lo <> 0 Then
                partials(i) = lo
                i = i + 1
            End If
            x = hi
        Next j
        n = i
        If x <> 0 Then
            partials(n) = x
            n = n + 1
        End If
    Next k
    hi = 0
    lo = 0
    If n > 0 Then
        n = n - 1
        hi = partials(n)
        Do While n > 0
            x = hi
            n = n - 1
            y = partials(n)
            hi = x + y
            yr = hi - x
            lo = y - yr
            If lo <> 0 Then Exit Do
        Loop
        If n > 0 Then
            If (lo < 0 And partials(n - 1) < 0) Or (lo > 0 And partials(n - 1) > 0) Then
                y = lo * 2
                halfTop = EngineMath_LargestDouble() * 0.5
                If Abs(hi) <= halfTop Then
                    x = hi + y
                    yr = x - hi
                    If y = yr Then hi = x
                Else
                    ' At half scale (exact: hi and y are far from the subnormals): CPython's x is infinite when
                    ' the half sum reaches 2^1023, and then y <> yr keeps hi.
                    x = hi * 0.5 + y * 0.5
                    If Abs(x) <= halfTop Then
                        x = x * 2
                        yr = x - hi
                        If y = yr Then hi = x
                    End If
                End If
            End If
        End If
    End If
    EngineMath_FSum = hi
End Function

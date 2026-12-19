Attribute VB_Name = "EngineWalk"
Option Explicit

' The funding walk of one pass over a pooled year (unit K-5b, design K-5 sections 2 and 3), a port of
' funding_direct._Pass. Part 1 (K-5b1): the year's scale, the reprice threshold and the walk's own constants, each
' equal to Python's by hex. The walk itself comes with part 2 (K-5b2). No sheet, no file, no text.

' The step budget: local quotes a pass may take (funding_direct.STEP_BUDGET).
Private Const STEP_BUDGET As Long = 600
' The threshold's units in the last place of the year's scale (funding_direct.REPRICE_ULPS).
Private Const REPRICE_ULPS As Double = 8
' The scale from which 8 ulp of it passes 1e-6: 2^30 (design 4.8), a whole literal.
Private Const THRESHOLD_BRANCH As Double = 1073741824
' The module's own fault (WalkDomain): a request outside what EngineWalk numbers.
Private Const WALK_FAULT As Long = 20728

' Stop with the module's fault, never an answer.
Private Sub WalkFault(ByVal reason As String)
    Err.Raise WALK_FAULT, "EngineWalk", "WalkDomain: " & reason
End Sub

' The year's scale: the largest of capacity, cash income and required spending (the first kept on a tie).
' Rule: the reprice threshold scales with the year (design 4.8, port rule 13).
' Source: record:search-tolerances
' Python: funding_direct.year_scale.
Public Function EngineWalk_YearScale(ByVal capacity As Double, ByVal cashIncome As Double, _
                                     ByVal requiredSpending As Double) As Double
    EngineWalk_YearScale = PyMax(PyMax(capacity, Abs(cashIncome)), Abs(requiredSpending))
End Function

' The missed-knot threshold of a year: REPRICE below a scale of size 2^30, else the larger of REPRICE and 8 ulp of
' the scale's size (Python's ulp of a negative number is the ulp of its size), for every finite scale.
' Rule: below 2^30, 8 ulp of the scale is at most 2^-20 < 1e-6, so REPRICE governs (design 4.8).
' Source: record:search-tolerances
' Python: funding_direct.reprice_threshold.
Public Function EngineWalk_RepriceThreshold(ByVal scale As Double, ByVal reprice As Double) As Double
    Dim size As Double
    size = Abs(scale)
    If size < THRESHOLD_BRANCH Then
        EngineWalk_RepriceThreshold = reprice
    Else
        EngineWalk_RepriceThreshold = PyMax(reprice, REPRICE_ULPS * EngineMath_Ulp(size))
    End If
End Function

' One constant of the walk, for the start-of-run check by hex: 1 the threshold branch 2^30, 2 REPRICE_ULPS, 3 the
' step budget; any other number is the module's fault.
' Rule: every constant of the walk is checked against Python's by hex before it is used.
' Source: record:the-walk-in-vba
Public Function EngineWalk_Constant(ByVal which As Long) As Double
    If which = 1 Then
        EngineWalk_Constant = THRESHOLD_BRANCH
    ElseIf which = 2 Then
        EngineWalk_Constant = REPRICE_ULPS
    ElseIf which = 3 Then
        EngineWalk_Constant = CDbl(STEP_BUDGET)
    Else
        WalkFault "no such constant."
    End If
End Function

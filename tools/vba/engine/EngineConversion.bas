Attribute VB_Name = "EngineConversion"
Option Explicit

' A comparison is a value, never a pending transaction. Rows 1..51 are the grid, 53 is
' custom, 54 holds selection and display data, 55 the three six-value summary columns.
' Each populated slot has its own presence bit. No worksheet text enters the engine.
Public Const CV_YEAR As Long = 1
Public Const CV_AGE As Long = 2
Public Const CV_WORKING As Long = 3
Public Const CV_SEPP As Long = 4
Public Const CV_GROSS As Long = 5
Public Const CV_PAID As Long = 6
Public Const CV_CONVERTED As Long = 7
Public Const CV_TAX As Long = 8
Public Const CV_CREDIT As Long = 9
Public Const CV_MARGIN As Long = 10
Public Const CV_DRAW As Long = 11
Public Const CV_PASSES As Long = 14
Public Const CV_ACTIVE_TOTAL As Long = 18
Public Const CV_NOT_SELECTED As Long = 1
Public Const CV_REFUSED As Long = 2
Public Const CV_ABOVE_CAP As Long = 3
Public Const CV_ADMITTED As Long = 4
Public Const CV_FUNDED As Long = 1
Public Const CV_SHORTFALL As Long = 2
Public Const CV_REDUCED As Long = 3
Public Const CV_REVIEW As Long = 4
Private Const CV_CAP As Double = 1000000000000#
Private Const CV_CUSTOM As Long = 53
Private Const CV_SETUP As Long = 54
Private Const CV_SUMMARY As Long = 55

' The plan year that the entered age asks for, or 0.
' Rule: a numeric zero selects the first retirement year. A truth value, text or blank never does.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.conversion:opening_of
Private Function SelectPeriod(ByVal kind As Long, ByVal age As Double) As Long
    Dim first As Double
    Dim startAge As Double
    If kind <> ENGINE_CELL_NUMBER Then Exit Function
    startAge = EnginePlan_Number(8)
    first = PyMax(startAge + 1, EnginePlan_Number(10))
    If age = 0 Then age = first
    If Not (age >= first And age <= EnginePlan_Number(53) And age <= 125) Then Exit Function
    If EnginePlan_Whole(age) = age Then SelectPeriod = EnginePlan_Count(age - startAge)
End Function

' Say whether an entered amount is admitted, refused or above the cap.
' Rule: reject nonnumbers and negative values before the separate money cap.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.conversion:_amount
Private Function AmountCode(ByVal kind As Long, ByVal amount As Double) As Long
    AmountCode = CV_REFUSED
    If kind <> ENGINE_CELL_NUMBER Or Not EngineMath_Finite(amount) Then Exit Function
    If amount < 0 Then Exit Function
    AmountCode = CV_ABOVE_CAP
    If amount <= CV_CAP Then AmountCode = CV_ADMITTED
End Function

' The largest conversion that the year could make.
' Rule: SEPP prevents conversion. Only account order two constrains the bound by remaining headroom.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.conversion:upper_bound
Private Function UpperBound(ByRef question() As Double, ByRef active() As Double) As Double
    Dim amount As Double
    Dim ceiling As Double
    If active(CV_SEPP) > 0 Then Exit Function
    amount = question(QF_OPENING_TRADITIONAL)
    ceiling = amount
    If question(QF_ORDER) = 2 Then ceiling = question(QF_HEADROOM)
    UpperBound = PyMax(0, PyMin(amount - question(QF_MANDATORY), ceiling))
End Function

' The conversion amounts that the comparison tries.
' Rule: truncate the smaller limit once. Multiply each step before dividing by fifty.
' Source: record:vba-port-rules
' Python: risk_engine.conversion:grid_requests
Public Sub EngineConversion_Grid(ByVal bound As Double, ByVal displayLimit As Double, _
        ByRef largest As Double, ByRef spacing As Double, ByRef requests() As Double)
    Dim k As Long
    Dim last As Long
    Dim stepCount As Double
    Dim cents As Double
    Erase requests
    spacing = 0
    largest = 0
    If AmountCode(ENGINE_CELL_NUMBER, displayLimit) <> CV_ADMITTED Or Not EngineMath_Finite(bound) Or bound < 0 Then
        Err.Raise ENGINE_ERROR, "EngineConversion", "Invalid grid bound or display limit."
    End If
    cents = 100
    stepCount = 50
    largest = EngineDecimal_Cents15(PyMin(bound, displayLimit), True) / cents
    spacing = largest
    If largest > 0 Then last = 1
    If largest >= 0.5 Then
        last = 50
        spacing = largest / stepCount
    End If
    ReDim requests(0 To last)
    If last = 1 Then
        requests(1) = largest
    Else
        For k = 1 To last
            requests(k) = EngineDecimal_Cents15((k * largest) / stepCount, False) / cents
            If requests(k) <= requests(k - 1) Then Err.Raise ENGINE_ERROR, "EngineConversion", "Grid did not rise."
        Next k
    End If
    If requests(last) <> largest Then Err.Raise ENGINE_ERROR, "EngineConversion", "Wrong final grid request."
End Sub

' Settle the kept year once with a given conversion amount.
' Rule: preserve the opening. Change exactly the amount and its allowance, without indexing the request.
' Source: record:the-walk-in-vba
' Python: risk_engine.conversion:candidate_inputs
Private Function PriceOne(ByRef question() As Double, ByRef active() As Double, ByVal request As Double) As Long
    Dim v() As Double
    Dim layers(1 To 4) As Double
    Dim j As Long
    Dim ended As Long
    Dim allowed As Boolean
    EngineFunding_ClearDetail
    If question(QF_OWNED) <> 0 Or question(QF_MISSOURI_AT_PAR) <> 0 Then
        Err.Raise ENGINE_ERROR, "EngineConversion", "Owned brokerage is not ported."
    End If
    ReDim v(1 To UBound(question))
    For j = 1 To UBound(v)
        v(j) = question(j)
    Next j
    For j = 1 To 4
        layers(j) = active(CV_PASSES + j)
    Next j
    allowed = (active(CV_WORKING) = 0 And active(CV_SEPP) = 0)
    v(QF_REQUESTED_CONVERSION) = request
    v(QF_CONVERSION_ALLOWED) = 0
    If allowed Then v(QF_CONVERSION_ALLOWED) = 1
    If EngineFunding_Check(v) <> 0 Then Err.Raise ENGINE_ERROR, "EngineConversion", "Invalid opening."
    EngineQuote_Load v, UBound(v)
    If Not EngineQuote_Pure() Then Err.Raise ENGINE_ERROR, "EngineConversion", "Changed conversion quote."
    ended = EngineFunding_Solve(True, layers, 4)
    If ended <> 0 And ended <> ENGINE_PATH_REVIEW Then
        Err.Raise ENGINE_ERROR, "EngineConversion", "Conversion funding stopped."
    End If
    If Not EngineQuote_Pure() Then Err.Raise ENGINE_ERROR, "EngineConversion", "Funding changed its facts."
    For j = 1 To UBound(v)
        If j <> QF_REQUESTED_CONVERSION And j <> QF_CONVERSION_ALLOWED Then
            If question(j) <> v(j) Then Err.Raise ENGINE_ERROR, "EngineConversion", "Opening changed."
        End If
    Next j
    If EngineFunding_Passes() <> 1 Or EngineFunding_Convert() <> _
            (allowed And request > 0 And question(QF_OPENING_TRADITIONAL) > 0) Then
        Err.Raise ENGINE_ERROR, "EngineConversion", "Expected one exact conversion pass."
    End If
    PriceOne = ended
End Function

' Price one conversion amount and fill its row.
' Rule: keep a best failed transaction, withhold costs on a reduced payment and all amounts on review.
' Source: record:the-walk-in-vba
' Python: risk_engine.conversion:candidate
Public Sub EngineConversion_SolveOne(ByRef question() As Double, ByRef active() As Double, ByVal request As Double, _
        ByVal r As Long, ByRef cvRows() As Double, ByRef flags() As Boolean, ByRef stats() As Double)
    Dim j As Long
    Dim halfCent As Double
    Dim ended As Long
    For j = 1 To 22
        flags(r, j) = False
        cvRows(r, j) = 0
    Next j
    For j = 1 To 8
        stats(r, j) = 0
    Next j
    If AmountCode(ENGINE_CELL_NUMBER, request) <> CV_ADMITTED Then Err.Raise ENGINE_ERROR, "EngineConversion", "Invalid request."
    ended = PriceOne(question, active, request)
    cvRows(r, 1) = request
    flags(r, 1) = True
    flags(r, 3) = True
    If EngineFunding_Convert() Then stats(r, 2) = 1
    If ended = ENGINE_PATH_REVIEW Then
        cvRows(r, 3) = CV_REVIEW
        stats(r, 6) = EngineFunding_Code()
        stats(r, 7) = EngineWalk_ReviewPiece()
        stats(r, 8) = EngineWalk_ReviewDetail()
        EngineFunding_ClearDetail
        Exit Sub
    End If
    stats(r, 1) = EngineFunding_Passes()
    stats(r, 3) = EngineFunding_Counter(1, True)
    stats(r, 4) = EngineFunding_Counter(2, True)
    stats(r, 5) = EngineFunding_Counter(14, True)
    For j = 2 To 22
        flags(r, j) = True
    Next j
    cvRows(r, 2) = EngineQuote_Out(QO_CONVERSION)
    halfCent = 5
    halfCent = halfCent / 1000
    cvRows(r, 3) = CV_FUNDED
    If Not EngineFunding_Funded() Then
        cvRows(r, 3) = CV_SHORTFALL
    ElseIf Abs(cvRows(r, 2) - request) > halfCent Then
        cvRows(r, 3) = CV_REDUCED
    End If
    cvRows(r, 4) = EngineQuote_Out(QO_AGI)
    cvRows(r, 5) = EngineQuote_Out(QO_ACA_MAGI)
    flags(r, 6) = (question(QF_ACA_FPL) > 0)
    If flags(r, 6) Then cvRows(r, 6) = cvRows(r, 5) / question(QF_ACA_FPL)
    cvRows(r, 7) = EngineQuote_Out(QO_TAXABLE_SS)
    For j = 0 To 2
        cvRows(r, 8 + j) = EngineQuote_Out(QO_TAXABLE_DRAW + j)
    Next j
    cvRows(r, 11) = EngineQuote_Out(QO_PREMIUM_CREDIT)
    cvRows(r, 13) = EngineQuote_Out(QO_FEDERAL_ORDINARY) + EngineQuote_Out(QO_FEDERAL_GAINS)
    cvRows(r, 14) = EngineQuote_Out(QO_AMT)
    cvRows(r, 15) = EngineQuote_Out(QO_NIIT)
    cvRows(r, 16) = EngineQuote_Out(QO_STATE_INCOME_TAX)
    cvRows(r, 17) = EngineQuote_Out(QO_TOTAL_TAX)
    cvRows(r, 18) = PyMax(0, -EngineQuote_Out(QO_MARGIN))
    flags(r, 12) = (cvRows(r, 3) = CV_FUNDED)
    flags(r, 19) = flags(r, 12)
    If flags(r, 12) Then
        cvRows(r, 12) = active(CV_GROSS) - cvRows(r, 11)
        cvRows(r, 19) = cvRows(r, 17) + cvRows(r, 12)
    End If
    flags(r, 20) = False
    flags(r, 21) = False
    cvRows(r, 22) = PyMax(0, question(QF_OPENING_TRADITIONAL) - cvRows(r, 9) - cvRows(r, 2))
    EngineFunding_ClearDetail
End Sub

' Fill the differences between one row and the rows before it.
' Rule: compare funded costs to zero and rates to the immediate predecessor only when modeled amounts rise.
' Source: record:the-walk-in-vba
' Python: risk_engine.conversion:_derived
Private Sub Derive(ByVal r As Long, ByRef cvRows() As Double, ByRef flags() As Boolean)
    If Not flags(r, 19) Then Exit Sub
    If flags(1, 19) Then
        cvRows(r, 20) = cvRows(r, 19) - cvRows(1, 19)
        flags(r, 20) = True
    End If
    If r = 1 Then Exit Sub
    If flags(r - 1, 19) And cvRows(r, 2) > cvRows(r - 1, 2) Then
        cvRows(r, 21) = (cvRows(r, 19) - cvRows(r - 1, 19)) / (cvRows(r, 2) - cvRows(r - 1, 2))
        flags(r, 21) = True
    End If
End Sub

' Fill the summary of the plan's own conversion and the custom one.
' Rule: active health is floored before addition. Custom adds tax first, even when not fully funded.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.conversion:_summary
Private Sub ConversionSummary(ByRef active() As Double, ByRef cvRows() As Double, ByRef flags() As Boolean)
    Dim j As Long
    Dim r As Long
    Dim c As Long
    r = CV_SUMMARY
    c = CV_CUSTOM
    cvRows(r, 1) = active(CV_CONVERTED)
    cvRows(r, 2) = active(CV_TAX)
    cvRows(r, 3) = active(CV_CREDIT)
    cvRows(r, 4) = active(CV_TAX) + PyMax(0, active(CV_GROSS) - active(CV_CREDIT))
    cvRows(r, 5) = PyMax(0, -active(CV_MARGIN))
    cvRows(r, 6) = active(CV_DRAW) + active(CV_DRAW + 1) + active(CV_DRAW + 2)
    For j = 1 To 6
        flags(r, j) = True
    Next j
    If Not flags(c, 2) Then Exit Sub
    cvRows(r, 7) = cvRows(c, 2)
    cvRows(r, 8) = cvRows(c, 17)
    cvRows(r, 9) = cvRows(c, 11)
    cvRows(r, 10) = cvRows(c, 17) + active(CV_GROSS) - cvRows(c, 11)
    cvRows(r, 11) = cvRows(c, 18)
    cvRows(r, 12) = cvRows(c, 8) + cvRows(c, 9) + cvRows(c, 10)
    For j = 1 To 6
        flags(r, 6 + j) = True
        If active(CV_PAID) = 1 And cvRows(c, 3) = CV_FUNDED Then
            cvRows(r, 12 + j) = cvRows(r, 6 + j) - cvRows(r, j)
            flags(r, 12 + j) = True
        End If
    Next j
End Sub

' Set up a comparison and price the custom amount.
' Rule: prepare the selected year and independent custom price. Return only the number of grid rows.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.conversion:compare
Public Function EngineConversion_Prepare(ByVal ageKind As Long, ByVal age As Double, _
        ByVal requestKind As Long, ByVal request As Double, ByVal limitKind As Long, ByVal displayLimit As Double, _
        ByRef question() As Double, ByRef active() As Double, ByRef requests() As Double, _
        ByRef cvRows() As Double, ByRef flags() As Boolean, ByRef stats() As Double) As Long
    Dim k As Long
    Dim j As Long
    Dim s As Long
    Erase requests
    k = SelectPeriod(ageKind, age)
    EngineKernel_ConversionOpening k, question, active
    ReDim cvRows(1 To CV_SUMMARY, 1 To 22)
    ReDim flags(1 To CV_SUMMARY, 1 To 22)
    ReDim stats(1 To CV_CUSTOM, 1 To 8)
    s = CV_SETUP
    flags(s, 7) = True
    flags(s, 8) = True
    cvRows(s, 7) = CV_NOT_SELECTED
    cvRows(s, 8) = CV_NOT_SELECTED
    If k > 0 Then
        cvRows(s, 1) = k + 5
        cvRows(s, 2) = active(CV_YEAR)
        cvRows(s, 3) = active(CV_AGE)
        cvRows(s, 4) = UpperBound(question, active)
        cvRows(s, 7) = AmountCode(limitKind, displayLimit)
        cvRows(s, 8) = AmountCode(requestKind, request)
        For j = 1 To 4
            flags(s, j) = True
        Next j
        If cvRows(s, 8) = CV_ADMITTED Then EngineConversion_SolveOne question, active, request, CV_CUSTOM, cvRows, flags, stats
        If cvRows(s, 7) = CV_ADMITTED Then
            EngineConversion_Grid cvRows(s, 4), displayLimit, cvRows(s, 5), cvRows(s, 6), requests
            flags(s, 5) = True
            flags(s, 6) = True
            EngineConversion_Prepare = UBound(requests) + 1
        End If
    End If
End Function

' Price one row of the grid.
' Rule: only compare a grid row to a completed predecessor. The custom price is outside this loop.
' Source: record:the-walk-in-vba
' Python: risk_engine.conversion:_derived
Public Sub EngineConversion_PriceRow(ByVal r As Long, ByRef question() As Double, ByRef active() As Double, _
        ByRef requests() As Double, ByRef cvRows() As Double, ByRef flags() As Boolean, ByRef stats() As Double)
    If r < 1 Or r > 51 Or r > UBound(requests) + 1 Then Err.Raise ENGINE_ERROR, "EngineConversion", "Invalid grid row."
    If flags(r, 1) Then Err.Raise ENGINE_ERROR, "EngineConversion", "Repeated grid row."
    If r > 1 Then
        If Not flags(r - 1, 1) Then Err.Raise ENGINE_ERROR, "EngineConversion", "Missing grid row."
    End If
    EngineConversion_SolveOne question, active, requests(r - 1), r, cvRows, flags, stats
    Derive r, cvRows, flags
End Sub

' Refuse to go on when the plan under the comparison has changed.
' Rule: after yielding, require the same complete baseline and selected year's unmodified facts.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.conversion:opening_of
Public Sub EngineConversion_RequireOpening(ByRef question() As Double, ByRef active() As Double, ByRef cvRows() As Double)
    Dim heldQuestion() As Double
    Dim heldActive() As Double
    Dim j As Long
    Dim k As Long
    k = EnginePlan_Count(cvRows(CV_SETUP, 1)) - 5
    EngineKernel_ConversionOpening k, heldQuestion, heldActive
    If UBound(question) <> UBound(heldQuestion) Or UBound(active) <> UBound(heldActive) Then GoTo Changed
    For j = 1 To UBound(question)
        If question(j) <> heldQuestion(j) Then GoTo Changed
    Next j
    For j = 1 To UBound(active)
        If active(j) <> heldActive(j) Then GoTo Changed
    Next j
    Exit Sub
Changed:
    Err.Raise ENGINE_ERROR, "EngineConversion", "The base opening changed."
End Sub

' Fill the summary once every row is priced.
' Rule: only summarize a selected year with every requested grid row accounted for.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.conversion:_summary
Public Sub EngineConversion_Finish(ByRef requests() As Double, ByRef active() As Double, _
        ByRef cvRows() As Double, ByRef flags() As Boolean)
    Dim r As Long
    If Not flags(CV_SETUP, 1) Then Exit Sub
    If cvRows(CV_SETUP, 7) = CV_ADMITTED Then
        For r = 1 To UBound(requests) + 1
            If Not flags(r, 1) Or Not flags(r, 3) Or cvRows(r, 1) <> requests(r - 1) Then
                Err.Raise ENGINE_ERROR, "EngineConversion", "Incomplete comparison grid."
            End If
        Next r
    End If
    ConversionSummary active, cvRows, flags
End Sub

' Run a whole comparison and hand over its rows.
' Rule: reject the grid and custom independently. Publish copies only after the complete calculation.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.conversion:compare
Public Sub EngineConversion_Run(ByVal ageKind As Long, ByVal age As Double, _
        ByVal requestKind As Long, ByVal request As Double, ByVal limitKind As Long, ByVal displayLimit As Double, _
        ByRef results() As Double, ByRef present() As Boolean, ByRef costs() As Double)
    Dim question() As Double
    Dim active() As Double
    Dim cvRows() As Double
    Dim flags() As Boolean
    Dim stats() As Double
    Dim requests() As Double
    Dim gridCount As Long
    Dim r As Long
    Erase results
    Erase present
    Erase costs
    gridCount = EngineConversion_Prepare(ageKind, age, requestKind, request, limitKind, displayLimit, _
            question, active, requests, cvRows, flags, stats)
    For r = 1 To gridCount
        EngineConversion_PriceRow r, question, active, requests, cvRows, flags, stats
    Next r
    EngineConversion_Finish requests, active, cvRows, flags
    results = cvRows
    present = flags
    costs = stats
End Sub

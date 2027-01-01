Attribute VB_Name = "EngineFunds"
Option Explicit

' Turn the funds and mixes a person chose into the Mix block. It takes cell values and touches no sheet and no file.
'
' EngineFunds_Resolve takes the raw cells of Asset_Allocation and Fund_List and gives the rows of the Mix block
' (contracts/engine_facts.json), one column a fund, or raises ENGINE_ERROR with one sentence for the person.
' Port of tools/risk_engine/funds.py: the same cells, the same order of checks and the same arithmetic. Neither
' engine reads a calculated figure.
'
' A blank share is 0%, and the account total proves it. No other missing figure is ever taken as zero.
' A row with no fund before the last fund in use is an asset named Empty with zeros, so each fund keeps its row.

' The rows of the funds and of the three typed mixes on Asset_Allocation, for the messages.
Private Const PLAN_ROW As Long = 6
Private Const PLAN_FUNDS As Long = 10
Private Const MIX_FIRST As Long = 24
Private Const MIX_STRIDE As Long = 18
Private Const MY_MIXES As Long = 3
Private Const MIX_TOTAL As Long = 8
Private Const STARTER_FUNDS As Long = 5
Private Const ACCOUNTS As Long = 4
' Fund_List holds the listed funds and then the person's own, in columns A to Q.
Private Const LISTED_FUNDS As Long = 32
Private Const FUND_TOTAL As Long = 40
Private Const COLUMN_TICKER As Long = 1
Private Const COLUMN_TYPE As Long = 3
Private Const COLUMN_RETURN As Long = 4
Private Const COLUMN_YOURS As Long = 9
Private Const COLUMN_EARLY As Long = 13
Private Const COLUMN_LIKE As Long = 14
Private Const COLUMN_CLOSENESS As Long = 15
Private Const COLUMN_STATE As Long = 16
Private Const COLUMN_YOUR_STATE As Long = 17
Private Const BINARY_COMPARE As Long = 0

' The funds of the plan by row: the figures used, the listed fund each takes its correlations from and how closely.
Private mUsed(1 To PLAN_FUNDS) As Boolean
Private mName(1 To PLAN_FUNDS) As String
Private mFigure(1 To PLAN_FUNDS, 1 To 5) As Double
Private mEarly(1 To PLAN_FUNDS) As Double
Private mExempt(1 To PLAN_FUNDS) As Double
Private mBase(1 To PLAN_FUNDS) As Long
Private mClose(1 To PLAN_FUNDS) As Double

' Refuse the funds or mixes with a sentence for the person.
' Rule: a refusal names the fund, the row or the account, and says what to enter.
' Source: record:written-rows-close-the-display-boundary
Private Sub Refuse(ByVal reason As String)
    Err.Raise ENGINE_ERROR, "EngineFunds", reason
End Sub

' Whether a cell holds nothing. A cell with an empty text counts as one.
' Rule: a blank is told apart from a zero.
' Source: record:inputs-that-v180-adds
' Python: risk_engine.funds:blank
Private Function IsBlank(ByVal held As Variant) As Boolean
    If VarType(held) = vbEmpty Then
        IsBlank = True
    ElseIf VarType(held) = vbString Then
        IsBlank = (Len(held) = 0)
    End If
End Function

' Whether a cell holds a mixNumber, which goes to x. A logical value, a text and an error are not numbers.
' Rule: only a stored number is read as one.
' Source: record:written-rows-close-the-display-boundary
' Python: risk_engine.funds:as_number
Private Function AsNumber(ByVal held As Variant, ByRef x As Double) As Boolean
    x = 0
    If VarType(held) = vbDouble Then
        x = held
        AsNumber = True
    End If
End Function

' Whether a cell holds exactly this text. Capital letters count.
' Rule: a ticker matches in full or not at all.
' Source: record:written-rows-close-the-display-boundary
' Python: risk_engine.funds:_match
Private Function IsText(ByVal held As Variant, ByVal wanted As String) As Boolean
    If VarType(held) = vbString Then IsText = (StrComp(held, wanted, BINARY_COMPARE) = 0)
End Function

' A share as a percentage with up to six decimals and no trailing zeros.
' Rule: the text is built from whole numbers, so both engines and every locale write the same digits.
' Source: record:vba-port-rules
' Python: risk_engine.funds:percent_text
Private Function PercentText(ByVal value As Double) As String
    Dim units As Double
    Dim whole As Double
    Dim part As String
    If Abs(value) >= 10000 Then
        PercentText = "over 1000000%"
        Exit Function
    End If
    units = Int(Abs(value) * 100# * 1000000 + 0.5)
    whole = Int(units / 1000000)
    part = Right("000000" & CStr(CLng(units - whole * 1000000)), 6)
    Do While Right(part, 1) = "0"
        part = Left(part, Len(part) - 1)
    Loop
    PercentText = CStr(CLng(whole))
    If Len(part) > 0 Then PercentText = PercentText & "." & part
    If value < 0 And units > 0 Then PercentText = "-" & PercentText
    PercentText = PercentText & "%"
End Function

' The name of one of the five figures with its article.
' Rule: a refusal names the figure as Fund_List heads its column.
' Source: record:written-rows-close-the-display-boundary
' Python: risk_engine.funds:_article
Private Function FigureName(ByVal position As Long) As String
    Select Case position
        Case 1
            FigureName = "a return"
        Case 2
            FigureName = "a fund fee"
        Case 3
            FigureName = "a volatility"
        Case 4
            FigureName = "an ordinary income yield"
        Case Else
            FigureName = "a qualified dividend yield"
    End Select
End Function

' The name of a mix, as the list on Plan Inputs shows it.
' Rule: the three typed mixes come first, then the five starter mixes.
' Source: record:written-rows-close-the-display-boundary
Private Function MixName(ByVal mixNumber As Long) As String
    If mixNumber <= MY_MIXES Then
        MixName = "My mix " & CStr(mixNumber)
    Else
        MixName = "Starter " & CStr(100 - 20 * (mixNumber - 4)) & "/" & CStr(20 * (mixNumber - 4))
    End If
End Function

' The name of an account.
' Rule: the accounts are taxable, traditional, Roth and HSA, in that order.
' Source: record:written-rows-close-the-display-boundary
Private Function AccountName(ByVal account As Long) As String
    Select Case account
        Case 1
            AccountName = "Taxable"
        Case 2
            AccountName = "Traditional"
        Case 3
            AccountName = "Roth"
        Case Else
            AccountName = "HSA"
    End Select
End Function

' One figure of a fund, or the sentence that says what is wrong with it.
' Rule: a missing or unusable figure stops the plan and is never read as zero.
' Source: record:written-rows-close-the-display-boundary
' Python: risk_engine.funds:_figure
Private Function Figure(ByVal fund As String, ByVal position As Long, ByVal held As Variant) As Double
    Dim x As Double
    If IsBlank(held) Then Refuse fund & " needs " & FigureName(position) & "."
    If Not AsNumber(held, x) Then Refuse fund & " has " & FigureName(position) & " that is not a number."
    If position = 1 Then
        If x <= -1 Then Refuse fund & " needs a return above -100%."
    ElseIf position = 2 Then
        If x < 0 Or x >= 1 Then Refuse fund & " needs a fund fee from 0% to less than 100%."
    ElseIf x < 0 Then
        Refuse fund & " needs " & FigureName(position) & " of 0% or more."
    End If
    Figure = x
End Function

' Load the figures of the fund that row r of the plan names.
' Rule: a fund is one row of Fund_List; the return used is the entered return after the fund fee.
' Source: record:written-rows-close-the-display-boundary
' Python: risk_engine.funds:_fund
Private Sub LoadFund(ByRef funds As Variant, ByVal r As Long, ByVal fund As String)
    Dim k As Long
    Dim listed As Long
    Dim own As Long
    Dim place As Long
    Dim held As Variant
    Dim model As String
    Dim x As Double
    For k = 1 To FUND_TOTAL
        If IsText(funds(k, COLUMN_TICKER), fund) Then
            place = k
            If k <= LISTED_FUNDS Then
                listed = listed + 1
            Else
                own = own + 1
            End If
        End If
    Next k
    If listed + own = 0 Then Refuse fund & " is not in Fund_List. Check its spelling and capital letters."
    If listed > 0 And own > 0 Then Refuse fund & " is in the list. Use Your figure instead."
    If own > 1 Then Refuse fund & " is entered twice in Your own funds. Rename one."
    If listed > 1 Then Refuse fund & " is twice in the listed funds. Use an original copy of the workbook."
    For k = 1 To 5
        held = funds(place, COLUMN_RETURN + k - 1)
        If listed > 0 And k <> 2 Then
            ' Your figure has a column for each figure but the fund fee, which stands second.
            If k = 1 Then
                If Not IsBlank(funds(place, COLUMN_YOURS)) Then held = funds(place, COLUMN_YOURS)
            Else
                If Not IsBlank(funds(place, COLUMN_YOURS + k - 2)) Then held = funds(place, COLUMN_YOURS + k - 2)
            End If
        End If
        mFigure(r, k) = Figure(fund, k, held)
    Next k
    If IsText(funds(place, COLUMN_EARLY), "Y") Then
        mEarly(r) = 1
    ElseIf IsText(funds(place, COLUMN_EARLY), "N") Then
        mEarly(r) = 0
    Else
        Refuse fund & " needs Y or N for early-loss tests."
    End If
    mBase(r) = place
    mClose(r) = 1
    If own > 0 Then
        mBase(r) = 0
        If VarType(funds(place, COLUMN_LIKE)) = vbString Then model = funds(place, COLUMN_LIKE)
        If Len(model) > 0 Then
            For k = LISTED_FUNDS To 1 Step -1
                If IsText(funds(k, COLUMN_TICKER), model) Then mBase(r) = k
            Next k
        End If
        If mBase(r) = 0 Then Refuse fund & " needs a listed fund that it moves most like."
        If Not AsNumber(funds(place, COLUMN_CLOSENESS), x) Then x = -1
        If x < 0 Or x > MostCloseness() Then Refuse "Enter how closely " & fund & " follows " & model & ", from 0 to 0.99."
        mClose(r) = x
    End If
    held = funds(place, COLUMN_STATE)
    If listed > 0 Then
        If Not IsBlank(funds(place, COLUMN_YOUR_STATE)) Then held = funds(place, COLUMN_YOUR_STATE)
    End If
    If IsText(held, "Y") Then
        mExempt(r) = 1
        If mFigure(r, 5) <> 0 Then Refuse fund & " is marked as Treasury interest, so its qualified dividend yield must be 0%."
    ElseIf IsText(held, "N") Then
        mExempt(r) = 0
    Else
        Refuse fund & " needs Y or N for state tax."
    End If
    If mFigure(r, 2) <> 0 Then mFigure(r, 1) = (1 + mFigure(r, 1)) * (1 - mFigure(r, 2)) - 1
    If IsText(funds(place, COLUMN_TYPE), "T-bills") Or IsText(funds(place, COLUMN_TYPE), "Short-term Treasuries") Then
        If mFigure(r, 4) - mFigure(r, 1) > IncomeTolerance() Then
            Refuse fund & "'s income yield is above its return. Lower the yield or raise the return."
        End If
    End If
    mName(r) = fund
    mUsed(r) = True
End Sub

' How far a yield may stand above the return before it counts as above it.
' Rule: the last digits of a sum are no reason to refuse a yield equal to the return.
' Source: record:vba-port-rules
Private Function IncomeTolerance() As Double
    Dim one As Double
    one = 1
    IncomeTolerance = one / 1000000000000#
End Function

' Load the funds of the plan; returns the last row in use.
' Rule: a row is empty or names one fund, and no fund is named twice.
' Source: record:written-rows-close-the-display-boundary
' Python: risk_engine.funds:_plan_funds
Private Function LoadFunds(ByRef tickers As Variant, ByRef funds As Variant) As Long
    Dim r As Long
    Dim k As Long
    Dim last As Long
    Dim fund As String
    For r = 1 To PLAN_FUNDS
        mUsed(r) = False
        mName(r) = "Empty"
        For k = 1 To 5
            mFigure(r, k) = 0
        Next k
        mEarly(r) = 0
        mExempt(r) = 0
        mBase(r) = 1
        mClose(r) = 1
    Next r
    For r = 1 To PLAN_FUNDS
        If Not IsBlank(tickers(r, 1)) Then
            If VarType(tickers(r, 1)) <> vbString Then
                Refuse "Row " & CStr(PLAN_ROW + r - 1) & " needs a fund from the list."
            End If
            fund = tickers(r, 1)
            For k = 1 To r - 1
                If mUsed(k) And IsText(tickers(k, 1), fund) Then Refuse fund & " is listed twice. Keep one."
            Next k
            LoadFund funds, r, fund
            last = r
        End If
    Next r
    If last = 0 Then Refuse "Choose at least one fund in Funds in this plan."
    LoadFunds = last
End Function

' Load the four accounts of a mix the person typed into rows top + 1 to top + 4 of held.
' Rule: each account adds to 100%, within one part in a thousand million, and an empty row holds nothing.
' Source: record:written-rows-close-the-display-boundary
' Python: risk_engine.funds:_my_mix
Private Sub LoadMyMix(ByVal mixNumber As Long, ByRef mixes As Variant, ByVal last As Long, ByVal top As Long, _
                      ByRef held As Variant)
    Dim weights(1 To PLAN_FUNDS) As Double
    Dim account As Long
    Dim r As Long
    Dim first As Long
    Dim total As Double
    Dim largest As Double
    Dim x As Double
    Dim place As String
    first = MIX_STRIDE * (mixNumber - 1)
    For account = 1 To ACCOUNTS
        largest = 0
        For r = 1 To PLAN_FUNDS
            x = 0
            If Not IsBlank(mixes(first + r, account)) Then
                place = " in row " & CStr(MIX_FIRST + first + r - 1)
                If Not AsNumber(mixes(first + r, account), x) Then
                    Refuse MixName(mixNumber) & " has a " & AccountName(account) & " share" & place & " that is not a number."
                End If
                If x < 0 Then Refuse MixName(mixNumber) & " has a " & AccountName(account) & " share below 0%" & place & "."
                If x > 0 And Not mUsed(r) Then
                    Refuse MixName(mixNumber) & " has " & PercentText(x) & place & ", but row " & CStr(PLAN_ROW + r - 1) & _
                        " has no fund. Choose a fund or enter 0%."
                End If
            End If
            weights(r) = x
            If x > largest Then largest = x
            If r <= last Then held(top + account, r) = x
        Next r
        ' Shares too large to add give the same refusal as any other share above 1,000,000%.
        total = largest
        If largest < 10000 Then total = EngineMath_FSum(weights, 1, PLAN_FUNDS)
        If Abs(total - 1) > Tolerance() Then
            Refuse AccountName(account) & " adds to " & PercentText(total) & " in " & MixName(mixNumber) & ". Make it 100%."
        End If
    Next account
End Sub

' How far an account's total may stand from 100%.
' Rule: a constant that is not exact is built once from whole numbers, never written as a decimal.
' Source: record:vba-port-rules
Private Function Tolerance() As Double
    Dim one As Double
    one = 1
    Tolerance = one / 1000000000
End Function

' The most a person's own fund can follow a listed one.
' Rule: a constant that is not exact is built once from whole numbers, never written as a decimal.
' Source: record:vba-port-rules
Private Function MostCloseness() As Double
    Dim top As Double
    top = 99
    MostCloseness = top / 100
End Function

' Load a starter mix into rows top + 1 to top + 4 of held: the same shares in every account.
' Rule: every fund of a starter mix is in the plan, and the mix is never changed to fit the plan.
' Source: record:written-rows-close-the-display-boundary
' Python: risk_engine.funds:_starter_mix
Private Sub LoadStarter(ByVal mixNumber As Long, ByRef starters As Variant, ByVal last As Long, ByVal top As Long, _
                        ByRef held As Variant)
    Dim weights(1 To PLAN_FUNDS) As Double
    Dim damaged As String
    Dim k As Long
    Dim r As Long
    Dim place As Long
    Dim x As Double
    damaged = MixName(mixNumber) & " is damaged. Use an original copy of the workbook."
    For k = 1 To STARTER_FUNDS
        If VarType(starters(k, 1)) <> vbString Then Refuse damaged
        If Not AsNumber(starters(k, 1 + mixNumber - MY_MIXES), x) Then Refuse damaged
        If x <> 0 Then
            place = 0
            For r = 1 To last
                If mUsed(r) And place = 0 Then
                    If IsText(starters(k, 1), mName(r)) Then place = r
                End If
            Next r
            If place = 0 Then
                Refuse "Add " & starters(k, 1) & " to Funds in this plan, or choose one of your mixes."
            End If
            weights(place) = x
        End If
    Next k
    For r = 1 To last
        If weights(r) < 0 Then Refuse damaged
    Next r
    If Abs(EngineMath_FSum(weights, 1, PLAN_FUNDS) - 1) > Tolerance() Then Refuse damaged
    For r = 1 To last
        For k = 1 To ACCOUNTS
            held(top + k, r) = weights(r)
        Next k
    Next r
End Sub

' Load the correlations of the plan's funds into the block. A row with no fund moves with nothing.
' Rule: a listed pair keeps its listed figure, and a person's own fund takes that of the fund it moves most like,
' times how closely it follows it.
' Source: record:written-rows-close-the-display-boundary
' Python: risk_engine.funds:_correlation
Private Sub LoadCorrelations(ByRef funds As Variant, ByRef table As Variant, ByVal last As Long, ByRef held As Variant)
    Dim damaged As String
    Dim i As Long
    Dim j As Long
    Dim x As Double
    Dim mirror As Double
    damaged = "Check the correlations on Fund_List. Use an original copy of the workbook."
    For i = 1 To last
        If mUsed(i) Then
            If VarType(funds(mBase(i), COLUMN_TICKER)) <> vbString Then Refuse damaged
            If Not IsText(table(1 + mBase(i), 1), funds(mBase(i), COLUMN_TICKER)) Then Refuse damaged
            If Not IsText(table(1, 1 + mBase(i)), funds(mBase(i), COLUMN_TICKER)) Then Refuse damaged
        End If
    Next i
    For i = 1 To last
        For j = 1 To last
            x = 0
            If mUsed(i) And mUsed(j) Then
                If Not AsNumber(table(1 + mBase(i), 1 + mBase(j)), x) Then Refuse damaged
                If Not AsNumber(table(1 + mBase(j), 1 + mBase(i)), mirror) Then Refuse damaged
                If x <> mirror Or Abs(x) > 1 Then Refuse damaged
                If mBase(i) = mBase(j) And x <> 1 Then Refuse damaged
                x = x * (mClose(i) * mClose(j))
            End If
            If i = j Then x = 1
            held(MIX_ROW_CORRELATION + i - 1, j) = x
        Next j
    Next i
End Sub

' The rows of the Mix block for the plan's funds and its two chosen mixes; returns how many funds there are.
' tickers holds A6:A15, mixes B24:E69 and starters A78:F82 of Asset_Allocation; funds holds A5:Q44 and table the
' correlations with their two rows of tickers, AE4:BK36, of Fund_List.
' Rule: the plan's assets come from the cells a person fills and the listed figures alone, checked in one order.
' Source: record:written-rows-close-the-display-boundary
' Python: risk_engine.funds:resolve
Public Function EngineFunds_Resolve(ByRef tickers As Variant, ByRef mixes As Variant, ByRef starters As Variant, _
                                    ByRef funds As Variant, ByRef table As Variant, ByVal working As Double, _
                                    ByVal retirement As Double, ByRef held As Variant) As Long
    Dim numbers(1 To 2) As Double
    Dim rows() As Variant
    Dim last As Long
    Dim top As Long
    Dim k As Long
    Dim r As Long
    numbers(1) = working
    numbers(2) = retirement
    For k = 1 To 2
        If numbers(k) < 1 Or numbers(k) > MIX_TOTAL Or Int(numbers(k)) <> numbers(k) Then
            Refuse "Choose an investment mix from the list on Plan Inputs."
        End If
    Next k
    last = LoadFunds(tickers, funds)
    ReDim rows(1 To MIX_FIXED_ROWS + last, 1 To last)
    For k = 1 To 2
        top = MIX_ROW_CORRELATION + last - 1 + ACCOUNTS * (k - 1)
        If numbers(k) <= MY_MIXES Then
            LoadMyMix CLng(numbers(k)), mixes, last, top, rows
        Else
            LoadStarter CLng(numbers(k)), starters, last, top, rows
        End If
    Next k
    LoadCorrelations funds, table, last, rows
    For r = 1 To last
        rows(MIX_ROW_ASSET_NAMES, r) = mName(r)
        rows(MIX_ROW_MEANS, r) = mFigure(r, 1)
        rows(MIX_ROW_VOLATILITIES, r) = mFigure(r, 3)
        rows(MIX_ROW_ORDINARY_YIELDS, r) = mFigure(r, 4)
        rows(MIX_ROW_QUALIFIED_YIELDS, r) = mFigure(r, 5)
        rows(MIX_ROW_EARLY_LOSS, r) = mEarly(r)
        rows(MIX_ROW_STATE_EXEMPT, r) = mExempt(r)
    Next r
    held = rows
    EngineFunds_Resolve = last
End Function

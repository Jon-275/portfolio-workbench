Attribute VB_Name = "EngineMarketRows"
Option Explicit

' Worksheet-shaped Variant arrays only. The caller supplies a single 1900-system serial.
' The Writer owns cell normalization and the separate final assignment of the context.
Private Const TRIAL_ROWS As Long = 2033
Private Const TRIAL_WIDTH As Long = 285
Private Const AUDIT_ROWS As Long = 3
Private Const AUDIT_WIDTH As Long = 4791
Private Const YEAR_WIDTH As Long = 38
Private Const DATE_COLUMN As Long = 28

' The text that says how large the batch was.
' Rule: match the release text, including the comma at capacity and singular at one pair.
' Source: record:how-the-vba-engine-is-checked-decision-a9
' Python: native_bootstrap:build_captures
Private Function BatchCaption(ByVal pairs As Long) As String
    Dim quantity As String
    Dim noun As String
    quantity = CStr(pairs)
    If pairs = 1000 Then quantity = "1,000"
    noun = "paths"
    If pairs = 1 Then noun = "path"
    BatchCaption = "Updated " & quantity & " paired " & noun & " and 33 stress cases."
End Function

' Return an amount, or refuse one that a cell cannot hold.
' Rule: preserve all bits for transport, including signed zero. Refuse an unrepresentable financial amount.
' Source: record:parity-contract
' Python: cell_numbers:refuse_subnormal
Private Function MarketAmount(ByVal amount As Double, ByVal smallest As Double, ByVal largest As Double, _
        ByVal tableLabel As String, ByVal rowIndex As Long, ByVal colIndex As Long) As Double
    If Not (Abs(amount) <= largest) Or (amount <> 0 And Abs(amount) < smallest) Then
        Err.Raise ENGINE_ERROR, "EngineMarketRows", "Invalid amount in " & tableLabel & " at row " & _
                  CStr(rowIndex + 7) & " column " & CStr(colIndex) & "."
    End If
    MarketAmount = amount
End Function

' Build the cells of the trial sheet.
' Rule: write fixed, flexible and stress trials by storage position. All unoccupied slots remain Empty.
' Source: record:how-the-vba-engine-is-checked-decision-a9
' Python: native_bootstrap:_trial_row
Private Sub TrialBlocks(ByVal pairs As Long, ByVal liveContext As String, ByVal stamp As Double, _
                        ByVal smallest As Double, ByVal largest As Double, ByRef blocks() As Variant)
    Dim trials() As Variant
    Dim ids() As Variant
    Dim fields() As Double
    Dim present() As Boolean
    Dim total As Long
    Dim i As Long
    Dim j As Long
    Dim code As Long
    total = pairs + pairs + PATH_RETURN_STRESSES + PATH_RETURN_STRESSES + PATH_FIXED_STRESSES
    If total > TRIAL_ROWS Then Err.Raise ENGINE_ERROR, "EngineMarketRows", "Too many market records."
    ReDim trials(1 To TRIAL_ROWS, 1 To TRIAL_WIDTH)
    ReDim ids(1 To TRIAL_ROWS, 1 To 1)
    For i = 1 To total
        EngineMarket_Record i, fields, present
        If Not present(1) Or Not present(3) Or fields(3) <> 1 Or present(2) Or present(DATE_COLUMN) Then
            Err.Raise ENGINE_ERROR, "EngineMarketRows", "Malformed market record."
        End If
        code = EnginePlan_Count(fields(1))
        If EngineMarket_Position(pairs, code) <> i Then Err.Raise ENGINE_ERROR, "EngineMarketRows", "Wrong trial order."
        ids(i, 1) = fields(1)
        trials(i, 1) = liveContext
        trials(i, DATE_COLUMN - 1) = CDbl(Int(stamp))
        For j = 3 To TRIAL_WIDTH
            If present(j) Then trials(i, j - 1) = MarketAmount(fields(j), smallest, largest, "the market trials", i, j)
        Next j
        trials(i, TRIAL_WIDTH) = liveContext
    Next i
    blocks(1) = trials
    blocks(2) = ids
End Sub

' Build the cells of the three ranked ledgers.
' Rule: each fixed rank has its own ID and ledger, starting with the opening year, even for repeated IDs.
' Source: record:how-the-vba-engine-is-checked-decision-a9
' Python: native_bootstrap:_funding_row
Private Sub FundingBlocks(ByVal pairs As Long, ByVal years As Long, ByVal liveContext As String, _
                          ByVal smallest As Double, ByVal largest As Double, ByRef blocks() As Variant)
    Dim audits() As Variant
    Dim ids() As Variant
    Dim values() As Double
    Dim code As Long
    Dim i As Long
    Dim j As Long
    Dim k As Long
    Dim place As Long
    ReDim audits(1 To AUDIT_ROWS, 1 To AUDIT_WIDTH)
    ReDim ids(1 To AUDIT_ROWS, 1 To 1)
    For i = 1 To AUDIT_ROWS
        EngineMarket_Audit i, code, values
        If code < 1 Or code > pairs Or UBound(values, 1) <> years Or UBound(values, 2) <> YEAR_WIDTH Then
            Err.Raise ENGINE_ERROR, "EngineMarketRows", "Invalid ranked funding ledger."
        End If
        ids(i, 1) = CDbl(code)
        audits(i, 1) = liveContext
        audits(i, 2) = 1#
        place = 2
        For k = 0 To years
            For j = 1 To YEAR_WIDTH
                place = place + 1
                audits(i, place) = MarketAmount(values(k, j), smallest, largest, "the saved market paths", i, place + 1)
            Next j
        Next k
        audits(i, AUDIT_WIDTH) = liveContext
    Next i
    blocks(5) = audits
    blocks(6) = ids
End Sub

' Build the cells that describe the batch.
' Rule: preserve the exact batch timestamp and seed. Z8 is never part of an ordinary write block.
' Source: record:how-the-vba-engine-is-checked-decision-a9
' Python: native_bootstrap:build_captures
Private Sub MarketMetadata(ByVal pairs As Long, ByVal seed As Double, ByVal stamp As Double, ByRef blocks() As Variant)
    Dim header(1 To 2, 1 To 1) As Variant
    Dim details(1 To 6, 1 To 1) As Variant
    Dim k As Long
    header(1, 1) = "complete"
    header(2, 1) = stamp
    details(1, 1) = BatchCaption(pairs)
    details(2, 1) = CDbl(pairs)
    details(3, 1) = seed
    For k = 1 To 3
        details(k + 3, 1) = CDbl(EngineMarket_RankedID(k))
    Next k
    blocks(3) = header
    blocks(4) = details
End Sub

' Build every cell block of a finished batch.
' Rule: only the matching finished batch and current base may supply arrays. A failure retires every output.
' Source: record:how-the-vba-engine-is-checked-decision-a9
' Python: native_bootstrap:build_captures
Public Sub EngineMarketRows_Build(ByVal baseStatus As String, ByVal liveContext As String, ByVal pairs As Long, _
        ByVal seed As Double, ByVal stamp As Double, ByRef blocks() As Variant, ByRef stored As String)
    Dim years As Long
    Dim smallest As Double
    Dim largest As Double
    Dim j As Long
    Dim failure As Long
    Dim reason As String
    stored = ""
    Erase blocks
    On Error GoTo Failed
    If baseStatus <> "current" Then Err.Raise ENGINE_ERROR, "EngineMarketRows", "Calculate the base plan first."
    years = EngineMarket_RequireCurrent(liveContext, pairs, seed)
    If Mid$(liveContext, 1, 12) <> "native-risk-" Then Err.Raise ENGINE_ERROR, "EngineMarketRows", "Invalid market identity."
    If Not (stamp >= 1 And stamp < 2958466) Then Err.Raise ENGINE_ERROR, "EngineMarketRows", "Invalid market timestamp."
    largest = EngineMath_LargestDouble()
    smallest = 1
    For j = 1 To 1022
        smallest = smallest * 0.5
    Next j
    ReDim blocks(1 To 6)
    TrialBlocks pairs, liveContext, stamp, smallest, largest, blocks
    FundingBlocks pairs, years, liveContext, smallest, largest, blocks
    MarketMetadata pairs, seed, stamp, blocks
    stored = liveContext
    Exit Sub
Failed:
    failure = Err.Number
    reason = Err.Description
    On Error GoTo 0
    Erase blocks
    stored = ""
    Err.Raise failure, "EngineMarketRows", reason
End Sub

' The first 15 digits of an amount, with their scale.
' Rule: round the shortest decimal half away at 15 significant digits. Drop one or two digits
' from the low limb before joining it to the high part, keeping all integers below 2^53.
' Source: record:parity-contract
Private Function ViewDigits(ByVal amount As Double, ByRef decimalScale As Long, ByRef shortened As Boolean) As Double
    Dim limbs As Long
    Dim k As Long
    Dim high As Double
    Dim low As Double
    Dim digitStep As Double
    Dim whole As Double
    Dim digits As Double
    Dim minimum As Double
    decimalScale = EngineDecimal_Shortest(amount, limbs)
    For k = limbs - 1 To 1 Step -1
        high = high * 10000000 + EngineDecimal_DigitLimb(k)
    Next k
    low = EngineDecimal_DigitLimb(0)
    digitStep = 1
    Do While high >= 100000000 * digitStep
        digitStep = digitStep * 10
        decimalScale = decimalScale + 1
    Loop
    shortened = (digitStep > 1)
    whole = Int(low / digitStep)
    digits = high * (10000000 / digitStep) + whole
    If (low - whole * digitStep) * 2 >= digitStep Then digits = digits + 1
    minimum = 10000000# * 10000000#
    If digits >= minimum * 10 Then
        digits = minimum
        decimalScale = decimalScale + 1
    End If
    Do While digits < minimum
        digits = digits * 10
        decimalScale = decimalScale - 1
    Loop
    ViewDigits = digits
End Function

' Whether a saved cell still stands for this amount.
' Rule: a worksheet may retain either the raw double or its exact 15-digit save. Never round both sides.
' Source: record:parity-contract
Private Function SameSavedAmount(ByVal actual As Double, ByVal saved As Double) As Boolean
    Dim rawScale As Long
    Dim savedScale As Long
    Dim shortened As Boolean
    Dim digits As Double
    Dim held As Double
    If actual = saved Then
        SameSavedAmount = True
        Exit Function
    End If
    If actual = 0 Or saved = 0 Or (actual < 0) <> (saved < 0) Then Exit Function
    digits = ViewDigits(Abs(actual), rawScale, shortened)
    If Not shortened Then Exit Function
    held = ViewDigits(Abs(saved), savedScale, shortened)
    SameSavedAmount = Not shortened And digits = held And rawScale = savedScale
End Function

' Read a saved cell as a number.
' Rule: reject coercion of blanks, booleans and numeric text at the saved cell boundary.
' Source: record:parity-contract
Private Function ViewNumber(ByVal value As Variant) As Double
    If VarType(value) <> vbDouble Then Err.Raise ENGINE_ERROR, "EngineMarketRows", "Expected a numeric market cell."
    ViewNumber = value
End Function

' Refuse a saved text that is not the expected one.
' Rule: the two trial signatures and the separately committed context must match by binary comparison.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub CheckText(ByVal held As Variant, ByVal expected As String)
    If VarType(held) <> vbString Then Err.Raise ENGINE_ERROR, "EngineMarketRows", "Missing market text."
    If StrComp(held, expected, 0) <> 0 Then Err.Raise ENGINE_ERROR, "EngineMarketRows", "Market record changed."
End Sub

' Check that the requested path belongs to the saved batch, and read its code.
' Rule: read the complete Z6:Z14 stamp and the selected A:JZ row, even immediately after a successful batch.
' Source: record:how-the-vba-engine-is-checked-decision-a9
' Python: native_bootstrap:build_captures
Private Sub ViewIdentity(ByVal requested As Variant, ByVal at As Long, ByVal liveContext As String, _
        ByVal metadata As Variant, ByVal original As Variant, ByRef code As Long, ByRef pairs As Long, ByRef seed As Double)
    Dim stamp As Double
    Dim k As Long
    Dim rankID As Long
    If Len(liveContext) > 32767 Or Mid$(liveContext, 1, 12) <> "native-risk-" Then
        Err.Raise ENGINE_ERROR, "EngineMarketRows", "Invalid market identity."
    End If
    If LBound(metadata, 1) <> 1 Or UBound(metadata, 1) <> 9 Or LBound(metadata, 2) <> 1 Or UBound(metadata, 2) <> 1 Then
        Err.Raise ENGINE_ERROR, "EngineMarketRows", "Invalid market header."
    End If
    If LBound(original, 1) <> 1 Or UBound(original, 1) <> 1 Or LBound(original, 2) <> 1 Or UBound(original, 2) <> 286 Then
        Err.Raise ENGINE_ERROR, "EngineMarketRows", "Invalid trial width."
    End If
    CheckText metadata(1, 1), "complete"
    stamp = ViewNumber(metadata(2, 1))
    If Not (stamp >= 1 And stamp < 2958466) Then Err.Raise ENGINE_ERROR, "EngineMarketRows", "Invalid market timestamp."
    CheckText metadata(3, 1), liveContext
    pairs = EnginePlan_Count(ViewNumber(metadata(5, 1)))
    For k = 7 To 9
        rankID = EnginePlan_Count(ViewNumber(metadata(k, 1)))
        If rankID < 1 Or rankID > pairs Then Err.Raise ENGINE_ERROR, "EngineMarketRows", "Wrong fixed trial ID."
    Next k
    seed = ViewNumber(metadata(6, 1))
    If Not (seed >= 0 And seed <= 4294967295# And seed = Fix(seed)) Then Err.Raise ENGINE_ERROR, "EngineMarketRows", "Invalid seed."
    code = EnginePlan_Count(ViewNumber(requested))
    If EngineMarket_Position(pairs, code) <> at Then Err.Raise ENGINE_ERROR, "EngineMarketRows", "Wrong record position."
    CheckText metadata(4, 1), BatchCaption(pairs)
    CheckText original(1, 2), liveContext
    CheckText original(1, 286), liveContext
    If ViewNumber(original(1, 1)) <> code Or ViewNumber(original(1, 3)) <> 1 Or ViewNumber(original(1, DATE_COLUMN)) <> Int(stamp) Then
        Err.Raise ENGINE_ERROR, "EngineMarketRows", "Trial identity or date changed."
    End If
End Sub

' Compare a path run again with its saved trial.
' Rule: compare the entire trial, including first shortfall, both balance series and every absent slot.
' Source: record:how-the-vba-engine-is-checked-decision-a9
' Python: native_bootstrap:_trial_row
Private Sub CheckTrial(ByVal original As Variant, ByVal at As Long, ByRef fields() As Double, ByRef present() As Boolean, _
        ByVal smallest As Double, ByVal largest As Double)
    Dim j As Long
    Dim actual As Double
    Dim saved As Double
    Dim matches As Boolean
    For j = 1 To TRIAL_WIDTH
        If present(j) Then
            actual = MarketAmount(fields(j), smallest, largest, "the market trials", at, j)
            saved = MarketAmount(ViewNumber(original(1, j)), smallest, largest, "the market trials", at, j)
            Select Case j
                Case 1, 3, 4, 5, 9, 11, 33
                    matches = (actual = saved)
                Case Else
                    matches = SameSavedAmount(actual, saved)
            End Select
        Else
            matches = (j = 2 Or j = DATE_COLUMN Or IsEmpty(original(1, j)))
        End If
        If Not matches Then Err.Raise ENGINE_ERROR, "EngineMarketRows", "Selected trial changed at column " & CStr(j) & "."
    Next j
End Sub

' Build the rows and the key of one path view.
' Rule: return fresh annual postings with a separate key. Failure exposes neither a prefix nor a key.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Public Sub EngineMarketRows_View(ByVal requested As Variant, ByVal at As Long, ByVal baseStatus As String, _
        ByVal marketStatus As String, ByVal liveContext As String, ByVal metadata As Variant, ByVal original As Variant, _
        ByRef viewRows As Variant, ByRef key As Variant)
    Dim code As Long
    Dim pairs As Long
    Dim seed As Double
    Dim fields() As Double
    Dim present() As Boolean
    Dim grid() As Double
    Dim report(1 To 125, 1 To 8) As Variant
    Dim identity(1 To 1, 1 To 4) As Variant
    Dim badYear As Long
    Dim whyCode As Long
    Dim ended As Long
    Dim k As Long
    Dim j As Long
    Dim smallest As Double
    Dim largest As Double
    Dim failure As Long
    Dim reason As String
    viewRows = Empty
    key = Empty
    On Error GoTo Failed
    If baseStatus <> "current" Or marketStatus <> "current" Then
        Err.Raise ENGINE_ERROR, "EngineMarketRows", "Calculate the base and market plans first."
    End If
    ViewIdentity requested, at, liveContext, metadata, original, code, pairs, seed
    ended = EngineMarket_Replay(code, pairs, seed, fields, present, grid, badYear, whyCode)
    If ended <> ENGINE_PATH_POSTED Then
        Err.Raise ENGINE_ERROR, "EngineMarketRows", "Path " & CStr(code) & " did not post. Result " & CStr(ended) & _
                  ", reason " & CStr(whyCode) & "."
    End If
    largest = EngineMath_LargestDouble()
    smallest = 1
    For j = 1 To 1022
        smallest = smallest * 0.5
    Next j
    CheckTrial original, at, fields, present, smallest, largest
    For k = 1 To UBound(grid, 1)
        For j = 1 To 8
            If Not (Abs(grid(k, j)) <= largest) Or (grid(k, j) <> 0 And Abs(grid(k, j)) < smallest) Then
                Err.Raise ENGINE_ERROR, "EngineMarketRows", "Invalid path amount in year " & CStr(grid(k, 2)) & "."
            End If
            report(k, j) = grid(k, j)
        Next j
    Next k
    identity(1, 1) = CDbl(code)
    identity(1, 2) = liveContext
    identity(1, 3) = CDbl(pairs)
    identity(1, 4) = seed
    viewRows = report
    key = identity
    Exit Sub
Failed:
    failure = Err.Number
    reason = Err.Description
    On Error GoTo 0
    viewRows = Empty
    key = Empty
    If badYear <> 0 Then reason = reason & " Year " & CStr(badYear) & "."
    Err.Raise failure, "EngineMarketRows", reason
End Sub

' Check a path view against its saved trial before it is written.
' Rule: bind a proposed display to its retained trial, including annual balances, the last age and blank tail.
' Source: record:how-the-vba-engine-is-checked-decision-a9
' Python: native_bootstrap:_trial_row
Public Sub EngineMarketRows_ValidateView(ByVal requested As Variant, ByVal at As Long, ByVal metadata As Variant, _
        ByVal original As Variant, ByVal key As Variant, ByVal block As Variant)
    Dim code As Long
    Dim pairs As Long
    Dim seed As Double
    Dim age As Double
    Dim calendarYear As Double
    Dim n As Long
    Dim k As Long
    Dim j As Long
    Dim saved As Double
    Dim shortFlag As Double
    Dim prior As Double
    Dim biggest As Double
    Dim smallest As Double
    ViewIdentity requested, at, key(1, 2), metadata, original, code, pairs, seed
    If code <> ViewNumber(key(1, 1)) Or pairs <> ViewNumber(key(1, 3)) Or seed <> ViewNumber(key(1, 4)) Then
        Err.Raise ENGINE_ERROR, "EngineMarketRows", "Path key no longer matches its trial."
    End If
    If pairs <> EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_PAIRS, 1) Or _
            seed <> EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_SEED, 1) Then
        Err.Raise ENGINE_ERROR, "EngineMarketRows", "The market settings changed."
    End If
    age = EnginePlan_Number(8)
    calendarYear = 2026
    If EnginePlan_Has(130) Then calendarYear = EnginePlan_Whole(EnginePlan_Number(130))
    n = EnginePlan_Count(ViewNumber(original(1, 33)) - age)
    If n < 1 Or n > 125 Then Err.Raise ENGINE_ERROR, "EngineMarketRows", "Invalid path horizon."
    biggest = EngineMath_LargestDouble()
    smallest = 1
    For j = 1 To 1022
        smallest = smallest * 0.5
    Next j
    saved = MarketAmount(ViewNumber(original(1, 160)), smallest, biggest, "the market trials", at, 160)
    prior = ViewNumber(block(1, 3))
    If Not SameSavedAmount(prior, saved) Then Err.Raise ENGINE_ERROR, "EngineMarketRows", "Wrong path opening."
    For k = 1 To n
        If ViewNumber(block(k, 1)) <> age + k Or ViewNumber(block(k, 2)) <> calendarYear + k Then
            Err.Raise ENGINE_ERROR, "EngineMarketRows", "Wrong path calendar."
        End If
        If ViewNumber(block(k, 3)) <> prior Then Err.Raise ENGINE_ERROR, "EngineMarketRows", "Wrong prior close."
        saved = MarketAmount(ViewNumber(original(1, 34 + k)), smallest, biggest, "the market trials", at, 34 + k)
        If Not SameSavedAmount(ViewNumber(block(k, 4)), saved) Then Err.Raise ENGINE_ERROR, "EngineMarketRows", "Wrong real close."
        prior = ViewNumber(block(k, 5))
        saved = MarketAmount(ViewNumber(original(1, 160 + k)), smallest, biggest, "the market trials", at, 160 + k)
        If Not SameSavedAmount(prior, saved) Then Err.Raise ENGINE_ERROR, "EngineMarketRows", "Wrong nominal close."
        If ViewNumber(block(k, 6)) < 0 Or ViewNumber(block(k, 7)) < 0 Then
            Err.Raise ENGINE_ERROR, "EngineMarketRows", "Negative path shortfall or spending cut."
        End If
        shortFlag = ViewNumber(block(k, 8))
        If shortFlag <> 0 And shortFlag <> 1 Then Err.Raise ENGINE_ERROR, "EngineMarketRows", "Invalid short flag."
    Next k
    For k = n + 1 To 125
        For j = 1 To 8
            If Not IsEmpty(block(k, j)) Then Err.Raise ENGINE_ERROR, "EngineMarketRows", "Unexpected trailing year."
        Next j
    Next k
End Sub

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

' Rule: preserve all bits for transport, including signed zero. Refuse an unrepresentable financial amount.
' Source: record:parity-contract
' Python: cell_numbers:refuse_subnormal
Private Function MarketAmount(ByVal amount As Double, ByVal smallest As Double, ByVal largest As Double, _
        ByVal sheetLabel As String, ByVal rowIndex As Long, ByVal colIndex As Long) As Double
    If Not (Abs(amount) <= largest) Or (amount <> 0 And Abs(amount) < smallest) Then
        Err.Raise ENGINE_ERROR, "EngineMarketRows", "Invalid amount on " & sheetLabel & " at row " & _
                  CStr(rowIndex + 7) & " column " & CStr(colIndex) & "."
    End If
    MarketAmount = amount
End Function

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
            If present(j) Then trials(i, j - 1) = MarketAmount(fields(j), smallest, largest, "Risk_Trials", i, j)
        Next j
        trials(i, TRIAL_WIDTH) = liveContext
    Next i
    blocks(1) = trials
    blocks(2) = ids
End Sub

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
                audits(i, place) = MarketAmount(values(k, j), smallest, largest, "Funding_Path_Data", i, place + 1)
            Next j
        Next k
        audits(i, AUDIT_WIDTH) = liveContext
    Next i
    blocks(5) = audits
    blocks(6) = ids
End Sub

' Rule: preserve the exact batch timestamp and seed. Z8 is never part of an ordinary write block.
' Source: record:how-the-vba-engine-is-checked-decision-a9
' Python: native_bootstrap:build_captures
Private Sub MarketMetadata(ByVal pairs As Long, ByVal seed As Double, ByVal stamp As Double, ByRef blocks() As Variant)
    Dim header(1 To 2, 1 To 1) As Variant
    Dim details(1 To 3, 1 To 1) As Variant
    header(1, 1) = "complete"
    header(2, 1) = stamp
    details(1, 1) = BatchCaption(pairs)
    details(2, 1) = CDbl(pairs)
    details(3, 1) = seed
    blocks(3) = header
    blocks(4) = details
End Sub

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

Attribute VB_Name = "EngineMarket"
Option Explicit

' Rule: check the pair count before any arithmetic on the caller's count or index.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub CheckPairs(ByVal pairs As Long)
    If pairs < 1 Or pairs > PATH_PAIRS_LIMIT Then Err.Raise ENGINE_ERROR, "EngineMarket", "Invalid pair count."
End Sub

' Rule: execute a fixed trial and its flexible leg together, then all three groups of stress cases.
' Source: record:how-the-vba-engine-is-checked-decision-a9
' Python: native_bootstrap:build_captures
Public Function EngineMarket_Code(ByVal pairs As Long, ByVal ordinal As Long) As Long
    Dim offset As Long
    Dim two As Long
    CheckPairs pairs
    two = 2
    If ordinal < 1 Or ordinal > pairs + pairs + PATH_RETURN_STRESSES + PATH_RETURN_STRESSES + PATH_FIXED_STRESSES Then
        Err.Raise ENGINE_ERROR, "EngineMarket", "Path outside the batch."
    End If
    offset = ordinal - pairs - pairs - 1
    If offset < 0 Then
        EngineMarket_Code = (ordinal + 1) \ two
        If ordinal Mod two = 0 Then EngineMarket_Code = EngineMarket_Code + PATH_FLEXIBLE
    ElseIf offset < PATH_RETURN_STRESSES Then
        EngineMarket_Code = PATH_RETURN_STRESS + offset
    ElseIf offset < PATH_RETURN_STRESSES + PATH_RETURN_STRESSES Then
        EngineMarket_Code = PATH_FLEXIBLE_STRESS + offset - PATH_RETURN_STRESSES
    Else
        EngineMarket_Code = PATH_FIXED_STRESS + offset - PATH_RETURN_STRESSES - PATH_RETURN_STRESSES
    End If
End Function

' Rule: write separate fixed and flexible groups. Only codes in this batch have a stored position.
' Source: record:how-the-vba-engine-is-checked-decision-a9
' Python: risk_engine.market:path_specs
Public Function EngineMarket_Position(ByVal pairs As Long, ByVal code As Long) As Long
    CheckPairs pairs
    If code >= 1 And code <= pairs Then
        EngineMarket_Position = code
    ElseIf code > PATH_FLEXIBLE And code <= PATH_FLEXIBLE + pairs Then
        EngineMarket_Position = pairs + code - PATH_FLEXIBLE
    ElseIf code >= PATH_RETURN_STRESS And code < PATH_RETURN_STRESS + PATH_RETURN_STRESSES Then
        EngineMarket_Position = pairs + pairs + 1 + code - PATH_RETURN_STRESS
    ElseIf code >= PATH_FLEXIBLE_STRESS And code < PATH_FLEXIBLE_STRESS + PATH_RETURN_STRESSES Then
        EngineMarket_Position = pairs + pairs + PATH_RETURN_STRESSES + 1 + code - PATH_FLEXIBLE_STRESS
    ElseIf code >= PATH_FIXED_STRESS And code < PATH_FIXED_STRESS + PATH_FIXED_STRESSES Then
        EngineMarket_Position = pairs + pairs + PATH_RETURN_STRESSES + PATH_RETURN_STRESSES + 1 + code - PATH_FIXED_STRESS
    Else
        Err.Raise ENGINE_ERROR, "EngineMarket", "Code outside the batch."
    End If
End Function

Attribute VB_Name = "EngineMarketNotice"
Option Explicit

' Whether it is time to show progress again.
' Rule: wait a quarter second between progress updates, allowing for Timer wrapping at midnight.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Public Function EngineMarketNotice_YieldDue(ByVal previousTick As Double, ByVal currentTick As Double) As Boolean
    Dim elapsed As Double
    elapsed = currentTick - previousTick
    If elapsed < 0 Then elapsed = elapsed + 86400
    EngineMarketNotice_YieldDue = (elapsed >= 0.25)
End Function

' The sentence about paths that need review, or nothing.
' Rule: put the first review ahead of any subsequent refusal, cancellation or failure.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function ReviewNotice(ByRef report() As Long) As String
    Dim amount As String
    Dim passName As String
    If report(MB_REVIEWS) = 0 Then Exit Function
    amount = CStr(report(MB_REVIEWS)) & " paths need"
    If report(MB_REVIEWS) = 1 Then amount = "1 path needs"
    passName = "without conversion"
    If report(MB_CONVERT) = 1 Then passName = "with conversion"
    ReviewNotice = amount & " review so far. First review on path " & CStr(report(MB_FIRST_CODE)) & _
        " in " & CStr(report(MB_FIRST_YEAR)) & ", rule " & CStr(report(MB_RULE)) & _
        ", piece " & CStr(report(MB_PIECE)) & ", pass " & passName & ", detail " & CStr(report(MB_DETAIL)) & ". "
End Function

' The sentence that says why and where the batch stopped.
' Rule: distinguish funding refusals from runtime errors even when their numeric codes coincide.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function StopNotice(ByRef report() As Long, ByVal note As String) As String
    Dim location As String
    Dim reason As String
    location = "path " & CStr(report(MB_STOP_CODE))
    If report(MB_STOP_YEAR) > 0 Then location = location & " in " & CStr(report(MB_STOP_YEAR))
    Select Case report(MB_STOP)
        Case MB_STOP_CANCEL
            If report(MB_STOP_CODE) = 0 Then
                StopNotice = "Cancelled before the first path. "
            Else
                StopNotice = "Cancelled after " & location & ". "
            End If
        Case MB_REFUSED
            reason = "NotPorted"
            If report(MB_REASON) = 18 Then reason = "SignedZero"
            StopNotice = "Refused " & location & " (" & reason & "). The workbook cannot calculate this case. "
        Case MB_FAULT
            reason = note
            If reason = "" And report(MB_REASON) = 19 Then reason = "DrawAboveCentLimit"
            StopNotice = "Failed on " & location & " (error " & CStr(report(MB_REASON)) & "). "
            If reason <> "" Then
                If Mid$(reason, Len(reason), 1) <> "." Then reason = reason & "."
                StopNotice = StopNotice & reason & " "
            End If
    End Select
End Function

' The message for a batch that wrote nothing.
' Rule: describe only terminal unwritten outcomes. No running, ready or invalid batch can claim publication.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Public Function EngineMarketNotice_Unwritten() As String
    Dim report() As Long
    Dim note As String
    EngineMarket_Snapshot report, note
    Select Case report(MB_STAGE)
        Case MB_INCOMPLETE, MB_FAILED, MB_CANCELLED
            EngineMarketNotice_Unwritten = ReviewNotice(report) & StopNotice(report, note) & "No cells changed. Any previous batch remains in place."
    End Select
End Function

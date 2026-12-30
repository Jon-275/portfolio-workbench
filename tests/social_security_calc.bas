Option Explicit

' LibreOffice driver of tests/test_social_security.py. It is never packaged, and it is not one of the modules
' the port-rule lint reads. It needs ParityCodec, ParityHarness and EngineSocialSecurity only.
'
' SocialSecurity_Run takes its folder from ENGINE_PARITY_DIR. values.txt holds the law figures and then the
' calls, one after another: the number of the function and its arguments (test_social_security.CALLS).
' actual.txt gets one ledger line for each call, "0 0 call function value", or the line "0 0 call 11 error"
' when the function refuses. started.txt is written first and done.txt last, and no dialog is shown.

Private Const REFUSED_FIELD As Long = 11

Private mMonths() As Double
Private mNumerators() As Double

' Read one table: its first key, its last key and its figures. Moves p past it.
Private Sub ReadTable(ByRef v() As Double, ByRef p As Long, ByRef figures() As Double)
    Dim first As Long
    Dim last As Long
    Dim k As Long
    first = CLng(v(p))
    last = CLng(v(p + 1))
    ReDim figures(first To last)
    For k = first To last
        figures(k) = v(p + 2 + k - first)
    Next k
    p = p + 3 + last - first
End Sub

' One 1 or 0 for a Boolean, as Python's float(bool).
Private Function OneOrZero(ByVal held As Boolean) As Double
    OneOrZero = 0
    If held Then OneOrZero = 1
End Function

' Answer the call at v(p). Moves p to the next call before the function runs, so a refusal loses no place.
Private Function Answer(ByRef v() As Double, ByRef p As Long, ByVal op As Long) As Double
    Dim a As Long
    a = p + 1
    Select Case op
        Case 1
            p = p + 2
            Answer = EngineSocialSecurity_FullRetirementMonths(CLng(v(a)), mMonths)
        Case 2
            p = p + 4
            Answer = EngineSocialSecurity_ClaimNumerator(CLng(v(a)), v(a + 1), v(a + 2), mNumerators)
        Case 3
            p = p + 4
            Answer = EngineSocialSecurity_ClaimAmount(v(a), CLng(v(a + 1)), v(a + 2))
        Case 4
            p = p + 5
            Answer = EngineSocialSecurity_Gross(v(a), CLng(v(a + 1)), v(a + 2), v(a + 3))
        Case 5
            p = p + 5
            Answer = EngineSocialSecurity_SurvivorGross(v(a), v(a + 1), v(a + 2), v(a + 3))
        Case 6
            p = p + 6
            Answer = EngineSocialSecurity_MonthlyExempt(v(a), v(a + 1), v(a + 2), v(a + 3), v(a + 4))
        Case 7
            p = p + 6
            Answer = OneOrZero(EngineSocialSecurity_Tested(v(a), v(a + 1), CLng(v(a + 2)), CLng(v(a + 3)), CLng(v(a + 4))))
        Case 8
            p = p + 11
            Answer = EngineSocialSecurity_Withheld(v(a), v(a + 1), CLng(v(a + 2)), CLng(v(a + 3)), CLng(v(a + 4)), _
                CLng(v(a + 5)), v(a + 6), v(a + 7), v(a + 8), v(a + 9))
        Case 9
            p = p + 3
            Answer = EngineSocialSecurity_Received(v(a), v(a + 1))
        Case 10
            p = p + 3
            Answer = EngineSocialSecurity_PrimaryShare(v(a), v(a + 1))
        Case Else
            Err.Raise 20799, "social_security_calc", "No function has this number."
    End Select
End Function

' The ledger line of one call. A refusal of the engine module is an answer; any other error ends the run.
Private Function LineOf(ByRef v() As Double, ByRef p As Long, ByVal callNumber As Long) As String
    Dim op As Long
    Dim value As Double
    Dim code As Long
    op = CLng(v(p))
    On Error GoTo Refused
    value = Answer(v, p, op)
    On Error GoTo 0
    LineOf = ParityCodec_LedgerLine(0, 0, callNumber, op, value)
    Exit Function
Refused:
    code = Err.Number
    Resume Told
Told:
    On Error GoTo 0
    If code <> SOCIAL_FAULT Then Err.Raise 20799, "social_security_calc", "Call " & CStr(callNumber) & " ended with error " & CStr(code)
    LineOf = ParityCodec_LedgerLine(0, 0, callNumber, REFUSED_FIELD, CDbl(code))
End Function

' Read the calls, answer each and write the ledger.
Private Sub RunCalls(ByVal folderName As String)
    Dim v() As Double
    Dim total As Long
    Dim p As Long
    Dim callNumber As Long
    Dim f As Integer
    ParityCodec_Begin folderName
    total = ParityCodec_ReadValues(folderName & "/values.txt", v)
    p = 1
    ReadTable v, p, mMonths
    ReadTable v, p, mNumerators
    f = FreeFile
    Open folderName & "/actual.txt" For Output As #f
    Do While p <= total
        callNumber = callNumber + 1
        Print #f, LineOf(v, p, callNumber)
    Loop
    Close #f
    ParityCodec_End
End Sub

' Headless entry point. Always leaves done.txt; error.txt names a failure.
Public Sub SocialSecurity_Run()
    Dim folderName As String
    Dim message As String
    folderName = Environ("ENGINE_PARITY_DIR")
    On Error GoTo Failed
    Parity_WriteText folderName & "/started.txt", "started"
    RunCalls folderName
    Parity_WriteText folderName & "/done.txt", "done"
    Exit Sub
Failed:
    message = "Error " & CStr(Err.Number) & ": " & Err.Description
    Resume Cleanup
Cleanup:
    On Error Resume Next
    Reset
    Parity_WriteText folderName & "/error.txt", message
    Parity_WriteText folderName & "/done.txt", "failed"
End Sub

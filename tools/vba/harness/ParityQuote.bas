Option Explicit

' The quote mode of the parity harness. Never packaged into the product workbook. Needs
' ParityCodec, ParityHarness and the engine's kernel modules (EngineSchedule, EngineDecimal,
' EngineState, EngineQuote), so it is installed only beside them.
'
' ParityQuote_Run takes its folder from the ENGINE_PARITY_DIR environment variable (headless
' LibreOffice). ParityQuote_RunIn takes it as an argument (Excel on the Mac). Both follow the
' rules of Parity_RunIn: started.txt first, every run-time error trapped, error.txt on a
' failure, done.txt last ("done" or "failed"), and no dialog. The manifest must name the
' mode quote and carry the digest ParityHarness holds for the quote field list.
'
'   quote   cases.txt holds, for each case, "case n count", count numbers in the exact
'           transport (one year's facts vector, tests/engine_quote_fixture.flatten), then
'           "requests m" and m lines "op convert side" and the draw. Op 1 is the plain quote
'           (EngineQuote_Plain), op 2 the local quote (EngineQuote_Local). actual.txt gets
'           ledger lines "case change request field value": the status under field 1, and
'           for a priced request every output; a local quote's nearest changes go under
'           change numbers 1 and up. Python wrote its answers to expected.txt the same way.
'
'   percents  when the manifest counts owner percents (count_percents above zero), each line
'           of percents.txt holds two owner amounts in the exact transport; percents_actual.txt
'           gets "k percent" a line from EngineDecimal_OwnerPercent, as Python wrote
'           percents_expected.txt from missouri_tax._primary_income_percent.

Private Const PARITY_QUOTE_REFUSED As Long = 20706
Private Const FIELD_STATUS As Long = 1
Private Const FIELD_PLAIN As Long = 1
Private Const FIELD_LOCAL As Long = 42
Private Const FIELD_CHANGE As Long = 49

Private mCase As Long
Private mRequest As Long

' Write the answer to one request to the open file.
Private Sub WriteAnswer(ByVal f As Integer, ByVal op As Long, ByVal status As Long)
    Dim k As Long
    Dim changes As Long
    Print #f, ParityCodec_LedgerLine(mCase, 0, mRequest, FIELD_STATUS, CDbl(status))
    If status <> 0 Then Exit Sub
    If op = 1 Then
        For k = 1 To QO_TOTAL
            Print #f, ParityCodec_LedgerLine(mCase, 0, mRequest, FIELD_PLAIN + k, EngineQuote_Out(k))
        Next k
        Exit Sub
    End If
    changes = EngineQuote_LocalChanges()
    Print #f, ParityCodec_LedgerLine(mCase, 0, mRequest, FIELD_LOCAL, EngineQuote_LocalValue())
    For k = 1 To 3
        Print #f, ParityCodec_LedgerLine(mCase, 0, mRequest, FIELD_LOCAL + k, EngineQuote_LocalPiece(k))
    Next k
    Print #f, ParityCodec_LedgerLine(mCase, 0, mRequest, FIELD_LOCAL + 4, EngineQuote_LocalDistance())
    If EngineQuote_LocalQuadratic() Then
        Print #f, ParityCodec_LedgerLine(mCase, 0, mRequest, FIELD_LOCAL + 5, 1)
    Else
        Print #f, ParityCodec_LedgerLine(mCase, 0, mRequest, FIELD_LOCAL + 5, 0)
    End If
    Print #f, ParityCodec_LedgerLine(mCase, 0, mRequest, FIELD_LOCAL + 6, CDbl(changes))
    For k = 1 To changes
        Print #f, ParityCodec_LedgerLine(mCase, k, mRequest, FIELD_CHANGE, EngineQuote_ChangeDistance(k))
        Print #f, ParityCodec_LedgerLine(mCase, k, mRequest, FIELD_CHANGE + 1, CDbl(EngineQuote_ChangeRule(k)))
        If EngineQuote_ChangeJump(k) Then
            Print #f, ParityCodec_LedgerLine(mCase, k, mRequest, FIELD_CHANGE + 2, 1)
        Else
            Print #f, ParityCodec_LedgerLine(mCase, k, mRequest, FIELD_CHANGE + 2, 0)
        End If
        Print #f, ParityCodec_LedgerLine(mCase, k, mRequest, FIELD_CHANGE + 3, CDbl(EngineQuote_ChangeOwner(k)))
    Next k
End Sub

' Answer every case of cases.txt into actual.txt. Returns the number of requests answered.
' Python: engine_quote_fixture.write_fixture wrote the cases and expected.txt.
Private Function RunCases(ByVal folderName As String) As Long
    Dim lines() As String
    Dim tokens() As String
    Dim values() As Double
    Dim total As Long
    Dim at As Long
    Dim count As Long
    Dim requests As Long
    Dim k As Long
    Dim op As Long
    Dim status As Long
    Dim answered As Long
    Dim f As Integer
    total = ParityCodec_ReadLines(folderName & "/cases.txt", lines)
    f = FreeFile
    Open folderName & "/actual.txt" For Output As #f
    at = 1
    answered = 0
    Do While at <= total
        tokens = Split(lines(at), " ")
        If UBound(tokens) <> 2 Or tokens(0) <> "case" Then
            Err.Raise PARITY_QUOTE_REFUSED, "ParityQuote", "Not a case line: " & lines(at)
        End If
        mCase = ParityCodec_Whole(tokens(1))
        mRequest = 0
        count = ParityCodec_Whole(tokens(2))
        If at + count + 1 > total Then Err.Raise PARITY_QUOTE_REFUSED, "ParityQuote", "A case ends early."
        ReDim values(1 To count)
        For k = 1 To count
            tokens = Split(lines(at + k), " ")
            values(k) = ParityCodec_FromTokens(tokens, 0)
        Next k
        at = at + count + 1
        EngineQuote_Load values, count
        tokens = Split(lines(at), " ")
        If UBound(tokens) <> 1 Or tokens(0) <> "requests" Then
            Err.Raise PARITY_QUOTE_REFUSED, "ParityQuote", "Not a requests line: " & lines(at)
        End If
        requests = ParityCodec_Whole(tokens(1))
        If at + requests > total Then Err.Raise PARITY_QUOTE_REFUSED, "ParityQuote", "A case's requests end early."
        For k = 1 To requests
            mRequest = k
            tokens = Split(lines(at + k), " ")
            If UBound(tokens) <> 6 Then Err.Raise PARITY_QUOTE_REFUSED, "ParityQuote", "Not a request: " & lines(at + k)
            op = ParityCodec_Whole(tokens(0))
            If op = 1 Then
                status = EngineQuote_Plain(ParityCodec_FromTokens(tokens, 3), (ParityCodec_Whole(tokens(1)) = 1))
            Else
                status = EngineQuote_Local(ParityCodec_FromTokens(tokens, 3), (ParityCodec_Whole(tokens(1)) = 1), _
                                           ParityCodec_Whole(tokens(2)))
            End If
            WriteAnswer f, op, status
            answered = answered + 1
        Next k
        at = at + requests + 1
    Loop
    Close #f
    RunCases = answered
End Function

' How many owner percents the manifest counts; none when it has no such line.
Private Function PercentTotal(ByVal folderName As String) As Long
    Dim lines() As String
    Dim total As Long
    Dim k As Long
    PercentTotal = 0
    total = ParityCodec_ReadLines(folderName & "/manifest.txt", lines)
    For k = 1 To total
        If Left(lines(k), 15) = "count_percents " Then PercentTotal = ParityCodec_Whole(Mid(lines(k), 16))
    Next k
End Function

' Answer every pair of owner amounts of percents.txt into percents_actual.txt.
' Python: engine_quote_fixture.write_percents wrote the pairs and compare_percents reads the answers.
Private Sub RunPercents(ByVal folderName As String, ByVal expected As Long)
    Dim lines() As String
    Dim tokens() As String
    Dim total As Long
    Dim k As Long
    Dim f As Integer
    total = ParityCodec_ReadLines(folderName & "/percents.txt", lines)
    If total <> expected Then Err.Raise PARITY_QUOTE_REFUSED, "ParityQuote", "percents.txt does not hold the count of the manifest."
    f = FreeFile
    Open folderName & "/percents_actual.txt" For Output As #f
    For k = 1 To total
        mRequest = k
        tokens = Split(lines(k), " ")
        If UBound(tokens) <> 7 Then Err.Raise PARITY_QUOTE_REFUSED, "ParityQuote", "Not a pair of amounts: " & lines(k)
        Print #f, CStr(k) & " " & CStr(EngineDecimal_OwnerPercent(ParityCodec_FromTokens(tokens, 0), _
                                                                   ParityCodec_FromTokens(tokens, 4)))
    Next k
    Close #f
End Sub

' Run the quote mode in the given folder. Always leaves done.txt; error.txt names a failure.
Public Sub ParityQuote_RunIn(ByVal folderName As String)
    Dim message As String
    Dim modeName As String
    Dim answered As Long
    On Error GoTo Failed
    mCase = 0
    mRequest = 0
    Parity_WriteText folderName & "/started.txt", "started"
    modeName = Parity_ReadMode(folderName)
    If modeName <> "quote" Then
        Err.Raise PARITY_QUOTE_REFUSED, "ParityQuote", "ParityQuote_Run runs the mode quote only, not " & modeName & "."
    End If
    ParityCodec_Begin folderName
    answered = RunCases(folderName)
    mCase = 0
    If PercentTotal(folderName) > 0 Then RunPercents folderName, PercentTotal(folderName)
    ParityCodec_End
    Parity_WriteText folderName & "/answered.txt", CStr(answered)
    Parity_WriteText folderName & "/done.txt", "done"
    Exit Sub
Failed:
    message = "Error " & CStr(Err.Number) & ": " & Err.Description & " (case " & CStr(mCase) & _
        ", request " & CStr(mRequest) & ")"
    Resume Cleanup
Cleanup:
    On Error Resume Next
    Reset
    ParityCodec_End
    Parity_WriteText folderName & "/error.txt", message
    Parity_WriteText folderName & "/done.txt", "failed"
End Sub

' Headless entry point: the folder comes from the environment.
' Python: engine_quote_fixture.run_quote starts it.
Public Sub ParityQuote_Run()
    ParityQuote_RunIn Environ("ENGINE_PARITY_DIR")
End Sub

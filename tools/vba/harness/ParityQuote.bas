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
'
'   digits  when the manifest counts digit values (count_digits above zero), each line of
'           digits.txt holds one double above zero in the exact transport; digits_actual.txt
'           gets "k digits power" a line from EngineDecimal_Shortest, as Python wrote
'           digits_expected.txt from repr.
'
'   policy  (unit K-4a, invariant I7) the manifest names the mode policy and carries the
'           digest ParityHarness holds for the policy field list. state_law.txt holds the
'           state law constants (EngineStatePolicy_SetLaw). For each household folder
'           households.txt lists: state.txt names the jurisdiction and the policy version on
'           two lines, resolved by EngineStatePolicy_Resolve; inputs.txt is read into the
'           typed store and the plan loaded, as the facts mode does; on the entered rate
'           (path 0) and the Samples path (path 1) the facts, the federal policy and the state
'           policy are built, and actual.txt gets ledger lines "path schedule year field
'           value": the year's status under field 1 and, for a priced year, its federal
'           policy values and its state policy values (schedule 0), then each state schedule's
'           numbers under schedule 1 and up. admitted.txt gets "household 1" when a workbook
'           can name the policy, else "household 0". Python wrote expected.txt and
'           admitted_expected.txt the same way (tests/engine_policy_fixture.py).
'
'   chained (design section 4.2, the chained leg) a quote-mode manifest that counts chained
'           households (chained_households above zero). state_law.txt holds the state law; for
'           each household folder of households.txt, inputs.txt and state.txt are loaded as the
'           policy mode loads them and the facts, federal policy and state policy are built on the
'           entered rate (path 0). The household's cases.txt is read as in mode quote, each case
'           line also naming its calendar year: every place of the vector VBA builds itself is
'           written from its own facts and policy (ChainVector), the vector goes to vector.txt as
'           ledger lines "case 0 place 0 value", and the requests are answered into the household's
'           actual.txt, again.txt and purity.txt. Python: tests/engine_chained_fixture.py.

Private Const PARITY_QUOTE_REFUSED As Long = 20706
Private Const FIELD_STATUS As Long = 1
Private Const FIELD_PLAIN As Long = 1
Private Const FIELD_LOCAL As Long = 42
Private Const FIELD_CHANGE As Long = 50
' Every this many requests is answered twice; the second answer goes to again.txt (invariant I6).
Private Const AGAIN_EVERY As Long = 10

Private mCase As Long
Private mRequest As Long
Private mHousehold As String
Private mFile As Integer
' True in the chained leg: each case line names its year, and VBA builds the vector's own places.
Private mChained As Boolean

' Write the answer to one request to the open file; check is the local quote's self-check (I3).
' Rule: every compared field is written and must be equal bit for bit.
' Source: record:parity-contract
Private Sub WriteAnswer(ByVal f As Integer, ByVal op As Long, ByVal status As Long, ByVal check As Long)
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
    Print #f, ParityCodec_LedgerLine(mCase, 0, mRequest, FIELD_LOCAL + 7, CDbl(check))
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

' Answer one request and write the answer to the open file f.
' Rule: both engines answer the same request and every field must be equal.
' Source: record:parity-contract
' Python: engine_quote_fixture:expected_answer
Private Sub Answer(ByVal f As Integer, ByVal op As Long, ByVal convert As Boolean, ByVal side As Long, ByVal draw As Double)
    Dim status As Long
    Dim check As Long
    check = 0
    If op = 1 Then
        status = EngineQuote_Plain(draw, convert)
    Else
        status = EngineQuote_Local(draw, convert, side)
        If status = 0 Then check = EngineQuote_SelfCheck(draw, convert, side)
    End If
    WriteAnswer f, op, status, check
End Sub

' Answer every case of cases.txt into actual.txt. Returns the number of requests answered.
' Every AGAIN_EVERY-th request is answered a second time into again.txt, and after each case's
' requests purity.txt gets "case 1" when its facts and schedules are as the load left them, else
' "case 0" (invariant I6). In Python: engine_quote_fixture.write_fixture wrote the cases and expected.txt.
' Rule: the engine must answer every request that the fixture holds, or the comparison fails.
' Source: record:harness-results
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
    Dim answered As Long
    Dim f As Integer
    Dim fAgain As Integer
    Dim fPure As Integer
    Dim fVector As Integer
    Dim calendarYear As Long
    Dim chained() As Double
    Dim chainedCount As Long
    total = ParityCodec_ReadLines(folderName & "/cases.txt", lines)
    f = FreeFile
    Open folderName & "/actual.txt" For Output As #f
    fAgain = FreeFile
    Open folderName & "/again.txt" For Output As #fAgain
    fPure = FreeFile
    Open folderName & "/purity.txt" For Output As #fPure
    If mChained Then
        fVector = FreeFile
        Open folderName & "/vector.txt" For Output As #fVector
    End If
    at = 1
    answered = 0
    Do While at <= total
        tokens = Split(lines(at), " ")
        If (mChained And UBound(tokens) <> 3) Or (Not mChained And UBound(tokens) <> 2) Or tokens(0) <> "case" Then
            Err.Raise PARITY_QUOTE_REFUSED, "ParityQuote", "Not a case line: " & lines(at)
        End If
        If mChained Then calendarYear = ParityCodec_Whole(tokens(3))
        mCase = ParityCodec_Whole(tokens(1))
        mRequest = 0
        count = ParityCodec_Whole(tokens(2))
        If count < 1 Or count > total - at - 1 Then Err.Raise PARITY_QUOTE_REFUSED, "ParityQuote", "A case ends early."
        If mChained And count < QF_TOTAL Then Err.Raise PARITY_QUOTE_REFUSED, "ParityQuote", "Short chained vector."
        ReDim values(1 To count)
        For k = 1 To count
            tokens = Split(lines(at + k), " ")
            If UBound(tokens) <> 3 Then Err.Raise PARITY_QUOTE_REFUSED, "ParityQuote", "Not one case value."
            values(k) = ParityCodec_FromTokens(tokens, 0)
        Next k
        at = at + count + 1
        If mChained Then
            chainedCount = ChainVector(values, calendarYear, chained)
            For k = 1 To chainedCount
                Print #fVector, ParityCodec_LedgerLine(mCase, 0, k, 0, chained(k))
            Next k
            EngineQuote_Load chained, chainedCount
        Else
            EngineQuote_Load values, count
        End If
        tokens = Split(lines(at), " ")
        If UBound(tokens) <> 1 Or tokens(0) <> "requests" Then
            Err.Raise PARITY_QUOTE_REFUSED, "ParityQuote", "Not a requests line: " & lines(at)
        End If
        requests = ParityCodec_Whole(tokens(1))
        If requests < 0 Or requests > total - at Then Err.Raise PARITY_QUOTE_REFUSED, "ParityQuote", "A case's requests end early."
        For k = 1 To requests
            mRequest = k
            tokens = Split(lines(at + k), " ")
            If UBound(tokens) <> 6 Then Err.Raise PARITY_QUOTE_REFUSED, "ParityQuote", "Not a request: " & lines(at + k)
            op = ParityCodec_Whole(tokens(0))
            Answer f, op, (ParityCodec_Whole(tokens(1)) = 1), ParityCodec_Whole(tokens(2)), ParityCodec_FromTokens(tokens, 3)
            If k Mod AGAIN_EVERY = 0 Then
                Answer fAgain, op, (ParityCodec_Whole(tokens(1)) = 1), ParityCodec_Whole(tokens(2)), _
                       ParityCodec_FromTokens(tokens, 3)
            End If
            answered = answered + 1
        Next k
        If EngineQuote_Pure() Then
            Print #fPure, CStr(mCase) & " 1"
        Else
            Print #fPure, CStr(mCase) & " 0"
        End If
        If requests = total - at Then Exit Do
        at = at + requests + 1
    Loop
    If mChained Then Close #fVector
    Close #fPure
    Close #fAgain
    Close #f
    RunCases = answered
End Function

' The chained leg's vector of one recorded year: Python's vector (py) with every place VBA builds itself written
' from its own year facts (EngineFacts), federal policy (EnginePolicy) and state policy (EngineStatePolicy), then the
' bracket charts and the state schedules from the policy (EngineYear_PolicyPlaces, unit K-5e). The other places (the
' walk's balances and cash, which EngineYear_Open builds, and the transport's constants) stay as Python wrote them.
' Returns the vector's length.
' Rule: the chained leg builds the quote facts from the engine's own year facts and policies.
' Source: record:confirmed-payroll-results-k-3p
' Python: engine_chained_fixture:chained_vector
Private Function ChainVector(ByRef py() As Double, ByVal calendarYear As Long, ByRef v() As Double) As Long
    Dim k As Long
    Dim y As Long
    Dim j As Long
    k = 0
    For y = 1 To EngineFacts_YearTotal()
        If CLng(EngineFacts_Year(y, FACT_YEAR)) = calendarYear Then k = y
    Next y
    If k = 0 Then Err.Raise PARITY_QUOTE_REFUSED, "ParityQuote", "The plan has no year " & CStr(calendarYear) & "."
    If EngineStatePolicy_Status(k) <> PS_PRICED Then
        Err.Raise PARITY_QUOTE_REFUSED, "ParityQuote", "The state policy refuses year " & CStr(calendarYear) & "."
    End If
    ReDim v(1 To QF_TOTAL)
    For j = 1 To QF_TOTAL
        v(j) = py(j)
    Next j
    ChainVector = EngineYear_PolicyPlaces(k, v)
End Function

' Build one household's facts and policy on the entered rate and answer its cases (the chained leg).
' In Python: engine_chained_fixture.write_fixture wrote the folder.
' Rule: the chained leg loads the entered inputs and builds its own facts and policies.
' Source: record:confirmed-payroll-results-k-3p
Private Function RunChainedHousehold(ByVal folderName As String, ByVal householdName As String) As Long
    Dim lines() As String
    Dim code As Long
    mHousehold = householdName
    If ParityCodec_ReadLines(folderName & "/" & householdName & "/state.txt", lines) <> 2 Then
        Err.Raise PARITY_QUOTE_REFUSED, "ParityQuote", "state.txt must hold a jurisdiction and a version."
    End If
    code = EngineStatePolicy_Resolve(lines(1), lines(2))
    ParityLoader_ReadBlocks folderName & "/" & householdName & "/inputs.txt"
    EnginePlan_Load
    EngineStatePolicy_Select code
    EngineFacts_Build False
    EnginePolicy_Build
    EngineStatePolicy_Build
    RunChainedHousehold = RunCases(folderName & "/" & householdName)
End Function

' The chained leg: set the state law, then answer every listed household's cases in list order. Returns the requests.
' Rule: the chained leg loads the entered inputs and builds its own facts and policies.
' Source: record:confirmed-payroll-results-k-3p
Private Function RunChained(ByVal folderName As String) As Long
    Dim law() As Double
    Dim total As Long
    Dim listed() As String
    Dim k As Long
    Dim answered As Long
    total = ParityCodec_ReadValues(folderName & "/state_law.txt", law)
    EngineStatePolicy_SetLaw law, total
    total = ParityCodec_ReadLines(folderName & "/households.txt", listed)
    answered = 0
    mChained = True
    For k = 1 To total
        If listed(k) = "" Then Err.Raise PARITY_QUOTE_REFUSED, "ParityQuote", "The household list holds a blank line."
        answered = answered + RunChainedHousehold(folderName, listed(k))
    Next k
    mChained = False
    mHousehold = ""
    EngineStatePolicy_Select SP_NONE
    RunChained = answered
End Function

' How many items the manifest counts under one name (count_percents, count_digits); none when it has no such line.
' Rule: a comparison of no values is never a pass, so the counts travel with the files.
' Source: record:harness-results
Private Function ManifestCount(ByVal folderName As String, ByVal countName As String) As Long
    Dim lines() As String
    Dim total As Long
    Dim k As Long
    ManifestCount = 0
    total = ParityCodec_ReadLines(folderName & "/manifest.txt", lines)
    For k = 1 To total
        If Left(lines(k), Len(countName) + 1) = countName & " " Then
            ManifestCount = ParityCodec_Whole(Mid(lines(k), Len(countName) + 2))
        End If
    Next k
End Function

' Answer every pair of owner amounts of percents.txt into percents_actual.txt.
' In Python: engine_quote_fixture.write_percents wrote the pairs and compare_percents reads the answers.
' Rule: both engines answer the same request and every answer must be equal.
' Source: record:parity-contract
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

' The digits of one shortest decimal as text: the limbs from the highest, each but the first padded to 7 digits.
' Rule: the digits are compared as whole limbs, never as a printed number.
' Source: record:vba-port-rules
Private Function DigitText(ByVal limbs As Long) As String
    Dim k As Long
    Dim text As String
    Dim part As String
    text = CStr(EngineDecimal_DigitLimb(limbs - 1))
    For k = limbs - 2 To 0 Step -1
        part = CStr(EngineDecimal_DigitLimb(k))
        text = text & String(7 - Len(part), "0") & part
    Next k
    DigitText = text
End Function

' Answer every value of digits.txt with its shortest decimal into digits_actual.txt.
' In Python: engine_quote_fixture.write_digits wrote the values and compare_digits reads the answers.
' Rule: both engines answer the same request and every answer must be equal.
' Source: record:parity-contract
Private Sub RunDigits(ByVal folderName As String, ByVal expected As Long)
    Dim lines() As String
    Dim tokens() As String
    Dim total As Long
    Dim k As Long
    Dim limbs As Long
    Dim power As Long
    Dim f As Integer
    total = ParityCodec_ReadLines(folderName & "/digits.txt", lines)
    If total <> expected Then Err.Raise PARITY_QUOTE_REFUSED, "ParityQuote", "digits.txt does not hold the count of the manifest."
    f = FreeFile
    Open folderName & "/digits_actual.txt" For Output As #f
    For k = 1 To total
        mRequest = k
        tokens = Split(lines(k), " ")
        If UBound(tokens) <> 3 Then Err.Raise PARITY_QUOTE_REFUSED, "ParityQuote", "Not one value: " & lines(k)
        power = EngineDecimal_Shortest(ParityCodec_FromTokens(tokens, 0), limbs)
        Print #f, CStr(k) & " " & DigitText(limbs) & " " & CStr(power)
    Next k
    Close #f
End Sub

' Write one path of the plan now loaded: each year's status, federal and state policy values and schedules.
' Rule: every compared field is written and must be equal bit for bit.
' Source: record:parity-contract
' Python: engine_policy_fixture:expected_path
Private Sub WritePolicyPath(ByVal f As Integer, ByVal pathIndex As Long)
    Dim k As Long
    Dim place As Long
    Dim s As Long
    Dim n As Long
    Dim j As Long
    Dim calendarYear As Long
    Dim status As Long
    Dim schedules As Long
    EngineFacts_Build (pathIndex = 1)
    EnginePolicy_Build
    EngineStatePolicy_Build
    For k = 1 To EngineFacts_YearTotal()
        calendarYear = CLng(EngineFacts_Year(k, FACT_YEAR))
        status = EngineStatePolicy_Status(k)
        Print #f, ParityCodec_LedgerLine(pathIndex, 0, calendarYear, 1, CDbl(status))
        If status = PS_PRICED Then
            For place = 1 To POLICY_TOTAL
                Print #f, ParityCodec_LedgerLine(pathIndex, 0, calendarYear, 1 + place, EnginePolicy_Value(k, place))
            Next place
            For place = 1 To SPV_TOTAL
                Print #f, ParityCodec_LedgerLine(pathIndex, 0, calendarYear, 1 + POLICY_TOTAL + place, _
                    EngineStatePolicy_Value(k, place))
            Next place
            schedules = CLng(EngineStatePolicy_Value(k, SPV_SCHEDULE_COUNT))
            For s = 1 To schedules
                n = EngineStatePolicy_Schedule(k, s)
                For j = 1 To n
                    Print #f, ParityCodec_LedgerLine(pathIndex, s, calendarYear, j, EngineStatePolicy_Row(j))
                Next j
            Next s
        End If
    Next k
End Sub

' Price the policy of one household folder into its actual.txt and say in admitted.txt whether a workbook can
' name its state policy. In Python: engine_policy_fixture.export_household.
' Rule: both engines build the policy from the same entered inputs.
' Source: record:parity-contract
Private Sub RunPolicyHousehold(ByVal folderName As String, ByVal householdName As String, ByVal fAdmitted As Integer)
    Dim lines() As String
    Dim code As Long
    mHousehold = householdName
    If ParityCodec_ReadLines(folderName & "/" & householdName & "/state.txt", lines) <> 2 Then
        Err.Raise PARITY_QUOTE_REFUSED, "ParityQuote", "state.txt must hold a jurisdiction and a version."
    End If
    code = EngineStatePolicy_Resolve(lines(1), lines(2))
    ParityLoader_ReadBlocks folderName & "/" & householdName & "/inputs.txt"
    EnginePlan_Load
    EngineStatePolicy_Select code
    mFile = FreeFile
    Open folderName & "/" & householdName & "/actual.txt" For Output As #mFile
    WritePolicyPath mFile, 0
    WritePolicyPath mFile, 1
    Close #mFile
    mFile = 0
    If EngineStatePolicy_Admitted(code) Then
        Print #fAdmitted, householdName & " 1"
    Else
        Print #fAdmitted, householdName & " 0"
    End If
End Sub

' Mode policy: set the state law, then price every listed household in list order. Returns how many.
' Rule: both engines build the policy from the same entered inputs.
' Source: record:parity-contract
Private Function RunPolicy(ByVal folderName As String) As Long
    Dim law() As Double
    Dim total As Long
    Dim listed() As String
    Dim k As Long
    Dim fAdmitted As Integer
    total = ParityCodec_ReadValues(folderName & "/state_law.txt", law)
    EngineStatePolicy_SetLaw law, total
    total = ParityCodec_ReadLines(folderName & "/households.txt", listed)
    fAdmitted = FreeFile
    Open folderName & "/admitted.txt" For Output As #fAdmitted
    For k = 1 To total
        If listed(k) = "" Then Err.Raise PARITY_QUOTE_REFUSED, "ParityQuote", "The household list holds a blank line."
        RunPolicyHousehold folderName, listed(k), fAdmitted
    Next k
    Close #fAdmitted
    mHousehold = ""
    EngineStatePolicy_Select SP_NONE
    RunPolicy = total
End Function

' Run the quote or the policy mode in the given folder. Always leaves done.txt; error.txt names a failure.
' Rule: an entry point traps its errors, writes a result file and a done file, and shows no dialog.
' Source: record:vba-port-rules
Public Sub ParityQuote_RunIn(ByVal folderName As String)
    Dim message As String
    Dim modeName As String
    Dim answered As Long
    Dim counted As Long
    On Error GoTo Failed
    mCase = 0
    mRequest = 0
    mHousehold = ""
    Parity_WriteText folderName & "/started.txt", "started"
    modeName = Parity_ReadMode(folderName)
    If modeName <> "quote" And modeName <> "policy" Then
        Err.Raise PARITY_QUOTE_REFUSED, "ParityQuote", "ParityQuote_Run runs the modes quote and policy, not " & modeName & "."
    End If
    ParityCodec_Begin folderName
    mChained = False
    If modeName = "quote" And ManifestCount(folderName, "chained_households") > 0 Then
        answered = RunChained(folderName)
        ParityCodec_End
        Parity_WriteText folderName & "/answered.txt", CStr(answered)
        Parity_WriteText folderName & "/done.txt", "done"
        Exit Sub
    End If
    If modeName = "policy" Then
        answered = RunPolicy(folderName)
        ParityCodec_End
        Parity_WriteText folderName & "/answered.txt", CStr(answered)
        Parity_WriteText folderName & "/done.txt", "done"
        Exit Sub
    End If
    answered = RunCases(folderName)
    mCase = 0
    counted = ManifestCount(folderName, "count_percents")
    If counted > 0 Then RunPercents folderName, counted
    counted = ManifestCount(folderName, "count_digits")
    If counted > 0 Then RunDigits folderName, counted
    ParityCodec_End
    Parity_WriteText folderName & "/answered.txt", CStr(answered)
    Parity_WriteText folderName & "/done.txt", "done"
    Exit Sub
Failed:
    message = "Error " & CStr(Err.Number) & ": " & Err.Description & " (case " & CStr(mCase) & _
        ", request " & CStr(mRequest) & ")"
    If mHousehold <> "" Then message = message & " (household " & mHousehold & ")"
    Resume Cleanup
Cleanup:
    On Error Resume Next
    mChained = False
    Reset
    Kill folderName & "/answered.txt"
    If modeName = "quote" Then
        Kill folderName & "/actual.txt"
        Kill folderName & "/again.txt"
        Kill folderName & "/purity.txt"
        Kill folderName & "/percents_actual.txt"
        Kill folderName & "/digits_actual.txt"
    End If
    ParityCodec_End
    Parity_WriteText folderName & "/error.txt", message
    Parity_WriteText folderName & "/done.txt", "failed"
End Sub

' Headless entry point: the folder comes from the environment.
' In Python: engine_quote_fixture.run_quote starts it.
' Rule: the harness installs the modules in a throwaway profile and starts them by a macro URL.
' Source: record:how-it-runs
Public Sub ParityQuote_Run()
    ParityQuote_RunIn Environ("ENGINE_PARITY_DIR")
End Sub

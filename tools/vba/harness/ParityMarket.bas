Option Explicit

' The market modes of the parity harness (unit K-7a, design r3/design-k7.md). Never packaged into the product
' workbook. Needs ParityCodec, ParityHarness and the engine's kernel modules (EngineMath, EngineRandom,
' EnginePaths), so it is installed only beside them.
'
' ParityMarket_Run takes its folder from the ENGINE_PARITY_DIR environment variable (headless LibreOffice).
' ParityMarket_RunIn takes it as an argument (Excel on the Mac, tests/engine_market_mac.py). Both follow the rules of
' Parity_RunIn: started.txt first, every run-time error trapped, error.txt on a failure, done.txt last ("done" or
' "failed"), and no dialog (port rule 17). Each mode's manifest carries the digest of its own field list, which this
' module holds, and counts what it holds; any other manifest is refused.
'
'   hostmath  (M19) probes.txt holds "count n", then one probe a line: the operation code and one operand in the
'             exact transport. actual.txt gets "0 op probe 1 value": the host's Log, Sqr, Exp, Cos or Sin of the
'             operand, or the shared log1p form of EnginePaths. Python: tests/engine_market_export.py.
'   exact     (M17, M18) probes.txt as the legal mode of ParityFunding writes it: the operation code, the count of
'             operands, then each. actual.txt gets "0 output probe field value": field 1 the status (0, or the error
'             number the probe raised), field 2 each value. The operations: EngineMath_FSum over the operands, and
'             every constant of EnginePaths (EngineRandom's pi among them).
'   draws     (M7, M8, M9) settings.txt holds "count n", then per setting a "setting" line (its count, then its
'             numbers, as EnginePaths_Setup takes them) and a "codes" line (its count, then the codes in code order).
'             actual.txt gets the ledger of DRAWS_FIELDS (trial = the setting, policy = the code); a setting is
'             written only when all its codes are specified, and a refused one writes its status only, with its
'             error number and message in refused.txt ("setting number quoted-message").
'   words     (M7) trials.txt holds "count n", then "seed trial years" a line. words.txt gets one line per trial:
'             the seed, the trial, then each 32-bit word as eight hex digits.
'   record    codes.txt names a contiguous block. Read the typed plan in record/, then write trial.txt
'             and path_audit.txt in local ordinal order. No context or timestamp is published.
'   full      built by unit K-7c. Ends the run as failed, naming its unit.

Private Const PARITY_MARKET_REFUSED As Long = 20709
Private Const PARITY_MARKET_NOT_BUILT As Long = 20710
' The digests of tests/parity_fields.HOST_FIELDS, EXACT_FIELDS, DRAWS_FIELDS and WORDS_FIELDS; a test holds them equal.
Private Const RECORD_FIELDS_DIGEST As String = "6043a280ff33ba631d2dae18a92b2433035a61e2b99d91538a5292ef5d879f1b"
Private Const HOST_FIELDS_DIGEST As String = "7cce5eaff9597be316f851a2bc6ee7da3b374cb4bb32ff0c1fd9fec0272c3c9c"
Private Const EXACT_FIELDS_DIGEST As String = "9ccdfa5afb859464ee21f577d3b014edadd85432388f80245381bccd8bf32103"
Private Const DRAWS_FIELDS_DIGEST As String = "5e3574fb7698d5498db84597381d737861b7dc329b63c2c9b296218c2b84bc62"
Private Const WORDS_FIELDS_DIGEST As String = "9eae9b46d94b869c923012316a18757952a40083175dd8301e60453530a3fbef"
' Host operation codes, as tests/engine_market_export.HOST_OPS holds them.
Private Const HOST_LOG As Long = 1
Private Const HOST_SQR As Long = 2
Private Const HOST_EXP As Long = 3
Private Const HOST_COS As Long = 4
Private Const HOST_SIN As Long = 5
Private Const HOST_LOG1P_FORM As Long = 6
' Exact operation codes, as tests/engine_market_export.EXACT_OPS holds them.
Private Const EXACT_FSUM As Long = 1
Private Const EXACT_CONSTANTS As Long = 2
' The fields of DRAWS_FIELDS and EXACT_FIELDS, by number.
Private Const FIELD_STATUS As Long = 1
Private Const FIELD_VALUE As Long = 2
Private Const DRAW_STATUS As Long = 1
Private Const DRAW_CODES As Long = 2
Private Const DRAW_WORD As Long = 3
Private Const DRAW_NORMAL As Long = 4
Private Const DRAW_RETURN As Long = 5
Private Const DRAW_INFLATION As Long = 6
Private Const DRAW_END_AGE As Long = 7
Private Const DRAW_MEDICAL_FLOOR As Long = 8
Private Const DRAW_FLEXIBLE As Long = 9
Private Const DRAW_YEARS As Long = 10

' The most ledger lines one code writes: four, then five a year and twelve a drawn year, for 125 years.
Private Const CODE_LINES As Long = 2129
' The item being answered, for the failure message, and which kind it is.
Private mItem As Long
Private mPairLeg As Long
Private Const ALLOW_REUSE As Boolean = True
Private mKind As String
' The lines of the setting being answered, written only when the setting is complete.
Private mLines() As String
Private mCount As Long

' Stop with the harness's own error number and a plain reason.
' Rule: a fixture file that is not the one Python writes ends the run as failed, named.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub Refuse(ByVal reason As String)
    Err.Raise PARITY_MARKET_REFUSED, "ParityMarket", reason
End Sub

' The mode the manifest names, with its count (the probes, settings or trials), refused unless the manifest carries
' the digest this module holds for that mode's field list.
' Rule: a manifest written for another field list is refused, never read.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function ReadManifest(ByVal folderName As String, ByRef counted As Long, ByRef first As Long) As String
    Dim lines() As String
    Dim total As Long
    Dim k As Long
    Dim found As String
    Dim carried As String
    Dim held As String
    Dim countName As String
    counted = -1
    total = ParityCodec_ReadLines(folderName & "/manifest.txt", lines)
    For k = 1 To total
        If Left(lines(k), 5) = "mode " Then
            If lines(k) = "mode record" Then ClearRecords folderName
            If found <> "" Then Refuse "Duplicate mode."
            found = Mid(lines(k), 6)
        End If
        If Left(lines(k), 14) = "fields_digest " Then carried = Mid(lines(k), 15)
    Next k
    If found = "hostmath" Then
        held = HOST_FIELDS_DIGEST
        countName = "count_probes "
    ElseIf found = "exact" Then
        held = EXACT_FIELDS_DIGEST
        countName = "count_probes "
    ElseIf found = "draws" Then
        held = DRAWS_FIELDS_DIGEST
        countName = "count_settings "
    ElseIf found = "words" Then
        held = WORDS_FIELDS_DIGEST
        countName = "count_trials "
    ElseIf found = "record" Then
        If total <> 5 Then Refuse "Wrong record manifest size."
        If lines(1) <> "schema 1" Or lines(2) <> "mode record" Then Refuse "Wrong record schema."
        If lines(3) <> "fields_digest " & RECORD_FIELDS_DIGEST Then Refuse "Wrong record digest."
        If Left(lines(4), 12) <> "count_paths " Or Left(lines(5), 12) <> "count_start " Then Refuse "Wrong counts."
        counted = ParityCodec_Whole(Mid(lines(4), 13))
        first = ParityCodec_Whole(Mid(lines(5), 13))
        If counted < 1 Or first < 1 Or counted > 2033 Or first > 2033 Then Refuse "Invalid record block."
        ReadManifest = found
        Exit Function
    ElseIf found = "full" Then
        Err.Raise PARITY_MARKET_NOT_BUILT, "ParityMarket", "Parity mode full is not built yet (unit K-7c)."
    Else
        Refuse "ParityMarket_Run runs the modes hostmath, exact, draws, words, record and full, not " & found & "."
    End If
    If carried <> held Then Refuse "manifest.txt was written for another " & found & " field list."
    For k = 1 To total
        If Left(lines(k), Len(countName)) = countName Then counted = ParityCodec_Whole(Mid(lines(k), Len(countName) + 1))
    Next k
    If counted < 0 Then Refuse "manifest.txt does not count what the mode reads."
    ReadManifest = found
End Function

' One host probe: the operation on the operand, as the host computes it.
' Rule: every host-math operand class is measured against Python on the same host before any path code (M19).
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function HostAnswer(ByVal op As Long, ByVal x As Double) As Double
    If op = HOST_LOG Then
        HostAnswer = Log(x)
    ElseIf op = HOST_SQR Then
        HostAnswer = Sqr(x)
    ElseIf op = HOST_EXP Then
        HostAnswer = Exp(x)
    ElseIf op = HOST_COS Then
        HostAnswer = Cos(x)
    ElseIf op = HOST_SIN Then
        HostAnswer = Sin(x)
    ElseIf op = HOST_LOG1P_FORM Then
        HostAnswer = EnginePaths_Log1p(x)
    Else
        Refuse "Not a host operation: " & CStr(op)
    End If
End Function

' Mode hostmath: answer every probe of probes.txt into actual.txt, a line at a time; returns how many were answered.
' Rule: the probes Python wrote are answered in order, and their count is the manifest's.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function RunHost(ByVal folderName As String, ByVal expected As Long) As Long
    Dim fin As Integer
    Dim fout As Integer
    Dim piece As String
    Dim parts() As String
    Dim tokens() As String
    Dim total As Long
    Dim k As Long
    Dim n As Long
    Dim op As Long
    Dim seenCount As Boolean
    fin = FreeFile
    Open folderName & "/probes.txt" For Input As #fin
    fout = FreeFile
    Open folderName & "/actual.txt" For Output As #fout
    Do While Not EOF(fin)
        Line Input #fin, piece
        total = ParityCodec_PieceLines(piece, parts)
        For k = 1 To total
            If Not seenCount Then
                If parts(k) <> "count " & CStr(expected) Then Refuse "probes.txt does not start with the manifest's count."
                seenCount = True
            Else
                n = n + 1
                mItem = n
                tokens = Split(parts(k), " ")
                If UBound(tokens) <> 4 Then Refuse "Not a host probe: " & parts(k)
                op = ParityCodec_Whole(tokens(0))
                Print #fout, ParityCodec_LedgerLine(0, op, n, 1, HostAnswer(op, ParityCodec_FromTokens(tokens, 1)))
            End If
        Next k
    Loop
    Close #fout
    Close #fin
    If n <> expected Then Refuse "probes.txt does not hold the probes the manifest counts."
    RunHost = n
End Function

' Keep one ledger line of the setting being answered.
' Rule: a setting's values are written whole or not at all, as Python's path_specs yields all paths or refuses.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub Keep(ByVal setting As Long, ByVal code As Long, ByVal slot As Long, ByVal fieldIndex As Long, _
                 ByVal x As Double)
    mCount = mCount + 1
    If mCount > UBound(mLines) Then Refuse "A setting holds more values than its codes can."
    mLines(mCount) = ParityCodec_LedgerLine(setting, code, slot, fieldIndex, x)
End Sub

' One exact probe into the open file: its status, then each value when the status is 0.
' Rule: a fault is an answer of the probe, compared with Python's, never a pass.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub AnswerExact(ByVal f As Integer, ByVal probe As Long, ByVal op As Long, ByRef operands() As Double, _
                        ByVal count As Long)
    Dim values() As Double
    Dim filled As Long
    Dim status As Long
    Dim k As Long
    ReDim values(1 To PATH_CONSTANTS)
    On Error GoTo Trapped
    If op = EXACT_FSUM Then
        values(1) = EngineMath_FSum(operands, 1, count)
        filled = 1
    ElseIf op = EXACT_CONSTANTS Then
        For k = 1 To PATH_CONSTANTS
            values(k) = EnginePaths_Constant(k)
        Next k
        filled = PATH_CONSTANTS
    Else
        On Error GoTo 0
        Refuse "Not an exact operation: " & CStr(op)
    End If
    GoTo Settled
Trapped:
    status = Err.Number
    Resume Settled
Settled:
    On Error GoTo 0
    Print #f, ParityCodec_LedgerLine(0, 0, probe, FIELD_STATUS, CDbl(status))
    If status <> 0 Then Exit Sub
    For k = 1 To filled
        Print #f, ParityCodec_LedgerLine(0, k, probe, FIELD_VALUE, values(k))
    Next k
End Sub

' The numbers of one tagged line (tag, count, then each number in the exact transport, or each whole number when
' whole is True) into values(1 To count); returns the count. Any other line is refused.
' Rule: the fixture Python wrote is read as written, never guessed.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function TaggedLine(ByVal text As String, ByVal tag As String, ByVal whole As Boolean, _
                            ByRef values() As Double) As Long
    Dim tokens() As String
    Dim count As Long
    Dim width As Long
    Dim k As Long
    tokens = Split(text, " ")
    If UBound(tokens) < 1 Then Refuse "Not a " & tag & " line: " & Left(text, 80)
    If tokens(0) <> tag Then Refuse "A " & tag & " line is missing: " & Left(text, 80)
    count = ParityCodec_Whole(tokens(1))
    width = 4
    If whole Then width = 1
    If UBound(tokens) <> 1 + width * count Then Refuse "A " & tag & " line's numbers are not its count."
    If count > 0 Then
        ReDim values(1 To count)
    Else
        ReDim values(1 To 1)
    End If
    For k = 1 To count
        If whole Then
            values(k) = ParityCodec_Whole(tokens(1 + k))
        Else
            values(k) = ParityCodec_FromTokens(tokens, 2 + 4 * (k - 1))
        End If
    Next k
    TaggedLine = count
End Function

' Mode exact: answer every probe of probes.txt into actual.txt; returns how many were answered.
' Rule: the probes Python wrote are answered in order, and their count is the manifest's.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function RunExact(ByVal folderName As String, ByVal expected As Long) As Long
    Dim lines() As String
    Dim tokens() As String
    Dim operands() As Double
    Dim total As Long
    Dim count As Long
    Dim n As Long
    Dim k As Long
    Dim f As Integer
    total = ParityCodec_ReadLines(folderName & "/probes.txt", lines)
    If total < 1 Then Refuse "probes.txt is empty."
    If lines(1) <> "count " & CStr(expected) Or total <> expected + 1 Then
        Refuse "probes.txt does not hold the probes the manifest counts."
    End If
    f = FreeFile
    Open folderName & "/actual.txt" For Output As #f
    For n = 1 To expected
        mItem = n
        tokens = Split(lines(n + 1), " ")
        If UBound(tokens) < 1 Then Refuse "Not a probe: " & Left(lines(n + 1), 80)
        count = ParityCodec_Whole(tokens(1))
        If UBound(tokens) <> 1 + 4 * count Then Refuse "A probe's operands are not its count."
        If count > 0 Then
            ReDim operands(1 To count)
        Else
            ReDim operands(1 To 1)
        End If
        For k = 1 To count
            operands(k) = ParityCodec_FromTokens(tokens, 2 + 4 * (k - 1))
        Next k
        AnswerExact f, n, ParityCodec_Whole(tokens(0)), operands, count
    Next n
    Close #f
    RunExact = expected
End Function

' Specify every listed code of one setting into mLines: the setting's status and path count, then for each code its
' years, last age, medical floor and flexible flag, its four returns and inflation a year and, for a random code, its
' six words and normals a year. Raises what EnginePaths raises.
' Rule: any code of a run is specified from the setting alone, as market.path_specs gives it (M6, M9).
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub AnswerSetting(ByVal setting As Long, ByRef numbers() As Double, ByVal count As Long, _
                          ByRef codes() As Double, ByVal codeCount As Long)
    Dim k As Long
    Dim code As Long
    Dim year As Long
    Dim j As Long
    Dim flag As Double
    EnginePaths_Setup numbers, count
    Keep setting, 0, 0, DRAW_STATUS, 0
    Keep setting, 0, 0, DRAW_CODES, CDbl(EnginePaths_Count())
    For k = 1 To codeCount
        code = codes(k)
        EnginePaths_Spec code
        flag = 0
        If EnginePaths_Flexible() Then flag = 1
        Keep setting, code, 0, DRAW_YEARS, CDbl(EnginePaths_Years())
        Keep setting, code, 0, DRAW_END_AGE, EnginePaths_EndAge()
        Keep setting, code, 0, DRAW_MEDICAL_FLOOR, EnginePaths_MedicalFloor()
        Keep setting, code, 0, DRAW_FLEXIBLE, flag
        For year = 1 To EnginePaths_Years()
            Keep setting, code, year, DRAW_INFLATION, EnginePaths_Inflation(year)
            For j = 1 To 4
                Keep setting, code, 4 * (year - 1) + j, DRAW_RETURN, EnginePaths_Return(year, j)
            Next j
        Next year
        For year = 1 To EnginePaths_DrawYears()
            For j = 0 To 5
                Keep setting, code, 6 * (year - 1) + j + 1, DRAW_WORD, EnginePaths_Word(year, j)
                Keep setting, code, 6 * (year - 1) + j + 1, DRAW_NORMAL, EnginePaths_Normal(year, j)
            Next j
        Next year
    Next k
End Sub

' Answer one setting into mLines; returns its status: 0, or the error number EnginePaths or EngineRandom raised,
' with its message in reason. A refusal of the harness itself ends the run.
' Rule: a refusal is an answer of the setting, compared with Python's, never a pass (test item 7).
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function TrySetting(ByVal setting As Long, ByRef numbers() As Double, ByVal count As Long, _
                            ByRef codes() As Double, ByVal codeCount As Long, ByRef reason As String) As Long
    Dim code As Long
    On Error GoTo Trapped
    reason = ""
    AnswerSetting setting, numbers, count, codes, codeCount
    TrySetting = 0
    Exit Function
Trapped:
    code = Err.Number
    reason = Err.Description
    Resume Caught
Caught:
    On Error GoTo 0
    If code = PARITY_MARKET_REFUSED Or code = PARITY_MARKET_NOT_BUILT Then Err.Raise code, "ParityMarket", reason
    TrySetting = code
End Function

' Mode draws: answer every setting of settings.txt; returns how many were answered. A setting EnginePaths or
' EngineRandom refused writes its status (the error number) to actual.txt and its message to refused.txt.
' Rule: a setting's values are written whole or not at all, as Python's path_specs yields all paths or refuses.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function RunDraws(ByVal folderName As String, ByVal expected As Long) As Long
    Dim lines() As String
    Dim numbers() As Double
    Dim codes() As Double
    Dim total As Long
    Dim count As Long
    Dim codeCount As Long
    Dim n As Long
    Dim k As Long
    Dim status As Long
    Dim reason As String
    Dim f As Integer
    Dim r As Integer
    total = ParityCodec_ReadLines(folderName & "/settings.txt", lines)
    If total < 1 Then Refuse "settings.txt is empty."
    If lines(1) <> "count " & CStr(expected) Or total <> 2 * expected + 1 Then
        Refuse "settings.txt does not hold the settings the manifest counts."
    End If
    f = FreeFile
    Open folderName & "/actual.txt" For Output As #f
    r = FreeFile
    Open folderName & "/refused.txt" For Output As #r
    mKind = "setting"
    For n = 1 To expected
        mItem = n
        count = TaggedLine(lines(2 * n), "setting", False, numbers)
        codeCount = TaggedLine(lines(2 * n + 1), "codes", True, codes)
        ' Sized once for the most a setting can hold (ReDim Preserve loses a module array's values in LibreOffice).
        ReDim mLines(1 To 2 + codeCount * CODE_LINES)
        mCount = 0
        status = TrySetting(n, numbers, count, codes, codeCount, reason)
        If status = 0 Then
            For k = 1 To mCount
                Print #f, mLines(k)
            Next k
        Else
            Print #f, ParityCodec_LedgerLine(n, 0, 0, DRAW_STATUS, CDbl(status))
            Print #r, CStr(n) & " " & CStr(status) & " " & ParityCodec_Quote(reason)
        End If
    Next n
    Close #r
    Close #f
    RunDraws = expected
End Function

' A 32-bit word, held as a whole Double, as eight hex digits: the two 16-bit halves, each as four.
' Rule: words are compared as the record writes them, eight hex digits each (M7).
' Source: record:s4-generator
Private Function WordHex(ByVal word As Double) As String
    Dim high As Long
    Dim low As Long
    high = Int(word / 65536)
    low = word - CDbl(high) * 65536
    WordHex = Right("000" & Hex(high), 4) & Right("000" & Hex(low), 4)
End Function

' Mode words: write every trial of trials.txt to words.txt; returns how many were written.
' Rule: equal (seed, trial) give equal words on every host (M7).
' Source: record:s4-generator
Private Function RunWords(ByVal folderName As String, ByVal expected As Long) As Long
    Dim lines() As String
    Dim tokens() As String
    Dim h() As Long
    Dim total As Long
    Dim n As Long
    Dim k As Long
    Dim words As Long
    Dim text As String
    Dim f As Integer
    total = ParityCodec_ReadLines(folderName & "/trials.txt", lines)
    If total < 1 Then Refuse "trials.txt is empty."
    If lines(1) <> "count " & CStr(expected) Or total <> expected + 1 Then
        Refuse "trials.txt does not hold the trials the manifest counts."
    End If
    f = FreeFile
    Open folderName & "/words.txt" For Output As #f
    mKind = "trial"
    For n = 1 To expected
        mItem = n
        tokens = Split(lines(n + 1), " ")
        If UBound(tokens) <> 2 Then Refuse "Not a trial: " & lines(n + 1)
        EngineRandom_SeedState Val(tokens(0)), CDbl(ParityCodec_Whole(tokens(1))), h
        words = 6 * ParityCodec_Whole(tokens(2))
        text = tokens(0) & " " & tokens(1)
        For k = 1 To words
            text = text & " " & WordHex(EngineRandom_NextWord(h))
        Next k
        Print #f, text
    Next n
    Close #f
    RunWords = expected
End Function

' Rule: read the one typed household, never a second portfolio or a supplied price path.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub RecordSettings(ByRef vec() As Double)
    Dim n As Long
    Dim place As Long
    Dim k As Long
    Dim j As Long
    If EngineInputs_ColumnTotal(BLOCK_MARKET) <> 1 Or _
            EngineInputs_RowTotal(BLOCK_MARKET) <> MARKET_FIXED_ROWS + PATH_RETURN_STRESSES Then
        Refuse "Wrong market block size."
    End If
    n = EnginePlan_AssetTotal()
    place = PS_STRESS_COUNT + PATH_RETURN_STRESSES + 1
    ReDim vec(1 To place + n * (10 + n) + 8)
    vec(PS_PAIRS) = EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_PAIRS, 1)
    vec(PS_SEED) = EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_SEED, 1)
    vec(PS_VOLATILITY) = EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_VOLATILITY, 1)
    vec(PS_BASIS) = EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_RETURN_BASIS, 1)
    If EngineInputs_Flag(BLOCK_MARKET, MARKET_ROW_VARY_INFLATION, 1) Then vec(PS_VARY) = 1
    vec(PS_DEVIATION) = EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_INFLATION_SD, 1)
    vec(PS_PERSISTENCE) = EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_PERSISTENCE, 1)
    vec(PS_LOWER) = EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_INFLATION_LOWER, 1)
    vec(PS_UPPER) = EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_INFLATION_UPPER, 1)
    vec(PS_INFLATION) = EnginePlan_Number(14)
    vec(PS_RETIREMENT) = EnginePlan_Number(10)
    vec(PS_OPENING) = EnginePlan_Number(8)
    vec(PS_LAST) = EnginePlan_Number(53)
    vec(PS_SHOCK_YEARS) = EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_STRESS_YEARS, 1)
    vec(PS_STRESS_COUNT) = PATH_RETURN_STRESSES
    For k = 1 To PATH_RETURN_STRESSES
        vec(PS_STRESS_COUNT + k) = EngineInputs_Number(BLOCK_MARKET, MARKET_FIXED_ROWS + k, 1)
    Next k
    vec(place) = n
    For k = MIX_ROW_MEANS To MIX_FIXED_ROWS + n
        If k <> MIX_ROW_ORDINARY_YIELDS And k <> MIX_ROW_QUALIFIED_YIELDS Then
            For j = 1 To n
                place = place + 1
                vec(place) = EnginePlan_Mix(k, j)
            Next j
        End If
    Next k
    For j = ASSUME_RETURNS_WORKING_TAXABLE To ASSUME_RETURNS_RETIRED_HSA
        place = place + 1
        vec(place) = EngineFacts_Assume(j)
    Next j
    If place <> UBound(vec) Then Refuse "Wrong setting width."
End Sub

' Rule: run the flexible half immediately after each fixed trial, followed by the three stress groups.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function RecordCode(ByVal ordinal As Long, ByVal pairs As Long) As Long
    Dim offset As Long
    offset = ordinal - 2 * pairs - 1
    If offset < 0 Then
        RecordCode = (ordinal + 1) \ 2
        If ordinal Mod 2 = 0 Then RecordCode = RecordCode + PATH_FLEXIBLE
    ElseIf offset < PATH_RETURN_STRESSES Then
        RecordCode = PATH_RETURN_STRESS + offset
    ElseIf offset < 2 * PATH_RETURN_STRESSES Then
        RecordCode = PATH_FLEXIBLE_STRESS + offset - PATH_RETURN_STRESSES
    ElseIf offset < 2 * PATH_RETURN_STRESSES + PATH_FIXED_STRESSES Then
        RecordCode = PATH_FIXED_STRESS + offset - 2 * PATH_RETURN_STRESSES
    Else
        Refuse "Path outside the batch."
    End If
End Function

' Rule: export the two captured legs in request order only after both succeed.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub RecordPair(ByVal code As Long, ByRef vec() As Double, ByVal h As Long, ByVal f As Integer, ByVal fAudit As Integer)
    Dim rows() As Double
    Dim flags() As Boolean
    Dim audit() As Double
    Dim reused As Boolean
    Dim review() As Double
    Dim ended As Long
    Dim leg As Long
    Dim j As Long
    Dim k As Long
    Dim at As Long
    ended = EngineKernel_Pair(code, vec, EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_GUARDRAIL_1, 1), _
        EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_GUARDRAIL_2, 1), EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_GUARDRAIL_3, 1), _
        ALLOW_REUSE, rows, flags, audit, reused, mPairLeg, review)
    If ended = ENGINE_PATH_REVIEW Then
        Refuse "Review code " & CStr(code + (mPairLeg - 1) * PATH_FLEXIBLE) & " year " & CStr(review(FUNDING_DETAIL_YEAR)) & _
            " rule " & CStr(review(FUNDING_DETAIL_REVIEW_RULE)) & " piece " & CStr(review(FUNDING_DETAIL_REVIEW_PIECE)) & _
            " conversion " & CStr(review(FUNDING_DETAIL_CONVERSION_PASS)) & " detail " & CStr(review(FUNDING_DETAIL_REVIEW_DETAIL))
    End If
    If ended <> 0 Then Refuse "Pair did not post."
    For leg = 1 To 2
        at = h + leg - 1
        mPairLeg = leg
        If Not flags(leg, 1) Or rows(leg, 1) <> code + (leg - 1) * PATH_FLEXIBLE Then Refuse "Wrong pair code."
        For j = 1 To 285
            If flags(leg, j) Then Print #f, ParityCodec_LedgerLine(at, 0, 0, j, rows(leg, j))
        Next j
        For k = 1 To UBound(audit, 2)
            For j = 1 To 40
                Print #fAudit, ParityCodec_LedgerLine(at, 0, k, j, audit(leg, k, j))
            Next j
        Next k
    Next leg
    mPairLeg = 0
End Sub

' Rule: only completed paths produce a trial and an audit, with no padding for missing values.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function RunRecords(ByVal folderName As String, ByVal expected As Long, ByVal first As Long) As Long
    Dim codes() As String
    Dim vec() As Double
    Dim fields() As Double
    Dim present() As Boolean
    Dim f As Integer
    Dim fAudit As Integer
    Dim h As Long
    Dim j As Long
    Dim code As Long
    Dim years As Long
    Dim ended As Long
    mKind = "path"
    ParityFunding_LoadRecord folderName
    RecordSettings vec
    EnginePaths_Setup vec, UBound(vec)
    If ParityCodec_ReadLines(folderName & "/codes.txt", codes) <> expected Then Refuse "Wrong path count."
    For h = 1 To expected
        mItem = first + h - 1
        code = ParityCodec_Whole(codes(h))
        If code <> RecordCode(mItem, CLng(vec(PS_PAIRS))) Then Refuse "Wrong path order."
    Next h
    f = FreeFile
    Open folderName & "/trial.txt" For Output As #f
    fAudit = FreeFile
    Open folderName & "/path_audit.txt" For Output As #fAudit
    h = 1
    Do While h <= expected
        mItem = first + h - 1
        code = ParityCodec_Whole(codes(h))
        If h < expected And code <= vec(PS_PAIRS) Then
            RecordPair code, vec, h, f, fAudit
            h = h + 1
        Else
            ended = EngineKernel_Scenario(code, vec, EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_GUARDRAIL_1, 1), _
                EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_GUARDRAIL_2, 1), EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_GUARDRAIL_3, 1))
            If ended <> 0 Then Refuse "Scenario did not post."
            years = EnginePaths_Years()
            If EngineKernel_Posted() <> years Then Refuse "Incomplete scenario."
            EngineKernel_Trial fields, present
            If UBound(fields) <> 285 Or UBound(present) <> 285 Then Refuse "Wrong record width."
            If Not present(1) Or fields(1) <> code Then Refuse "Wrong trial code."
            For j = 1 To 285
                If present(j) Then Print #f, ParityCodec_LedgerLine(h, 0, 0, j, fields(j))
            Next j
            ParityFunding_RecordAudit fAudit, h, years
        End If
        RunRecords = h
        h = h + 1
    Loop
    Close #fAudit
    Close #f
    EngineKernel_Invalidate
    EngineStatePolicy_Select SP_NONE
End Function

' Rule: remove prior or incomplete answers only in the disposable fixture folder.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub ClearRecords(ByVal folderName As String)
    On Error Resume Next
    Kill folderName & "/answered.txt"
    Kill folderName & "/trial.txt"
    Kill folderName & "/path_audit.txt"
    Kill folderName & "/error.txt"
End Sub

' Run in the given folder. Always leaves done.txt; error.txt names a failure.
' Rule: every harness entry point traps its errors, writes a done-file and shows no dialog (port rule 17).
' Source: record:how-the-vba-engine-is-checked-decision-a9
Public Sub ParityMarket_RunIn(ByVal folderName As String)
    Dim message As String
    Dim modeName As String
    Dim counted As Long
    Dim first As Long
    Dim answered As Long
    On Error GoTo Failed
    mItem = 0
    mPairLeg = 0
    mKind = "probe"
    Parity_WriteText folderName & "/started.txt", "started"
    modeName = ReadManifest(folderName, counted, first)
    ParityCodec_Begin folderName
    If modeName = "hostmath" Then
        answered = RunHost(folderName, counted)
    ElseIf modeName = "exact" Then
        answered = RunExact(folderName, counted)
    ElseIf modeName = "draws" Then
        answered = RunDraws(folderName, counted)
    ElseIf modeName = "words" Then
        answered = RunWords(folderName, counted)
    ElseIf modeName = "record" Then
        answered = RunRecords(folderName, counted, first)
        If answered <> counted Then Refuse "Incomplete record block."
    Else
        Refuse "Missing market mode."
    End If
    ParityCodec_End
    Parity_WriteText folderName & "/answered.txt", CStr(answered)
    Parity_WriteText folderName & "/done.txt", "done"
    Exit Sub
Failed:
    If mPairLeg = 2 Then mItem = mItem + 1
    message = "Error " & CStr(Err.Number) & ": " & Err.Description & " (" & mKind & " " & CStr(mItem) & ")"
    Resume Cleanup
Cleanup:
    On Error Resume Next
    Reset
    If modeName = "record" Then
        EngineKernel_Invalidate
        EngineStatePolicy_Select SP_NONE
        ClearRecords folderName
    End If
    ParityCodec_End
    Parity_WriteText folderName & "/error.txt", message
    Parity_WriteText folderName & "/done.txt", "failed"
End Sub

' Headless entry point: the folder comes from the environment.
' Rule: the CI harness reads its folder from ENGINE_PARITY_DIR.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Public Sub ParityMarket_Run()
    ParityMarket_RunIn Environ("ENGINE_PARITY_DIR")
End Sub

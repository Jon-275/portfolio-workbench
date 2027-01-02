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
'   full      writes six typed worksheet blocks and the identity for one complete ranked batch.

Private Const PARITY_MARKET_REFUSED As Long = 20709
Private Const FULL_FIELDS_DIGEST As String = "89452aaab059fd3d00f1878c074aab648cc37ae02e4cfa7ce42f37da6db37e8f"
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

' The most ledger lines one code writes: four, then five a year and twenty-four a drawn year, for 125 years.
Private Const CODE_LINES As Long = 3629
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

' Parse the unsigned decimal seed without a locale conversion or a signed Long.
' Rule: the words fixture writes one canonical 32-bit seed per trial.
' Source: record:s4-generator
Private Function WordSeed(ByVal token As String) As Double
    Dim k As Long
    Dim digit As Long
    Dim result As Double
    If Len(token) < 1 Or Len(token) > 10 Then Refuse "Invalid seed length."
    If Len(token) > 1 And Left(token, 1) = "0" Then Refuse "A seed has a leading zero."
    For k = 1 To Len(token)
        digit = Asc(Mid(token, k, 1)) - 48
        If digit < 0 Or digit > 9 Then Refuse "Invalid seed digit."
        result = result * 10 + digit
    Next k
    If result > 4294967295# Then Refuse "Invalid seed range."
    WordSeed = result
End Function

' Count the two setting lines and the maximum output of every supplied code.
' Rule: the output array must have a representable upper bound before allocation.
' Source: record:vba-port-rules
Private Function DrawLineCount(ByVal codeCount As Long) As Long
    Dim needed As Double
    needed = 2 + CDbl(codeCount) * CODE_LINES
    If codeCount < 0 Or needed > 2147483647 Then Refuse "Too many draw codes."
    DrawLineCount = CLng(needed)
End Function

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
            If lines(k) = "mode record" Or lines(k) = "mode full" Then ClearRecords folderName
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
        If total <> 5 Then Refuse "Wrong full manifest size."
        If lines(1) <> "schema 1" Or lines(2) <> "mode full" Then Refuse "Wrong full schema."
        If lines(3) <> "fields_digest " & FULL_FIELDS_DIGEST Then Refuse "Wrong full digest."
        If Left(lines(4), 12) <> "count_pairs " Or Left(lines(5), 15) <> "count_strategy " Then Refuse "Wrong full counts."
        counted = ParityCodec_Whole(Mid(lines(4), 13))
        first = ParityCodec_Whole(Mid(lines(5), 16))
        If counted < 1 Or counted > 1000 Or first < 0 Or first > 2 Then Refuse "Invalid full settings."
        ReadManifest = found
        Exit Function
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
    If count < 0 Or UBound(tokens) - 1 <> CDbl(width) * count Then Refuse "A " & tag & " line's numbers are not its count."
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
    If lines(1) <> "count " & CStr(expected) Or total - 1 <> expected Then
        Refuse "probes.txt does not hold the probes the manifest counts."
    End If
    f = FreeFile
    Open folderName & "/actual.txt" For Output As #f
    For n = 1 To expected
        mItem = n
        tokens = Split(lines(n + 1), " ")
        If UBound(tokens) < 1 Then Refuse "Not a probe: " & Left(lines(n + 1), 80)
        count = ParityCodec_Whole(tokens(1))
        If count < 0 Or UBound(tokens) - 1 <> 4 * CDbl(count) Then Refuse "A probe's operands are not its count."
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
' words and normals a year (six of each, or twelve with more than five assets). Raises what EnginePaths raises.
' Rule: any code of a run is specified from the setting alone, as market.path_specs gives it (M6, M9).
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub AnswerSetting(ByVal setting As Long, ByRef numbers() As Double, ByVal count As Long, _
                          ByRef codes() As Double, ByVal codeCount As Long)
    Dim k As Long
    Dim code As Long
    Dim year As Long
    Dim j As Long
    Dim flag As Double
    Dim slot As Long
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
            For j = 0 To EnginePaths_LastDraw()
                slot = CDbl(year - 1) * (EnginePaths_LastDraw() + 1) + j + 1
                Keep setting, code, slot, DRAW_WORD, EnginePaths_Word(year, j)
                Keep setting, code, slot, DRAW_NORMAL, EnginePaths_Normal(year, j)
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
    If code = PARITY_MARKET_REFUSED Then Err.Raise code, "ParityMarket", reason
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
    If lines(1) <> "count " & CStr(expected) Or total - 1 <> 2 * CDbl(expected) Then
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
        ReDim mLines(1 To DrawLineCount(codeCount))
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
    Dim years As Long
    Dim text As String
    Dim f As Integer
    total = ParityCodec_ReadLines(folderName & "/trials.txt", lines)
    If total < 1 Then Refuse "trials.txt is empty."
    If lines(1) <> "count " & CStr(expected) Or total - 1 <> expected Then
        Refuse "trials.txt does not hold the trials the manifest counts."
    End If
    f = FreeFile
    Open folderName & "/words.txt" For Output As #f
    mKind = "trial"
    For n = 1 To expected
        mItem = n
        tokens = Split(lines(n + 1), " ")
        If UBound(tokens) <> 2 Then Refuse "Not a trial: " & lines(n + 1)
        years = ParityCodec_Whole(tokens(2))
        If years < 0 Or years > 125 Then Refuse "Trial years must be from 0 to 125."
        EngineRandom_SeedState WordSeed(tokens(0)), CDbl(ParityCodec_Whole(tokens(1))), h
        words = 6 * years
        text = tokens(0) & " " & tokens(1)
        For k = 1 To words
            text = text & " " & WordHex(EngineRandom_NextWord(h))
        Next k
        Print #f, text
    Next n
    Close #f
    RunWords = expected
End Function

' Run one pair of paths and write both results.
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
        Refuse "Review code " & CStr(code + CDbl(mPairLeg - 1) * PATH_FLEXIBLE) & " year " & CStr(review(FUNDING_DETAIL_YEAR)) & _
            " rule " & CStr(review(FUNDING_DETAIL_REVIEW_RULE)) & " piece " & CStr(review(FUNDING_DETAIL_REVIEW_PIECE)) & _
            " conversion " & CStr(review(FUNDING_DETAIL_CONVERSION_PASS)) & " detail " & CStr(review(FUNDING_DETAIL_REVIEW_DETAIL))
    End If
    If ended <> 0 Then Refuse "Pair did not post."
    For leg = 1 To 2
        at = h + leg - 1
        mPairLeg = leg
        If Not flags(leg, 1) Or rows(leg, 1) <> code + CDbl(leg - 1) * PATH_FLEXIBLE Then Refuse "Wrong pair code."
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

' Run every listed path and write its record.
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
    EngineMarket_Settings vec
    EnginePaths_Setup vec, UBound(vec)
    If ParityCodec_ReadLines(folderName & "/codes.txt", codes) <> expected Then Refuse "Wrong path count."
    For h = 1 To expected
        mItem = first + h - 1
        code = ParityCodec_Whole(codes(h))
        If code <> EngineMarket_Code(CLng(vec(PS_PAIRS)), mItem) Then Refuse "Wrong path order."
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

' Write every filled cell of one output block.
' Rule: visit all slots, leaving only Empty cells out of both streams.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub FullBlock(ByVal slot As Long, ByVal block As Variant, ByVal rows As Long, ByVal cols As Long, _
                       ByVal f As Integer, ByVal g As Integer)
    Dim i As Long
    Dim j As Long
    If Not IsArray(block) Then Refuse "Missing block."
    If LBound(block, 1) <> 1 Or LBound(block, 2) <> 1 Then Refuse "Wrong origin."
    If UBound(block, 1) <> rows Or UBound(block, 2) <> cols Then Refuse "Wrong size."
    For i = 1 To rows
        For j = 1 To cols
            Select Case VarType(block(i, j))
                Case vbEmpty
                Case vbDouble
                    Print #f, ParityCodec_LedgerLine(slot, i, 0, j, block(i, j))
                Case vbString
                    Print #g, CStr(slot) & " " & CStr(i) & " " & CStr(j) & " " & block(i, j)
                Case Else
                    Refuse "Wrong cell type."
            End Select
        Next j
    Next i
End Sub

' Run a whole batch in one of three ways and write its output blocks.
' Rule: the three execution choices must agree on every field of all six output blocks and on the stored identity.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function RunFull(ByVal folderName As String, ByVal pairs As Long, ByVal strategy As Long) As Long
    Dim vec() As Double
    Dim blocks() As Variant
    Dim report() As Long
    Dim live As String
    Dim stored As String
    Dim note As String
    Dim stage As Long
    Dim steps As Long
    Dim seed As Double
    Dim stamp As Double
    Dim f As Integer
    Dim g As Integer
    live = "native-risk-v6|Example|CaseSensitive|"
    stamp = 46123.625
    mKind = "full"
    Call ParityFunding_LoadRecord(folderName)
    EngineMarket_Settings vec
    If vec(PS_PAIRS) <> pairs Then Refuse "Wrong full pair count."
    seed = vec(PS_SEED)
    EngineMarket_Start 2033, (strategy <> 2), (strategy = 0), live
    Do While EngineMarket_Next() <> 0
        mItem = EngineMarket_Next()
        steps = steps + 1
        If steps > 2 * pairs + 36 Then Refuse "Too many full executions."
        stage = EngineMarket_Advance()
    Loop
    EngineMarket_Snapshot report, note
    If stage <> MB_COMPLETE Then Refuse "Full batch stopped. " & note
    If steps <> 2 * pairs + 36 Or report(MB_TOTAL) <> 2 * pairs + 33 Or report(MB_AUDITED) <> 3 Then
        Refuse "Incomplete full batch."
    End If
    EngineMarketRows_Build "current", live, pairs, seed, stamp, blocks, stored
    If stored <> live Or LBound(blocks) <> 1 Or UBound(blocks) <> 6 Then Refuse "Wrong full identity or shape."
    f = FreeFile
    Open folderName & "/numbers.txt" For Output As #f
    g = FreeFile
    Open folderName & "/texts.txt" For Output As #g
    FullBlock 1, blocks(1), 2033, 285, f, g
    FullBlock 2, blocks(2), 2033, 1, f, g
    FullBlock 3, blocks(3), 2, 1, f, g
    FullBlock 4, blocks(4), 6, 1, f, g
    FullBlock 5, blocks(5), 3, 4791, f, g
    FullBlock 6, blocks(6), 3, 1, f, g
    Print #g, "7 1 1 " & stored
    Close #f
    Close #g
    EngineMarket_Reset
    EngineKernel_Invalidate
    EngineStatePolicy_Select SP_NONE
    RunFull = pairs
End Function

' Delete the answers of an earlier run.
' Rule: remove prior or incomplete answers only in the disposable fixture folder.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub ClearRecords(ByVal folderName As String)
    On Error Resume Next
    Kill folderName & "/answered.txt"
    Kill folderName & "/numbers.txt"
    Kill folderName & "/texts.txt"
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
    ElseIf modeName = "full" Then
        answered = RunFull(folderName, counted, first)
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
    If modeName = "record" Or modeName = "full" Then
        EngineMarket_Reset
        EngineKernel_Invalidate
        EngineStatePolicy_Select SP_NONE
        ClearRecords folderName
    Else
        Kill folderName & "/answered.txt"
        Kill folderName & "/actual.txt"
        Kill folderName & "/refused.txt"
        Kill folderName & "/words.txt"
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

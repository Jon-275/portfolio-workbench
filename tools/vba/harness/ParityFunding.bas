Option Explicit

' The funding modes of the parity harness (unit K-5). Never packaged into the product workbook. Needs
' ParityCodec, ParityHarness and the engine's kernel modules (EngineMath, EngineLegal, EngineSchedule, EngineQuote,
' EngineWalk, EngineFunding), so it is installed only beside them.
'
' ParityFunding_Run takes its folder from the ENGINE_PARITY_DIR environment variable (headless LibreOffice).
' ParityFunding_RunIn takes it as an argument (Excel on the Mac). Both follow the rules of Parity_RunIn:
' started.txt first, every run-time error trapped, error.txt on a failure, done.txt last ("done" or "failed"),
' and no dialog (port rule 17).
'
'   legal   (built) the manifest names the mode legal and carries the digest of the probe field list,
'           which this module holds. probes.txt holds "count n", then one probe a line: the operation
'           code, the number of operands, then each operand in the exact transport. actual.txt gets
'           ledger lines "0 output probe field value": field 1 the status (0, or the error number the
'           probe's fault raised), field 2 each value under output 1 and up, only when the status is 0.
'           The operations: the host's own arithmetic, EngineMath (K-5a1), EngineLegal (K-5a2), and the
'           walk's scale, threshold and constants with K-4's root and status classes for the walk (K-5b1).
'           Python: tests/engine_funding_export.py writes the probes and its expected answers.
'   table, funding   (built, units K-5b and K-5c) the manifest carries the digest of the walk field list, which this module
'           holds, and count_walks. walks.txt holds "count n", a "constants" line (the closeness of the Roth layers'
'           sum, EngineLegal_SetConstants), then each walk: a "walk" line, and in mode table its replay ("plain",
'           "local" and "status" lines, EngineWalk's table seam), in mode funding its "quote" line (K-4's facts
'           vector, EngineQuote_Load). Each line is its tag, its count of numbers, then each in the exact transport.
'           The walk line holds, in mode table, the year facts EngineWalk_TableFact numbers (1 to 11), the convert
'           flag and the Roth limits layers; in mode funding the convert flag and the layers. actual.txt gets ledger
'           lines "1 item walk field value" of the walk field list (walk 0: the constants checked first), and
'           receipt.txt one "name count" line each: walks, selected, review, refused, fault, not_built (the fault
'           20726 of a part of the walk not built; since unit K-5c no part raises it, and it is still counted apart,
'           expected 0), lookup_misses and walk_signed_zero.
'           Python: tests/engine_funding_export.py writes the walks and the answers Python's walk gave.
'           A table manifest without count_walks is refused.
'   funding with count_years   (built, unit K-5d) the manifest carries the digest of the year field list, which this
'           module holds. years.txt holds "count n", a "constants" line, then each year: a "year" line (its exact flag,
'           then its Roth limits layers) and a "quote" line (K-4's facts vector). Each year is checked
'           (EngineFunding_Check), loaded and solved in steps (EngineFunding_Begin, _NextPass, _Settle). actual.txt
'           gets ledger lines "pass item year field value" of the year field list: each pass's walk under its pass
'           number (1 or 2) with the walk field list's numbers, and the year's own answer under pass 0, item 0: how it
'           ended and its code, the passes walked, and when posted its status, request, lower request, convert flag
'           and the posted quote's 40 fields (year 0: the constants, under pass 0). receipt.txt: years, posted,
'           funded, unfunded, review, refused, fault, second_passes, allowance, not_ported, signed_zero, cent_limit.
'           Python: tests/engine_funding_years.py writes the years and the answers Python's solve_funding gave.
'           A funding manifest that counts neither its walks nor its years is refused.
'   opening   (built, unit K-5e) the manifest names the mode opening, carries the digest of the opening field list,
'           which this module holds, and counts its households and years. state_law.txt holds the state law;
'           constants.txt a "constants" line: the Roth layers' closeness (EngineLegal_SetConstants), then the facts
'           vector's seven transport constants (EngineYear_SetConstants). For each household folder of households.txt,
'           inputs.txt and state.txt are loaded as the chained quote leg loads them, the facts and both policies are
'           built on the entered rate (path 0) and the run starts (EngineYear_Start); years.txt holds "count m", then
'           per plan year a "year" line (its calendar year, its number in the run, its plan year) and a "state" line
'           (the state at the top of the year, EngineYear_SetState). Each year is opened (EngineYear_Open) and its
'           request selected (EngineYear_Select). actual.txt gets ledger lines "pass item year field value" of the
'           opening field list: the constants and each household's opening state (item h) under year 0; under the
'           year's number its SEPP balance, surcharge, seasoned conversions, layers, access layers (item k), every place
'           of its facts vector (item = place), its last pass's walk under that pass's number and its own answer under
'           pass 0 as mode funding writes them. receipt.txt: households, the year receipt's twelve counts,
'           payroll_years and places. Python: tests/engine_year_opening.py.
'   base, audit, paths   built by unit K-5f. Each ends the run as failed with "Parity mode <name> is not built yet".

Private Const PARITY_FUNDING_REFUSED As Long = 20707
Private Const PARITY_FUNDING_NOT_BUILT As Long = 20708
' The digest of tests/parity_fields.PROBE_FIELDS; a test holds the two equal.
Private Const PROBE_FIELDS_DIGEST As String = "f4cb3ea9df19e58a68d1f469106c269d617727558c062f726ded1d8c93d47550"
' The digest of tests/parity_fields.WALK_FIELDS; a test holds the two equal.
Private Const WALK_FIELDS_DIGEST As String = "5a6db2a5e074f35b511429b012f24fc7482849e66cea934d2dc45dbe64df9dc6"
' The digest of tests/parity_fields.YEAR_FIELDS; a test holds the two equal.
Private Const YEAR_FIELDS_DIGEST As String = "5811af3aaf64fa6152d04651badfb80c2426a9e32125bc95f3a9bbe13b631284"
' The digest of tests/parity_fields.OPENING_FIELDS; a test holds the two equal.
Private Const POLICY_DIGEST As String = "432bb26c8279d2afc516ec8d4d9c81bf13b78a1bf16807310b02f2a370c6800e"
Private Const DETAIL_DIGEST As String = "ed549f5f0e5fafdb22420a01d41df1c4a22982757ac053cd5625fa6b187a2980"
Private Const SUPPLIED_DIGEST As String = "b8a95fed96c78d9fe241cbbcb8e7e16e04f7d7cd333b69975f7e3b73e32d1a4c"
Private Const CLOSE_DIGEST As String = "e4c4449a785e0d04b3661c832a035bfb14b3fde70936c71eec2dfd4d7337c6a6"
Private Const OPENING_FIELDS_DIGEST As String = "7c0a2c85294b51e1b93cc62caa8231317d2956b2dd2faaf8fea57a80d93173f1"
' The places of the opening field list after the year field list's 77: the opening state (30 places), then the SEPP
' balance, the surcharge, the seasoned conversions, the layer count, each access layer and each vector place.
Private Const OF_START As Long = 78
Private Const OF_SEPP_BALANCE As Long = 108
Private Const OF_SURCHARGE As Long = 109
Private Const OF_SEASONED_1 As Long = 110
Private Const OF_LAYERS As Long = 112
Private Const OF_ACCESS As Long = 113
Private Const OF_VECTOR As Long = 114
' The places of the year's own answer in the year field list, after the walk field list's 30: how it ended, its code,
' the passes, the status, request, lower request and convert flag, then the posted quote's 40 fields from YF_QUOTE.
Private Const YF_END As Long = 31
Private Const YF_CODE As Long = 32
Private Const YF_PASSES As Long = 33
Private Const YF_STATUS As Long = 34
Private Const YF_REQUESTED As Long = 35
Private Const YF_LOWER As Long = 36
Private Const YF_CONVERT As Long = 37
Private Const YF_QUOTE As Long = 38
Private Const QUOTE_FIELDS As Long = 40
' The refusals only VBA makes (EngineWalk): NotPorted, SignedZero and a capacity past 2^53 cents.
Private Const REFUSED_NOT_PORTED As Long = 17
Private Const REFUSED_SIGNED_ZERO As Long = 18
Private Const REFUSED_CENT_LIMIT As Long = 19
' The allowance counter of a pass (funding_direct.Counters, 12).
Private Const ALLOWANCE_COUNTER As Long = 12
' The places of the walk field list: how the walk ended, its selection or review, its listed points, its trace, the
' constants, then the 15 counters from WF_COUNTER.
Private Const WF_END As Long = 1
Private Const WF_CODE As Long = 2
Private Const WF_PIECE As Long = 3
Private Const WF_DETAIL As Long = 4
Private Const WF_CONVERT As Long = 5
Private Const WF_DRAW As Long = 6
Private Const WF_LOWER As Long = 7
Private Const WF_FUNDED As Long = 8
Private Const WF_POINTS As Long = 9
Private Const WF_POINT As Long = 10
Private Const WF_TRACE As Long = 11
Private Const WF_TRACE_DRAW As Long = 12
Private Const WF_TRACE_SIDE As Long = 13
Private Const WF_TRACE_KIND As Long = 14
Private Const WF_CONSTANT As Long = 15
Private Const WF_COUNTER As Long = 16
Private Const WALK_COUNTER_TOTAL As Long = 15
' How a walk ends (EngineWalk_Walk), and the fault a part of the walk not built ends a pass with (none since K-5c).
Private Const END_SELECTED As Long = 0
Private Const END_REVIEW As Long = 1
Private Const END_REFUSED As Long = 2
Private Const END_FAULT As Long = 3
Private Const WALK_NOT_BUILT As Long = 20726
' The year facts of a table walk (EngineWalk_TableFact 1 to 11), then its convert flag.
Private Const TABLE_FACTS As Long = 11
Private Const FIELD_STATUS As Long = 1
Private Const FIELD_VALUE As Long = 2
' Operation codes, as tests/engine_funding_export.OPS holds them.
Private Const OP_ADD As Long = 1
Private Const OP_SUB As Long = 2
Private Const OP_MUL As Long = 3
Private Const OP_DIV As Long = 4
Private Const OP_INT As Long = 5
Private Const OP_SQR As Long = 6
Private Const OP_LESS As Long = 7
Private Const OP_EQUAL As Long = 8
Private Const OP_MULSUB As Long = 9
Private Const OP_TWOPRODUCT As Long = 10
Private Const OP_ULP As Long = 20
Private Const OP_SUM As Long = 21
Private Const OP_ACCUMULATE As Long = 22
Private Const OP_CENTOF As Long = 30
Private Const OP_EDGEPAIR As Long = 31
Private Const OP_REFUSELARGE As Long = 32
Private Const OP_SUMSIGN As Long = 33
Private Const OP_LEGAL As Long = 40
Private Const OP_EXHAUSTION As Long = 41
Private Const OP_CONSTANTS As Long = 42
Private Const OP_FIRSTROOT As Long = 50
Private Const OP_YEARSCALE As Long = 51
Private Const OP_THRESHOLD As Long = 52
Private Const OP_STATUSCLASS As Long = 53
Private Const OP_WALKCONSTANTS As Long = 54
Private Const OP_WALKCONSTANT As Long = 55
' The queries of op legal, as tests/engine_funding_export.QUERIES holds them.
Private Const QUERY_NEXT As Long = 1
Private Const QUERY_BELOW As Long = 2
Private Const QUERY_NEXT_ABOVE As Long = 3
Private Const QUERY_AT_OR_BELOW As Long = 4
Private Const QUERY_FIRST_ABOVE As Long = 5
' The constants EngineLegal_Constant numbers, 1 to this.
Private Const LEGAL_CONSTANTS As Long = 7
' The constants EngineWalk_Constant numbers, 1 to this.
Private Const WALK_CONSTANTS As Long = 3

' The probe or walk being answered, for the failure message, and which of the two it is.
Private mProbe As Long
Private mItem As String
' The receipt of a walk run, in its order: walks, selected, review, refused, fault, not_built, lookup_misses,
' walk_signed_zero.
Private mReceipt(1 To 8) As Long
' The receipt of a year run, in its order: years, posted, funded, unfunded, review, refused, fault, second_passes,
' allowance, not_ported, signed_zero, cent_limit.
Private mYears(1 To 12) As Long
Private Const ANNUAL_DIGEST As String = "028ff3c9fb16f5a6275946f4a5aa6fce61562299818c2c03a34cc8346746c72c"
Private Const BASE_DIGEST As String = "53a355c675e94306a26b08668fd943f660b58cd3673ea5667e31f34dc2534444"
Private mAnnualFile As Integer
Private mBase As Boolean
Private mTransactions As Long
Private mChecked As Long
' The values of the probe being answered, 1 to mFilled, and the size of mOutputs, held in its own variable (in
' LibreOffice an array whose own UBound sizes it loses what is written to it; ParityCodec_ReadLines).
Private mOutputs() As Double
Private mFilled As Long
Private mRoom As Long

' Stop with the harness's own error number and a plain reason.
' Rule: a probe file that is not the one Python writes ends the run as failed, named.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub Refuse(ByVal reason As String)
    Err.Raise PARITY_FUNDING_REFUSED, "ParityFunding", reason
End Sub

' Decode a signed structural field without rounding it into another request.
' Rule: whole engine fault probes pass through. A fractional or out-of-range selector fails the fixture.
' Source: record:vba-port-rules
Private Function ProbeLong(ByVal x As Double) As Long
    If Not (x >= -2147483648# And x <= 2147483647) Then Refuse "A selector is outside the Long range."
    If x <> Fix(x) Then Refuse "A selector must be whole."
    ProbeLong = CLng(x)
End Function

' The mode the manifest names. Mode legal must carry the probe list's digest and count its probes (count_probes),
' returned in probes; modes table and funding, when they count their walks (count_walks, returned in walks), the walk
' list's digest; mode funding, when it counts its years (count_years, returned in years), the year list's digest;
' mode opening the opening list's digest and its households (count_households) and years. walks, years and
' households are -1 when the manifest does not count them.
' Rule: a manifest written for another field list is refused, never read.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function ReadManifest(ByVal folderName As String, ByRef probes As Long, ByRef walks As Long, _
                              ByRef years As Long, ByRef households As Long) As String
    Dim lines() As String
    Dim total As Long
    Dim k As Long
    Dim found As String
    Dim carried As String
    probes = -1
    walks = -1
    years = -1
    households = -1
    total = ParityCodec_ReadLines(folderName & "/manifest.txt", lines)
    For k = 1 To total
        If Left(lines(k), 5) = "mode " Then found = Mid(lines(k), 6)
        If Left(lines(k), 14) = "fields_digest " Then carried = Mid(lines(k), 15)
        If Left(lines(k), 13) = "count_probes " Then probes = ParityCodec_Whole(Mid(lines(k), 14))
        If Left(lines(k), 12) = "count_walks " Then walks = ParityCodec_Whole(Mid(lines(k), 13))
        If Left(lines(k), 12) = "count_years " Then years = ParityCodec_Whole(Mid(lines(k), 13))
        If Left(lines(k), 17) = "count_households " Then households = ParityCodec_Whole(Mid(lines(k), 18))
    Next k
    If found = "legal" Then
        If carried <> PROBE_FIELDS_DIGEST Then Refuse "manifest.txt was written for another probe field list."
        If probes < 0 Then Refuse "manifest.txt does not count the probes."
    End If
    If (found = "table" Or found = "funding") And walks >= 0 Then
        If carried <> WALK_FIELDS_DIGEST Then Refuse "manifest.txt was written for another walk field list."
    End If
    If found = "funding" And years >= 0 Then
        If walks >= 0 Then Refuse "manifest.txt counts both walks and years."
        If carried <> YEAR_FIELDS_DIGEST Then Refuse "manifest.txt was written for another year field list."
    End If
    If found = "base" Or found = "audit" Then
        If carried <> BASE_DIGEST Then Refuse "Wrong base field list."
        If households <> 1 Or years < 1 Then Refuse "Missing base population."
    End If
    If found = "path-audit" Then
        If carried <> "8a86aa36362be4d17fb7717db830861a54aff383ca947ec3de204700440af9c8" Then Refuse "Wrong audit fields."
        If households <> 1 Or years < 0 Then Refuse "Missing audit horizon."
    End If
    If found = "ledger" Or found = "blocks" Then
        If carried <> "a6f31d0572f8850352b93c95ec9ff26523dc043f36359190228b14d0669277b6" Then Refuse "Wrong ledger fields."
        If households <> 1 Or years < 0 Then Refuse "Missing ledger horizon."
    End If
    If found = "supplied" Then
        If carried <> SUPPLIED_DIGEST Then Refuse "Wrong path field list."
        If households <> 1 Or years < 0 Then Refuse "Missing return horizon."
    End If
    If found = "continuous" Then
        If carried <> CLOSE_DIGEST Then Refuse "Wrong continuous field list."
        If households < 1 Or years < 0 Then Refuse "Missing continuous population."
    End If
    If found = "opening" Then
        If carried <> OPENING_FIELDS_DIGEST Then Refuse "manifest.txt was written for another opening field list."
        If households < 0 Or years < 0 Then Refuse "manifest.txt does not count the households and years."
    End If
    ReadManifest = found
End Function

' 1 for True and 0 for False, as Python's expected answers write a comparison.
' Rule: a comparison's answer is written as a number of its own, never as VBA's -1.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function ProbeFlag(ByVal held As Boolean) As Double
    If held Then
        ProbeFlag = 1
    Else
        ProbeFlag = 0
    End If
End Function

' One more output of the probe being answered.
' Rule: a probe's values are written in the order Python writes its expected values.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub Emit(ByVal amount As Double)
    mFilled = mFilled + 1
    If mFilled > mRoom Then
        mRoom = 2 * mRoom
        ReDim Preserve mOutputs(1 To mRoom)
    End If
    mOutputs(mFilled) = amount
End Sub

' Op legal: reset a legal set to operands 1 (M) and 2 (C), add the points that follow operand 3 (their count) in
' order, write the listed points (count, then each), then answer each (kind, draw) pair that follows: found, value.
' Rule: the legal set is built and asked as the walk builds and asks it, by the engine's own procedures.
' Source: record:exact-cents-in-vba
Private Sub AnswerLegal(ByRef operands() As Double, ByVal count As Long)
    Dim adds As Long
    Dim k As Long
    Dim kind As Long
    Dim found As Boolean
    Dim value As Double
    Const queryWidth As Long = 2
    If count < 3 Then Refuse "Missing legal operands."
    adds = ProbeLong(operands(3))
    If adds < 0 Or adds > count - 3 Then Refuse "Invalid legal addition count."
    If (count - 3 - adds) Mod queryWidth <> 0 Then Refuse "Incomplete legal query."
    ' Validate every selector before a domain fault can end this probe with a ledger status.
    For k = 4 + adds To count - 1 Step queryWidth
        kind = ProbeLong(operands(k))
        If kind <> QUERY_NEXT And kind <> QUERY_BELOW And kind <> QUERY_NEXT_ABOVE And _
           kind <> QUERY_AT_OR_BELOW And kind <> QUERY_FIRST_ABOVE Then
            Refuse "Not a legal-set query: " & CStr(kind)
        End If
    Next k
    EngineLegal_Reset operands(1), operands(2)
    For k = 4 To 3 + adds
        EngineLegal_Add operands(k)
    Next k
    Emit CDbl(EngineLegal_PointCount())
    For k = 1 To EngineLegal_PointCount()
        Emit EngineLegal_Point(k)
    Next k
    For k = 4 + adds To count - 1 Step queryWidth
        found = True
        If operands(k) = QUERY_NEXT Then
            value = EngineLegal_Next(operands(k + 1), found)
        ElseIf operands(k) = QUERY_BELOW Then
            value = EngineLegal_Below(operands(k + 1), found)
        ElseIf operands(k) = QUERY_NEXT_ABOVE Then
            value = EngineLegal_NextAbove(operands(k + 1), found)
        ElseIf operands(k) = QUERY_AT_OR_BELOW Then
            value = EngineLegal_AtOrBelow(operands(k + 1), found)
        Else
            value = CDbl(EngineLegal_FirstAbove(operands(k + 1)))
        End If
        Emit ProbeFlag(found)
        Emit value
    Next k
End Sub

' Op exhaustion: operands M, broker_low, broker_high, traditional, traditional_high, C, roth, then the Roth limits
' layers; writes the count of exhaustion points, then each.
' Rule: the exhaustion points take the allocation facts as arguments, with no quote (design section 8, K-5a2).
' Source: record:exact-cents-in-vba
Private Sub AnswerExhaustion(ByRef operands() As Double, ByVal count As Long)
    Dim limits() As Double
    Dim points() As Double
    Dim total As Long
    Dim k As Long
    ReDim limits(1 To count)
    For k = 8 To count
        limits(k - 7) = operands(k)
    Next k
    total = EngineLegal_Exhaustion(operands(1), operands(2), operands(3), operands(4), operands(5), operands(6), _
                                   operands(7), limits, count - 7, points)
    Emit CDbl(total)
    For k = 1 To total
        Emit points(k)
    Next k
End Sub

' Answer one probe into mOutputs; returns its status: 0, or the error number an engine procedure raised, which is
' compared with Python's like any value. A refusal of the harness itself ends the run.
' Rule: every operation is the host's own or one engine procedure, with no arithmetic of the harness around it.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function AnswerOp(ByVal op As Long, ByRef operands() As Double, ByVal count As Long) As Long
    Dim code As Long
    Dim reason As String
    Dim found As Boolean
    Dim signedZero As Boolean
    Dim p As Double
    Dim e As Double
    Dim k As Long
    On Error GoTo Trapped
    If op = OP_ULP Then
        Emit EngineMath_Ulp(operands(1))
    ElseIf op = OP_ADD Then
        Emit operands(1) + operands(2)
    ElseIf op = OP_SUB Then
        Emit operands(1) - operands(2)
    ElseIf op = OP_MUL Then
        Emit operands(1) * operands(2)
    ElseIf op = OP_DIV Then
        Emit operands(1) / operands(2)
    ElseIf op = OP_INT Then
        Emit Int(operands(1))
    ElseIf op = OP_SQR Then
        Emit Sqr(operands(1))
    ElseIf op = OP_LESS Then
        Emit ProbeFlag(operands(1) < operands(2))
    ElseIf op = OP_EQUAL Then
        Emit ProbeFlag(operands(1) = operands(2))
    ElseIf op = OP_MULSUB Then
        Emit operands(1) * operands(2) - operands(3)
    ElseIf op = OP_TWOPRODUCT Then
        EngineLegal_TwoProduct operands(1), operands(2), p, e
        Emit e
    ElseIf op = OP_SUM Then
        Emit EngineMath_Sum(operands, 1, count)
    ElseIf op = OP_ACCUMULATE Then
        EngineMath_Accumulate operands, 1, count, mOutputs
        mFilled = count
        mRoom = count
    ElseIf op = OP_CENTOF Then
        p = EngineLegal_CentOf(operands(1), operands(2), operands(3), operands(4), found)
        Emit ProbeFlag(found)
        Emit p
    ElseIf op = OP_EDGEPAIR Then
        EngineLegal_EdgePair operands(1), operands(2) <> 0, operands(4), operands(3) <> 0, p, e
        Emit p
        Emit e
    ElseIf op = OP_REFUSELARGE Then
        Emit ProbeFlag(EngineLegal_RefuseLarge(operands(1)))
    ElseIf op = OP_SUMSIGN Then
        Emit CDbl(EngineLegal_SumSign(operands(1), operands(2), operands(3), operands(4)))
    ElseIf op = OP_LEGAL Then
        AnswerLegal operands, count
    ElseIf op = OP_EXHAUSTION Then
        AnswerExhaustion operands, count
    ElseIf op = OP_CONSTANTS Then
        EngineLegal_SetConstants operands(1)
        For k = 1 To LEGAL_CONSTANTS
            Emit EngineLegal_Constant(k)
        Next k
    ElseIf op = OP_FIRSTROOT Then
        If count <> 5 Then Refuse "Wrong selector operand count."
        ' Operand 5 is the quote's status before the call; the status after it is the fourth value.
        EngineSchedule_Reset 1
        EngineSchedule_Refuse ProbeLong(operands(5))
        p = EngineSchedule_FirstRootAfter(operands(1), operands(2), operands(3), operands(4), found, signedZero)
        Emit ProbeFlag(found)
        Emit p
        Emit ProbeFlag(signedZero)
        Emit CDbl(EngineSchedule_Status())
    ElseIf op = OP_YEARSCALE Then
        Emit EngineWalk_YearScale(operands(1), operands(2), operands(3))
    ElseIf op = OP_THRESHOLD Then
        Emit EngineWalk_RepriceThreshold(operands(1), operands(2))
    ElseIf op = OP_STATUSCLASS Then
        If count <> 1 Then Refuse "Wrong selector operand count."
        Emit CDbl(EngineSchedule_StatusClass(ProbeLong(operands(1))))
    ElseIf op = OP_WALKCONSTANTS Then
        For k = 1 To WALK_CONSTANTS
            Emit EngineWalk_Constant(k)
        Next k
    ElseIf op = OP_WALKCONSTANT Then
        If count <> 1 Then Refuse "Wrong selector operand count."
        Emit EngineWalk_Constant(ProbeLong(operands(1)))
    Else
        Refuse "Not a probe operation: " & CStr(op)
    End If
    AnswerOp = 0
    Exit Function
Trapped:
    code = Err.Number
    reason = Err.Description
    Resume Caught
Caught:
    On Error GoTo 0
    If code = PARITY_FUNDING_REFUSED Or code = PARITY_FUNDING_NOT_BUILT Then Err.Raise code, "ParityFunding", reason
    AnswerOp = code
End Function

' Answer one probe into the open file: its status, then each value when the status is 0.
' Rule: a fault is an answer of the probe, compared with Python's, never a pass.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub AnswerProbe(ByVal f As Integer, ByVal op As Long, ByRef operands() As Double, ByVal count As Long)
    Dim status As Long
    Dim k As Long
    mRoom = 8
    ReDim mOutputs(1 To mRoom)
    mFilled = 0
    status = AnswerOp(op, operands, count)
    Print #f, ParityCodec_LedgerLine(0, 0, mProbe, FIELD_STATUS, CDbl(status))
    If status <> 0 Then Exit Sub
    For k = 1 To mFilled
        Print #f, ParityCodec_LedgerLine(0, k, mProbe, FIELD_VALUE, mOutputs(k))
    Next k
End Sub

' Mode legal: answer every probe of probes.txt into actual.txt; returns how many were answered.
' Rule: the probes Python wrote are answered in order, each with its own operands, and their count is the manifest's.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function RunLegal(ByVal folderName As String, ByVal expected As Long) As Long
    Dim lines() As String
    Dim tokens() As String
    Dim operands() As Double
    Dim total As Long
    Dim count As Long
    Dim k As Long
    Dim n As Long
    Dim f As Integer
    total = ParityCodec_ReadLines(folderName & "/probes.txt", lines)
    If total < 1 Then Refuse "probes.txt is empty."
    If lines(1) <> "count " & CStr(expected) Or total - 1 <> expected Then
        Refuse "probes.txt does not hold the probes the manifest counts."
    End If
    f = FreeFile
    Open folderName & "/actual.txt" For Output As #f
    For n = 1 To expected
        mProbe = n
        tokens = Split(lines(n + 1), " ")
        If UBound(tokens) < 1 Then Refuse "Not a probe: " & lines(n + 1)
        count = ParityCodec_Whole(tokens(1))
        If count < 0 Or UBound(tokens) - 1 <> 4 * CDbl(count) Then Refuse "A probe's operands are not its count: " & lines(n + 1)
        If count > 0 Then
            ReDim operands(1 To count)
            For k = 1 To count
                operands(k) = ParityCodec_FromTokens(tokens, 2 + 4 * (k - 1))
            Next k
        Else
            ReDim operands(1 To 1)
        End If
        AnswerProbe f, ParityCodec_Whole(tokens(0)), operands, count
    Next n
    Close #f
    RunLegal = expected
End Function

' The numbers of one line of walks.txt (tag, count, then each number in the exact transport) into values(1 To
' count); returns the count. A line with another tag, or whose numbers are not its count, is refused.
' Rule: the walks Python wrote are read as written, never guessed.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function WalkLine(ByVal text As String, ByVal tag As String, ByRef values() As Double) As Long
    Dim tokens() As String
    Dim count As Long
    Dim k As Long
    tokens = Split(text, " ")
    If UBound(tokens) < 1 Then Refuse "Not a line of walks.txt: " & text
    If tokens(0) <> tag Then Refuse "walks.txt holds " & tokens(0) & " where a " & tag & " line belongs."
    count = ParityCodec_Whole(tokens(1))
    If count < 0 Or UBound(tokens) - 1 <> 4 * CDbl(count) Then Refuse "A line's numbers are not its count: " & text
    If count > 0 Then
        ReDim values(1 To count)
    Else
        ReDim values(1 To 1)
    End If
    For k = 1 To count
        values(k) = ParityCodec_FromTokens(tokens, 2 + 4 * (k - 1))
    Next k
    WalkLine = count
End Function

' The tag of a line of walks.txt.
' Rule: the walks Python wrote are read as written, never guessed.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function LineTag(ByVal text As String) As String
    Dim at As Long
    at = InStr(text, " ")
    If at = 0 Then
        LineTag = text
    Else
        LineTag = Left(text, at - 1)
    End If
End Function

' Walk one pass and return how it ended (0 selected, 1 review, 2 refused, 3 fault); code gets EngineWalk_Code, or
' the error number of a fault the walk raised (a draw the replay does not hold, a quote's or EngineLegal's fault),
' which is compared with Python's like any value.
' Rule: a fault is an answer of the walk, compared with Python's, never a pass.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function WalkOne(ByVal convert As Boolean, ByRef limits() As Double, ByVal layers As Long, _
                         ByRef code As Long) As Long
    Dim reason As String
    On Error GoTo Trapped
    WalkOne = EngineWalk_Walk(convert, limits, layers)
    code = EngineWalk_Code()
    Exit Function
Trapped:
    code = Err.Number
    reason = Err.Description
    Resume Caught
Caught:
    On Error GoTo 0
    If code = PARITY_FUNDING_REFUSED Or code = PARITY_FUNDING_NOT_BUILT Then Err.Raise code, "ParityFunding", reason
    WalkOne = END_FAULT
End Function

' Write one walk's answer to the open file, under trial (1 in the walk modes, the pass number in a year run): how it
' ended and its code; for a refusal or a fault the convert flag only; for a selection its draw, lower request and
' status, for a review its rule's piece and site; then the convert flag, the listed points, the 15 counters and the
' trace.
' Rule: a walk writes what Python's export writes for it, field by field (tests/engine_funding_export.outcome_rows).
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub WriteWalk(ByVal f As Integer, ByVal trial As Long, ByVal walk As Long, ByVal ended As Long, _
                      ByVal code As Long, ByVal convert As Boolean)
    Dim k As Long
    Print #f, ParityCodec_LedgerLine(trial, 0, walk, WF_END, CDbl(ended))
    Print #f, ParityCodec_LedgerLine(trial, 0, walk, WF_CODE, CDbl(code))
    Print #f, ParityCodec_LedgerLine(trial, 0, walk, WF_CONVERT, ProbeFlag(convert))
    If ended = END_REFUSED Or ended = END_FAULT Then Exit Sub
    If ended = END_SELECTED Then
        Print #f, ParityCodec_LedgerLine(trial, 0, walk, WF_DRAW, EngineWalk_Selection(1))
        Print #f, ParityCodec_LedgerLine(trial, 0, walk, WF_LOWER, EngineWalk_Selection(2))
        Print #f, ParityCodec_LedgerLine(trial, 0, walk, WF_FUNDED, ProbeFlag(EngineWalk_Funded()))
    Else
        Print #f, ParityCodec_LedgerLine(trial, 0, walk, WF_PIECE, CDbl(EngineWalk_ReviewPiece()))
        Print #f, ParityCodec_LedgerLine(trial, 0, walk, WF_DETAIL, CDbl(EngineWalk_ReviewDetail()))
    End If
    Print #f, ParityCodec_LedgerLine(trial, 0, walk, WF_POINTS, CDbl(EngineLegal_PointCount()))
    For k = 1 To EngineLegal_PointCount()
        Print #f, ParityCodec_LedgerLine(trial, k, walk, WF_POINT, EngineLegal_Point(k))
    Next k
    For k = 1 To WALK_COUNTER_TOTAL
        Print #f, ParityCodec_LedgerLine(trial, 0, walk, WF_COUNTER + k - 1, CDbl(EngineWalk_Counter(k)))
    Next k
    Print #f, ParityCodec_LedgerLine(trial, 0, walk, WF_TRACE, CDbl(EngineWalk_TraceCount()))
    For k = 1 To EngineWalk_TraceCount()
        Print #f, ParityCodec_LedgerLine(trial, k, walk, WF_TRACE_DRAW, EngineWalk_Trace(k, 1))
        Print #f, ParityCodec_LedgerLine(trial, k, walk, WF_TRACE_SIDE, EngineWalk_Trace(k, 2))
        Print #f, ParityCodec_LedgerLine(trial, k, walk, WF_TRACE_KIND, EngineWalk_Trace(k, 3))
    Next k
End Sub

' Count one walk's end in the receipt.
' Rule: every walk is counted by how it ended; a part not built is counted apart from the other faults.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub TallyWalk(ByVal ended As Long, ByVal code As Long)
    mReceipt(1) = mReceipt(1) + 1
    If ended = END_SELECTED Then
        mReceipt(2) = mReceipt(2) + 1
    ElseIf ended = END_REVIEW Then
        mReceipt(3) = mReceipt(3) + 1
    ElseIf ended = END_REFUSED Then
        mReceipt(4) = mReceipt(4) + 1
    ElseIf code = WALK_NOT_BUILT Then
        mReceipt(6) = mReceipt(6) + 1
    Else
        mReceipt(5) = mReceipt(5) + 1
    End If
    mReceipt(7) = mReceipt(7) + EngineWalk_LookupMisses()
    mReceipt(8) = mReceipt(8) + EngineWalk_SignedZeroCalls()
End Sub

' Modes table and funding: walk every pass of walks.txt into actual.txt and write receipt.txt; returns how many were
' walked. First the constants every walk run checks by hex: EngineWalk's three, then EngineLegal's seven.
' Rule: the walks Python wrote are walked in order, each with its own year, and their count is the manifest's.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function RunWalks(ByVal folderName As String, ByVal modeName As String, ByVal expected As Long) As Long
    Dim lines() As String
    Dim values() As Double
    Dim header() As Double
    Dim limits() As Double
    Dim total As Long
    Dim at As Long
    Dim n As Long
    Dim k As Long
    Dim count As Long
    Dim headerCount As Long
    Dim layers As Long
    Dim first As Long
    Dim side As Long
    Dim ended As Long
    Dim code As Long
    Dim convert As Boolean
    Dim tag As String
    Dim f As Integer
    Dim fReceipt As Integer
    total = ParityCodec_ReadLines(folderName & "/walks.txt", lines)
    If total < 2 Then Refuse "walks.txt is too short."
    If lines(1) <> "count " & CStr(expected) Then Refuse "walks.txt does not hold the walks the manifest counts."
    count = WalkLine(lines(2), "constants", values)
    If count <> 1 Then Refuse "The constants line holds one number."
    EngineLegal_SetConstants values(1)
    For k = 1 To 8
        mReceipt(k) = 0
    Next k
    f = FreeFile
    Open folderName & "/actual.txt" For Output As #f
    For k = 1 To WALK_CONSTANTS
        Print #f, ParityCodec_LedgerLine(1, k, 0, WF_CONSTANT, EngineWalk_Constant(k))
    Next k
    For k = 1 To LEGAL_CONSTANTS
        Print #f, ParityCodec_LedgerLine(1, WALK_CONSTANTS + k, 0, WF_CONSTANT, EngineLegal_Constant(k))
    Next k
    at = 3
    For n = 1 To expected
        mProbe = n
        If at > total Then Refuse "walks.txt ends before walk " & CStr(n) & "."
        headerCount = WalkLine(lines(at), "walk", header)
        at = at + 1
        If modeName = "table" Then
            first = TABLE_FACTS + 1
        Else
            first = 1
        End If
        If headerCount < first Then Refuse "A walk line is shorter than its facts."
        convert = (header(first) <> 0)
        layers = headerCount - first
        ReDim limits(1 To layers + 1)
        For k = 1 To layers
            limits(k) = header(first + k)
        Next k
        If modeName = "table" Then
            EngineWalk_UseTable True
            For k = 1 To TABLE_FACTS
                EngineWalk_TableFact k, header(k)
            Next k
            Do While at <= total
                tag = LineTag(lines(at))
                If tag = "plain" Then
                    count = WalkLine(lines(at), tag, values)
                    EngineWalk_TableEntry values(1), 0, 0, values, 2, count
                ElseIf tag = "local" Then
                    count = WalkLine(lines(at), tag, values)
                    EngineWalk_TableEntry values(1), 1, 0, values, 2, count
                ElseIf tag = "status" Then
                    count = WalkLine(lines(at), tag, values)
                    If count <> 3 Then Refuse "A status line holds a side, a draw and a status."
                    side = ProbeLong(values(1))
                    If side <> 0 And side <> 1 Then Refuse "Invalid table side."
                    EngineWalk_TableEntry values(2), side, ProbeLong(values(3)), values, 1, 0
                Else
                    Exit Do
                End If
                at = at + 1
            Loop
        Else
            EngineWalk_UseTable False
            If at > total Then Refuse "walks.txt ends before the quote line of walk " & CStr(n) & "."
            count = WalkLine(lines(at), "quote", values)
            at = at + 1
            EngineQuote_Load values, count
        End If
        ended = WalkOne(convert, limits, layers, code)
        WriteWalk f, 1, n, ended, code, convert
        TallyWalk ended, code
    Next n
    Close #f
    If at <> total + 1 Then Refuse "walks.txt holds lines after its last walk."
    fReceipt = FreeFile
    Open folderName & "/receipt.txt" For Output As #fReceipt
    Print #fReceipt, "walks " & CStr(mReceipt(1))
    Print #fReceipt, "selected " & CStr(mReceipt(2))
    Print #fReceipt, "review " & CStr(mReceipt(3))
    Print #fReceipt, "refused " & CStr(mReceipt(4))
    Print #fReceipt, "fault " & CStr(mReceipt(5))
    Print #fReceipt, "not_built " & CStr(mReceipt(6))
    Print #fReceipt, "lookup_misses " & CStr(mReceipt(7))
    Print #fReceipt, "walk_signed_zero " & CStr(mReceipt(8))
    Close #fReceipt
    RunWalks = expected
End Function

' Walk the year's next pass with every error trapped; returns how the step ended: 0 when it walked a pass, 1 when
' the pass rule asks for none, or 2 when it raised a fault (code gets the error number, compared with Python's).
' Rule: a fault is an answer of the year, compared with Python's, never a pass.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function YearPass(ByRef code As Long) As Long
    Dim reason As String
    On Error GoTo Trapped
    If EngineFunding_NextPass() Then
        YearPass = 0
    Else
        YearPass = 1
    End If
    Exit Function
Trapped:
    code = Err.Number
    reason = Err.Description
    Resume Caught
Caught:
    On Error GoTo 0
    If code = PARITY_FUNDING_REFUSED Or code = PARITY_FUNDING_NOT_BUILT Then Err.Raise code, "ParityFunding", reason
    YearPass = 2
End Function

' Settle the year with every error trapped; returns 0, or the error number of the fault it raised.
' Rule: a fault is an answer of the year, compared with Python's, never a pass.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function YearSettle() As Long
    Dim code As Long
    Dim reason As String
    On Error GoTo Trapped
    EngineFunding_Settle
    YearSettle = 0
    Exit Function
Trapped:
    code = Err.Number
    reason = Err.Description
    Resume Caught
Caught:
    On Error GoTo 0
    If code = PARITY_FUNDING_REFUSED Or code = PARITY_FUNDING_NOT_BUILT Then Err.Raise code, "ParityFunding", reason
    YearSettle = code
End Function

' Write the year's own answer (pass 0, item 0): how it ended and its code, the passes, and when posted its status,
' request, lower request, convert flag and the posted quote's fields; and count it in the receipt.
' Rule: a year writes what Python's export writes for it, field by field (tests/engine_funding_years.solved).
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub WriteYear(ByVal f As Integer, ByVal year As Long, ByVal ended As Long, ByVal code As Long, _
                      ByVal passes As Long)
    Dim k As Long
    Print #f, ParityCodec_LedgerLine(0, 0, year, YF_END, CDbl(ended))
    Print #f, ParityCodec_LedgerLine(0, 0, year, YF_CODE, CDbl(code))
    Print #f, ParityCodec_LedgerLine(0, 0, year, YF_PASSES, CDbl(passes))
    mYears(1) = mYears(1) + 1
    If passes = 2 Then mYears(8) = mYears(8) + 1
    If ended = END_SELECTED Then
        Print #f, ParityCodec_LedgerLine(0, 0, year, YF_STATUS, ProbeFlag(EngineFunding_Funded()))
        Print #f, ParityCodec_LedgerLine(0, 0, year, YF_REQUESTED, EngineFunding_Posted(1))
        Print #f, ParityCodec_LedgerLine(0, 0, year, YF_LOWER, EngineFunding_Posted(2))
        Print #f, ParityCodec_LedgerLine(0, 0, year, YF_CONVERT, ProbeFlag(EngineFunding_Convert()))
        For k = 1 To QUOTE_FIELDS
            Print #f, ParityCodec_LedgerLine(0, 0, year, YF_QUOTE + k - 1, EngineQuote_Out(k))
        Next k
        mYears(2) = mYears(2) + 1
        If EngineFunding_Funded() Then
            mYears(3) = mYears(3) + 1
        Else
            mYears(4) = mYears(4) + 1
        End If
        mYears(9) = mYears(9) + EngineWalk_Counter(ALLOWANCE_COUNTER)
    ElseIf ended = END_REVIEW Then
        mYears(5) = mYears(5) + 1
    ElseIf ended = END_REFUSED Then
        mYears(6) = mYears(6) + 1
        If code = REFUSED_NOT_PORTED Then mYears(10) = mYears(10) + 1
        If code = REFUSED_SIGNED_ZERO Then mYears(11) = mYears(11) + 1
        If code = REFUSED_CENT_LIMIT Then mYears(12) = mYears(12) + 1
    Else
        mYears(7) = mYears(7) + 1
    End If
End Sub

' Solve the loaded year n in steps and write it: code is the input check's (0 when the facts passed and were
' loaded). Each pass's walk is written under its pass number: with first 1 every pass, with first 2 only the last
' (a first pass that selects and is followed by a second is not written); a pass is written before the next one
' walks, and the last after the settlement, which may move its allowance counter. Then the year's own answer. As in
' EngineFunding_Solve, the passes stop only when EngineFunding_NextPass walks none, so a pass after a review or
' refusal is the module's.
' Rule: a year writes what Python's export writes for it, field by field (tests/engine_funding_years.solved).
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub StepYear(ByVal f As Integer, ByVal n As Long, ByVal code As Long, ByVal exact As Boolean, _
                     ByRef limits() As Double, ByVal layers As Long, ByVal first As Long)
    Dim ended As Long
    Dim stepped As Long
    Dim passes As Long
    passes = 0
    ended = END_SELECTED
    If code <> 0 Then
        ended = END_FAULT
    Else
        code = EngineFunding_Begin(exact, limits, layers)
        If code <> 0 Then ended = END_FAULT
    End If
    If ended = END_SELECTED Then
        Do
            stepped = YearPass(code)
            If stepped = 1 Then Exit Do
            passes = passes + 1
            If stepped = 2 Then
                ended = END_FAULT
                WriteWalk f, passes, n, END_FAULT, code, EngineFunding_Convert()
                Exit Do
            End If
            ended = EngineFunding_End()
            code = EngineFunding_Code()
            If ended <> END_SELECTED Or EngineFunding_PassDue() Then
                If passes >= first Or ended <> END_SELECTED Then
                    WriteWalk f, passes, n, ended, code, EngineFunding_Convert()
                End If
            Else
                code = YearSettle()
                If code <> 0 Then ended = END_FAULT
                WriteWalk f, passes, n, END_SELECTED, 0, EngineFunding_Convert()
                Exit Do
            End If
        Loop
    End If
    WriteYear f, n, ended, code, passes
End Sub

' Mode funding with count_years: check, load and solve every year of years.txt in steps, writing each pass's walk
' under its pass number and the year's own answer into actual.txt, then receipt.txt; returns how many were solved.
' First the constants every walk run checks by hex, under pass 0. A pass is written before the next one walks, and
' the last after the settlement, which may move its allowance counter. As in EngineFunding_Solve, the passes stop
' only when EngineFunding_NextPass walks none, so a pass after a review or refusal is the module's, not the loop's.
' Rule: the years Python wrote are solved in order, each with its own facts, and their count is the manifest's.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function RunYears(ByVal folderName As String, ByVal expected As Long) As Long
    Dim lines() As String
    Dim values() As Double
    Dim header() As Double
    Dim limits() As Double
    Dim total As Long
    Dim at As Long
    Dim n As Long
    Dim k As Long
    Dim count As Long
    Dim headerCount As Long
    Dim layers As Long
    Dim code As Long
    Dim f As Integer
    Dim fReceipt As Integer
    total = ParityCodec_ReadLines(folderName & "/years.txt", lines)
    If total < 2 Then Refuse "years.txt is too short."
    If lines(1) <> "count " & CStr(expected) Then Refuse "years.txt does not hold the years the manifest counts."
    count = WalkLine(lines(2), "constants", values)
    If count <> 1 Then Refuse "The constants line holds one number."
    EngineLegal_SetConstants values(1)
    For k = 1 To 12
        mYears(k) = 0
    Next k
    EngineWalk_UseTable False
    f = FreeFile
    Open folderName & "/actual.txt" For Output As #f
    For k = 1 To WALK_CONSTANTS
        Print #f, ParityCodec_LedgerLine(0, k, 0, WF_CONSTANT, EngineWalk_Constant(k))
    Next k
    For k = 1 To LEGAL_CONSTANTS
        Print #f, ParityCodec_LedgerLine(0, WALK_CONSTANTS + k, 0, WF_CONSTANT, EngineLegal_Constant(k))
    Next k
    at = 3
    For n = 1 To expected
        mProbe = n
        If at >= total Then Refuse "years.txt ends before year " & CStr(n) & "."
        headerCount = WalkLine(lines(at), "year", header)
        If headerCount < 1 Then Refuse "A year line holds its exact flag first."
        layers = headerCount - 1
        ReDim limits(1 To layers + 1)
        For k = 1 To layers
            limits(k) = header(1 + k)
        Next k
        count = WalkLine(lines(at + 1), "quote", values)
        at = at + 2
        If count < QF_TOTAL Then Refuse "A quote line is shorter than the facts vector's fixed places."
        code = EngineFunding_Check(values)
        If code = 0 Then EngineQuote_Load values, count
        StepYear f, n, code, header(1) <> 0, limits, layers, 1
    Next n
    Close #f
    If at <> total + 1 Then Refuse "years.txt holds lines after its last year."
    fReceipt = FreeFile
    Open folderName & "/receipt.txt" For Output As #fReceipt
    Print #fReceipt, "years " & CStr(mYears(1))
    Print #fReceipt, "posted " & CStr(mYears(2))
    Print #fReceipt, "funded " & CStr(mYears(3))
    Print #fReceipt, "unfunded " & CStr(mYears(4))
    Print #fReceipt, "review " & CStr(mYears(5))
    Print #fReceipt, "refused " & CStr(mYears(6))
    Print #fReceipt, "fault " & CStr(mYears(7))
    Print #fReceipt, "second_passes " & CStr(mYears(8))
    Print #fReceipt, "allowance " & CStr(mYears(9))
    Print #fReceipt, "not_ported " & CStr(mYears(10))
    Print #fReceipt, "signed_zero " & CStr(mYears(11))
    Print #fReceipt, "cent_limit " & CStr(mYears(12))
    Close #fReceipt
    RunYears = expected
End Function

' Check that the walk changed no input of the quote.
' Rule: S10 compares the entire input vector and the sealed account split and schedules, then
' checks every output of a fresh plain quote at the posted request, including signed zero.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub CheckPurity(ByRef beforeWalk() As Double)
    Dim original(1 To QO_TOTAL) As Double
    Dim j As Long
    If Not EngineQuote_Pure() Then Refuse "S10: the walk changed quote inputs."
    If UBound(beforeWalk) <> EngineYear_VectorTotal() Then Refuse "S10: vector length changed."
    For j = 1 To QO_TOTAL
        original(j) = EngineQuote_Out(j)
    Next j
    If EngineFunding_RepriceAnnual() <> QS_PRICED Then
        Refuse "S10: the posted request cannot be repriced."
    End If
    For j = 1 To QO_TOTAL
        If ParityCodec_Encode(original(j)) <> ParityCodec_Encode(EngineQuote_Out(j)) Then
            Refuse "S10: repricing changed quote field " & CStr(j)
        End If
    Next j
    If Not EngineQuote_Pure() Then Refuse "S10: repricing changed quote inputs."
    For j = 1 To EngineYear_VectorTotal()
        If ParityCodec_Encode(beforeWalk(j)) <> ParityCodec_Encode(EngineYear_Vector(j)) Then
            Refuse "S10: changed funding vector field " & CStr(j)
        End If
    Next j
End Sub

' Write every figure of one posted year.
' Rule: one checked posting per ordinal. Keep conditional keys sparse and use the calendar year.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub WriteAnnual(ByVal h As Long, ByVal k As Long, ByVal ordinal As Long)
    Dim fieldIndex As Long
    Dim value As Double
    Dim postedYear As Long
    Dim owner As Long
    Dim checks As Long
    If mTransactions + 1 <> ordinal Then Refuse "Missing or repeated annual transaction."
    checks = EngineSettle_Checks()
    If checks < 1 Then Refuse "Missing balance checks."
    postedYear = CLng(EngineFacts_Year(k, FACT_YEAR))
    If Not mBase Then owner = h
    For fieldIndex = 1 To ANNUAL_TOTAL
        If EngineSettle_Read(k, fieldIndex, value) Then
            If mBase And fieldIndex > 98 Then Refuse "Unexpected conditional base field."
            Print #mAnnualFile, ParityCodec_LedgerLine(owner, 0, postedYear, fieldIndex, value)
        ElseIf fieldIndex <= 98 Then
            Refuse "Missing common annual field."
        End If
    Next fieldIndex
    mTransactions = mTransactions + 1
    mChecked = mChecked + checks
End Sub

' Open and select every plan year of one household folder, writing its opening state under item h of year 0 and each
' year under its number in the run; returns the household's years. A year line names its calendar year, its number
' and its plan year, which must be the plan's own; the state line is the state at the top of the year.
' Rule: the years Python wrote are opened in order, first from Start and later from Python's state.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function OpeningHousehold(ByVal f As Integer, ByVal folderName As String, ByVal householdName As String, _
                                  ByVal h As Long, ByVal previous As Long, _
                                  ByRef payrollYears As Long, ByRef places As Long, ByVal chained As Boolean) As Long
    Dim lines() As String
    Dim header() As Double
    Dim values() As Double
    Dim total As Long
    Dim count As Long
    Dim at As Long
    Dim n As Long
    Dim k As Long
    Dim m As Long
    Dim ordinal As Long
    Dim beforeWalk() As Double
    Dim planYear As Long
    Dim code As Long
    Dim ended As Long
    Dim passes As Long
    LoadProjection folderName, householdName, False
    EngineYear_Start
    For k = 1 To YS_TOTAL
        Print #f, ParityCodec_LedgerLine(0, h, 0, OF_START + k - 1, EngineYear_State(k))
    Next k
    total = ParityCodec_ReadLines(folderName & "/" & householdName & "/years.txt", lines)
    If total < 1 Then Refuse "years.txt is empty."
    If Left(lines(1), 6) <> "count " Then Refuse "years.txt starts with its count."
    m = ParityCodec_Whole(Mid(lines(1), 7))
    If m <> EngineFacts_YearTotal() Then Refuse "The year count differs from the plan horizon."
    If chained Then
        If total <> 1 + m Then Refuse "years.txt does not hold the years it counts."
    Else
        If total <> 1 + 2 * m Then Refuse "years.txt does not hold the years it counts."
    End If
    at = 2
    For n = 1 To m
        If WalkLine(lines(at), "year", header) <> 3 Then
            Refuse "A year line holds its calendar year, number and plan year."
        End If
        at = at + 1
        If Not chained Then
            count = WalkLine(lines(at), "state", values)
            at = at + 1
        End If
        ordinal = previous + n
        mProbe = ordinal
        If header(2) <> ordinal Then Refuse "A year line is out of ordinal sequence."
        If header(3) <> n Then Refuse "A year line has the wrong plan position."
        planYear = n
        If EngineFacts_Year(planYear, FACT_YEAR) <> header(1) Then Refuse "A year line names another plan year."
        If chained Then
            If EngineYear_State(YS_HISTORY) <> n - 1 Then Refuse "Wrong carried year."
        ElseIf n = 1 Then
            If count <> YS_TOTAL Then Refuse "Wrong opening state length."
            For k = 1 To YS_TOTAL
                If values(k) <> EngineYear_State(k) Then Refuse "The opening state differs from the plan."
            Next k
        Else
            EngineYear_SetState values, count
        End If
        EngineYear_Open planYear
        Print #f, ParityCodec_LedgerLine(0, 0, ordinal, OF_SEPP_BALANCE, EngineYear_Opened(YO_SEPP_BALANCE))
        Print #f, ParityCodec_LedgerLine(0, 0, ordinal, OF_SURCHARGE, EngineYear_Opened(YO_SURCHARGE))
        Print #f, ParityCodec_LedgerLine(0, 0, ordinal, OF_SEASONED_1, EngineYear_Opened(YO_SEASONED_1))
        Print #f, ParityCodec_LedgerLine(0, 0, ordinal, OF_SEASONED_1 + 1, EngineYear_Opened(YO_SEASONED_2))
        Print #f, ParityCodec_LedgerLine(0, 0, ordinal, OF_LAYERS, CDbl(EngineYear_Layers()))
        For k = 1 To EngineYear_Layers()
            Print #f, ParityCodec_LedgerLine(0, k, ordinal, OF_ACCESS, EngineYear_Access(k))
        Next k
        ReDim beforeWalk(1 To EngineYear_VectorTotal())
        For k = 1 To EngineYear_VectorTotal()
            beforeWalk(k) = EngineYear_Vector(k)
            Print #f, ParityCodec_LedgerLine(0, k, ordinal, OF_VECTOR, beforeWalk(k))
        Next k
        places = places + EngineYear_VectorTotal()
        If EngineFacts_PayConfirmed(planYear) Then payrollYears = payrollYears + 1
        ended = EngineYear_Select()
        code = EngineFunding_Code()
        passes = EngineFunding_Passes()
        If passes > 0 Then WriteWalk f, passes, ordinal, ended, code, EngineFunding_Convert()
        WriteYear f, ordinal, ended, code, passes
        If chained Then
            If ended <> 0 Then Refuse "The funding year did not post."
            CheckPurity beforeWalk
            EngineSettle_Post planYear
            WriteAnnual h, planYear, ordinal
            For k = 1 To YS_TOTAL
                Print #f, ParityCodec_LedgerLine(0, 0, ordinal, OF_VECTOR + k, EngineYear_State(k))
            Next k
            For k = 1 To 2 * planYear
                Print #f, ParityCodec_LedgerLine(0, k, ordinal, OF_VECTOR + YS_TOTAL + 1, EngineYear_History(k))
            Next k
        End If
    Next n
    OpeningHousehold = m
End Function

' Mode opening: set the state law and the constants, then open and select every year of every listed household in
' list order into actual.txt, and write receipt.txt; returns how many years were selected, which must be the
' manifest's count, as the households must be. First the constants every walk run checks by hex, under year 0.
' Rule: the households and years Python wrote are run in order, and their counts are the manifest's.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function RunOpening(ByVal folderName As String, ByVal expectedHouseholds As Long, _
                            ByVal expectedYears As Long, ByVal chained As Boolean) As Long
    Dim listed() As String
    Dim lines() As String
    Dim total As Long
    Dim k As Long
    Dim answered As Long
    Dim payrollYears As Long
    Dim places As Long
    Dim f As Integer
    Dim fReceipt As Integer
    If chained Then
        If ParityCodec_ReadLines(folderName & "/annual_schema.txt", lines) <> 1 Then Refuse "Missing annual schema."
        If lines(1) <> ANNUAL_DIGEST Then Refuse "Wrong annual schema."
        mTransactions = 0
        mChecked = 0
        mAnnualFile = FreeFile
        If mBase Then
            Open folderName & "/actual_base.txt" For Output As #mAnnualFile
        Else
            Open folderName & "/actual_annual.txt" For Output As #mAnnualFile
        End If
    End If
    SetupProjection folderName
    For k = 1 To 12
        mYears(k) = 0
    Next k
    f = FreeFile
    Open folderName & "/actual.txt" For Output As #f
    For k = 1 To WALK_CONSTANTS
        Print #f, ParityCodec_LedgerLine(0, k, 0, WF_CONSTANT, EngineWalk_Constant(k))
    Next k
    For k = 1 To LEGAL_CONSTANTS
        Print #f, ParityCodec_LedgerLine(0, WALK_CONSTANTS + k, 0, WF_CONSTANT, EngineLegal_Constant(k))
    Next k
    total = ParityCodec_ReadLines(folderName & "/households.txt", listed)
    If total <> expectedHouseholds Then Refuse "households.txt does not list the households the manifest counts."
    answered = 0
    payrollYears = 0
    places = 0
    For k = 1 To total
        If listed(k) = "" Then Refuse "The household list holds a blank line."
        answered = answered + OpeningHousehold(f, folderName, listed(k), k, answered, payrollYears, places, chained)
    Next k
    Close #f
    EngineStatePolicy_Select SP_NONE
    If answered <> expectedYears Then Refuse "The households hold another count of years than the manifest's."
    If chained Then
        Close #mAnnualFile
        If mTransactions <> answered Or mYears(2) <> answered Then Refuse "Missing annual balances."
        fReceipt = FreeFile
        Open folderName & "/audit.txt" For Output As #fReceipt
        Print #fReceipt, "years " & CStr(answered)
        Print #fReceipt, "transactions " & CStr(mTransactions)
        Print #fReceipt, "balances_checked " & CStr(mChecked)
        Print #fReceipt, "balances_open " & CStr(answered - mTransactions)
        Close #fReceipt
    End If
    fReceipt = FreeFile
    Open folderName & "/receipt.txt" For Output As #fReceipt
    Print #fReceipt, "households " & CStr(total)
    Print #fReceipt, "years " & CStr(mYears(1))
    Print #fReceipt, "posted " & CStr(mYears(2))
    Print #fReceipt, "funded " & CStr(mYears(3))
    Print #fReceipt, "unfunded " & CStr(mYears(4))
    Print #fReceipt, "review " & CStr(mYears(5))
    Print #fReceipt, "refused " & CStr(mYears(6))
    Print #fReceipt, "fault " & CStr(mYears(7))
    Print #fReceipt, "second_passes " & CStr(mYears(8))
    Print #fReceipt, "allowance " & CStr(mYears(9))
    Print #fReceipt, "not_ported " & CStr(mYears(10))
    Print #fReceipt, "signed_zero " & CStr(mYears(11))
    Print #fReceipt, "cent_limit " & CStr(mYears(12))
    Print #fReceipt, "payroll_years " & CStr(payrollYears)
    Print #fReceipt, "places " & CStr(places)
    Close #fReceipt
    RunOpening = answered
End Function

' Delete the answers of an earlier run.
' Rule: only missing scratch files may be ignored. Keep Resume Next out of the caller in Calc.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub ClearResults(ByVal folderName As String)
    On Error Resume Next
    Kill folderName & "/path_audit.txt"
    Kill folderName & "/actual_ledger.txt"
    Kill folderName & "/actual_policy.txt"
    Kill folderName & "/actual_detail.txt"
    Kill folderName & "/actual_annual.txt"
    Kill folderName & "/actual_base.txt"
    Kill folderName & "/audit.txt"
    Kill folderName & "/actual.txt"
    Kill folderName & "/receipt.txt"
    Kill folderName & "/answered.txt"
End Sub

' Run the mode the manifest names in the given folder. Always leaves done.txt; error.txt names a failure.
' Rule: every harness entry point traps its errors, writes a result file and a done-file, and shows no dialog.
' Source: record:vba-port-rules
Public Sub ParityFunding_RunIn(ByVal folderName As String)
    Dim message As String
    Dim modeName As String
    Dim probes As Long
    Dim walks As Long
    Dim years As Long
    Dim households As Long
    Dim answered As Long
    On Error GoTo Failed
    mProbe = 0
    mItem = "probe"
    Parity_WriteText folderName & "/started.txt", "started"
    ClearResults folderName
    modeName = ReadManifest(folderName, probes, walks, years, households)
    mBase = (modeName = "base" Or modeName = "audit")
    If modeName = "table" And walks < 0 Then
        Refuse "A table manifest counts its walks (count_walks)."
    ElseIf modeName = "funding" And walks < 0 And years < 0 Then
        Refuse "A funding manifest counts its walks (count_walks) or its years (count_years)."
    ElseIf modeName = "paths" Then
        Err.Raise PARITY_FUNDING_NOT_BUILT, "ParityFunding", "Parity mode " & modeName & " is not built yet (unit K-5f)."
    ElseIf Not mBase And modeName <> "legal" And modeName <> "table" And modeName <> "funding" And modeName <> "opening" And modeName <> "continuous" _
           And modeName <> "supplied" And modeName <> "ledger" And modeName <> "path-audit" And modeName <> "blocks" Then
        Refuse "ParityFunding_Run runs the modes legal, funding, table, opening, base, audit and paths, not " & _
               modeName & "."
    End If
    ParityCodec_Begin folderName
    If modeName = "legal" Then
        answered = RunLegal(folderName, probes)
    ElseIf modeName = "supplied" Or modeName = "ledger" Or modeName = "path-audit" Or modeName = "blocks" Then
        mItem = "scenario"
        answered = RunSupplied(folderName, years, modeName = "ledger" Or modeName = "blocks", _
                               modeName = "path-audit", modeName = "blocks")
    ElseIf modeName = "opening" Or modeName = "continuous" Or mBase Then
        mItem = "year"
        answered = RunOpening(folderName, households, years, modeName <> "opening")
    ElseIf years >= 0 Then
        mItem = "year"
        answered = RunYears(folderName, years)
    Else
        mItem = "walk"
        answered = RunWalks(folderName, modeName, walks)
    End If
    ParityCodec_End
    Parity_WriteText folderName & "/answered.txt", CStr(answered)
    Parity_WriteText folderName & "/done.txt", "done"
    Exit Sub
Failed:
    message = "Error " & CStr(Err.Number) & ": " & Err.Description & " (" & mItem & " " & CStr(mProbe) & ")"
    If Err.Number = 20734 Then
        message = "Error " & CStr(Err.Number) & ": identity " & Err.Description & " fails in year " & _
                  CStr(EngineSettle_FaultYear) & " by " & CStr(EngineSettle_FaultGap) & " (ordinal " & CStr(mProbe) & ")"
    End If
    Resume Cleanup
Cleanup:
    On Error Resume Next
    EngineFunding_RevokeAnnual
    Reset
    ClearResults folderName
    ParityCodec_End
    Parity_WriteText folderName & "/error.txt", message
    Parity_WriteText folderName & "/done.txt", "failed"
End Sub

' Headless entry point: the folder comes from the environment.
' Rule: the CI harness reads its folder from ENGINE_PARITY_DIR.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Public Sub ParityFunding_Run()
    ParityFunding_RunIn Environ("ENGINE_PARITY_DIR")
End Sub

' Load the state law and the constants that every household shares.
' Rule: all continuous modes read the same exact constants.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub SetupProjection(ByVal folderName As String)
    Dim law() As Double
    Dim lines() As String
    Dim values() As Double
    Dim total As Long
    Dim count As Long
    total = ParityCodec_ReadValues(folderName & "/state_law.txt", law)
    EngineStatePolicy_SetLaw law, total
    If ParityCodec_ReadLines(folderName & "/constants.txt", lines) <> 1 Then Refuse "constants.txt holds one line."
    count = WalkLine(lines(1), "constants", values)
    If count <> 8 Then Refuse "The constants line holds the closeness and the vector's seven constants."
    EngineLegal_SetConstants values(1)
    EngineYear_SetConstants values, 2
    EngineWalk_UseTable False
End Sub

' Load one household and build its facts and policies.
' Rule: rebuild all pricing inputs when the household changes.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub LoadProjection(ByVal folderName As String, ByVal householdName As String, ByVal baseOnly As Boolean)
    Dim lines() As String
    Dim code As Long
    If ParityCodec_ReadLines(folderName & "/" & householdName & "/state.txt", lines) <> 2 Then
        Refuse "state.txt must hold a jurisdiction and a version."
    End If
    code = EngineStatePolicy_Resolve(lines(1), lines(2))
    ParityLoader_ReadBlocks folderName & "/" & householdName & "/inputs.txt"
    If baseOnly Then
        EnginePlan_LoadBase
    Else
        EnginePlan_Load
    End If
    EngineStatePolicy_Select code
    EngineFacts_Build False
    EnginePolicy_Build
    EngineStatePolicy_Build
End Sub

' Run every listed household from its own opening year.
' Rule: exercise the production loop without accepting opening balances or expected answers.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function RunSupplied(ByVal folderName As String, ByVal years As Long, ByVal report As Boolean, _
                             ByVal auditPath As Boolean, ByVal baseOnly As Boolean) As Long
    Dim lines() As String
    Dim values() As Double
    Dim rates() As Double
    Dim householdName As String
    Dim total As Long
    Dim paths As Long
    Dim at As Long
    Dim h As Long
    Dim k As Long
    Dim j As Long
    Dim supplied As Boolean
    Dim ended As Long
    Dim f As Integer
    Dim fDetail As Integer
    Dim fAudit As Integer
    Dim samplePath As Long
    Dim baselineOnly As Boolean
    Dim answeredRows As Long
    Dim fReport As Integer
    Dim fPolicy As Integer
    Dim calendarYear As Long
    Dim value As Double
    If ParityCodec_ReadLines(folderName & "/detail_schema.txt", lines) <> 1 Then Refuse "Missing detail schema."
    If lines(1) <> DETAIL_DIGEST Then Refuse "Wrong detail schema."
    If ParityCodec_ReadLines(folderName & "/policy_schema.txt", lines) <> 1 Then Refuse "Missing policy schema."
    If lines(1) <> POLICY_DIGEST Then Refuse "Wrong policy schema."
    SetupProjection folderName
    If ParityCodec_ReadLines(folderName & "/households.txt", lines) <> 1 Then Refuse "Expected one plan."
    householdName = lines(1)
    LoadProjection folderName, householdName, baseOnly
    If EngineFacts_YearTotal() <> years Then Refuse "Wrong return horizon."
    If auditPath Then
        If ParityCodec_ReadLines(folderName & "/sample.txt", lines) <> 1 Then Refuse "Expected a sample identity."
        baselineOnly = (lines(1) = "baseline")
        If Not baselineOnly Then samplePath = ParityCodec_Whole(lines(1))
    End If
    total = ParityCodec_ReadLines(folderName & "/returns.txt", lines)
    If total < 1 Then Refuse "No return scenarios."
    If Left(lines(1), 6) <> "count " Then Refuse "Missing return scenario count."
    paths = ParityCodec_Whole(Mid(lines(1), 7))
    If paths < 1 Then Refuse "No return scenarios."
    at = 2
    f = FreeFile
    Open folderName & "/actual_annual.txt" For Output As #f
    fDetail = FreeFile
    Open folderName & "/actual_detail.txt" For Output As #fDetail
    fPolicy = FreeFile
    Open folderName & "/actual_policy.txt" For Output As #fPolicy
    If report Then
        fReport = FreeFile
        Open folderName & "/actual_ledger.txt" For Output As #fReport
    End If
    If auditPath Then
        If baselineOnly Then
            If paths <> 1 Then Refuse "Expected one baseline path."
        Else
            If samplePath < 1 Or samplePath > paths Then Refuse "Invalid price path."
        End If
        fAudit = FreeFile
        Open folderName & "/path_audit.txt" For Output As #fAudit
    End If
    For h = 1 To paths
        If auditPath Then
            EngineFacts_Build (h = samplePath)
            EnginePolicy_Build
            EngineStatePolicy_Build
        End If
        mProbe = h
        If at > total Then Refuse "Missing scenario."
        If WalkLine(lines(at), "path", values) <> 3 Then Refuse "Missing path identity."
        at = at + 1
        If values(1) <> h Or values(2) <> years Then Refuse "Wrong path identity."
        If values(3) <> 0 And values(3) <> 1 Then Refuse "Unknown return source."
        supplied = (values(3) = 1)
        If (baseOnly Or baselineOnly) And supplied Then Refuse "A base plan uses entered returns."
        ReDim rates(0 To years, 1 To 4)
        If supplied Then
            For k = 1 To years
                If at >= total Then Refuse "Missing rates."
                If WalkLine(lines(at), "year", values) <> 2 Then Refuse "Missing rate identity."
                If values(1) <> EngineFacts_Year(k, FACT_YEAR) Or values(2) <> k Then Refuse "Wrong rate year."
                If WalkLine(lines(at + 1), "rates", values) <> 4 Then Refuse "Expected four rates."
                at = at + 2
                For j = 1 To 4
                    rates(k, j) = values(j)
                Next j
            Next k
        End If
        ended = EngineKernel_Project(years, supplied, rates)
        If ended = 1 And report Then
            If EngineKernel_Posted() >= years Then Refuse "Invalid review prefix."
        Else
            If ended <> 0 Then Refuse "Projection ended with code " & CStr(EngineFunding_Code())
            If EngineKernel_Posted() <> years Then Refuse "Incomplete path."
        End If
        answeredRows = answeredRows + EngineKernel_Posted()
        If report Then ExportRows fReport, h
        If auditPath Then ExportAudit fAudit, h, years
        For k = 1 To EngineKernel_Posted()
            calendarYear = CLng(EngineFacts_Year(k, FACT_YEAR))
            For j = 1 To YEAR_POLICY_SENIOR_DEDUCTION_QUALIFIED_COUNT
                If EngineKernel_Policy(k, j, value) Then
                    Print #fPolicy, ParityCodec_LedgerLine(h, 0, calendarYear, j, value)
                End If
            Next j
            For j = 1 To FUNDING_DETAIL_REVIEW_DETAIL
                If EngineKernel_Detail(k, j, value) Then
                    Print #fDetail, ParityCodec_LedgerLine(h, 0, calendarYear, j, value)
                End If
            Next j
            For j = 1 To ANNUAL_TOTAL
                If EngineKernel_Entry(k, j, value) Then
                    Print #f, ParityCodec_LedgerLine(h, 0, calendarYear, j, value)
                End If
            Next j
            For j = 1 To YS_TOTAL
                Print #f, ParityCodec_LedgerLine(h, 0, calendarYear, ANNUAL_TOTAL + j, EngineKernel_Close(k, j))
            Next j
            For j = 1 To 2 * k
                value = EngineKernel_Close(k, YS_TOTAL + j)
                Print #f, ParityCodec_LedgerLine(h, j, calendarYear, ANNUAL_TOTAL + YS_TOTAL + 1, value)
            Next j
        Next k
    Next h
    If auditPath Then Close #fAudit
    If report Then Close #fReport
    Close #fPolicy
    Close #fDetail
    Close #f
    If at <> total + 1 Then Refuse "Unexpected trailing rates."
    EngineStatePolicy_Select SP_NONE
    RunSupplied = answeredRows
End Function

' Write every filled cell of the base plan's ledger.
' Rule: carry every nonblank amount and code at its actual workbook row, including numeric zero.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub ExportRows(ByVal f As Integer, ByVal h As Long)
    Dim grid() As Double
    Dim kinds() As Long
    Dim r As Long
    Dim j As Long
    EngineLedger_Base grid, kinds
    For r = LEDGER_FIRST_ROW To LEDGER_LAST_ROW
        For j = 1 To LEDGER_WIDTH
            If kinds(r, j) <> 0 Then Print #f, ParityCodec_LedgerLine(h, kinds(r, j), r, j, grid(r, j))
        Next j
    Next r
End Sub

' Write the 40 audit figures of each year of one path.
' Rule: compare posted funding amounts by path, year and native field position.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub ExportAudit(ByVal f As Integer, ByVal h As Long, ByVal n As Long)
    Dim savedFacts() As Double
    Dim amounts() As Double
    Dim selections() As Double
    Dim outputRows() As Double
    Dim k As Long
    Dim j As Long
    EngineLedger_PathInputs n, savedFacts, amounts, selections
    EngineLedger_AuditPath n, savedFacts, amounts, selections, outputRows
    For k = 1 To n
        For j = 1 To 40
            Print #f, ParityCodec_LedgerLine(h, 0, k, j, outputRows(k, j))
        Next j
    Next k
End Sub

' Load the household that another harness module runs.
' Rule: one fixed fixture directory, without nesting harness entry points or codec sessions.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Public Sub ParityFunding_LoadRecord(ByVal folderName As String)
    SetupProjection folderName
    LoadProjection folderName, "record", False
End Sub

' Write the audit figures of a path that another harness module ran.
' Rule: compare the same forty amounts as the independent path audit.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Public Sub ParityFunding_RecordAudit(ByVal f As Integer, ByVal h As Long, ByVal years As Long)
    ExportAudit f, h, years
End Sub

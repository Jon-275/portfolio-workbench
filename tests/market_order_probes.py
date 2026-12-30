"""Compare the execution ordinal and storage position without pricing a single year."""
import engine_market_export as export
import engine_parity as parity

COUNTS = (2, 3, 4, 5, 32, 33, 499, 999, 1000, 1)


def order(pairs):
    """The Python capture loop alternates the two legs, then visits stresses in stored order."""
    slots = export.run_codes(pairs)
    execution = [code for pair in zip(slots[:pairs], slots[pairs:2 * pairs], strict=True) for code in pair]
    execution.extend(slots[2 * pairs:])
    positions = {code: j for j, code in enumerate(slots, 1)}
    assert len(positions) == len(execution) == 2 * pairs + 33
    return [(pairs, code, positions[code]) for code in execution]


def run(case):
    sources = parity.loader_sources()
    case.assertIn('EngineMarket', sources)
    expected = [row for n in COUNTS for row in order(n)]
    case.assertEqual(expected[:4], [(2, 1, 1), (2, 1001, 3), (2, 2, 2), (2, 1002, 4)])
    hook = '        answered = RunWords(folderName, counted)'
    case.assertEqual(sources['ParityMarket'].count(hook), 1)
    sources['ParityMarket'] = sources['ParityMarket'].replace(
        hook, '        answered = OrderProbe(folderName)') + PROBE.replace(
            '@COUNTS@', ', '.join(str(x) for x in COUNTS))
    export.write_word_trials(case.folder, [(1, 1, 1)])
    parity.install_profile(case.profile, sources)
    case.ran(limit=120)
    actual = [tuple(map(int, line.split())) for line in (case.folder / 'order.txt').read_text().splitlines()]
    case.assertEqual(len(actual), len(expected))
    for ordinal, (want, got) in enumerate(zip(expected, actual, strict=True), 1):
        case.assertEqual(got, want, f'Execution step {ordinal}')
    case.assertEqual((case.folder / 'answered.txt').read_text().strip(), str(len(actual)))
    print(f'{len(actual)} execution codes and stored positions matched, with no annual projections.')


PROBE = """
Private Sub BadPosition(ByVal byCode As Boolean, ByVal n As Long, ByVal argument As Long)
    Dim found As Long
    Dim caught As Long
    On Error GoTo Rejected
    If byCode Then
        found = EngineMarket_Position(n, argument)
    Else
        found = EngineMarket_Code(n, argument)
    End If
    On Error GoTo 0
    Refuse "Accepted invalid sequence or code."
Rejected:
    caught = Err.Number
    On Error GoTo 0
    If caught <> ENGINE_ERROR Then Refuse "Unexpected position error " & CStr(caught)
End Sub

Private Function OrderProbe(ByVal folderName As String) As Long
    Dim n As Long
    Dim i As Long
    Dim j As Long
    Dim code As Long
    Dim at As Long
    Dim f As Integer
    Dim minimum As Long
    Dim maximum As Long
    Dim counts As Variant
    Dim bad As Variant
    maximum = 2147483647
    minimum = -maximum - 1
    bad = Array(minimum, -1, 0, 1001, maximum)
    For i = LBound(bad) To UBound(bad)
        BadPosition False, CLng(bad(i)), 1
        BadPosition True, CLng(bad(i)), 1
    Next i
    counts = Array(@COUNTS@)
    f = FreeFile
    Open folderName & "/order.txt" For Output As #f
    For i = LBound(counts) To UBound(counts)
        n = CLng(counts(i))
        For j = 1 To 2 * n + 33
            code = EngineMarket_Code(n, j)
            at = EngineMarket_Position(n, code)
            Print #f, CStr(n) & " " & CStr(code) & " " & CStr(at)
            OrderProbe = OrderProbe + 1
        Next j
        BadPosition False, n, minimum
        BadPosition False, n, 0
        BadPosition False, n, 2 * n + 34
        BadPosition False, n, maximum
        If n < 1000 Then
            BadPosition True, n, n + 1
            BadPosition True, n, n + 1001
        End If
        bad = Array(minimum, -1, 0, 2014, 2100, 2114, 2200, 2208, maximum)
        For j = LBound(bad) To UBound(bad)
            BadPosition True, n, CLng(bad(j))
        Next j
    Next i
    Close #f
End Function
"""

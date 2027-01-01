"""Drive the batch state from a disposable profile. No prices, time series or worksheet writes."""
import engine_market_export as export
import engine_parity as parity


def notice(stage: int, first: tuple, stop: tuple, note: str) -> str:
    """Describe observed results independently, preserving both review and later stop."""
    if stage not in (5, 6, 7):
        return ''
    parts = []
    if first:
        count, path, year, rule, piece, convert, detail = first
        label = 'with conversion' if convert else 'without conversion'
        noun = 'path needs' if count == 1 else 'paths need'
        parts.append(f'{count} {noun} review so far. First review on path {path} in {year}, '
                     f'rule {rule}, piece {piece}, pass {label}, detail {detail}.')
    if stop:
        kind, code, year, reason = stop
        where = f'path {code}' + (f' in {year}' if year else '')
        if kind == 4:
            parts.append(f'Cancelled after {where}.' if code else 'Cancelled before the first path.')
        elif kind == 2:
            status = {17: 'NotPorted', 18: 'SignedZero'}[reason]
            parts.append(f'Refused {where} ({status}). The workbook cannot calculate this case.')
        else:
            error = note or {19: 'DrawAboveCentLimit'}[reason]
            parts.append(f'Failed on {where} (error {reason}). {error}.')
    return ' '.join([*parts, 'No cells changed. Any previous batch remains in place.'])


def outcomes():
    """The expected snapshot is independent of the module's stage constants and transitions."""
    def snapshot(stage, n=1, visited=0, audited=0, last=0, first=(), stop=(), next_code=0, note=''):
        values = (stage, n, 2 * n + 33 if n else 0, visited, audited, last,
                  *(first or (0,) * 7), *(stop or (0,) * 4), next_code)
        return ' '.join(map(str, values)) + '|' + note + '|' + notice(stage, first, stop, note)

    yield snapshot(0, n=0)
    yield snapshot(1, n=1000, next_code=1)
    yield snapshot(2, n=1000, visited=2033, last=2207)
    yield snapshot(3, n=1000, visited=2033, last=2207, next_code=99)
    yield snapshot(4, n=1000, visited=2033, audited=3, last=901)
    yield snapshot(7, n=1000, visited=2033, audited=3, last=901, stop=(4, 901, 0, 0))
    yield snapshot(4, visited=35, audited=3, last=1)
    yield snapshot(8, n=0)
    yield snapshot(7, visited=1, last=1, stop=(4, 1, 0, 0))
    review = (1, 1, 2030, 2, 13, 1, 7)
    yield snapshot(5, visited=1, last=1, first=review, stop=(4, 1, 0, 0))
    yield snapshot(5, visited=2, last=1001, first=review, stop=(2, 1001, 2032, 18))
    yield snapshot(5, visited=35, last=2207, first=(2, *review[1:]))
    yield snapshot(5, n=2, visited=3, last=2, first=(1, 1001, 2030, 2, 13, 1, 7),
                   stop=(3, 2, 2034, 6), note='Overflow')
    yield snapshot(6, visited=1, last=1, stop=(2, 1, 2031, 17))
    yield snapshot(6, visited=1, last=1, stop=(3, 1, 2031, 19))
    yield snapshot(6, visited=1, last=1, stop=(3, 1, 0, 18), note='Setup')
    yield snapshot(5, visited=35, audited=2, last=1, first=review)
    yield snapshot(6, visited=35, audited=2, last=1, stop=(3, 1, 2031, 20810), note='Unreconciled')
    yield snapshot(0, n=0)
    yield snapshot(1, next_code=1)
    yield snapshot(7, stop=(4, 0, 0, 0))
    yield snapshot(6, visited=1, last=1, stop=(2, 1, 2032, 18))


def run(case):
    import vba_modules

    sources = parity.loader_sources()
    sources.update(vba_modules.sources([module for module in vba_modules.ENGINE if module.name == 'EngineMarketNotice']))
    for name in ('EngineMarketNotice_Unwritten', 'EngineMarketNotice_YieldDue'):
        case.assertEqual(sources['EngineMarketNotice'].count('Public Function ' + name + '('), 1, name)
    # Only the disposable profile may drive these transitions directly.
    for entry in ('Begin', 'Ranks', 'Accept'):
        name = 'Private Sub EngineMarket_' + entry
        case.assertEqual(sources['EngineMarket'].count(name), 1)
        sources['EngineMarket'] = sources['EngineMarket'].replace(name, 'Public Sub EngineMarket_' + entry)
    hook = '        answered = RunWords(folderName, counted)'
    case.assertEqual(sources['ParityMarket'].count(hook), 1)
    sources['ParityMarket'] = sources['ParityMarket'].replace(
        hook, '        answered = OutcomeProbe(folderName)') + PROBE
    export.write_word_trials(case.folder, [(1, 1, 1)])
    parity.install_profile(case.profile, sources)
    case.ran(limit=120)
    expected = list(outcomes())
    actual = (case.folder / 'outcomes.txt').read_text().splitlines()
    case.assertEqual(len(actual), len(expected))
    for i, (want, got) in enumerate(zip(expected, actual, strict=True), 1):
        case.assertEqual(got, want, f'Snapshot {i}')
    case.assertEqual((case.folder / 'answered.txt').read_text().strip(), str(len(actual)))
    print(f'{len(actual)} batch snapshots matched. Twelve malformed transitions refused.')


PROBE = """
Private Sub SnapshotProbe(ByVal f As Integer, ByRef n As Long)
    Dim report() As Long
    Dim note As String
    Dim j As Long
    Dim lineText As String
    Dim message As String
    message = EngineMarketNotice_Unwritten()
    EngineMarket_Snapshot report, note
    If LBound(report) <> 1 Or UBound(report) <> 17 Then Refuse "Wrong report width."
    For j = 1 To 17
        lineText = lineText & CStr(report(j)) & " "
        report(j) = 9876
    Next j
    Print #f, lineText & CStr(EngineMarket_Next()) & "|" & note & "|" & message
    n = n + 1
End Sub

Private Sub PostClean(ByVal n As Long)
    Dim j As Long
    Dim review() As Double
    For j = 1 To n
        EngineMarket_Accept EngineMarket_Next(), 0, 0, 0, review, "", False
    Next j
End Sub

Private Sub ReviewPath(ByVal code As Long, ByVal calendarYear As Long, ByVal piece As Double)
    Dim review() As Double
    ReDim review(1 To FUNDING_DETAIL_REVIEW_DETAIL)
    review(FUNDING_DETAIL_YEAR) = calendarYear
    review(FUNDING_DETAIL_STATUS) = 3
    review(FUNDING_DETAIL_REVIEW_RULE) = 2
    review(FUNDING_DETAIL_REVIEW_PIECE) = piece
    review(FUNDING_DETAIL_CONVERSION_PASS) = 1
    review(FUNDING_DETAIL_REVIEW_DETAIL) = 7
    EngineMarket_Accept code, 1, calendarYear, 2, review, "", False
End Sub

Private Sub RankProbe(ByVal a As Long, ByVal b As Long, ByVal c As Long)
    Dim codes() As Long
    ReDim codes(1 To 3)
    codes(1) = a
    codes(2) = b
    codes(3) = c
    EngineMarket_Ranks codes
    codes(1) = 900
End Sub

Private Sub ReadyProbe()
    EngineMarket_Begin 1, 35
    PostClean 35
    RankProbe 1, 1, 1
End Sub

Private Sub InvalidProbe(ByVal which As Long)
    Dim report() As Long
    Dim review() As Double
    Dim note As String
    Dim caught As Long
    If which <> 1 Then EngineMarket_Begin 1, 35
    If which = 3 Then PostClean 1
    If which = 6 Then PostClean 35
    If which = 7 Or which = 8 Then
        ReadyProbe
        PostClean 3
    End If
    If which >= 11 Then ReviewPath 1, 2030, 13
    On Error GoTo Rejected
    Select Case which
        Case 1
            EngineMarket_Begin 1000, 2032
        Case 2
            EngineMarket_Accept 1001, 0, 0, 0, review, "", False
        Case 3
            EngineMarket_Accept 1, 0, 0, 0, review, "", False
        Case 4
            EngineMarket_Accept 1, 4, 0, 0, review, "", False
        Case 5
            RankProbe 1, 1, 1
        Case 6
            RankProbe 1, 1, 2
        Case 7
            EngineMarket_Accept 1, 0, 0, 0, review, "", False
        Case 8
            EngineMarket_Begin 2147483647, 35
        Case 9
            EngineMarket_Accept 1, 2, 2029, 16, review, "", False
        Case 10
            ReviewPath 1, 2030, -1
        Case 11
            ReviewPath 1001, 2032, 1.25
        Case 12
            ReDim review(1 To FUNDING_DETAIL_REVIEW_DETAIL)
            review(FUNDING_DETAIL_YEAR) = 2032
            review(FUNDING_DETAIL_STATUS) = 3
            review(FUNDING_DETAIL_REVIEW_RULE) = 2
            review(FUNDING_DETAIL_REVIEW_DETAIL) = 1
            EngineMarket_Accept 1001, 1, 2032, 2, review, "", False
    End Select
    On Error GoTo 0
    Refuse "Accepted a malformed transition " & CStr(which)
Rejected:
    caught = Err.Number
    On Error GoTo 0
    If caught <> ENGINE_ERROR Then Refuse "Unexpected transition failure " & CStr(which)
    EngineMarket_Snapshot report, note
    If report(MB_STAGE) <> MB_INVALID Or EngineMarket_Next() <> 0 Then Refuse "Outcome remained usable."
End Sub

Private Function OutcomeProbe(ByVal folderName As String) As Long
    Dim f As Integer
    Dim n As Long
    Dim j As Long
    Dim review() As Double
    f = FreeFile
    Open folderName & "/outcomes.txt" For Output As #f
    EngineMarket_Reset
    SnapshotProbe f, n
    EngineMarket_Begin 1000, 2033
    SnapshotProbe f, n
    PostClean 2033
    SnapshotProbe f, n
    RankProbe 99, 501, 901
    SnapshotProbe f, n
    PostClean 3
    SnapshotProbe f, n
    EngineMarket_Cancel
    SnapshotProbe f, n
    ReadyProbe
    PostClean 3
    SnapshotProbe f, n
    InvalidProbe 1
    SnapshotProbe f, n
    EngineMarket_Begin 1, 35
    PostClean 1
    EngineMarket_Cancel
    SnapshotProbe f, n
    EngineMarket_Begin 1, 35
    ReviewPath 1, 2030, 13
    EngineMarket_Cancel
    SnapshotProbe f, n
    EngineMarket_Begin 1, 35
    ReviewPath 1, 2030, 13
    EngineMarket_Accept 1001, 2, 2032, 18, review, "", False
    EngineMarket_Cancel
    SnapshotProbe f, n
    EngineMarket_Begin 1, 35
    ReviewPath 1, 2030, 13
    ReviewPath 1001, 2032, 21
    PostClean 33
    SnapshotProbe f, n
    EngineMarket_Begin 2, 37
    PostClean 1
    ReviewPath 1001, 2030, 13
    EngineMarket_Accept 2, 3, 2034, 6, review, "Overflow", False
    SnapshotProbe f, n
    EngineMarket_Begin 1, 35
    EngineMarket_Accept 1, 2, 2031, 17, review, "", False
    SnapshotProbe f, n
    EngineMarket_Begin 1, 35
    EngineMarket_Accept 1, 2, 2031, 19, review, "", False
    SnapshotProbe f, n
    EngineMarket_Begin 1, 35
    EngineMarket_Accept 1, 3, 0, 18, review, "Setup", False
    SnapshotProbe f, n
    ReadyProbe
    PostClean 1
    ReviewPath 1, 2030, 13
    SnapshotProbe f, n
    ReadyProbe
    PostClean 1
    EngineMarket_Accept 1, 3, 2031, 20810, review, "Unreconciled", False
    SnapshotProbe f, n
    For j = 2 To 12
        InvalidProbe j
    Next j
    EngineMarket_Reset
    SnapshotProbe f, n
    EngineMarket_Begin 1, 35
    SnapshotProbe f, n
    EngineMarket_Cancel
    SnapshotProbe f, n
    EngineMarket_Begin 1, 35
    EngineMarket_Accept 1, 2, 2032, 18, review, "", False
    SnapshotProbe f, n
    If EngineMarketNotice_YieldDue(5, 5) Then Refuse "Same tick yielded."
    If EngineMarketNotice_YieldDue(5, 5.125) Then Refuse "Early yield."
    If Not EngineMarketNotice_YieldDue(5, 5.25) Then Refuse "Lost exact quarter."
    If Not EngineMarketNotice_YieldDue(5, 6) Then Refuse "Lost delayed yield."
    If EngineMarketNotice_YieldDue(86399.875, 0) Then Refuse "Early rollover."
    If Not EngineMarketNotice_YieldDue(86399.875, 0.125) Then Refuse "Lost rollover."
    Close #f
    OutcomeProbe = n
End Function
"""

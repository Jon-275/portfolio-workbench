"""The Python side of the one test-only review seam (unit K-6a; design r3/design-k6.md, B19).

No household built from workbook inputs reaches a funding review, so every review case is
forced: ``forced_review`` makes the year loop's solver raise ``WalkNeedsReview(rule, piece,
convert, detail)`` in one plan year, and ``annual`` then raises ``YearNeedsReview`` there with
the years before it. The detail is carried as a code of the registry's
``funding_detail.review_detail`` table; the Python detail string is that code's text. The seam
computes nothing else, and no module under ``tools/`` refers to it (a test scans them). VBA's
side (a flag in ``EngineWalk`` set only by ``ParityLedger``) is unit K-6b's.
"""

from __future__ import annotations

from collections.abc import Iterator
from contextlib import contextmanager
from typing import Any

from risk_engine import annual, ledger
from risk_engine.funding import FundingRecord, FundingResult
from risk_engine.funding_direct import WalkNeedsReview


@contextmanager
def forced_review(model: Any, year: int, rule: str, piece: int, convert: bool, detail: int) -> Iterator[None]:
    """Make ``model``'s runs meet a review in calendar ``year`` with this rule, piece, pass and detail code.

    The rule must be a rule of the registry's code table and ``detail`` a 1-based code of its
    detail table; the years before ``year`` are solved as the engine solves them.
    """
    rules, details = ledger.CODES['funding_detail.review_rule'], ledger.CODES['funding_detail.review_detail']
    if rule not in rules or not 1 <= detail <= len(details):
        raise ValueError(f'The seam needs a coded rule and detail, not {rule!r} and {detail!r}.')
    calendar = [period.sheet.year for period in model.periods]
    if year not in calendar:
        raise ValueError(f'{year} is not a year of the plan.')
    target, original, calls = calendar.index(year), annual.solve_funding_recorded, [0]

    def solve(*arguments: Any, **options: Any) -> tuple[FundingResult, FundingRecord | None]:
        """Solve as the engine does until the forced year, then meet the review."""
        position = calls[0]
        calls[0] += 1
        if position == target:
            calls[0] = 0
            raise WalkNeedsReview(rule, piece, convert, details[detail - 1])
        return original(*arguments, **options)

    annual.solve_funding_recorded = solve
    try:
        yield
    finally:
        annual.solve_funding_recorded = original


def assert_unarmed(sources: dict[str, str]) -> None:
    """Reject hook declarations, calls, flags and indirect name references outside disposable profiles."""
    import re
    pattern = re.compile(r'EngineWalk_TestReview|mTestReview|EngineYear_TestCalendar', re.IGNORECASE)
    for module, source in sources.items():
        if pattern.search(source):
            raise ValueError(f'{module} contains the review test hook.')


def host_sources(sources: dict[str, str], requests: dict[int, tuple[int, str, int, bool, int]]) -> dict[str, str]:
    """Instrument disposable VBA modules only. Each request is consumed at one walk in one numbered path."""
    assert_unarmed(sources)
    patched = dict(sources)

    def insert(module: str, anchor: str, replacement: str) -> None:
        """Only instrument known call sites. Missing and repeated sites are unsafe."""
        if patched[module].count(anchor) != 1:
            raise ValueError(f'Unexpected {module} source for the review test.')
        patched[module] = patched[module].replace(anchor, replacement)

    args = ['        EngineWalk_TestReview 0, 0, 0, False, 0']
    for h, (year, rule, piece, convert, detail) in requests.items():
        code = ledger.CODES['funding_detail.review_rule'].index(rule) + 1
        for item in (h, year, detail):
            if type(item) is not int or not 1 <= item <= 2147483647:
                raise ValueError('Invalid test review identity.')
        if (type(piece) is not int or not 0 <= piece <= 2147483647 or type(convert) is not bool
                or detail > len(ledger.CODES['funding_detail.review_detail'])):
            raise ValueError('Invalid test review detail.')
        args.append(f'        If h = {h} Then EngineWalk_TestReview {year}, {code}, {piece}, {convert}, {detail}')
    anchor = '        ended = EngineKernel_Project(years, supplied, rates)'
    clear = args[0]
    insert('ParityFunding', anchor, '\n'.join([*args, anchor, clear]))
    anchor = ('Cleanup:\n    On Error Resume Next\n    EngineFunding_RevokeAnnual\n'
              '    Reset\n    ClearResults folderName')
    insert('ParityFunding', anchor, anchor + '\n' + clear)
    patched['EngineYear'] += """
' The test selects the calendar year the walk is pricing.
Public Function EngineYear_TestCalendar() As Double
    EngineYear_TestCalendar = EngineFacts_Year(mYear, FACT_YEAR)
End Function
"""
    insert('EngineWalk', 'Private mConvert As Boolean', """Private mConvert As Boolean
Private mTestReviewYear As Long
Private mTestReviewRule As Long
Private mTestReviewPiece As Long
Private mTestReviewConvert As Boolean
Private mTestReviewDetail As Long""")
    anchor = '    EngineLegal_Reset mMandatory, mCapacity'
    insert('EngineWalk', anchor, """    If mTestReviewYear > 0 And Not mTable Then
        If EngineYear_TestCalendar() = mTestReviewYear Then
            mTestReviewYear = 0
            ToReview mTestReviewRule, mTestReviewDetail
            mPiece = mTestReviewPiece
            mConvert = mTestReviewConvert
            EngineWalk_Walk = mEnd
            Exit Function
        End If
    End If
""" + anchor)
    patched['EngineWalk'] += """
' No setter is included in a product build.
Public Sub EngineWalk_TestReview(ByVal yr As Long, ByVal rule As Long, ByVal piece As Long, _
                                ByVal convert As Boolean, ByVal detail As Long)
    mTestReviewYear = 0
    If yr = 0 Then Exit Sub
    If rule < 1 Or rule > 4 Or piece < 0 Or detail < 1 Or detail > 9 Then
        Err.Raise ENGINE_ERROR, "EngineWalk", "Invalid test review."
    End If
    mTestReviewRule = rule
    mTestReviewPiece = piece
    mTestReviewConvert = convert
    mTestReviewDetail = detail
    mTestReviewYear = yr
End Sub
"""
    return patched

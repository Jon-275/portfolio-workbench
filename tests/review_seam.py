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

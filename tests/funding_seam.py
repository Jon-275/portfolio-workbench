"""Put a substitute funding solver where the year loop calls one (unit K-6a, B11).

``annual._fund`` calls ``funding.solve_funding_recorded``, which returns the posted result
and the settled pass's ``FundingRecord``. A test that runs the engine with another solver
(the stage S3 search, a stage oracle) patches ``annual.solve_funding_recorded`` with
``unrecorded(solver)``: the solver's result, and no record, because a substitute walks no
pass. Such a run's years therefore carry no funding record (``YearResult.ledger['funding']``
is ``None``), named, as under the workbook's request rule. ``annual`` no longer holds the name
``solve_funding``, so a patch of it fails rather than silently not running. The types are
imported for checking only, so that ``python_baseline`` can import this module on the v1.7.0
engine to add a household to its record.
"""

from __future__ import annotations

from collections.abc import Callable
from typing import TYPE_CHECKING, Any

if TYPE_CHECKING:  # The v1.7.0 engine has no FundingRecord; python_baseline imports this module there to record.
    from risk_engine.funding import FundingRecord, FundingResult

    Recorded = Callable[..., tuple[FundingResult, FundingRecord | None]]


def unrecorded(solver: Callable[..., FundingResult]) -> Recorded:
    """Return ``solver`` in the year loop's calling form: its result with no funding record."""

    def solve(*arguments: Any, **options: Any) -> tuple[FundingResult, FundingRecord | None]:
        """Answer the year with the substitute solver; it walks no pass, so it has no record."""
        return solver(*arguments, **options), None

    return solve


def observed(original: Recorded, keep: Callable[[FundingResult], None]) -> Recorded:
    """Return the year loop's solver unchanged, with ``keep`` called on each posted result."""

    def solve(*arguments: Any, **options: Any) -> tuple[FundingResult, FundingRecord | None]:
        """Solve as the engine does and hand the posted result to ``keep``."""
        result, record = original(*arguments, **options)
        keep(result)
        return result, record

    return solve

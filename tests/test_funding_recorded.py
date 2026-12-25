"""Hold ``funding.solve_funding_recorded`` to design K-6 B11 (unit K-6a, pre-check 2026-12-20).

Invariants, as built:

R1. Same result. On every year of the 52 recorded households, ``solve_funding_recorded``
    returns the very ``FundingResult`` that ``solve_funding`` returns, and
    ``solve_funding_counted``'s outputs are unchanged (one private body, the facts built once).
R2. The record is the settled pass's. ``passes`` is the number of passes (the settled one
    is always the last), ``posted_request`` and ``posted_lower`` are the result's posted
    requests, and ``selected_draw`` and ``lower`` are the pass's own (before ``_posted``).
R3. The kind has one defined value, by the first rule that holds in the order ``mandatory``,
    ``whole``, ``exhaustion``, ``edge_cent``; a plan with owned accounts is ``not_checked``; a
    draw that meets none is refused (a guard). ``mandatory`` needs a forced distribution:
    ``M > 0`` (council finding: a year with no forced distribution and a draw of 0 is ``whole``,
    so the only-draw-is-M column flags only real forced-distribution years).
R4. One seam. ``annual`` no longer holds the name ``solve_funding``, so a stale patch of it
    fails; every year of an engine run carries the record, and a run under a substitute
    solver (``funding_seam.unrecorded``) or the workbook's request rule carries none.

The kinds reached on the recorded households are counted and printed, each kind named,
zero counts included. All data is fictional.
"""

from __future__ import annotations

from collections import Counter
from types import SimpleNamespace
from typing import Any
from unittest import TestCase, mock

import funding_s3
import python_baseline
import python_baseline_model
import schedule_cases
from funding_seam import unrecorded
from risk_engine import annual, funding
from risk_engine.funding import (
    LEGAL_KINDS, FundingRecord, legal_kind, solve_funding, solve_funding_counted, solve_funding_recorded,
)

REPORT: list[str] = []


def tearDownModule() -> None:
    """Print each figure the pull request quotes."""
    for line in REPORT:
        print(f'\nfunding record: {line}')


def facts(mandatory: float, points: tuple[float, ...] = (), ownership: object = None) -> SimpleNamespace:
    """Return the few quote facts ``legal_kind`` reads, for a constructed year."""
    return SimpleNamespace(ownership=ownership, allocation=SimpleNamespace(mandatory=mandatory),
                           cash=SimpleNamespace(roth_access=()), points=points)


def exhausting(*draws: float) -> mock._patch:
    """Make the year's exhaustion points the given draws."""
    return mock.patch.object(funding, 'exhaustion', lambda allocation, access: tuple(
        SimpleNamespace(draw=draw) for draw in draws))


class LegalKindTests(TestCase):
    """R3 on constructed years: the order, the owned-account kind and the guard."""

    def test_the_kinds_and_their_order_are_pinned(self) -> None:
        self.assertEqual(LEGAL_KINDS, ('mandatory', 'whole', 'exhaustion', 'edge_cent', 'not_checked'))

    def test_each_rule_in_order(self) -> None:
        with exhausting(5.0, 7.25):
            cases = (
                (1.0, 1.0, (), 'mandatory'),     # M that is also a whole dollar: mandatory first
                (0.0, 0.0, (), 'whole'),         # no forced distribution (M = 0) and no draw: whole, not M
                (1.25, 1.25, (1.25,), 'mandatory'),  # M that is also listed
                (5.0, 1.25, (5.0,), 'whole'),    # an exhaustion point at a whole dollar: whole first
                (7.25, 1.25, (7.25,), 'exhaustion'),  # a non-whole exhaustion point that is also listed
                (3.01, 1.25, (3.01,), 'edge_cent'),
            )
            for draw, mandatory, points, kind in cases:
                with self.subTest(draw=draw):
                    self.assertEqual(legal_kind(draw, facts(mandatory), points), kind)

    def test_whole_and_exhaustion_swapped_is_caught(self) -> None:
        """The mutant that tests exhaustion before whole names a whole-dollar exhaustion point ``exhaustion``."""
        with exhausting(5.0):
            self.assertEqual(legal_kind(5.0, facts(1.25), (5.0,)), 'whole')
            self.assertEqual(legal_kind(5.0, facts(1.25), ()), 'whole')

    def test_an_owned_plan_is_not_checked_and_never_legal(self) -> None:
        with exhausting(5.0):
            self.assertEqual(legal_kind(5.0, facts(1.25, ownership=object()), ()), 'not_checked')
            self.assertEqual(legal_kind(3.017, facts(1.25, ownership=object()), ()), 'not_checked')

    def test_a_draw_in_no_rule_is_refused(self) -> None:
        with exhausting(5.0), self.assertRaisesRegex(ValueError, 'not in the legal set'):
            legal_kind(3.5, facts(1.25), (3.25,))


class RecordedHouseholdTests(TestCase):
    """R1 and R2 on every year of the 52 recorded households, with the kinds counted."""

    def test_the_result_is_solve_funding_s_and_the_record_is_the_settled_pass_s(self) -> None:
        kinds: Counter[str] = Counter()
        years = retried = zero_m_whole = 0
        for name in schedule_cases.names():
            for year in schedule_cases.years(name):
                with self.subTest(household=name, year=year.year):
                    result, record = solve_funding_recorded(year.tax, year.income, year.cash, exact=year.exact)
                    counted, passes = solve_funding_counted(year.tax, year.income, year.cash, exact=year.exact)
                    self.assertEqual(result, solve_funding(year.tax, year.income, year.cash, exact=year.exact))
                    self.assertEqual(result, counted)
                    self.assertEqual(result.walk, counted.walk)
                    self.assertEqual(result, year.result)
                    settled = passes[-1]
                    self.assertEqual(record, FundingRecord(
                        settled.draw, settled.lower, settled.convert, result.requested_draw, result.lower_draw,
                        len(passes), record.kind))
                    self.assertEqual(record.passes, len(result.walk))
                    found = funding.quote_facts(year.tax, year.income, year.cash)
                    self.assertEqual(record.kind, recomputed_kind(found, float(settled.draw), settled.points))
                    zero_m_whole += record.kind == 'whole' and found.allocation.mandatory == 0 and settled.draw == 0
                    kinds[record.kind] += 1
                    years += 1
                    retried += record.passes - 1
        self.assertEqual(years, 2169)
        self.assertEqual(sum(kinds.values()), years)
        self.assertEqual(kinds['not_checked'], 0)  # no recorded household owns its brokerage accounts
        REPORT.append(f'{years} recorded years; kinds ' + ', '.join(f'{kind} {kinds[kind]}' for kind in LEGAL_KINDS)
                      + f' (whole includes {zero_m_whole} years with no forced distribution and no draw; edge_cent '
                      f'is reached only by the constructed cases of LegalKindTests); years retried without a '
                      f'conversion {retried}')


def recomputed_kind(found: Any, draw: float, points: tuple[float, ...]) -> str:
    """Name a settled draw's kind from the year's facts, apart from ``legal_kind``: the test's own reading of B11."""
    allocation = found.allocation
    if found.ownership is not None:
        return 'not_checked'
    if allocation.mandatory > 0 and draw == allocation.mandatory:
        return 'mandatory'
    if draw == int(draw):
        return 'whole'
    if draw in {point.draw for point in funding.exhaustion(allocation, found.cash.roth_access)}:
        return 'exhaustion'
    if draw in points:
        return 'edge_cent'
    return 'none'


class SeamTests(TestCase):
    """R4: one seam, the record on every engine year, none under a substitute."""

    def test_annual_has_no_solve_funding(self) -> None:
        self.assertFalse(hasattr(annual, 'solve_funding'))
        with self.assertRaises(AttributeError):
            with mock.patch.object(annual, 'solve_funding', solve_funding):
                pass

    def test_every_engine_year_carries_the_record_and_a_substitute_carries_none(self) -> None:
        model = python_baseline_model.model(python_baseline.read('tx-single'))
        walked = model.run(model.baseline_returns, audit=True)
        self.assertTrue(walked.years)
        for row in walked.years:
            self.assertIsInstance(row.ledger['funding'], FundingRecord)
            self.assertNotIn('funding', row.audit)
        with funding_s3.undone():
            substituted = model.run(model.baseline_returns, audit=True)
        self.assertEqual([row.ledger['funding'] for row in substituted.years], [None] * len(substituted.years))
        plain = model.run(model.baseline_returns)
        self.assertEqual([row.ledger for row in plain.years], [None] * len(plain.years))

    def test_all_three_observers_preserve_recorded_funding(self) -> None:
        """A stale target, an empty observation or returning only half the pair must fail."""
        import engine_funding_years as years
        import engine_identities as identities
        import engine_year_opening as opening

        model = python_baseline_model.model(python_baseline.read('tx-single'))
        expected = model.run(model.baseline_returns, audit=True)
        seen = []

        def run() -> None:
            """Retain what the annual loop posted while the observer was installed."""
            seen.append(model.run(model.baseline_returns, audit=True))

        questions = years._asked(run)
        answers = identities._questions(run)
        self.assertGreater(len(expected.years), 0)
        self.assertEqual(len(questions), len(expected.years))
        self.assertEqual([q[2] for q in questions], [a[0] for a in answers])
        for q, answer, posted in zip(questions, answers, expected.years, strict=True):
            direct, record = solve_funding_recorded(*q[:3], exact=q[3])
            self.assertEqual(answer.result, direct)
            self.assertEqual(posted.ledger['funding'], record)
        original_run = annual.AnnualModel.run

        def capture(instance: Any, *args: Any, **kwargs: Any) -> Any:
            """Keep the actual result of the watched opening, including non-comparing fields."""
            found = original_run(instance, *args, **kwargs)
            seen.append(found)
            return found

        with mock.patch.object(annual.AnnualModel, 'run', capture):
            household = opening.run_household('tx-single', opening.opening_households()['tx-single'])
        self.assertEqual(len(seen), 3)
        for watched in seen:
            self.assertEqual(watched.years, expected.years)
            for actual, base in zip(watched.years, expected.years, strict=True):
                self.assertEqual(actual.ledger['funding'], base.ledger['funding'])
                self.assertEqual(actual.walk, base.walk)
        self.assertEqual([item.calendar_year for item in household.opened], [r.year for r in expected.years])
        self.assertTrue(all(item.year.passes for item in household.opened))

    def test_observers_reject_empty_runs(self) -> None:
        """An unobserved funding call must never qualify a population."""
        import engine_funding_years as years
        import engine_identities as identities
        for observer in (years._asked, identities._questions):
            with self.subTest(observer=observer.__name__), self.assertRaisesRegex(ValueError, 'No funding'):
                observer(lambda: None)

    def test_unrecorded_answers_with_the_substitute_and_no_record(self) -> None:
        year = schedule_cases.years('tx-single')[0]
        result, record = unrecorded(solve_funding)(year.tax, year.income, year.cash)
        self.assertEqual((result, record), (year.result, None))

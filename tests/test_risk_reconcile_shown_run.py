"""Hold ``annual.reconcile`` to unit K-5g: the workbook's saved rows are held to the run shown, and to nothing else.

Until unit K-5g ``reconcile`` ran the plan a second time under the formula workbook's own
request rule (requests to the cent) and held the saved rows to that run; the results shown
come from the whole-dollar walk (P-5, stage S4). The engine workbook saves the walk's own
rows, so the second run is gone: ``reconcile`` holds the saved rows to the one run it is
given. The cent rule is now a test-side oracle (``tests/workbook_cent_requests.py``). A test
that still holds a formula workbook's rows runs the plan and reconciles it inside one
``cent_run()`` block.

Two sets of annual rows exist for one plan and one path: **W**, the workbook's saved rows, and
**S**, the run passed to ``reconcile``. Invariants:

R1. A run is refused exactly when W differs from S by more than the tolerance in a year before
    the first yielding sale. Rows the walk wrote reconcile with no difference at all, in every
    recorded household.
R2. ``base`` must be the model's own run of its baseline path under the rule in force: a
    guardrail run, a run of another path, a run made under a stage engine and reconciled
    outside it, and a cent run reconciled outside its block are each refused.
R3. The receipt lost exactly seven keys and kept nineteen, in order; it holds numbers, text and
    ``None`` only. ``values_compared + known_h2_values`` is every audited value of every year.
R4. The first-yielding-sale rule is unchanged: under ``cent_run()`` each recorded household
    gives the years, values and first-sale years the receipt gave before K-5g.
R5. Nothing under ``tools`` imports or names the moved module or a name of the search, and
    ``reconcile`` and the report run no cent search.
R6. ``cent_run()`` is the stage S3 search by hex (``run`` and the block agree with the frozen
    record), restores the walk on the way out, refuses to start over another rule, and refuses
    a rule that cannot finish a year, naming the year, the reason and the function.
R7. Formula rows held to the walk with no cent rule are refused for the same six households
    as before the cent run existed, with the same counts.
R8. Every file that compares workbook cells with an engine run is listed with the run it
    holds; a holder of formula rows wraps each ``reconcile`` call and the run that makes its
    ``base`` in one ``with cent_run():`` block.

The workbook rows of the 52 households are the v1.7.0 record's audited rows, which equal the
formula workbooks to a cent. They price Oregon on the Legislative Revenue Office amounts, so
the whole module runs with them put back (``or1_undone.undone``, entered in ``setUpModule``).

This module replaces ``test_risk_reconcile_walk_undone``. What it retired, and why, is listed
in ``RETIRED`` below and printed with the figures.
"""

from __future__ import annotations

import ast
import copy
import hashlib
import json
import os
import subprocess
import sys
from collections import Counter
from collections.abc import Iterator, Sequence
from contextlib import ExitStack
from dataclasses import replace
from functools import cache
from pathlib import Path
from types import SimpleNamespace
from typing import Any
from unittest import TestCase
from unittest.mock import patch

import funding_s3
import h2_undone
import or1_undone
import precision_moves
import python_baseline as baseline
import python_baseline_model
import s3_record
import state_plain
import workbook_cent_requests
from native_model_acceptance import walk_moves
from risk_engine import annual, funding, report
from risk_engine.annual import SHORTFALL, AnnualModel, held_to_workbook, reconcile, reconciled_line
from risk_engine.missouri_editable_tax import MISSOURI_OWNER_PREVIEW
from risk_engine.native_annual import NativeAnnualModel
from risk_engine.paths import Guardrail
from risk_engine.scenario import load_scenario
from risk_engine.state_quote import CaliforniaQuote
from workbook_cent_requests import cent_run

ROOT = Path(__file__).resolve().parents[1]
TOOLS = ROOT / 'tools'
TESTS = ROOT / 'tests'
SHIPPED = ROOT / 'workbook' / 'retirement-model.xlsm'
SHEETS = ('Projection', 'Cash_Flow', 'Healthcare', 'Roth_Access')
MODULE = 'workbook_cent_requests'
THIS = Path(__file__).name
# The search's own names: defined in the test-side module and named by no file under tools.
SEARCH_NAMES = ('select_funding_cent', '_legacy_selection', 'bisected', 'LegacyGrid', 'SearchBoundaries',
                'FundingCutoff', 'funding_requirements', 'search_boundaries', 'tax_floor', 'request_to_the_cent',
                'HeldRun', '_FundingSearch', 'cent_run')
# What left tools with the search: four checks only the search read, now functions of the moved module.
MOVED_HELPERS = ('certify_federal_search', 'bad_rates', 'chart_rates', 'marketplace_magi_at_agi')
# The receipt before unit K-5g, in order, and the seven keys it lost.
OLD_RECEIPT_KEYS = (
    'years', 'values_compared', 'max_difference', 'tolerance_dollars', 'first_yielding_sale_year',
    'first_yielding_sale_years', 'years_reconciled', 'known_h2_years', 'known_h2_values', 'known_h2_values_differing',
    'known_h2_max_difference', 'held_to', 'known_walk_values', 'known_walk_values_differing',
    'known_walk_years_differing', 'known_walk_first_year', 'known_walk_max_difference', 'known_walk_largest_cell',
    'first_shortfall_ages', 'shortfall_years_differing', 'shown_values_differing_from_workbook',
    'shown_max_difference_from_workbook', 'request_rule_ended_year', 'request_rule_ended_reason', 'unmeasured_years',
    'unmeasured_values')
REMOVED_KEYS = ('held_to', 'known_walk_values', 'known_walk_values_differing', 'known_walk_years_differing',
                'known_walk_first_year', 'known_walk_max_difference', 'known_walk_largest_cell')
RECEIPT_KEYS = tuple(key for key in OLD_RECEIPT_KEYS if key not in REMOVED_KEYS)
# The four base keys the filing receipt of ``native_bootstrap`` lost with them.
REMOVED_BASE_KEYS = ('base_held_to', 'base_known_walk_values', 'base_known_walk_values_differing',
                     'base_known_walk_max_difference')
# Plan: (years held, years, values held, H2 values differing, walk values differing, of, years the walk moves, largest).
# The first five figures are the receipt's under ``cent_run()``; the walk's are counted beside it, test-side.
PINNED = {
    'audit-edge-oregon': (5, 5, 500, 0, 168, 500, 5, '748.73'),
    'audit-other-oregon': (5, 5, 500, 0, 85, 500, 5, '2609.47'),
    'audit-control-smaller': (5, 5, 500, 0, 39, 500, 5, '0.74'),
    'or-single': (36, 36, 3600, 0, 90, 3600, 15, '0.99'),
    'or-joint': (36, 36, 3600, 0, 180, 3600, 30, '0.96'),
    'x-ks-joint-survivor-health': (29, 29, 2900, 0, 934, 2900, 29, '10.38'),
    'texas-example': (24, 60, 2304, 551, 335, 5760, 36, '1.38'),
}
# The households whose formula rows the walk does not reconcile, with the values named: the rule before the
# cent run existed, and the result again for a formula workbook reconciled without ``cent_run()``.
OLD_RULE_REFUSED = {'or-single': 90, 'or-joint': 180, 'audit-edge-oregon': 168, 'audit-other-oregon': 85,
                    'audit-control-smaller': 39, 'x-ks-joint-survivor-health': 934}
# The walk's values past the tolerance in the twelve shipped state baselines, from their v1.7.0 records.
BASELINE_WALK = {'ca-single': 348, 'ca-joint': 288, 'fl-single': 384, 'fl-joint': 372, 'tx-single': 384,
                 'tx-joint': 372, 'ks-single': 41, 'ks-joint': 41, 'or-single': 90, 'or-joint': 180,
                 'mo-single': 360, 'mo-joint': 307}
NOT_MOVED = ('audit-age-all', 'audit-edge-senior', 'audit-edge-liquidate', 'audit-other-large',
             'audit-cohort-default75', 'audit-cohort-cohort73', 'audit-control-nonqualified', 'audit-control-medicare')
# First shortfall age (the workbook's rows, the run they are held to) where the two differ under the cent
# rule: both moved at H2 (stage S2). The walk moves two more ages (movement S4): (cent run, walk).
AGES = {'audit-other-large': (36, 37), 'x-ca-single-high-conv': (84, 85)}
WALK_AGES = {'audit-edge-oregon': (66, None), 'audit-other-oregon': (66, 67)}
# R4, from the receipts of the commit before K-5g: the totals of the 52 households (years held, values held,
# known H2 values, known H2 values differing, households with a yielding sale, with none, comparing no year),
# and a digest of every household's years, values and first-sale years.
FIRST_SALE_TOTALS = (611, 59332, 150832, 18531, 41, 11, 18)
FIRST_SALE_DIGEST = '53fb70fc8e3451212b0961b02c0dd365290720a8684f86b2c95e09b6f112385f'
FIRST_SALE_SIDES_DIFFER = ('audit-age-all', 'audit-age-excess', 'audit-edge-liquidate', 'audit-other-large',
                           'x-or-joint-retry')
# Every assertion of ``test_risk_reconcile_walk_undone`` that has no successor here, and why.
RETIRED = (
    ('audit_cases.WALK_MOVES: the walk moves of 23 audit households, case by case',
     'reconcile no longer makes a second run to count them; three households and the 20,895 total are still measured here'),
    ('the receipt says held_to == "cent requests"', 'the key is gone: one run is both shown and held'),
    ('known_walk_first_year and known_walk_largest_cell of the seven pinned plans',
     'the keys are gone; the count, the years and the largest move are still measured test-side'),
    ('known_walk_values + unmeasured_values is every audited value', 'no second run, so nothing is unmeasured'),
    ('a workbook equal to the cent run passes although the results shown are 1,000 dollars away, and counts them',
     'there is no separate shown run to be away'),
    ('a workbook that asked whole dollars is refused (or-single, 90 values)',
     'inverted on purpose: the walk\'s own rows now reconcile with no difference (R1)'),
    ('a rule that ends at or after the first yielding sale is counted, with its years held to nothing',
     'cent_run() refuses every ended rule by name (ruling k9-revision-6, E7)'),
    ('reconcile refuses an ended rule with "could not be completed ... nothing certifies the workbook there"',
     'reconcile runs no rule; the refusal is cent_run()\'s, "cent rule ended in <year>: <reason>"'),
    ('the walk clause of the line, in both forms, word for word', 'the clause is gone; the whole line is pinned'),
    ('reconcile(model, base, returns) refuses a path the rows are not on', 'the returns parameter is gone'),
    ('no _request_rule is left on the model or the class', 'the attribute is gone from the engine'),
    ('the one importer under tools is annual.reconcile', 'there is none (R5)'),
    ('the four base_held_to / base_known_walk_* keys appear once in native_bootstrap', 'they are gone (R3)'),
)
REPORT: list[str] = []
OREGON_BASIS = ExitStack()


def setUpModule() -> None:
    """Put back the v1.7.0 Oregon amounts that the recorded workbook rows priced, for the whole module."""
    OREGON_BASIS.enter_context(or1_undone.undone())


def tearDownModule() -> None:
    """Restore the engine's Oregon amounts, then print each figure the pull request quotes."""
    OREGON_BASIS.close()
    REPORT.append(f'{len(RETIRED)} assertions of the replaced module are retired: '
                  + '; '.join(f'{what} ({why})' for what, why in RETIRED))
    for line in REPORT:
        print(f'\nreconcile, shown run: {line}')


def saved_rows(record: dict[str, Any]) -> tuple[SimpleNamespace, ...]:
    """Return a v1.7.0 record's audited rows in the shape of a workbook's saved rows."""
    rows = []
    for position, year in enumerate(record['ledger']['years']):
        cells = {sheet: {column: float.fromhex(value) for column, value in year['audit'][sheet].items()}
                 for sheet in SHEETS}
        rows.append(SimpleNamespace(row=6 + position, year=year['year'], projection=cells['Projection'],
                                    cash=cells['Cash_Flow'], health=cells['Healthcare'], roth=cells['Roth_Access']))
    return tuple(rows)


def with_rows(model: Any, rows: Sequence[Any]) -> Any:
    """Return a copy of a model whose scenario holds ``rows`` as the workbook's saved rows."""
    held = copy.copy(model)
    held.scenario = replace(model.scenario, years=tuple(rows))
    return held


@cache
def household(name: str) -> tuple[Any, Any]:
    """Return a recorded household's model, holding its v1.7.0 rows as the workbook's, and its run with the walk."""
    record = baseline.read(name)
    model = with_rows(python_baseline_model.model(record), saved_rows(record))
    return model, model.run(model.baseline_returns, audit=True)


@cache
def cent(name: str) -> tuple[Any, dict[str, Any]]:
    """Run one recorded household under the cent rule and reconcile it in the same block: the run and the receipt."""
    model, _ = household(name)
    with cent_run():
        held = model.run(model.baseline_returns, audit=True)
        return held, reconcile(model, held)


def names() -> tuple[str, ...]:
    """Name the 52 recorded households."""
    return tuple(item.name for item in baseline.households())


def audits(run: Any) -> list[dict[str, dict[str, float]]]:
    """Return the audited rows of a run's years."""
    return [year.audit for year in run.years]


def audited(run: Any) -> int:
    """Count the audited values of a run."""
    return sum(len(cells) for year in run.years for cells in year.audit.values())


def as_rows(years: Sequence[Any], cells_of: Sequence[dict[str, dict[str, float]]] | None = None) -> tuple[Any, ...]:
    """Return saved rows built from a run's audited years, or from ``cells_of`` in their place."""
    rows = []
    for position, year in enumerate(years):
        cells = year.audit if cells_of is None else cells_of[position]
        rows.append(SimpleNamespace(row=6 + position, year=year.year, projection=cells['Projection'],
                                    cash=cells['Cash_Flow'], health=cells['Healthcare'], roth=cells['Roth_Access']))
    return tuple(rows)


def shifted(years: Sequence[Any], amount: float, only: tuple[int, str, str] | None = None) -> list[dict[str, dict[str, float]]]:
    """Return the audited cells of ``years`` with every value, or the one at ``only``, moved by ``amount``."""
    return [{sheet: {column: value + amount if only in (None, (position, sheet, column)) else value
                     for column, value in cells.items()} for sheet, cells in year.audit.items()}
            for position, year in enumerate(years)]


def replace_cell(row: Any, sheet: str, column: str, amount: float) -> SimpleNamespace:
    """Return a saved row with one cell moved by ``amount``."""
    cells = {name: dict(vars(row)[name]) for name in ('projection', 'cash', 'health', 'roth')}
    cells[sheet][column] += amount
    return SimpleNamespace(row=row.row, year=row.year, **cells)


def tools_trees() -> Iterator[tuple[Path, ast.Module]]:
    """Parse every Python file under tools."""
    for path in sorted(TOOLS.rglob('*.py')):
        yield path, ast.parse(path.read_text())


def named_in(tree: ast.AST) -> set[str]:
    """Return every name a module's code uses, imports, defines or reads as an attribute (text and comments excluded)."""
    found: set[str] = set()
    for node in ast.walk(tree):
        if isinstance(node, ast.Name):
            found.add(node.id)
        elif isinstance(node, ast.Attribute):
            found.add(node.attr)
        elif isinstance(node, (ast.FunctionDef, ast.ClassDef)):
            found.add(node.name)
        elif isinstance(node, (ast.Import, ast.ImportFrom)):
            found.update(part for alias in node.names for part in alias.name.split('.'))
            if isinstance(node, ast.ImportFrom) and node.module:
                found.update(node.module.split('.'))
    return found


def importers(trees: Sequence[tuple[Path, ast.Module]]) -> list[tuple[str, str | None]]:
    """List each import of the moved module as (file, enclosing function or None)."""
    found = []
    for path, tree in trees:
        inside: dict[ast.AST, str | None] = {}
        for function in ast.walk(tree):
            if isinstance(function, (ast.FunctionDef, ast.AsyncFunctionDef)):
                for node in ast.walk(function):
                    inside.setdefault(node, function.name)
        for node in ast.walk(tree):
            if isinstance(node, (ast.Import, ast.ImportFrom)) and (
                    any(MODULE in alias.name.split('.') for alias in node.names)
                    or (isinstance(node, ast.ImportFrom) and MODULE in (node.module or '').split('.'))):
                found.append((path.name, inside.get(node)))
    return found


class RecordedHouseholdTests(TestCase):
    """The 52 recorded households: formula rows under the cent rule, the walk's own rows, and what the walk moves."""

    def test_every_household_reconciles_under_the_cent_rule_and_the_walk_s_moves_are_counted(self) -> None:
        """52 of 52 pass inside ``cent_run()``; the pinned plans, the totals, the 8 unmoved plans; no rule ends."""
        moved = total = 0
        unmoved = []
        for name in names():
            with self.subTest(household=name):
                held, found = cent(name)
                _, shown = household(name)
                self.assertEqual(found['values_compared'] + found['known_h2_values'], audited(held))
                self.assertEqual(found['years_reconciled'] + found['known_h2_years'], found['years'])
                self.assertEqual((found['request_rule_ended_year'], found['request_rule_ended_reason'],
                                  found['unmeasured_years'], found['unmeasured_values']), (None, None, 0, 0))
                # One run is shown and held, so the shown counts are the held run's own.
                self.assertEqual(found['first_shortfall_ages']['shown'], held.first_failure_age)
                differing, values, years, largest = walk_moves(audits(shown), audits(held))
                self.assertEqual(values, audited(held))
                moved += differing
                total += values
                if not differing:
                    unmoved.append(name)
                if name in PINNED:
                    self.assertEqual((found['years_reconciled'], found['years'], found['values_compared'],
                                      found['known_h2_values_differing'], differing, values, years, f'{largest:.2f}'),
                                     PINNED[name])
                if name in BASELINE_WALK:
                    self.assertEqual(differing, BASELINE_WALK[name])
        self.assertEqual((moved, total, len(names()) - len(unmoved)), (20895, 210164, 44))
        self.assertEqual(tuple(unmoved), NOT_MOVED)
        REPORT.append(f'{len(names())} of {len(names())} recorded households reconcile inside cent_run(); 0 households '
                      f'where the cent rule ended; the walk moves {moved:,} of {total:,} audited values by more than '
                      f'{SHORTFALL} in {len(names()) - len(unmoved)} households and none in {len(unmoved)} '
                      f'({", ".join(unmoved)}), counted test-side against the cent run')
        REPORT.append('walk values past a cent in the twelve shipped baselines (v1.7.0 rows): '
                      + ', '.join(f'{name} {count}' for name, count in BASELINE_WALK.items()))

    def test_formula_rows_held_to_the_walk_are_refused_for_exactly_six_households(self) -> None:
        """R7: with no cent rule, ``reconcile`` refuses the six named plans, with their counts, and passes the other 46."""
        refused = {}
        for name in names():
            try:
                reconcile(*household(name))
            except ValueError as error:
                refused[name] = int(str(error).split(' values')[0].rsplit(' ', 1)[1])
        self.assertEqual(refused, OLD_RULE_REFUSED)
        REPORT.append(f'formula rows held to the walk, with no cent rule, are refused for {len(refused)} of '
                      f'{len(names())}: ' + ', '.join(f'{name} ({count} values)' for name, count in refused.items()))

    def test_rows_the_walk_wrote_reconcile_with_no_difference_in_every_household(self) -> None:
        """R1, the engine workbook's case: each household's saved rows replaced by its own walk run."""
        for name in names():
            with self.subTest(household=name):
                model, shown = household(name)
                found = reconcile(with_rows(model, as_rows(shown.years)), shown)
                self.assertEqual(found['values_compared'] + found['known_h2_values'], audited(shown))
                self.assertEqual((found['max_difference'], found['known_h2_values_differing'],
                                  found['known_h2_max_difference'], found['shown_values_differing_from_workbook'],
                                  found['shown_max_difference_from_workbook'], found['shortfall_years_differing']),
                                 (0.0, 0, 0.0, 0, 0.0, 0))
        REPORT.append(f'rows written by the walk reconcile to the run shown with 0 differences in {len(names())} of '
                      f'{len(names())} households, the six the walk refuses on formula rows among them '
                      f'({", ".join(OLD_RULE_REFUSED)})')

    def test_the_first_shortfall_ages_are_named_where_they_differ(self) -> None:
        """Under the cent rule two plans differ, both since H2; the walk moves two more ages, counted beside."""
        differ = {name: (ages['workbook'], ages['shown']) for name in names()
                  if (ages := cent(name)[1]['first_shortfall_ages'])['workbook'] != ages['shown']}
        self.assertEqual(differ, AGES)
        by_walk = {name: (cent(name)[0].first_failure_age, household(name)[1].first_failure_age) for name in names()
                   if cent(name)[0].first_failure_age != household(name)[1].first_failure_age}
        self.assertEqual(by_walk, WALK_AGES)
        for name in names():
            # The workbook's age is the released rule on its own rows, which is the v1.7.0 record's age.
            self.assertEqual(cent(name)[1]['first_shortfall_ages']['workbook'],
                             baseline.read(name)['ledger']['first_failure_age'], name)
        for name in WALK_AGES:
            with funding_s3.undone():
                model = household(name)[0]
                self.assertEqual(model.run(model.baseline_returns, audit=True).first_failure_age, WALK_AGES[name][0])
        self.assertIn("; the workbook's rows first show a shortfall at age 36 and the results shown at age 37 "
                      '(1 years differ in shortfall state).', reconciled_line(cent('audit-other-large')[1]))
        self.assertIn("; the workbook's rows first show a shortfall at age 84 and the results shown at age 85 "
                      '(1 years differ in shortfall state).', reconciled_line(cent('x-ca-single-high-conv')[1]))
        self.assertNotIn('first show a shortfall', reconciled_line(cent('audit-edge-oregon')[1]))
        REPORT.append(f'first shortfall age (workbook rows, cent run) differs in {len(differ)} of {len(names())} '
                      f'households, both since H2: {differ}. The walk moves {len(by_walk)} more ages (cent run, walk): '
                      f'{by_walk}')

    def test_the_run_under_the_workbook_s_rule_is_the_stage_s3_record_by_hex(self) -> None:
        """R6: all 55 base plans of the frozen stage S3 record, every audited value; the block gives the same rows."""
        kinds: Counter[str] = Counter()
        plans = values = 0
        for population in precision_moves.RECORDED:
            for name in precision_moves.names(population):
                with self.subTest(population=population, plan=name):
                    if population == 'households':
                        model = python_baseline_model.model(baseline.read(name))
                    else:
                        import older_layout_baseline as older  # noqa: PLC0415 - only this population needs it
                        import saved_ledger  # noqa: PLC0415
                        model = NativeAnnualModel(saved_ledger.scenario(baseline.read(name, older.GOLDEN)))
                    held = workbook_cent_requests.run(model, model.baseline_returns)
                    self.assertIsNone(held.ended_year)
                    recorded = [year['audit'] for year in s3_record.read(population, name)['ledger']['years']]
                    self.assertEqual([baseline.number(year.audit) for year in held.years], recorded)
                    if population == 'households':
                        self.assertEqual([baseline.number(year.audit) for year in cent(name)[0].years], recorded)
                    plans += 1
                    values += sum(len(cells) for year in held.years for cells in year.audit.values())
                    for period in model.periods:
                        state = period.year_tax.state
                        kinds[type(state).__name__ + (
                            (' with a dated exemption' if state.exemption is not None else ' forecast')
                            if isinstance(state, CaliforniaQuote) else '')] += 1
                    kinds['owned brokerage plans'] += model.scenario.brokerage_ownership is not None
                    kinds['Missouri at-par plans'] += model.scenario.state_policy == MISSOURI_OWNER_PREVIEW
        self.assertEqual(plans, 55)
        covered = {kind for kind, count in kinds.items() if count}
        self.assertEqual(covered, {'CaliforniaQuote forecast', 'NoStateIncomeTax', 'SharedStateQuote'})
        REPORT.append(f'{plans} base plans of the stage S3 record, {values:,} audited values, equal by hex under the '
                      f'moved search (the four moved checks included); plan years by state quote '
                      f'{dict(sorted(kinds.items()))}. Not covered by the record, and held by the search\'s own tests '
                      'instead: the Kansas candidate quote (test_risk_state_quote, test_risk_brokerage_transaction), '
                      'California with a dated exemption (test_risk_cent_selector_sweep, test_risk_h3_cent_oracle), '
                      'owned brokerage and Missouri at par (test_risk_missouri_brokerage_settlement)')


class FirstSaleTests(TestCase):
    """R4: the first-yielding-sale rule gives what it gave before K-5g."""

    def test_the_first_yielding_sale_figures_of_every_household_are_unchanged(self) -> None:
        """Years and values held, known H2 values and both first-sale years, against the receipts before K-5g."""
        figures = {}
        for name in names():
            found = cent(name)[1]
            sides = found['first_yielding_sale_years']
            figures[name] = [found[key] for key in ('years_reconciled', 'years', 'values_compared', 'known_h2_years',
                                                    'known_h2_values', 'known_h2_values_differing',
                                                    'first_yielding_sale_year')] + [sides['workbook'], sides['engine']]
        receipts = [cent(name)[1] for name in names()]
        totals = (sum(found['years_reconciled'] for found in receipts), sum(found['values_compared'] for found in receipts),
                  sum(found['known_h2_values'] for found in receipts),
                  sum(found['known_h2_values_differing'] for found in receipts),
                  sum(found['first_yielding_sale_year'] is not None for found in receipts),
                  sum(found['known_h2_years'] == 0 for found in receipts),
                  sum(found['years_reconciled'] == 0 for found in receipts))
        self.assertEqual(totals, FIRST_SALE_TOTALS)
        self.assertEqual(hashlib.sha256(json.dumps(figures, sort_keys=True).encode()).hexdigest(), FIRST_SALE_DIGEST)
        apart = tuple(name for name in names() if figures[name][-2] != figures[name][-1])
        self.assertEqual(apart, FIRST_SALE_SIDES_DIFFER)
        for name in apart:
            self.assertEqual(figures[name][-3:], [2027, 2027, None], name)
            self.assertIn('; the workbook first sells with a yield in 2027 and the engine in no year, so the years are '
                          'compared up to the earlier', reconciled_line(cent(name)[1]))
        REPORT.append(f'first yielding sale, unchanged from the receipts before K-5g in {len(names())} households: '
                      f'{totals[0]} years and {totals[1]:,} values held, {totals[2]:,} values from the first sale '
                      f'counted as known H2 differences ({totals[3]:,} past a cent); {totals[4]} households sell with '
                      f'a yield, {totals[5]} hold every year and {totals[6]} compare no year; workbook and engine name '
                      f'different first-sale years in {len(apart)} ({", ".join(apart)})')

    def test_the_years_from_the_first_sale_are_counted_and_the_years_before_it_refuse(self) -> None:
        """The shipped example under the cent rule: a cell moved in 2050 is refused, the same cell in 2051 is counted."""
        model, _ = household('texas-example')
        rows = list(model.scenario.years)
        self.assertEqual((rows[23].year, rows[24].year), (2050, 2051))
        with cent_run():
            held = model.run(model.baseline_returns, audit=True)
            late = list(rows)
            late[24] = replace_cell(rows[24], 'cash', 'M', 1000.0)
            counted = reconcile(with_rows(model, late), held)
            early = list(rows)
            early[23] = replace_cell(rows[23], 'cash', 'M', 1000.0)
            with self.assertRaisesRegex(ValueError, r'No-shock reconciliation failed for 1 values.\n  Cash_Flow!M29'):
                reconcile(with_rows(model, early), held)
        whole = cent('texas-example')[1]
        self.assertEqual((counted['years_reconciled'], counted['values_compared'], counted['known_h2_values']),
                         (whole['years_reconciled'], whole['values_compared'], whole['known_h2_values']))
        self.assertEqual(counted['known_h2_values_differing'], whole['known_h2_values_differing'] + 1)


class RefusalTests(TestCase):
    """R1 and R2: what refuses a run."""

    def test_a_workbook_that_differs_from_the_run_in_a_held_year_is_refused_naming_the_cell(self) -> None:
        """``held_to_workbook`` alone: one prefix cell two tolerances off is refused, and two are both named."""
        held = cent('or-single')[0].years
        cells = shifted(held, 2 * SHORTFALL, (3, 'Projection', 'BH'))
        with self.assertRaisesRegex(ValueError, r'^No-shock reconciliation failed for 1 values.\n  Projection!BH9$'):
            held_to_workbook(as_rows(held, cells), held)
        self.assertEqual(held_to_workbook(as_rows(held), held)['values_compared'], 3600)
        cells[5]['Cash_Flow']['M'] += 2 * SHORTFALL
        with self.assertRaisesRegex(ValueError, r'^No-shock reconciliation failed for 2 values.\n  Projection!BH9\n  '
                                                r'Cash_Flow!M11$'):
            held_to_workbook(as_rows(held, cells), held)
        # Half the tolerance passes: the comparison refuses only what is beyond it.
        level = held_to_workbook(as_rows(held, shifted(held, SHORTFALL / 2, (3, 'Projection', 'BH'))), held)
        self.assertEqual(level['values_compared'], 3600)
        with self.assertRaisesRegex(ValueError, 'do not hold the same plan years'):
            held_to_workbook(as_rows(held)[:-1], held)

    def test_a_recorded_plan_with_one_prefix_cell_moved_is_refused_naming_the_cell(self) -> None:
        """or-single's workbook rows with Cash_Flow!M of its fourth year moved by two cents."""
        model, _ = household('or-single')
        rows = list(model.scenario.years)
        rows[3] = replace_cell(rows[3], 'cash', 'M', 0.02)
        held = cent('or-single')[0]  # before the block: the cached helper opens its own cent run on first use
        with cent_run(), self.assertRaisesRegex(ValueError, r'No-shock reconciliation failed for 1 values.\n  Cash_Flow!M9'):
            reconcile(with_rows(model, rows), held)

    def test_a_run_that_is_not_the_plan_s_own_is_refused(self) -> None:
        """R2: a guardrail run, a shifted path, a stage S3 run and a cent run, each reconciled where it is not the rule."""
        model, shown = household('texas-example')
        message = "The run passed is not this plan's own run of the path it is reconciled on"
        openings = model.planned_openings(shown)
        cut = model.run(model.baseline_returns, guardrail=Guardrail(0.9, 0.5, 1.0),
                        planned_openings=tuple(2 * opening for opening in openings), audit=True)
        self.assertNotEqual(audits(cut), audits(shown))
        lower = tuple((rates[0] - 0.01, *rates[1:]) for rates in model.baseline_returns)
        other = model.run(lower, audit=True)
        with funding_s3.undone():
            staged = model.run(model.baseline_returns, audit=True)
        runs = (('guardrail', cut), ('shifted path', other), ('stage S3 run', staged),
                ('cent run outside its block', cent('texas-example')[0]))
        for name, run in runs:
            with self.subTest(run=name), self.assertRaisesRegex(ValueError, message):
                reconcile(model, run)
        # The reverse: the walk's run reconciled inside the block is not the plan's own run there.
        with cent_run(), self.assertRaisesRegex(ValueError, message):
            reconcile(model, shown)
        with self.assertRaisesRegex(ValueError, 'do not hold the same plan years'):
            reconcile(model, SimpleNamespace(years=shown.years[:-1]))
        with self.assertRaises(TypeError):
            reconcile(model, shown, lower)  # the returns parameter is gone
        REPORT.append(f'a run that is not the plan\'s own is refused in {len(runs) + 1} forms: '
                      + ', '.join(name for name, _ in runs) + ', the walk run inside a cent_run() block')

    def test_inside_a_stage_engine_formula_rows_reconcile_to_that_engine_s_run(self) -> None:
        """Under ``funding_s3.undone``, ``state_plain.undone`` and ``h2_undone.undone`` the run is a cent run."""
        pins = {'or-single': (36, 3600, 0), 'audit-edge-oregon': (5, 500, 0), 'texas-example': (24, 2304, 551)}
        for name, (years, values, later) in pins.items():
            model, _ = household(name)
            for stage in (funding_s3.undone, state_plain.undone, h2_undone.undone):
                with self.subTest(household=name, stage=stage.__module__), stage():
                    found = reconcile(model, model.run(model.baseline_returns, audit=True))
                    expected = 0 if stage is h2_undone.undone else later
                    self.assertEqual((found['years_reconciled'], found['values_compared'],
                                      found['known_h2_values_differing'], found['shown_values_differing_from_workbook']),
                                     (years, values, expected, expected))
                    self.assertEqual(tuple(found), RECEIPT_KEYS)


class EndedRuleTests(TestCase):
    """R6: the cent rule could not finish a year."""

    def ending(self, model: Any, year: int, fail: Any) -> Any:
        """Patch the search so that it ends in ``year`` as ``fail`` says, and return the patch."""
        original = workbook_cent_requests.solve_funding
        years = {id(period.year_tax): period.sheet.year for period in model.periods}
        self.assertEqual(len(years), len(model.periods))

        def solving(year_tax: Any, income: Any, cash: Any, *, exact: bool = False) -> Any:
            """Search as usual, except in the chosen year."""
            if years[id(year_tax)] == year:
                return fail(original(year_tax, income, cash, exact=exact))
            return original(year_tax, income, cash, exact=exact)
        return patch.object(workbook_cent_requests, 'solve_funding', solving)

    def refusal(self, model: Any) -> str:
        """Run and reconcile a plan inside ``cent_run()`` and return the block's refusal."""
        with self.assertRaises(ValueError) as refused:
            with cent_run():
                reconcile(model, model.run(model.baseline_returns, audit=True))
        self.assertNotIsInstance(refused.exception, annual.RequestRuleEnded)
        return str(refused.exception)

    def test_each_way_the_rule_can_end_names_the_year_and_the_rule_s_own_reason(self) -> None:
        """Convergence, the certified input check, the settlement check, a type error and an overflow."""
        model, _ = household('or-single')

        def raising(error: Exception) -> Any:
            """Return a search that raises ``error``."""
            def fail(result: Any) -> Any:
                raise error
            return fail
        cases = (
            (lambda result: replace(result, status='Check funding convergence'), 'the search ended in Check funding convergence'),
            (raising(ValueError('Certified funding requires monotone tax charts.')), 'Certified funding requires monotone tax charts.'),
            (raising(ValueError('The settlement does not match the certified funding quote.')),
             'The settlement does not match the certified funding quote.'),
            (raising(TypeError('The grid search takes scalar cash amounts.')), 'The grid search takes scalar cash amounts.'),
            (raising(OverflowError('cannot convert float infinity to integer')), 'cannot convert float infinity to integer'),
        )
        for fail, reason in cases:
            with self.subTest(reason=reason), self.ending(model, 2031, fail):
                held = workbook_cent_requests.run(model, model.baseline_returns)
                self.assertEqual((len(held.years), held.ended_year, held.ended_reason), (4, 2031, reason))
                self.assertEqual(self.refusal(model), f'cent rule ended in 2031: {reason} ({THIS}, refusal)')
        # A fault that is not the rule's own is not relabelled, by the run or by the block.
        with self.ending(model, 2031, raising(KeyError('a fault'))):
            with self.assertRaises(KeyError):
                workbook_cent_requests.run(model, model.baseline_returns)
            with self.assertRaises(KeyError), cent_run():
                model.run(model.baseline_returns, audit=True)
        self.assertTrue(workbook_cent_requests._walks())
        REPORT.append(f'{len(cases)} ways the cent rule can end (convergence status, two ValueErrors of the certified '
                      'search, TypeError, ArithmeticError): run() reports the year and the reason, and cent_run() '
                      'refuses naming the year, the reason and the function; another error is not relabelled')

    def test_the_block_refuses_a_rule_that_ends_in_a_held_year(self) -> None:
        """The shipped example with the rule ending in 2030: the block names the year, and no receipt is made."""
        model = AnnualModel(load_scenario(SHIPPED))
        self.assertIn(2030, {period.sheet.year for period in model.periods})
        original = workbook_cent_requests.request_to_the_cent
        calls = [0]

        def ending(year_tax: Any, income: Any, cash: Any, *, exact: bool = False) -> Any:
            """End in the fourth year asked."""
            calls[0] += 1
            if calls[0] == 4:
                raise annual.RequestRuleEnded('the search ended in Check funding convergence')
            return original(year_tax, income, cash, exact=exact)
        with patch.object(workbook_cent_requests, 'request_to_the_cent', ending):
            self.assertEqual(self.refusal(model),
                             f'cent rule ended in 2030: the search ended in Check funding convergence ({THIS}, refusal)')

    def test_a_rule_that_ends_at_or_after_the_first_yielding_sale_is_refused_too(self) -> None:
        """The shipped example: ending in 2050, in 2051 (its first sale year) or in 2060 refuses, naming the year."""
        model = NativeAnnualModel(load_scenario(SHIPPED))

        def converge(result: Any) -> Any:
            """End the search as the released bisection does."""
            return replace(result, status='Check funding convergence')
        for year, written in ((2050, 23), (2051, 24), (2060, 33)):
            with self.subTest(year=year), self.ending(model, year, converge):
                held = workbook_cent_requests.run(model, model.baseline_returns)
                self.assertEqual((len(held.years), held.ended_year), (written, year))
                self.assertEqual(self.refusal(model), f'cent rule ended in {year}: the search ended in Check funding '
                                                      f'convergence ({THIS}, refusal)')
        REPORT.append('on the shipped example a cent rule ending in 2050, 2051 (the first yielding sale) or 2060 is '
                      'refused by cent_run() naming the year; before K-5g the last two were counted as held to nothing')

    def test_the_three_plans_at_the_money_cap_whose_cent_run_ends_are_pinned(self) -> None:
        """The Example with one money row at $1e12: rows 25, 26 and 27 run with the walk and end under the cent rule."""
        import test_risk_input_cap as capped  # noqa: PLC0415 - the population lives with the cap tests
        from risk_engine import money_cap  # noqa: PLC0415
        from risk_engine.facts import plan_facts  # noqa: PLC0415
        from risk_engine.plan_inputs import load_plan_inputs  # noqa: PLC0415
        from risk_engine.scenario import ScenarioError  # noqa: PLC0415

        ended, finished, stopped, refused, blocks = {}, [], [], [], {}
        for row in money_cap.MONEY_ROWS:
            sheet, place = capped.entry(row)
            try:
                inputs = load_plan_inputs(baseline.WORKBOOK, overrides={sheet: {place: capped.CAP}})
            except ScenarioError:
                refused.append(row)
                continue
            model = NativeAnnualModel.from_facts(inputs, plan_facts(inputs))
            try:
                model.run(model.baseline_returns, audit=True)
            except ValueError:
                stopped.append(row)
                continue
            held = workbook_cent_requests.run(model, model.baseline_returns)
            if held.ended_year is None:
                finished.append(row)
                continue
            ended[row] = (held.ended_year, held.ended_reason)
            with self.assertRaises(ValueError) as block, cent_run():
                model.run(model.baseline_returns, audit=True)
            blocks[row] = str(block.exception)
        reason = 'the search ended in Check funding convergence'
        self.assertEqual(ended, {25: (2048, reason), 26: (2051, reason), 27: (2051, reason)})
        self.assertEqual(blocks, {row: f'cent rule ended in {year}: {reason} ({THIS}, '
                                       'test_the_three_plans_at_the_money_cap_whose_cent_run_ends_are_pinned)'
                                  for row, (year, _) in ended.items()})
        self.assertEqual((tuple(stopped), len(finished), refused), (capped.FUNDING_STOPS, 31, [30]))
        REPORT.append(f'at the $1e12 cap on the Example, one money row at a time: {len(stopped)} rows stop in the walk '
                      f'(rows {", ".join(map(str, stopped))}), {len(refused)} is refused at load (row 30), '
                      f'{len(finished)} finish under both rules, and {len(ended)} run with the walk while the cent rule '
                      f'ends: {ended}. No workbook was recalculated for these (not checked with Calc); these named '
                      'ended cases sit outside every wrapped holder')


class ReceiptTests(TestCase):
    """R3: what the receipt and the line hold."""

    def test_the_receipt_lost_exactly_the_seven_named_keys(self) -> None:
        """26 keys before, 19 now, in the same order; the seven and the four base keys are in no tools file."""
        self.assertEqual((len(OLD_RECEIPT_KEYS), len(REMOVED_KEYS), len(RECEIPT_KEYS)), (26, 7, 19))
        self.assertEqual(set(REMOVED_KEYS), {'held_to', *(key for key in OLD_RECEIPT_KEYS if key.startswith('known_walk_'))})
        for name in names():
            self.assertEqual(tuple(cent(name)[1]), RECEIPT_KEYS, name)
        model, shown = household('texas-example')
        self.assertEqual(tuple(reconcile(model, shown)), RECEIPT_KEYS)
        for path in sorted(TOOLS.rglob('*.py')):
            text = path.read_text()
            for key in (*REMOVED_KEYS, *REMOVED_BASE_KEYS):
                self.assertNotIn(f"'{key}'", text, f'{path.name} still writes or reads {key}')
            self.assertNotIn('known_walk', text, path.name)
        REPORT.append(f'the reconcile receipt lost exactly {len(REMOVED_KEYS)} keys ({", ".join(REMOVED_KEYS)}) and '
                      f'keeps {len(RECEIPT_KEYS)}; the filing receipt lost {len(REMOVED_BASE_KEYS)} '
                      f'({", ".join(REMOVED_BASE_KEYS)}). request_rule_ended_year, request_rule_ended_reason, '
                      'unmeasured_years and unmeasured_values stay, always None, None, 0 and 0')

    def test_every_other_reader_of_the_removed_keys_is_named(self) -> None:
        """No file under tools or tests names ``known_walk`` but this module and four named files that hold no reader."""
        allowed = {
            f'tests/{THIS}': 'names the keys to hold their removal',
            'tests/cutover_record.py': 'the historical list of labels the cutover inventory searched for',
            'tests/cutover/dependency_inventory.py': 'the cutover preview\'s search terms',
            'tests/test_native_shared_state_verify.py': 'asserts the count is absent from the result',
            'tests/test_risk_shared_state_matrix_inputs.py': 'asserts three files no longer name it',
        }
        found = sorted(str(path.relative_to(ROOT)) for folder in (TOOLS, TESTS) for path in folder.rglob('*')
                       if path.is_file() and path.suffix in ('.py', '.sh', '.bas', '.cls', '.mjs', '.json', '.md')
                       and 'known_walk' in path.read_text(errors='replace'))
        self.assertEqual(found, sorted(allowed))
        REPORT.append(f'known_walk is named in {len(found)} files under tools and tests, none of them a reader: '
                      + '; '.join(f'{name} ({why})' for name, why in sorted(allowed.items())))

    def test_the_line_word_for_word(self) -> None:
        """A plan held in every year, the shipped example under the cent rule, and the same held to the walk."""
        self.assertEqual(reconciled_line(cent('or-single')[1]),
                         'No-shock reconciliation passed for 36 of 36 years and 3,600 values.')
        self.assertEqual(reconciled_line(cent('audit-control-medicare')[1]),
                         'No-shock reconciliation passed for 5 of 5 years and 480 values.')
        shipped = ('No-shock reconciliation passed for 24 of 60 years and 2,304 values; from the first brokerage sale '
                   'with a yield in 2051, 36 years and 3,456 values are reported as known H2 differences, not held to '
                   'the workbook ({count} differ by more than 0.01, the largest by {largest}).')
        self.assertEqual(reconciled_line(cent('texas-example')[1]), shipped.format(count=551, largest='3718.90'))
        self.assertEqual(reconciled_line(reconcile(*household('texas-example'))),
                         shipped.format(count=614, largest='3718.67'))
        for name in names():
            line = reconciled_line(cent(name)[1])
            for gone in ('own requests', 'results shown differ', 'held to nothing', 'that run'):
                self.assertNotIn(gone, line, name)

    def test_the_receipt_holds_numbers_text_and_none_only(self) -> None:
        """No row, run or model leaves ``reconcile``."""
        def plain(value: object) -> bool:
            """Say whether a value is a number, text, ``None`` or a dict of those."""
            if isinstance(value, dict):
                return all(isinstance(key, str) and plain(item) for key, item in value.items())
            return value is None or type(value) in (int, float, str)
        for name in names():
            self.assertTrue(plain(cent(name)[1]), name)

    def test_the_shown_against_workbook_count_is_kept(self) -> None:
        """The shipped example: 614 values of the walk past a cent from the formula rows; 551 of the cent run."""
        found = reconcile(*household('texas-example'))
        self.assertEqual((found['shown_values_differing_from_workbook'], found['known_h2_values_differing'],
                          f'{found["shown_max_difference_from_workbook"]:.2f}'), (614, 614, '3718.67'))
        held = cent('texas-example')[1]
        self.assertEqual((held['shown_values_differing_from_workbook'], held['known_h2_values_differing'],
                          f'{held["shown_max_difference_from_workbook"]:.2f}'), (551, 551, '3718.90'))
        # The 335 values the walk moves against the cent run are counted test-side (PINNED).
        self.assertEqual(walk_moves(audits(household('texas-example')[1]), audits(cent('texas-example')[0]))[0], 335)


class ShownResultsTests(TestCase):
    """R5 and R6: no cent search reaches a shown figure, and the block leaves the engine as it found it."""

    @classmethod
    def setUpClass(cls) -> None:
        """Load the shipped example once."""
        cls.scenario = load_scenario(SHIPPED)

    def analysed(self, trials: int) -> dict[str, Any]:
        """Run the report on the shipped example."""
        return report.run_analysis(self.scenario, trials=trials, seed=1, volatility=1,
                                   source_sha256=self.scenario.workbook_sha256, workbook_calculation='Test')

    def test_reconcile_and_the_report_run_no_cent_search(self) -> None:
        """A report of one and of five trials, a run and a reconciliation ask 0 requests; the control asks 60."""
        original = workbook_cent_requests.solve_funding
        calls = [0]

        def counted(*arguments: Any, **options: Any) -> Any:
            """Count a cent search and make it."""
            calls[0] += 1
            return original(*arguments, **options)
        counts = []
        with patch.object(workbook_cent_requests, 'solve_funding', counted):
            for trials in (1, 5):
                calls[0] = 0
                self.analysed(trials)
                counts.append(calls[0])
            model = AnnualModel(self.scenario)
            calls[0] = 0
            reconcile(model, model.run(model.baseline_returns, audit=True))
            counts.append(calls[0])
            workbook_cent_requests.run(model, model.baseline_returns)
        self.assertEqual((*counts, calls[0]), (0, 0, 0, 60))
        self.assertEqual(len(model.periods), 60)
        REPORT.append(f'the cent search is called {counts[0]} times in a report of 1 trial, {counts[1]} in a report of '
                      f'5 and {counts[2]} in a run with its reconciliation. The test-side control asks 60 requests.')

    def test_reconcile_does_not_change_the_model_and_the_block_restores_the_walk(self) -> None:
        """The run is equal by hex before ``reconcile``, after it, and after a ``cent_run()`` block."""
        model = NativeAnnualModel(self.scenario)
        before = model.run(model.baseline_returns, audit=True)
        state = dict(vars(model))
        reconcile(model, before)
        self.assertEqual(vars(model), state)
        solvers = (annual.solve_funding_recorded, funding.solve_funding)
        with cent_run():
            inside = model.run(model.baseline_returns, audit=True)
            self.assertFalse(workbook_cent_requests._walks())
        self.assertEqual((annual.solve_funding_recorded, funding.solve_funding), solvers)
        self.assertTrue(workbook_cent_requests._walks())
        self.assertNotEqual(audits(inside), audits(before))
        after = model.run(model.baseline_returns, audit=True)
        self.assertEqual(baseline.number(audits(after)), baseline.number(audits(before)))
        for name in ('_request_rule',):
            self.assertFalse(hasattr(model, name))

    def test_a_rule_left_in_place_would_be_seen(self) -> None:
        """Planted: the cent rule entered and not left moves the next run, and ``cent_run()`` refuses to start over it."""
        model = NativeAnnualModel(self.scenario)
        before = model.run(model.baseline_returns, audit=True)
        refusal = 'cent_run\\(\\) was entered while another funding rule was in place'
        with ExitStack() as left:
            left.enter_context(workbook_cent_requests._cent_rule())
            self.assertNotEqual(audits(model.run(model.baseline_returns, audit=True)), audits(before))
            with self.assertRaisesRegex(ValueError, refusal), cent_run():
                self.fail('the block started over a rule already in place')
        for stage in (funding_s3.undone, state_plain.undone, h2_undone.undone, cent_run):
            with self.subTest(stage=stage.__module__), stage(), self.assertRaisesRegex(ValueError, refusal), cent_run():
                self.fail('the block started inside a stage engine')
        # A stage engine entered inside the block replaces the rule, and the block's rule is back after it.
        with cent_run():
            with h2_undone.undone():
                self.assertIs(funding.solve_funding, workbook_cent_requests.solve_funding)
            self.assertIs(funding.solve_funding, workbook_cent_requests.request_to_the_cent)
        self.assertEqual(audits(model.run(model.baseline_returns, audit=True)), audits(before))

    def test_the_report_s_figures_do_not_depend_on_the_cent_run(self) -> None:
        """The base shown in every year is the direct run, with every entry to the cent rule refused."""
        refuse = AssertionError('Unexpected cent run')
        with patch.object(workbook_cent_requests, 'run', side_effect=refuse), \
                patch.object(workbook_cent_requests, 'request_to_the_cent', side_effect=refuse), \
                patch.object(workbook_cent_requests, 'solve_funding', side_effect=refuse):
            result = self.analysed(2)
            model = AnnualModel(self.scenario)
            base = model.run(model.baseline_returns, audit=True)
            reconcile(model, base)
        self.assertEqual(result['baseline']['first_shortfall_age'], base.first_failure_age)
        self.assertEqual([row['base'].hex() for row in result['annual']],
                         [row.real_balance.hex() for row in base.years])


class IsolationTests(TestCase):
    """R5: ``tools`` and the moved module, as a census of ``tools``."""

    def test_tools_import_nothing_from_the_moved_module(self) -> None:
        """No import under tools, by AST and by text; the engine imports without it; a planted importer is found."""
        trees = list(tools_trees())
        self.assertEqual(importers(trees), [])
        planted = (TOOLS / 'risk_engine' / 'planted.py', ast.parse('from workbook_cent_requests import run\n'))
        lazy = (TOOLS / 'risk_engine' / 'annual.py',
                ast.parse('def reconcile():\n    import workbook_cent_requests\n'))
        self.assertEqual(importers([*trees, planted, lazy]), [('planted.py', None), ('annual.py', 'reconcile')])
        named = [str(path.relative_to(ROOT)) for path in sorted(TOOLS.rglob('*'))
                 if path.is_file() and path.suffix in ('.py', '.sh', '.mjs', '.bas', '.cls', '.toml', '.txt', '.json')
                 and MODULE in path.read_text(errors='replace')]
        self.assertEqual(named, [])
        self.assertFalse((TOOLS / 'risk_engine' / f'{MODULE}.py').exists())
        self.assertEqual(Path(workbook_cent_requests.__file__).resolve(), TESTS / f'{MODULE}.py')
        # With tools alone on the path every engine module imports, and the moved module cannot be found.
        probe = ('import importlib, importlib.util, pkgutil, sys\n'
                 'import risk_engine\n'
                 'names = [m.name for m in pkgutil.walk_packages(risk_engine.__path__, "risk_engine.")]\n'
                 'for name in names:\n    importlib.import_module(name)\n'
                 f'assert "{MODULE}" not in sys.modules and not any(n.endswith("{MODULE}") for n in sys.modules)\n'
                 f'assert importlib.util.find_spec("{MODULE}") is None\n'
                 'print(len(names))\n')
        environment = {key: value for key, value in os.environ.items() if key != 'PYTHONPATH'}
        done = subprocess.run([sys.executable, '-c', probe], cwd=ROOT, env={**environment, 'PYTHONPATH': str(TOOLS)},
                              capture_output=True, text=True, check=False)
        self.assertEqual(done.returncode, 0, done.stderr)
        REPORT.append(f'isolation: 0 imports of {MODULE} under tools in {len(trees)} Python files, no tools file names '
                      f'it, and with tools alone on the path all {done.stdout.strip()} risk_engine modules import while '
                      'the module cannot be found')

    def test_the_search_s_names_live_in_the_test_side_module_alone(self) -> None:
        """No tools file defines, imports or reads a name of the search or a moved check; the moved module has all."""
        for path, tree in tools_trees():
            used = named_in(tree)
            self.assertEqual(sorted(used.intersection((*SEARCH_NAMES, *MOVED_HELPERS))), [], path.name)
        moved = ast.parse((TESTS / f'{MODULE}.py').read_text())
        self.assertEqual([name for name in SEARCH_NAMES if name not in named_in(moved)], [])
        defined = {node.name for node in moved.body if isinstance(node, ast.FunctionDef)}
        self.assertEqual([name for name in MOVED_HELPERS if name not in defined], [])
        self.assertTrue((TESTS / f'{MODULE}.py').read_text().startswith(
            '"""The formula workbook\'s own request rule, to the cent: a test-side oracle.'))

    def test_what_k5g_deleted_has_no_reader_left_and_the_seam_that_stays_is_named(self) -> None:
        """The request-rule attribute is in no tools file; ``RequestRuleEnded`` stays, read by ``annual`` alone."""
        readers: dict[str, set[str]] = {'_request_rule': set(), 'RequestRuleEnded': set()}
        for path, tree in tools_trees():
            used = named_in(tree)
            for name in readers:
                if name in used:
                    readers[name].add(path.name)
        self.assertEqual(readers, {'_request_rule': set(), 'RequestRuleEnded': {'annual.py'}})
        self.assertIn('RequestRuleEnded', named_in(ast.parse((TESTS / f'{MODULE}.py').read_text())))
        self.assertTrue(issubclass(annual.RequestRuleEnded, ValueError))
        signature = ast.parse((TOOLS / 'risk_engine' / 'annual.py').read_text())
        arguments = {node.name: [arg.arg for arg in (*node.args.args, *node.args.kwonlyargs)]
                     for node in signature.body if isinstance(node, ast.FunctionDef)
                     and node.name in ('reconcile', 'held_to_workbook')}
        self.assertEqual(arguments, {'reconcile': ['model', 'base', 'tolerance'],
                                     'held_to_workbook': ['saved_years', 'shown', 'tolerance']})
        REPORT.append('K-5g: workbook_cent_requests.py moved to tests with certify_federal_search, bad_rates, '
                      'chart_rates and marketplace_magi_at_agi as its own functions; gone from tools: _request_rule, '
                      'reconcile\'s second run and its returns parameter, the held/shown split of held_to_workbook, '
                      'the walk clause and the ended clause of the line, the seven receipt keys and the four base '
                      'keys of native_bootstrap. RequestRuleEnded stays in annual.py: the year loop names the year '
                      'of a rule that ends, and cent_run() reads it')


# The VBA engine and its candidate hold their own outputs to the walk directly. Name both the reference
# and the comparison call for each route, including the kernel transfer that runs without a worksheet.
ENGINE = 'VBA against the walk'
ENGINE_ROUTES = {
    'tests/base_population.py': ('ledger_view.written_view', 'rectangle'),
    'tests/kernel_review.py': ('ledger_view.kernel_values', 'parity.compare_values'),
    'tests/market_history.py': ('priced_model', 'market.identical'),
    'tests/native_transactions.py': ('path_model', 'check_cell'),
    'tests/one_time_expense_acceptance.py': ('market.path_model', 'compare_trial'),
    'tests/product_review.py': ('ledger_view.written_view', 'base_population.rectangle'),
    'tests/view_transaction.py': ('path_model', 'market.identical'),
}

# Every file outside the unit tests that runs the engine with audited rows, or calls one of the holders:
# what it holds a workbook to. RECONCILE: a formula workbook's rows through ``annual.reconcile`` inside
# ``cent_run()``. SHOWN: saved rows through ``annual.reconcile`` to the run shown, with no cent rule (rows the
# engine wrote; and the formula build of ``native_bootstrap``, which can import no test-side rule). SHEET: the
# trial sheets or worksheet rows of a formula workbook to the engine with the cent search put back, the walk
# counted beside it. NONE: no workbook cell is held to an engine value a request rule can move. WAITS: a Mac
# Excel capture against the Python reference, which cannot run until Excel may be driven again.
RECONCILE, SHOWN, SHEET, NONE, WAITS = 'reconcile in cent_run', 'reconcile to the shown run', 'sheet to the cent run', \
    'none', 'waits for a Mac capture'
HOLDERS = {
    **{name: (ENGINE,) for name in ENGINE_ROUTES},
    'tests/audit_cases.py': (RECONCILE,),
    'tests/brokerage_reference_check.py': (NONE,),
    'tests/california_policy_parity.py': (RECONCILE, SHEET),
    'tests/cutover_record.py': (NONE,),  # Its own ``reconcile`` compares test IDs, not workbook rows.
    'tests/engine_fixture.py': (NONE,),
    'tests/engine_funding_years.py': (NONE,),
    'tests/engine_identities.py': (NONE,),
    'tests/engine_year_opening.py': (NONE,),  # Transport compares VBA to the walk without a worksheet.
    'tests/florida_policy_parity.py': (RECONCILE, SHEET),
    'tests/irmaa_return_history_acceptance.py': (RECONCILE,),
    'tests/jump_inventory.py': (NONE,),
    'tests/multi_state_native_acceptance.py': (SHOWN, WAITS),
    'tests/native_capture_acceptance.py': (SHEET,),
    'tests/native_excel_acceptance.py': (WAITS,),
    'tests/native_model_acceptance.py': (SHEET,),
    'tests/ordered_inputs_acceptance.py': (RECONCILE,),
    'tests/parity_fields.py': (NONE,),
    'tests/precision_moves.py': (NONE,),
    'tests/price_routes.py': (NONE,),
    'tests/python_baseline.py': (NONE,),
    'tests/schedule_cases.py': (NONE,),
    'tests/shared_state_verify.py': (SHOWN, WAITS),
    'tests/single_native_profile_acceptance.py': (SHEET,),
    'tests/single_profile_acceptance.py': (RECONCILE,),
    'tests/state_filing_preview_acceptance.py': (RECONCILE, SHEET),
    'tests/survivor_floor_acceptance.py': (NONE,),
    'tests/texas_annual_preview_acceptance.py': (RECONCILE, SHEET),
    'tests/workbook_cent_requests.py': (NONE,),
    'tools/example_values.py': (NONE,),
    'tools/native_bootstrap.py': (SHOWN,),
    'tools/risk_engine/annual.py': (SHOWN,),
    'tools/risk_engine/market.py': (NONE,),
    'tools/risk_engine/market_batch.py': (NONE,),
    'tools/risk_engine/report.py': (NONE,),
}
# What a file of each kind must name: the route by which the run it holds is reached.
ROUTES = {RECONCILE: ('with cent_run():',), SHOWN: ('reconcile(', 'reconcile_current('),
          SHEET: ('funding_s3.undone()', 'h2_undone.undone()', 'validate_trial(')}
CALLS = ('audit=True', 'validate_trial(', 'compare_h2_rows(', 'reconcile(', 'reconcile_current(')
# The wrapped calls: file, function, and the with-blocks around each ``reconcile`` call, outermost first.
CENT, H2 = ('cent_run()',), ('cent_run()', 'h2_undone.undone()')
WRAPPED = {
    'tests/audit_cases.py': [('_engine_receipt', H2), ('_engine_receipt', CENT)],
    'tests/california_policy_parity.py': [('verify_annual_result', CENT)],
    'tests/florida_policy_parity.py': [('verify_annual', CENT)],
    'tests/irmaa_return_history_acceptance.py': [('verify', CENT), ('verify', H2)],
    'tests/ordered_inputs_acceptance.py': [('verify_result', CENT), ('verify_unused_phase', CENT)],
    'tests/single_profile_acceptance.py': [('verify_profile', CENT)],
    'tests/state_filing_preview_acceptance.py': [('verify_annual', CENT)],
    'tests/texas_annual_preview_acceptance.py': [('verify_preview', CENT)],
}
# One ``reconcile`` call of a formula holder is not in a ``cent_run()`` block: its function runs only inside
# ``h2_undone.undone()`` (the stage S1c engine, cent search included), where ``cent_run()`` would refuse to start.
STAGED = {'tests/florida_policy_parity.py': ('_verify_conversions', 'verify_conversions')}


def reconcile_sites(source: str) -> list[tuple[str, tuple[str, ...], bool]]:
    """List each ``reconcile(model, base)`` call: its function, its with-blocks outermost first, and whether
    its ``base`` is a ``.run(`` call made inside the outermost of those blocks."""
    tree = ast.parse(source)
    parents = {child: node for node in ast.walk(tree) for child in ast.iter_child_nodes(node)}

    def is_run(node: ast.AST) -> bool:
        """Say whether an expression is a call of a ``run`` method."""
        return isinstance(node, ast.Call) and isinstance(node.func, ast.Attribute) and node.func.attr == 'run'
    sites = []
    for node in ast.walk(tree):
        if not (isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id == 'reconcile'):
            continue
        blocks, owner, above = [], None, parents.get(node)
        while above is not None:
            if isinstance(above, ast.With):
                blocks.append(above)
            if isinstance(above, (ast.FunctionDef, ast.AsyncFunctionDef)) and owner is None:
                owner = above.name
            above = parents.get(above)
        blocks.reverse()
        chain = tuple(ast.unparse(item.context_expr) for block in blocks for item in block.items)
        base = node.args[1] if len(node.args) == 2 and not node.keywords else None
        inside = base is not None and is_run(base)
        if isinstance(base, ast.Name) and blocks:
            made = [item for item in ast.walk(blocks[0]) if isinstance(item, ast.Assign) and len(item.targets) == 1
                    and ast.unparse(item.targets[0]) == base.id and item.lineno < node.lineno]
            assigned = [item for item in ast.walk(tree) if isinstance(item, ast.Assign)
                        and any(ast.unparse(target) == base.id for target in item.targets)]
            inside = len(made) == 1 and is_run(made[0].value) and len(assigned) == 1
        sites.append((owner or '', chain, inside, node.lineno))
    return [site[:3] for site in sorted(sites, key=lambda site: site[3])]


def unwrapped(source: str, expected: Sequence[tuple[str, tuple[str, ...]]],
              staged: tuple[str, str] | None = None) -> list[str]:
    """Name what keeps a formula holder's ``reconcile`` calls from being the expected wrapped ones."""
    problems = []
    sites = reconcile_sites(source)
    wrapped = [site for site in sites if staged is None or site[0] != staged[0]]
    if [site[:2] for site in wrapped] != list(expected):
        problems.append(f'calls {[site[:2] for site in wrapped]}, expected {list(expected)}')
    problems += [f'{owner}: the base is not a run made inside the block' for owner, _, inside in wrapped if not inside]
    if 'from workbook_cent_requests import cent_run' not in source:
        problems.append('cent_run is not imported from workbook_cent_requests')
    if staged is not None:
        function, caller = staged
        if [site[:2] for site in sites if site[0] == function] != [(function, ())]:
            problems.append(f'{function} does not hold one plain reconcile call')
        tree = ast.parse(source)
        parents = {child: node for node in ast.walk(tree) for child in ast.iter_child_nodes(node)}
        calls = [node for node in ast.walk(tree) if isinstance(node, ast.Call) and isinstance(node.func, ast.Name)
                 and node.func.id == function]
        for call in calls:
            above, blocks, owner = parents.get(call), [], None
            while above is not None:
                if isinstance(above, ast.With):
                    blocks += [ast.unparse(item.context_expr) for item in above.items]
                if isinstance(above, ast.FunctionDef) and owner is None:
                    owner = above.name
                above = parents.get(above)
            if (owner, blocks) != (caller, ['h2_undone.undone()']):
                problems.append(f'{function} is called outside h2_undone.undone() in {owner}')
        if len(calls) != 1:
            problems.append(f'{function} is called {len(calls)} times')
    return problems


class HolderCensusTests(TestCase):
    """R8: every place that compares workbook cells with an engine run is listed with the run it holds."""

    def test_every_holder_is_listed_and_names_its_route(self) -> None:
        """A file that runs audited rows or calls a holder must be in ``HOLDERS`` with its comparison route."""
        found = sorted(
            str(path.relative_to(ROOT)) for folder in ('tests', 'tools', 'tools/risk_engine')
            for path in (ROOT / folder).glob('*.py')
            if not path.name.startswith('test_') and any(call in path.read_text() for call in CALLS))
        self.assertEqual(found, sorted(HOLDERS))
        for name, kinds in HOLDERS.items():
            text = (ROOT / name).read_text()
            if ENGINE in kinds:
                calls = [n for n in ast.walk(ast.parse(text)) if isinstance(n, ast.Call)]
                called = {ast.unparse(call.func) for call in calls}
                self.assertTrue(any(isinstance(call.func, ast.Attribute) and call.func.attr == 'run'
                                    and any(kw.arg == 'audit' and isinstance(kw.value, ast.Constant)
                                            and kw.value.value is True for kw in call.keywords)
                                    for call in calls), name)
                self.assertFalse(called.intersection({'funding_s3.undone', 'h2_undone.undone', 'cent_run',
                                                      'workbook_cent_requests.run'}), name)
                for required in ENGINE_ROUTES[name]:
                    self.assertIn(required, called, name)
            for kind in kinds:
                if kind in ROUTES:
                    self.assertTrue(any(route in text for route in ROUTES[kind]), (name, kind))
            if RECONCILE not in kinds and name != f'tests/{MODULE}.py':
                self.assertNotIn('cent_run', text, f'{name} is not a holder of formula rows')
        # The three holders the council named hold the sheet to the cent run and count the walk beside it.
        for name in ('tests/native_model_acceptance.py', 'tests/single_native_profile_acceptance.py',
                     'tests/native_capture_acceptance.py'):
            text = (ROOT / name).read_text()
            self.assertIn('funding_s3.undone()', text, name)
            self.assertTrue('walk_moves(' in text or 'walked' in text, name)
        # The conversion check prices its year inside ``h2_undone.undone``; taking the solver by module attribute
        # lets that stage engine's cent search reach it. Imported by name it ran the walk on the rule before H2 and
        # stopped at a missed knot (seen in Calc: texas_annual_preview_acceptance and florida_policy_parity).
        conversions = (ROOT / 'tests' / 'florida_policy_parity.py').read_text()
        self.assertIn('funding_rules.solve_funding(', conversions)
        self.assertNotRegex(conversions, r'from risk_engine\.funding import [^\n]*\bsolve_funding\b')
        counts = Counter(kind for kinds in HOLDERS.values() for kind in kinds)
        waiting = sorted(name for name, kinds in HOLDERS.items() if WAITS in kinds)
        shown = sorted(name for name, kinds in HOLDERS.items() if SHOWN in kinds)
        REPORT.append(f'holder census: {len(HOLDERS)} files outside the unit tests run audited rows or call a holder: '
                      f'{counts[RECONCILE]} hold formula rows through reconcile inside cent_run(), {counts[SHOWN]} '
                      f'reconcile to the run shown ({", ".join(shown)}), {counts[SHEET]} hold sheets to the cent run, '
                      f'{counts[ENGINE]} compare VBA against the walk, {counts[NONE]} hold no workbook cell a request '
                      f'rule can move, and {counts[WAITS]} compare a Mac Excel capture ({", ".join(waiting)})')

    def test_every_formula_holder_wraps_its_run_and_its_reconcile_in_one_block(self) -> None:
        """By AST: each ``reconcile`` call of a RECONCILE holder, its blocks and the run that makes its base."""
        holders = sorted(name for name, kinds in HOLDERS.items() if RECONCILE in kinds)
        self.assertEqual(holders, sorted(WRAPPED))
        calls = 0
        for name in holders:
            source = (ROOT / name).read_text()
            self.assertEqual(unwrapped(source, WRAPPED[name], STAGED.get(name)), [], name)
            calls += len(WRAPPED[name])
        for name in sorted(name for name, kinds in HOLDERS.items() if SHOWN in kinds):
            sites = reconcile_sites((ROOT / name).read_text())
            self.assertFalse([site for site in sites if 'cent_run()' in site[1]], name)
        # Mutants: a missing block, a base made outside it, a stage engine outside the cent rule, a second call.
        source = (ROOT / 'tests' / 'single_profile_acceptance.py').read_text()
        expected = WRAPPED['tests/single_profile_acceptance.py']
        wrap = '    with cent_run():\n        receipt = reconcile(model, model.run(model.baseline_returns, audit=True))\n'
        self.assertEqual(source.count(wrap), 1)
        for mutant in (
            source.replace(wrap, wrap.replace('with cent_run():', 'if True:')),
            source.replace(wrap, '    with cent_run():\n        receipt = reconcile(model, rollforward)\n'),
            source.replace(wrap, wrap + '    reconcile(model, rollforward)\n'),
            source.replace('from workbook_cent_requests import cent_run\n', 'from funding_s3 import undone as cent_run\n'),
        ):
            self.assertNotEqual(unwrapped(mutant, expected), [])
        nested = (ROOT / 'tests' / 'irmaa_return_history_acceptance.py').read_text()
        inverted = nested.replace('    with cent_run():\n        with h2_undone.undone():',
                                  '    with h2_undone.undone():\n        with cent_run():')
        self.assertNotEqual(inverted, nested)
        self.assertNotEqual(unwrapped(inverted, WRAPPED['tests/irmaa_return_history_acceptance.py']), [])
        florida = (ROOT / 'tests' / 'florida_policy_parity.py').read_text()
        bare = florida.replace('    with h2_undone.undone():\n        _verify_conversions(', '    if True:\n        _verify_conversions(')
        self.assertNotEqual(bare, florida)
        self.assertNotEqual(unwrapped(bare, WRAPPED['tests/florida_policy_parity.py'],
                                      STAGED['tests/florida_policy_parity.py']), [])
        REPORT.append(f'{calls} reconcile calls in {len(holders)} holders of formula rows sit in a cent_run() block '
                      'with the run that makes their base (2 of them with h2_undone.undone() inside it); 1 more runs '
                      'only inside h2_undone.undone() (florida_policy_parity._verify_conversions); 6 mutants are found')

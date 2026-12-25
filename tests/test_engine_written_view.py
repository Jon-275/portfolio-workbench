"""End-state 4 of unit K-6 (design r3/design-k6.md): the written view in Python against the v1.7.0 formulas.

``ledger_view.written_view`` gives every cell the engine writes for a base plan. Its new
fields (those ``annual``'s ``audit`` does not hold) are held here to the v1.7.0 workbook's
own formula cells, by each field's registry unit:

- ``usd_nominal`` and ``usd_real`` within $0.01 (reconcile's ``SHORTFALL``);
- ``rate`` and ``index`` within a relative 1e-12 of the larger magnitude, the worst ratio printed;
- ``age``, ``year``, ``count`` and ``flag`` exactly;
- ``text`` by text equality.

The oracle is ``annual.reconcile``'s rule as built: the run under the workbook's own request
rule (the test-side oracle ``tests/workbook_cent_requests.py``), compared over the
years before the first yielding sale. Where the oracle cannot reach a field, the field and the
plan are counted and named, never dropped:

- the Texas Example (``workbook/retirement-model.xlsm``) holds a saved value for every field,
  ``Checks`` included (read here from its own sheet, a test-side reader);
- the 52 recorded plans (the Texas Example among them) hold every saved value of the five release
  ledgers in ``tests/golden/ledger_v170`` (v1.7.0 tree, recalculated in Calc; ``tests/ledger_v170_record.py``),
  and their fact columns in ``tests/golden/python_v170``; the five affected Oregon plans run on
  both bases. Check each changed cell on the current basis and the entire pre-sale interval on
  the historical basis, including all conditional tax columns and all opening rows;
- ``cash_flow.draw_search_width`` has no source in the engine (``ledger_view.NOT_SOURCED``);
- the implied portfolio return (``projection.implied_portfolio_return``) in the first plan year is blank by M2 (design B12), where v1.7.0 wrote a return.

N1 is held here by the audit keys, which must stay the 96 audited fields of
``parity_fields.FIELDS``, and by ``YearResult.ledger`` holding the new values apart; the
``price_routes`` digests, the ``precision_moves`` records and the reconcile receipts keep their own
pins in their own modules.
"""

from __future__ import annotations

import csv
from hashlib import sha256
import json
import math
import or1_undone
import re
import types
import unittest
from collections import Counter, defaultdict
from contextlib import nullcontext
from collections.abc import Mapping
from dataclasses import fields as dataclass_fields, replace
from functools import cache
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

import engine_fixture
import engine_funding_export
import engine_policy_fixture
import ledger_v170_record
import parity_fields
import python_baseline
import python_baseline_model
import review_seam
import saved_ledger
import workbook_cent_requests
from risk_engine import annual, ledger, ledger_view, policy_view
from risk_engine.funding import LEGAL_KINDS
from risk_engine.funding_direct import Counters, WalkNeedsReview
from risk_engine.native_annual import NativeAnnualModel
from risk_engine.tax import (BASE_YEAR_FIELDS, BASE_YEAR_LABELS, CALIFORNIA_BASE_YEAR_FIELDS,
                              FEDERAL_BASE_YEAR_FIELDS)

ROOT = Path(__file__).resolve().parents[1]
WORKBOOK = ROOT / 'workbook' / 'retirement-model.xlsm'
RELATIVE = 1e-12
EXACT_UNITS = frozenset({'age', 'year', 'count', 'flag'})
DOLLAR_UNITS = frozenset({'usd_nominal', 'usd_real'})
RELATIVE_UNITS = frozenset({'rate', 'index'})
TEXT_UNITS = frozenset({'text'})
UNIT_RULES = EXACT_UNITS | DOLLAR_UNITS | RELATIVE_UNITS | TEXT_UNITS
RELEASE_SHEETS = ('Projection', 'Cash_Flow', 'Healthcare', 'Roth_Access', 'Checks')
SOURCE_KINDS = frozenset({
    'audit', 'audit or facts', 'audit or ledger.tax', 'facts', 'ledger.tax', 'ledger.status', 'ledger.seasoned',
    'ledger.funding', 'walk', 'review', 'YearResult', 'YearTax', 'TaxTables.base_year', 'formula', 'not sourced',
    'staged'})
# The differences the design decides, each named: M2's first-year blank, and the field with no source.
M2_FIRST_YEAR = ('projection.implied_portfolio_return', ledger.FIRST_ROW + 1)
NOT_SOURCED = frozenset(ledger_view.NOT_SOURCED)


def agrees(unit: str, saved: Any, written: Any) -> tuple[bool, float]:
    """Say whether a written value equals a saved one by its unit's rule; also the relative ratio for rates."""
    if unit not in UNIT_RULES:
        raise AssertionError(f'The registry unit {unit!r} has no comparison rule.')
    if saved == '':
        saved = None
    if saved is None or written is None or unit in TEXT_UNITS or isinstance(saved, str) or isinstance(written, str):
        return saved == written, 0.0
    saved, written = float(saved), float(written)
    if unit in EXACT_UNITS:
        return saved == written, 0.0
    if unit in DOLLAR_UNITS:
        return abs(saved - written) <= annual.SHORTFALL, 0.0
    scale = max(abs(saved), abs(written))
    ratio = 0.0 if scale == 0 else abs(saved - written) / scale
    return ratio <= RELATIVE, ratio


def new_fields() -> tuple[ledger.Field, ...]:
    """Return the v1.7.0 fields that ``annual``'s ``audit`` does not hold in every plan."""
    return tuple(item for sheet in RELEASE_SHEETS for item in ledger.COLUMNS[sheet]
                 if item.v170_column and ledger_view.field_source(item.name) != 'audit')


@cache
def texas() -> tuple[Any, Any, int, dict[tuple[str, int, str], Any]]:
    """Run the Texas Example under the workbook's own request rule; return its model, view, prefix and saved cells."""
    model = NativeAnnualModel(saved_ledger.live(WORKBOOK))
    held = workbook_cent_requests.run(model, model.baseline_returns)
    if held.ended_year is not None:
        raise AssertionError(f'The request rule ended in {held.ended_year}: {held.ended_reason}')
    saved_years = model.scenario.years
    prefix = annual.compared_prefix([year.projection for year in saved_years],
                                    [row.audit['Projection'] for row in held.years], annual.SHORTFALL,
                                    [year.year for year in saved_years])[0]
    view = ledger_view.written_view(model, held.years)
    book = load_workbook(WORKBOOK, read_only=True, data_only=True)
    saved: dict[tuple[str, int, str], Any] = {}
    for sheet in RELEASE_SHEETS:
        for row in book[sheet].iter_rows(min_row=ledger.FIRST_ROW, max_row=ledger.LAST_ROW):
            for cell in row:
                if hasattr(cell, 'column_letter'):
                    saved[sheet, cell.row, cell.column_letter] = cell.value
    book.close()
    return model, view, prefix, saved


@cache
def recorded(name: str) -> tuple[Mapping[str, Any], Any, tuple[Any, ...], Any]:
    """Return one recorded plan's record, model, walk years and written view (its fact fields do not depend on draws)."""
    record = python_baseline.read(name)
    model = python_baseline_model.model(record, as_recorded=True)
    years = tuple(model.run(model.baseline_returns, audit=True).years)
    return record, model, years, ledger_view.written_view(model, years)


def views() -> list[tuple[str, Any, tuple[Any, ...], Any]]:
    """Return each recorded plan's name, model, walk years and written view (the Texas Example among them)."""
    return [(household.name, *recorded(household.name)[1:]) for household in python_baseline.households()]


class FieldSourceTests(unittest.TestCase):
    """The field-source table: each registered field has exactly one source, of a known kind."""

    def test_schema_two_assignments(self) -> None:
        """Pin the reviewed registry of schema 4 including source, type, units and both column maps."""
        rows = [(f.name, f.sheet, f.column, f.v170_column, f.index, f.unit, f.type, f.written_by,
                 ledger_view.field_source(f.name)) for f in ledger.BY_NAME.values()]
        self.assertEqual(sha256(json.dumps(rows, separators=(',', ':')).encode()).hexdigest(),
                         'aa5b8e534a73c518bccb1dbd48c1b10bffc43d6e2e31d0786d27f371821db001')

    def test_every_field_has_one_known_source(self) -> None:
        """Every one of the 478 registered fields names one source kind; the not-sourced and staged ones are named."""
        sources = {name: ledger_view.field_source(name) for name in ledger.BY_NAME}
        self.assertEqual(len(sources), 478)
        unknown = {name: kind for name, kind in sources.items() if kind not in SOURCE_KINDS}
        self.assertEqual(unknown, {})
        self.assertEqual({name for name, kind in sources.items() if kind == 'not sourced'},
                         {'cash_flow.draw_search_width'})
        self.assertEqual({name for name, kind in sources.items() if kind == 'staged'}, set(ledger.STAGED))
        counts = Counter(sources.values())
        print(f'\nfield sources: {dict(sorted(counts.items()))}; not sourced: {sorted(NOT_SOURCED)}')

    def test_audited_columns_are_the_parity_fields(self) -> None:
        """The view's audited columns are the 96 audited fields of the parity list (one list, pinned)."""
        self.assertEqual({sheet: ' '.join(columns) for sheet, columns in ledger_view.AUDITED.items()},
                         {sheet: ' '.join(columns.split()) for sheet, columns in parity_fields._AUDITED.items()})

    def test_review_details_are_the_exports(self) -> None:
        """The view's review-detail patterns are the export's, and each code names a text of the registry."""
        self.assertEqual(ledger_view.REVIEW_DETAILS, engine_funding_export.WALK_DETAILS)
        self.assertEqual(len(ledger.CODES['funding_detail.review_detail']), len(ledger_view.REVIEW_DETAILS))
        self.assertEqual(dict(engine_funding_export.WALK_RULES),
                         {rule: code for code, rule in enumerate(ledger.CODES['funding_detail.review_rule'], 1)})

    def test_a_code_is_shown_by_its_tables_base(self) -> None:
        """A code shows ``table[code - base]``: the state kinds from the kernel's 0, every other table from 1."""
        self.assertEqual([ledger_view.code_text('year_policy.state_kind', kind) for kind in range(6)],
                         list(ledger.CODES['year_policy.state_kind']))
        self.assertEqual(ledger_view.code_text('funding_detail.review_rule', 1), 'MissedKnot')
        for name, code in (('year_policy.state_kind', 6), ('year_policy.state_kind', -1),
                           ('funding_detail.review_rule', 0), ('funding_detail.review_rule', 5)):
            with self.subTest(name=name, code=code), self.assertRaises(ValueError):
                ledger_view.code_text(name, code)

    def test_display_indexes_follow_port_rule_seven(self) -> None:
        """A price index rounds after every multiplication, identically to EngineFacts_Compound."""
        import ast
        from risk_engine.facts import compound
        source = ast.parse(Path(ledger_view.__file__).read_text(encoding='utf-8'))
        self.assertFalse(any(isinstance(node, ast.Pow) for node in ast.walk(source)))
        self.assertFalse(any(isinstance(node, ast.Call) and
                             (getattr(node.func, 'id', '') == 'pow' or getattr(node.func, 'attr', '') == 'pow')
                             for node in ast.walk(source)))
        self.assertEqual(ledger_view._index(.025, 0.), 1.)
        self.assertEqual(ledger_view._index(.025, 3.).hex(), '0x1.13af1a9fbe76cp+0')
        for invalid in (-1., 0.5):
            with self.assertRaises(ValueError):
                ledger_view._index(.025, invalid)
        plan = type('DisplayPlan', (), {
            'b': lambda self, key: {8: 65, 14: .03, 41: 1, 101: 1, 121: 1, 108: 1, 130: 2041}.get(key, 0.),
            'text': lambda self, key: 'Single' if key == 137 else self.b(key),
            'medical_rate': lambda self: .03,
            'opening': {('Projection', column): 0. for column in ('DC', 'DD', 'DE')},
        })()
        factor = compound(1.03, 15)
        self.assertEqual(factor.hex(), '0x1.8ed6f3de88ad5p+0')
        self.assertEqual(ledger_view._opening(plan)['Projection']['H'], factor)
        care = dict(D='Medicare', E='None', W=1., L=0.)
        proj = dict(A=15., C=65., CH='Single', E='Medicare')
        self.assertEqual(ledger_view._qualified_premiums(plan, care, proj), factor)

    def test_legal_kinds_are_the_code_table(self) -> None:
        """The funding record's legal kinds are the registry's code table, in order."""
        self.assertEqual(LEGAL_KINDS, tuple(ledger.CODES['funding_detail.legal_kind']))

    def test_every_unit_has_a_rule(self) -> None:
        """A registry unit with no comparison rule cannot pass unchecked."""
        self.assertLessEqual({item.unit for item in ledger.BY_NAME.values()}, UNIT_RULES)
        with self.assertRaises(AssertionError):
            agrees('furlongs', 1, 1)


class LedgerFieldsTests(unittest.TestCase):
    """``parity_fields.LEDGER_FIELDS``: the registry's 478 fields in its order, and their pinned digest."""

    DIGEST = '004969c7d30548bb3e3927cdca181c2c6c2d2ecda5b3adae81173b85054ca643'

    def test_ledger_fields_follow_the_registry(self) -> None:
        """The list is every registered field as ``sheet!column``, sheet by sheet in the registry's order."""
        import ledger_fields
        self.assertEqual(tuple(ledger.COLUMNS), ledger_fields.SHEETS)
        self.assertEqual(parity_fields.LEDGER_FIELDS,
                         tuple(f'{item.sheet}!{item.column}' for item in ledger.BY_NAME.values()))
        self.assertEqual(len(parity_fields.LEDGER_FIELDS), 478)
        self.assertEqual(len(set(parity_fields.LEDGER_FIELDS)), 478)

    def test_digest_is_pinned(self) -> None:
        """A change of the list changes the digest, which ParityLedger (K-6b) holds; this pin moves with it."""
        self.assertEqual(parity_fields.fields_digest(parity_fields.LEDGER_FIELDS), self.DIGEST)


class TexasExampleTests(unittest.TestCase):
    """End-state 4 on the Texas Example: every new field against its saved v1.7.0 formula cell."""

    def test_new_fields_equal_the_v170_formulas(self) -> None:
        """Each new field equals the saved cell by its unit's rule in the opening row and every compared year."""
        _, view, prefix, saved = texas()
        self.assertGreater(prefix, 0)
        compared: Counter[str] = Counter()
        differing: dict[str, list[tuple[int, Any, Any]]] = defaultdict(list)
        worst: dict[str, float] = {}
        named: Counter[str] = Counter()
        later = 0
        rows = [*range(ledger.FIRST_ROW, ledger.FIRST_ROW + 1 + prefix),
                *range(ledger.FIRST_ROW + 1 + view.rows, ledger.LAST_ROW + 1)]
        for item in new_fields():
            if item.name in NOT_SOURCED:
                named[f'{item.name} (not sourced)'] += len(rows)
                continue
            for row in rows:
                if (item.name, row) == M2_FIRST_YEAR:
                    named[f'{item.name} (M2 first-year blank)'] += 1
                    self.assertIsNone(view.values[item.sheet, row, item.column])
                    continue
                ok, ratio = agrees(item.unit, saved.get((item.sheet, row, item.column)),
                                   view.values[item.sheet, row, item.column])
                compared[item.unit] += 1
                worst[item.name] = max(worst.get(item.name, 0.0), ratio)
                if not ok:
                    differing[item.name].append((row, saved.get((item.sheet, row, item.column)),
                                                 view.values[item.sheet, row, item.column]))
            later += view.rows - prefix
        self.assertEqual(dict(differing), {})
        ratios = {name: ratio for name, ratio in worst.items() if ratio}
        fields = len(new_fields()) - len(NOT_SOURCED)
        opening, years_cells = fields, fields * prefix - 1
        past = fields * (ledger.LAST_ROW - ledger.FIRST_ROW - view.rows)
        self.assertEqual(sum(compared.values()), opening + years_cells + past)
        print(f'\nTexas Example: {len(new_fields())} new fields; {sum(compared.values())} cells compared by unit '
              f'{dict(sorted(compared.items()))}, all within: {opening} in the opening row, {years_cells} in the '
              f'{prefix} compared years (of {view.rows}), {past} blank against blank past the last year; '
              f'{later} field-years after the first yielding sale not compared (H2); named and not compared: '
              f'{dict(named)}; worst relative ratios: {ratios or "none above 0"}')
        self.assertEqual(dict(named), {'cash_flow.draw_search_width (not sourced)': len(rows),
                                       'projection.implied_portfolio_return (M2 first-year blank)': 1})

    def test_blank_past_the_last_year(self) -> None:
        """Every cell of every sheet past the plan's last row is blank."""
        _, view, _, _ = texas()
        for (sheet, row, column), value in view.values.items():
            last = ledger.FIRST_ROW + view.rows if sheet in RELEASE_SHEETS else ledger.FIRST_ROW + view.rows - 1
            if row > last:
                self.assertIsNone(value, f'{sheet}!{column}{row}')

    def test_new_values_come_from_the_ledger_not_audit(self) -> None:
        """N1: the audit keys are the 96 audited fields; the new values live in ``YearResult.ledger``."""
        model = NativeAnnualModel(saved_ledger.live(WORKBOOK))
        years = model.run(model.baseline_returns, audit=True).years
        expected = {sheet: set(columns.split()) for sheet, columns in parity_fields._AUDITED.items()}
        for row in years:
            for sheet, values in row.audit.items():
                self.assertLessEqual(set(values), expected[sheet] | set(ledger_view.SOMETIMES_AUDITED))
            self.assertEqual(set(row.ledger), {'funding', 'status', 'tax', 'seasoned', 'rates'})
            self.assertIsNotNone(row.ledger['funding'])
        self.assertFalse(next(f for f in dataclass_fields(annual.YearResult) if f.name == 'ledger').compare)
        self.assertFalse(hasattr(annual, 'solve_funding'))


class RecordedPlanTests(unittest.TestCase):
    """End-state 4 on the 52 recorded plans, over the fields their records hold; the rest counted and named."""

    def test_recorded_fact_fields_equal_the_v170_cells(self) -> None:
        """Each fact field a record holds equals its saved cell in the opening row and every plan year."""
        names = [household.name for household in python_baseline.households()]
        self.assertEqual(len(names), 52)
        plans = names
        compared = 0
        not_compared: Counter[str] = Counter()
        differing: list[str] = []
        new = {(item.sheet, item.column): item for item in new_fields()}
        for name in plans:
            record, _, _, view = recorded(name)
            facts = record['facts']
            held = set()
            self.assertEqual(facts['rows'], list(range(ledger.FIRST_ROW + 1, ledger.FIRST_ROW + 1 + view.rows)))
            cells = [(sheet, ledger.FIRST_ROW, column, value) for sheet, columns in facts['opening'].items()
                     for column, value in columns.items()]
            cells += [(sheet, ledger.FIRST_ROW + 1 + position, column, value)
                      for sheet, columns in facts['years'].items() for column, values in columns.items()
                      for position, value in enumerate(values)]
            for sheet, row, column, value in cells:
                item = new.get((sheet, column))
                if item is None:
                    continue
                held.add(item.name)
                ok, _ = agrees(item.unit, python_baseline.uncell(value), view.values[sheet, row, column])
                compared += 1
                if not ok:
                    differing.append(f'{name} {sheet}!{column}{row}')
            for item in new.values():
                if item.name not in held:
                    not_compared[item.name] += 1
        self.assertEqual(differing, [])
        never = sorted(field for field, count in not_compared.items() if count == len(plans))
        some = {field: len(plans) - count for field, count in sorted(not_compared.items()) if count < len(plans)}
        print(f'\n{len(plans)} recorded plans: {compared} saved cells compared, all within; '
              f'{sum(not_compared.values())} field-by-plan pairs not compared (the records hold no saved value; '
              f'an open item for the lead). Never compared on a recorded plan ({len(never)}): {never}. '
              f'Compared on some plans only (field: plans compared): {some}')


class FlatReturnTests(unittest.TestCase):
    """Hold the implied return to the applied tape, even at the rounding boundary."""

    def test_no_return_is_distinct_from_no_capital(self) -> None:
        """Preserve the blank and every material or non-flat result."""
        implied = ledger_view.implied_return
        flat = (0.0,) * 4
        self.assertIsNone(implied(0, 100.0, 100.0, flat))
        self.assertIsNone(implied(1, 0.0, 100.0, flat))
        self.assertEqual(implied(1, 0.1, 5.1, flat), 5.1 / 0.1 - 1)
        for capital in (-0.01, 0.01, math.nextafter(1.0, 0.0), 1.0):
            self.assertEqual(implied(1, capital, capital, flat).hex(), 0.0.hex())
        for gap in (2 ** -52, -(2 ** -53), -(2 ** -52)):
            close = 1 + gap
            self.assertEqual(implied(1, 1.0, close, flat).hex(), 0.0.hex())
            for i in range(4):
                rates = tuple(2 ** -60 if i == j else 0.0 for j in range(4))
                self.assertEqual(implied(1, 1.0, close, rates), gap)
            self.assertEqual(implied(1, 1.0, close, (0.1, -0.1, 0.0, 0.0)), gap)
            self.assertEqual(implied(1, 0.5, 0.5 * close, flat), gap)
        for gap in (2 ** -51, -3 * 2 ** -53):
            self.assertEqual(implied(1, 1.0, 1 + gap, flat), gap)

    def test_raw_flat_residuals_on_both_bases(self) -> None:
        """Account for every changed return by household and year without widening the rate rule."""
        with (Path(__file__).parent / 'reference/written/flat.csv').open() as file:
            pins = list(csv.DictReader(file))
        self.assertEqual(Counter(r['basis'] for r in pins), {'old': 24, 'active': 27})
        actual = {}
        for basis in ('active', 'old'):
            with or1_undone.undone() if basis == 'old' else nullcontext():
                for plan in ('or-single', 'or-joint'):
                    model = python_baseline_model.model(python_baseline.read(plan), as_recorded=True)
                    held = workbook_cent_requests.run(model, model.baseline_returns)
                    view = ledger_view.written_view(model, held.years)
                    for index, result in enumerate(held.years):
                        if not index:
                            continue
                        row = ledger.FIRST_ROW + index + 1
                        prior = view.values['Projection', row - 1, 'BH']
                        denominator = prior + view.values['Projection', row, 'BO']
                        if not denominator:
                            continue
                        raw = view.values['Projection', row, 'BH'] / denominator - 1
                        if raw != view.values['Projection', row, 'BP']:
                            self.assertEqual(result.ledger['rates'], (0.0,) * 4)
                            self.assertEqual(view.values['Projection', row, 'BP'].hex(), 0.0.hex())
                            actual[basis, plan, result.year] = raw
        self.assertEqual(actual, {(r['basis'], r['plan'], int(r['year'])): float(r['raw']) for r in pins})


class RecordedFormulaTests(unittest.TestCase):
    """End-state 4 on the 52 recorded plans: every new field against the v1.7.0 saved ledgers (``ledger_v170``)."""

    def test_new_fields_equal_the_v170_saved_ledgers(self) -> None:
        """Each new field equals its v1.7.0 cell by unit in the opening row and every year the oracle compares."""
        new = new_fields()
        audited = [item for sheet in RELEASE_SHEETS for item in ledger.COLUMNS[sheet]
                   if ledger_view.field_source(item.name) == 'audit']
        compared: Counter[str] = Counter()
        nonzero: Counter[str] = Counter()
        differing: dict[str, list[str]] = defaultdict(list)
        moved: dict[str, tuple[int, list[str]]] = {}
        # Freeze the comparable portion of each household separately. These pre-integration
        # observations from 486593a7 identify regressions, not a new source of tax rules.
        directory = Path(__file__).parent / 'reference/written'
        with (directory / 'coverage.csv').open(encoding='utf-8') as file:
            coverage = list(csv.DictReader(file))
        expected = {r['plan']: (int(r['years']), int(r['before_sale'])) for r in coverage}
        self.assertEqual((len(coverage), len(expected)), (52, 52))
        with (directory / 'oregon.csv').open(encoding='utf-8') as file:
            differences = list(csv.DictReader(file))
        approved = {(r['plan'], int(r['year']), r['field']): (float(r['saved']), float(r['active']))
                    for r in differences}
        self.assertEqual((len(differences), len(approved)), (1047, 1047))
        units: Counter[str] = Counter()
        worst: dict[str, float] = defaultdict(float)
        actual = set()
        seen: set[str] = set()
        h2 = ended = years_compared = 0
        m2: Counter[bool] = Counter()
        for household in python_baseline.households():
            name = household.name
            model = python_baseline_model.model(python_baseline.read(name), as_recorded=True)
            held = workbook_cent_requests.run(model, model.baseline_returns)
            saved = ledger_v170_record.saved(ledger_v170_record.read(name))
            first = ledger.FIRST_ROW
            workbook_rows = [{column: _number(saved.get(('Projection', first + 1 + position, column)))
                              for column in ('V', 'AC', 'AF')} for position in range(len(held.years))]
            prefix = annual.compared_prefix(workbook_rows, [row.audit['Projection'] for row in held.years],
                                            annual.SHORTFALL)[0]
            self.assertNotIn(name, seen)
            seen.add(name)
            self.assertEqual((len(held.years), prefix), expected[name], name)
            h2 += len(held.years) - prefix
            ended += held.ended_year is not None
            view = ledger_view.written_view(model, held.years)
            for item in audited:
                key0 = item.sheet, first, item.column
                self.assertTrue(agrees(item.unit, saved.get(key0), view.values[key0])[0], (name, key0))
            reference = view
            for position in range(prefix):
                row = first + 1 + position
                off = [item.name for item in audited
                       if not agrees(item.unit, saved.get((item.sheet, row, item.column)),
                                     view.values[item.sheet, row, item.column])[0]]
                if off and name not in moved:
                    moved[name] = (held.years[position].year, off)
                for field in off:
                    key = name, held.years[position].year, field
                    self.assertIn(key, approved)
                    actual.add(key)
                    old, active = approved[key]
                    item = ledger.BY_NAME[field]
                    cell = item.sheet, row, item.column
                    self.assertEqual(saved[cell], old, key)
                    self.assertTrue(agrees(item.unit, active, view.values[cell])[0], key)
            if name in moved:
                # Reprice the entire pre-sale interval on the old Oregon basis. A new
                # discrepancy cannot be waived merely because the plan is in Oregon.
                with or1_undone.undone():
                    original = python_baseline_model.model(python_baseline.read(name), as_recorded=True)
                    legacy = workbook_cent_requests.run(original, original.baseline_returns)
                    self.assertGreaterEqual(len(legacy.years), prefix)
                    reference = ledger_view.written_view(original, legacy.years)
                    for row in range(first + 1, first + 1 + prefix):
                        for item in audited:
                            cell = item.sheet, row, item.column
                            self.assertTrue(agrees(item.unit, saved.get(cell), reference.values[cell])[0],
                                            (name, cell, 'prior Oregon basis'))
            years_compared += prefix
            for item in new:
                if item.name in NOT_SOURCED:
                    continue
                for row in range(first, first + 1 + prefix):
                    cell = item.sheet, row, item.column
                    value, current = saved.get(cell), view.values[cell]
                    historical = reference.values[cell]
                    if (item.name, row) == M2_FIRST_YEAR or (
                            item.name == M2_FIRST_YEAR[0] and value == 0 and historical is None):
                        self.assertIsNone(historical, (name, cell))
                        self.assertIsNone(current, (name, cell))
                        m2[row == M2_FIRST_YEAR[1]] += 1
                        continue
                    ok, ratio = agrees(item.unit, value, historical)
                    if row == first:
                        self.assertTrue(agrees(item.unit, value, current)[0], (name, cell, "active opening"))
                    units[item.unit] += 1
                    if item.unit in RELATIVE_UNITS:
                        worst[item.name] = max(worst[item.name], ratio)
                    if name in moved and row > first and not agrees(item.unit, value, current)[0]:
                        key = name, held.years[row - first - 1].year, item.name
                        self.assertIn(key, approved, str(key))
                        self.assertEqual(approved[key][0], value, key)
                        self.assertTrue(agrees(item.unit, approved[key][1], current)[0], key)
                        actual.add(key)
                    compared[item.name] += 1
                    nonzero[item.name] += value not in (None, '', 0, 0.0)
                    if not ok:
                        differing[item.name].append(f'{name} {item.column}{row}: saved {value!r}, '
                                                    f'written {historical!r}')
        self.assertEqual({field: (len(found), found[:3]) for field, found in differing.items()}, {})
        self.assertEqual(seen, set(expected))
        self.assertEqual(actual, set(approved))
        print(f'Historical comparisons within tolerance by unit: {dict(units)}, beyond: 0, '
              f'worst relative gaps: {dict(worst)}, changed cells on the active basis: {len(actual)}')
        self.assertEqual((years_compared, h2, ended, sum(compared.values())), (611, 1558, 0, 82770))
        # A plan's audited fields may move from v1.7.0 only by a recorded stage: every such plan is an Oregon plan,
        # moved by OR-2's counted Oregon change (tests/golden/expected_moves/oregon-dor-basis.json and -chart.json).
        self.assertEqual({plan: python_baseline.read(plan)['scenario']['state_policy']['jurisdiction'] for plan in moved},
                         dict.fromkeys(moved, 'OR'))
        formula = [item.name for item in new if ledger_view.field_source(item.name) == 'formula']
        never = sorted(field for field in formula if not nonzero[field])
        plans = len(python_baseline.households())
        print(f'\nledger_v170, {plans} plans: {sum(compared.values())} new-field cells compared, all within, over '
              f'{years_compared} plan years and {plans} opening rows; {h2} plan years after the first yielding sale not '
              f'compared (H2); runs ended by the request rule {ended}; M2 blanks named and not compared: first year '
              f'{m2[True]}, a zero prior close plus BO (v1.7.0 wrote 0) {m2[False]}; plans whose audited fields moved from v1.7.0 '
              f'(also replayed on the prior basis) {len(moved)}: '
              + '; '.join(f'{plan} {year} ({len(fields)} fields: {", ".join(fields[:6])}'
                          f'{" ..." if len(fields) > 6 else ""})' for plan, (year, fields) in sorted(moved.items())))
        print('nonzero compared cells by new field: '
              + ', '.join(f'{item.name} {nonzero[item.name]}/{compared[item.name]}' for item in new
                          if item.name not in NOT_SOURCED))
        print(f'formula fields never nonzero in a compared year ({len(never)} of {len(formula)}): {never}')


def _number(value: Any) -> float:
    """Return a saved cell as a number, a blank as 0 (``first_yielding_sale`` reads numbers)."""
    return 0.0 if value in (None, '') else float(value)


class FundingDetailTests(unittest.TestCase):
    """B11 and B12 on Python's own view, over the 52 recorded plans and the Texas Example."""

    def _check_returns(
        self, name: str, years: tuple[Any, ...], view: ledger_view.View,
    ) -> tuple[list[list[str | int]], list[str]]:
        """Check both BP layers against the reported amounts, including openings and unused rows."""
        def number(value: object) -> float:
            """Reject a logical or missing value even when the expected amount is zero."""
            if isinstance(value, bool) or not isinstance(value, (float, int)) or not math.isfinite(value):
                self.fail(f'{name} expected a finite amount, got {value!r}')
            return float(value)

        saved = ledger_v170_record.saved(ledger_v170_record.read(name))
        opening = ('Projection', ledger.FIRST_ROW, 'BP')
        for layer in (saved, view.values, view.cells):
            self.assertEqual(number(layer[opening]).hex(), 0.0.hex(), (name, opening))
        moves: list[list[str | int]] = []
        tiny: list[str] = []
        for position, year in enumerate(years):
            row = ledger.FIRST_ROW + 1 + position
            key = ('Projection', row, 'BP')
            self.assertEqual(saved['Projection', row, 'B'], year.year, (name, key))
            capital = number(view.values['Projection', row - 1, 'BH']) + number(view.values['Projection', row, 'BO'])
            if position == 0 or capital == 0:
                self.assertIsNone(view.values[key], (name, year.year, key))
                self.assertIsNone(view.cells[key], (name, year.year, key))
                reason = 'first_year' if position == 0 else 'zero_capital_later'
                moves.append([name, year.year, f'BP{row}', reason, number(saved[key]).hex()])
                continue
            expected = number(view.values['Projection', row, 'BH']) / capital - 1
            if capital >= 1 and year.ledger['rates'] == (0.0,) * 4 and abs(expected) <= math.ulp(1.0):
                expected = 0.0
            for layer in (view.values, view.cells):
                self.assertEqual(number(layer[key]).hex(), expected.hex(), (name, year.year, key))
            if abs(capital) < 1:
                tiny.append(f'{name} {year.year} return {expected!r}')
        for row in range(ledger.FIRST_ROW + 1 + len(years), ledger.LAST_ROW + 1):
            for layer in (view.values, view.cells):
                self.assertIsNone(layer['Projection', row, 'BP'], (name, row))
        return moves, tiny

    def test_funding_detail_follows_the_record(self) -> None:
        """B11 on every written year: the record's columns, the posted-value rule, the draw identity, the status.

        Flags follow the legal kind, passes the walk, Short the year, the status ``YearResult.unfunded``;
        the selected draw, posted request, posted lower request and conversion pass are the record's
        own; the posted request is 0 where the selected draw is ``M`` (``_posted``), else the draw; the
        draws ``V + W + Y`` equal the selected draw within 4 units in the last place (``M``-only years
        exactly); the reason shows only on a sub-cent Unfunded year. B12: ``BP`` is blank in the first
        year and where the prior close plus ``BO`` is 0; years where it is within $1 of 0 are counted.
        """
        folder = ROOT / 'tests' / 'engine_expected_moves'
        record = folder / 'k6-m2.json'
        self.assertTrue(record.is_file(), 'The candidate M2 register is missing.')
        self.assertFalse(folder.is_symlink() or record.is_symlink())
        self.assertEqual(list(folder.iterdir()), [record])
        raw = record.read_bytes()
        self.assertEqual(sha256(raw).hexdigest(), 'ff0c4efd74da688598eaaef33790f1c9fc20e3f15716c9b9e89567b954f2ee6a')
        register = json.loads(raw)
        self.assertEqual(register['manifest_sha256'], {
            source: sha256((ROOT / 'tests' / 'golden' / source / 'MANIFEST.json').read_bytes()).hexdigest()
            for source in ('ledger_v170', 'python_v170', 'python_ls')})
        self.assertIsNone(register['new'])
        changes: list[list[str | int]] = []
        plans = sorted(views(), key=lambda plan: plan[0])
        column = {name.split('.', 1)[1]: item.column for name, item in ledger.BY_NAME.items()
                  if item.sheet == 'Funding_Detail'}
        kinds = reasons = m_only = unfunded = 0
        zero_shortfall: list[str] = []
        small: list[str] = []
        kinds_by_plan: dict[str, Counter[str]] = {}
        worst_gap = 0.0
        for name, _, years, view in plans:
            kinds_by_plan[name] = Counter()
            for position, result in enumerate(years):
                row = ledger.FIRST_ROW + position
                record = result.ledger['funding']

                def cell(field: str, row: int = row) -> Any:
                    """Return a Funding_Detail cell of this year."""
                    return view.values['Funding_Detail', row, column[field]]

                def draw(letter: str, row: int = row) -> float:
                    """Return a Projection cell of this year."""
                    return float(view.values['Projection', row + 1, letter])

                kind = cell('legal_kind')
                self.assertEqual(kind, record.kind)
                kinds_by_plan[name][kind] += 1
                kinds += 1
                self.assertEqual(cell('only_draw_is_m'), float(kind == 'mandatory'))
                self.assertEqual(cell('edge_cent'), float(kind == 'edge_cent'))
                self.assertEqual(cell('exhaustion_point'), float(kind == 'exhaustion'))
                self.assertEqual(cell('passes'), float(len(result.walk)))
                self.assertEqual(cell('short'), float(result.short))
                self.assertEqual(cell('status'), 'Unfunded' if result.unfunded else 'Funded')
                self.assertEqual((cell('selected_draw'), cell('posted_request'), cell('posted_lower_request'),
                                  cell('conversion_pass')),
                                 (float(record.selected_draw), float(record.posted_request),
                                  float(record.posted_lower), float(record.convert)))
                selected, forced = cell('selected_draw'), draw('T')
                self.assertEqual(cell('posted_request'), 0.0 if selected == forced else selected)
                self.assertEqual(cell('posted_lower_request'),
                                 0.0 if float(record.lower) == forced else float(record.lower))
                gap = draw_gap(draw('V'), draw('W'), draw('Y'), selected)
                worst_gap = max(worst_gap, gap)
                self.assertLessEqual(gap, 4)
                if kind == 'mandatory':
                    m_only += 1
                    self.assertGreater(forced, 0)
                    self.assertEqual((cell('posted_request'), selected, draw('V') + draw('W') + draw('Y')),
                                     (0.0, forced, forced))
                if result.unfunded:
                    unfunded += 1
                    if result.nominal_shortfall == 0:
                        zero_shortfall.append(f'{name} {result.year}')
                total = Counters()
                for counters in result.walk:
                    total.add(counters)
                for counter in ledger_view.COUNTER_NAMES:
                    self.assertEqual(cell(f'{counter}_all_passes'), getattr(total, counter))
                    self.assertEqual(cell(f'{counter}_settled_pass'), getattr(result.walk[-1], counter))
                reason = cell('shortfall_reason')
                sub_cent = result.unfunded and 0 < result.nominal_shortfall < annual.SHORTFALL
                self.assertEqual(reason is not None, sub_cent)
                reasons += reason is not None
            moves, tiny = self._check_returns(name, years, view)
            changes.extend(moves)
            small.extend(tiny)
            print(f'M2: {name}, {len(moves)} blanks in {len(years)} years')
        blanks = len(changes)
        self.assertEqual(zero_shortfall, [])
        exceptions = {name: dict(found) for name, found in kinds_by_plan.items()
                      if set(found) - {'whole'}}
        print(f'\nFunding_Detail: {kinds} years over {len(plans)} plans; only-M years {m_only} (each posts 0, '
              f'V + W + Y = M exactly); Unfunded years {unfunded}, with zero shortfall {len(zero_shortfall)}; '
              f'reasons shown {reasons}; largest draw-identity gap {worst_gap:g} units in the last place; '
              f'kinds other than whole, by plan: {exceptions}')
        print(f'M2: blanks of the implied portfolio return {blanks}; years with 0 < |prior close + BO| < $1 '
              f'{len(small)}: {small}')
        self.assertEqual((len(plans), kinds, blanks, small), (52, 2169, 423, []))
        self.assertEqual(changes, register['moves'])

    def test_each_b11_checker_fails_on_one_planted_unit_in_the_last_place(self) -> None:
        """Ruling 10: the draw identity fails one unit past its bound, and the M-only identity at one unit."""
        draw = 41234.56
        self.assertEqual(draw_gap(draw, 0.0, 0.0, draw), 0)
        self.assertLessEqual(draw_gap(draw, 0.0, 0.0, _ulps(draw, 4)), 4)
        self.assertGreater(draw_gap(draw, 0.0, 0.0, _ulps(draw, 5)), 4)
        self.assertNotEqual(_ulps(draw, 1), draw)

    def test_year_policy_is_what_the_quote_read(self) -> None:
        """B10: each Year_Policy row equals the fixtures' export of the year's own ``YearTax`` by hex."""
        column = policy_columns()
        rows = 0
        base_years: Counter[Any] = Counter()
        for _, model, years, view in views():
            self.assertEqual(policy_mismatches(model, years, view.values), [])
            for position, result in enumerate(years):
                row = ledger.FIRST_ROW + position
                self.assertEqual(view.values['Year_Policy', row, 'A'], float(result.year))
                for name in BASE_YEAR_FIELDS:
                    base_years[name, view.values['Year_Policy', row, column[f'{name}_base_year']]] += 1
                rows += 1
        self.assertEqual(rows, 2169)
        print(f'\nYear_Policy: {rows} rows equal the fixtures by hex; base years {dict(sorted(base_years.items(), key=str))}')

    def test_the_policy_check_fails_on_one_planted_unit_in_the_last_place(self) -> None:
        """Ruling 10: one federal and one state policy value moved by one unit in the last place are each caught."""
        _, model, years, view = views()[0]
        column = policy_columns()
        for name in (policy_view.FEDERAL_FIELDS[0], 'ordinary_rate_2'):
            with self.subTest(field=name):
                key = ('Year_Policy', ledger.FIRST_ROW + 1, column[name])
                planted = dict(view.values)
                planted[key] = math.nextafter(float(view.values[key]), math.inf)
                self.assertEqual(len(policy_mismatches(model, years, planted)), 1)

    def test_agrees_fails_one_unit_past_each_bound(self) -> None:
        """Ruling 10: the exact, dollar and relative rules of ``agrees`` each flip at one unit in the last place."""
        self.assertFalse(agrees('count', 3.0, math.nextafter(3.0, 4.0))[0])
        self.assertFalse(agrees('flag', 1.0, math.nextafter(1.0, 0.0))[0])
        for unit, saved in (('usd_nominal', 1234.5), ('rate', 0.0625), ('index', 1.7)):
            with self.subTest(unit=unit):
                edge = _edge(unit, saved)
                self.assertTrue(agrees(unit, saved, edge)[0])
                self.assertFalse(agrees(unit, saved, math.nextafter(edge, math.inf))[0])

    def test_review_row(self) -> None:
        """A review year's row shows rule, piece, pass and the detail's code text; its counters are blank."""
        model = NativeAnnualModel(saved_ledger.live(WORKBOOK))
        years = model.run(model.baseline_returns, audit=True).years[:3]
        cause = WalkNeedsReview('NoProgress', 4, True, 'the walk at 1200 does not advance')
        review = annual.YearNeedsReview(cause, years[-1].year + 1, years)
        view = ledger_view.written_view(model, years, review)
        column = {name.split('.', 1)[1]: item.column for name, item in ledger.BY_NAME.items()
                  if item.sheet == 'Funding_Detail'}
        row = ledger.FIRST_ROW + 3
        self.assertEqual(view.review, row)
        self.assertEqual(view.values['Funding_Detail', row, column['status']], 'Needs review')
        self.assertEqual(view.values['Funding_Detail', row, column['review_rule']], 'NoProgress')
        self.assertEqual(view.values['Funding_Detail', row, column['review_detail']], 'no advance')
        self.assertEqual(view.values['Funding_Detail', row, column['review_piece']], 4.0)
        self.assertEqual(view.values['Funding_Detail', row, column['conversion_pass']], 1.0)
        self.assertIsNone(view.values['Funding_Detail', row, column['passes']])
        for counter in ledger_view.COUNTER_NAMES:
            self.assertIsNone(view.values['Funding_Detail', row, column[f'{counter}_settled_pass']])
        self.assertIsNone(view.values['Year_Policy', row, 'A'])
        self.assertIsNone(view.values['Projection', row + 1, 'A'])
        with self.assertRaises(ValueError):
            ledger_view.written_view(model, years, annual.YearNeedsReview(
                WalkNeedsReview('ConstantTax', 1, False, 'x reprices to y'), years[-1].year + 1, years))

    def test_cell_rules(self) -> None:
        """``cells`` writes -0 as 0 and counts it; ``values`` keeps it; a subnormal value is refused."""
        model = NativeAnnualModel(saved_ledger.live(WORKBOOK))
        years = list(model.run(model.baseline_returns, audit=True).years[:2])
        audit = {sheet: dict(values) for sheet, values in years[0].audit.items()}
        audit['Projection']['AA'] = -0.0
        years[0] = _replaced(years[0], audit)
        view = ledger_view.written_view(model, years)
        key = ('Projection', ledger.FIRST_ROW + 1, 'AA')
        self.assertEqual(math.copysign(1, view.values[key]), -1)
        self.assertEqual(math.copysign(1, view.cells[key]), 1)
        self.assertIn(key, view.negative_zeros)
        audit['Projection']['AA'] = 5e-324
        with self.assertRaises(ValueError):
            ledger_view.written_view(model, [_replaced(years[0], audit), years[1]])


class FormulaBranchTests(unittest.TestCase):
    """The view's v1.7.0 formulas at the branches and bounds no recorded compared year reaches (council mutants).

    The saved ledgers prove each formula where a plan exercises it. These constructed cases pin
    the rest, each against the v1.7.0 formula text quoted, so that a changed comparison or
    factor fails: the IRMAA tier test is ``MAGI > bound`` (strict); ``ROUND`` is half away from
    zero; the Medicare-cost test is ``cost <= 0``; the missing-MAGI test is in the first two years
    only; the reconciliation flags a check more than $0.01 off; the qualified premiums count
    Medicare from age 65; the credit applies below 65; the HSA ownership test reads the prior
    year's HSA; the shortfall reason reads the settled pass. And the check residuals are zero on
    every year of every recorded plan when each account earns its own return.
    """

    def test_round_is_half_away_from_zero(self) -> None:
        """``ROUND(x, 0)``: 2.5 is 3 and -2.5 is -3, not Python's half-to-even."""
        self.assertEqual([ledger_view._excel_round(value) for value in (2.5, -2.5, 0.5, 1.4999)], [3.0, -3.0, 1.0, 1.0])

    def test_irmaa_tier_is_strictly_above_each_bound(self) -> None:
        """``--((Y)>(ROUND(B183*H/1000,0)*1000)*IF(Z="Single",1,2))``: a MAGI at a bound stays in the lower tier."""
        plan = _stub_plan({'B183': 106000, 'B184': 133000, 'B185': 167000, 'B186': 200000, 'B187': 500000,
                           **{f'E{row}': 100.0 * row for row in range(89, 95)}}, {14: 0.025})
        for single, factor in ((True, 1), (False, 2)):
            bound = 106000 * factor
            care = {'W': 1.0, 'X': 0.0, 'Y': float(bound), 'Z': 'Single' if single else 'MFJ'}
            proj = {'H': 1.0, 'B': 2027.0}
            self.assertEqual(ledger_view._irmaa(plan, care, proj), 8900.0)
            self.assertEqual(ledger_view._irmaa(plan, {**care, 'Y': bound + 0.01}, proj), 9000.0)

    def test_health_status_branches(self) -> None:
        """Medicare cost ``<= 0`` is missing; a missing MAGI (-1) is named in the first two plan years only."""
        plan = _stub_plan({}, {101: 1, 121: 1})
        care = {'D': 'Medicare', 'E': 'None', 'F': 100.0, 'G': 0.0, 'N': 0.0, 'U': 0.0, 'V': 0.0, 'W': 0.0, 'X': 1.0,
                'Y': 50000.0}
        self.assertEqual(ledger_view._health_status(plan, care, True, 0.0, 3), 'Missing Medicare cost')
        self.assertEqual(ledger_view._health_status(plan, {**care, 'G': 0.01}, True, 0.0, 3), 'OK')
        missing = {**care, 'G': 10.0, 'Y': -1.0}
        self.assertEqual([ledger_view._health_status(plan, missing, True, 0.0, position) for position in range(3)],
                         ['Missing IRMAA MAGI', 'Missing IRMAA MAGI', 'OK'])

    def test_reconciliation_flags_a_check_more_than_a_cent_off(self) -> None:
        """``Review`` when a check is more than $0.01 from 0, ``OK`` at $0.01."""
        flow = {column: 0.0 for column in ('AD', 'AE', 'AF', 'AG', 'AH', 'AI', 'AJ', 'AK', 'AL', 'AW')}
        flow['L'] = 'Funded'
        self.assertEqual(ledger_view._reconciliation({**flow, 'AD': 0.01}), 'OK')
        self.assertEqual(ledger_view._reconciliation({**flow, 'AD': 0.0101}), 'Review')
        self.assertEqual(ledger_view._reconciliation({**flow, 'AW': -0.0101}), 'Review')

    def test_qualified_premiums_count_medicare_from_65(self) -> None:
        """The owner's Medicare premiums count from age 65: ``IF(owner age>=65, ...)``."""
        plan = _stub_plan({}, {101: 1, 121: 1, 108: 2400.0, 109: 2400.0, 132: 0.0, 14: 0.0})
        care = {'D': 'Medicare', 'E': 'None', 'F': 0.0, 'G': 0.0, 'W': 1.0, 'X': 0.0, 'L': 0.0}
        proj = {'CH': 'Single', 'E': 'Retired', 'C': 65.0, 'D': 0.0, 'A': 1.0}
        self.assertEqual(ledger_view._qualified_premiums(plan, care, proj), 2400.0)
        self.assertEqual(ledger_view._qualified_premiums(plan, care, {**proj, 'C': 64.0}), 0.0)

    def test_credit_applies_below_65(self) -> None:
        """``AND(D="Marketplace",B116=1,OR(age<65,B102=4))``: at 65 no credit, at 64 the credit."""
        plan = _stub_plan({}, {116: 1, 117: 1, 102: 1, 103: 1, 72: 0})
        care = {'D': 'Marketplace', 'E': 'Marketplace'}
        self.assertEqual(ledger_view._credit_eligible(plan, care, {'C': 65.0, 'D': 65.0}, True), (0.0, 0.0))
        self.assertEqual(ledger_view._credit_eligible(plan, care, {'C': 64.0, 'D': 64.0}, True), (1.0, 1.0))

    def test_hsa_ownership_reads_the_prior_years_hsa(self) -> None:
        """The notice reads the prior year's HSA balance: a survivor's HSA that empties this year still shows it."""
        model = python_baseline_model.model(python_baseline.read('x-ks-joint-survivor-health'))
        first = next(place for place, period in enumerate(model.periods) if period.survivor)
        years = list(model.run(model.baseline_returns, audit=True).years[:first + 2])
        owned = types.SimpleNamespace(inputs={**model.inputs, 121: 2}, scenario=model.scenario,
                                      plan_inputs=model.plan_inputs, periods=model.periods, tables=model.tables)
        for position, balance in ((first - 1, 5000.0), (first, 0.0), (first + 1, 0.0)):
            audit = {sheet: dict(values) for sheet, values in years[position].audit.items()}
            audit['Projection']['BG'] = balance
            years[position] = _replaced(years[position], audit)
        view = ledger_view.written_view(owned, years)
        self.assertEqual([view.values['Healthcare', ledger.FIRST_ROW + 1 + position, 'T'] for position in (first, first + 1)],
                         ["HSA treated as the surviving spouse's", 'OK'])

    def test_reason_reads_the_settled_pass(self) -> None:
        """A sub-cent Unfunded year is between whole dollars only if its settled (last) pass closed a window."""
        result = types.SimpleNamespace(year=2030, age=70, short=True, unfunded=True, nominal_shortfall=0.004,
                                       ledger={'funding': None, 'status': 'Unfunded'},
                                       walk=(Counters(between_dollars=1), Counters()))
        self.assertEqual(ledger_view._funding_row(result)['shortfall_reason'], 'shortfall under one cent')
        result.walk = (Counters(), Counters(between_dollars=1))
        self.assertEqual(ledger_view._funding_row(result)['shortfall_reason'], 'between whole dollars')
        result.nominal_shortfall = 0.0
        self.assertIsNone(ledger_view._funding_row(result)['shortfall_reason'])

    def test_check_residuals_are_zero_when_each_account_earns_its_own_return(self) -> None:
        """Every check of Cash_Flow is within $0.01 of 0 and reconciles, on every year of the 52 plans."""
        years = roth_years = 0
        worst: dict[str, float] = {}
        for household in python_baseline.households():
            model = python_baseline_model.model(python_baseline.read(household.name))
            returns = tuple((taxable, traditional + 0.011, roth + 0.023, hsa + 0.007)
                            for taxable, traditional, roth, hsa in model.baseline_returns)
            run = model.run(returns, audit=True).years
            view = ledger_view.written_view(model, run)
            for position in range(len(run)):
                row = ledger.FIRST_ROW + 1 + position
                for column in ('AD', 'AE', 'AF', 'AG', 'AH', 'AI', 'AJ', 'AK', 'AL'):
                    value = abs(float(view.values['Cash_Flow', row, column]))
                    worst[column] = max(worst.get(column, 0.0), value)
                    self.assertLessEqual(value, annual.SHORTFALL, f'{household.name} Cash_Flow!{column}{row}')
                self.assertEqual(view.values['Cash_Flow', row, 'AM'], 'OK')
                roth_years += any(float(view.values['Roth_Access', row, column]) for column in 'UVWX')
                years += 1
        self.assertGreater(roth_years, 0)
        print(f'\ncheck residuals: {years} years, each account its own return; Roth withdrawals in {roth_years}; '
              f'largest residual by column {worst}')


class BaseYearTests(unittest.TestCase):
    """``TaxTables.base_year``: the year each indexed amount is dated from, read from the rows' own labels."""

    def test_labels_name_their_years(self) -> None:
        """Each label cell of ``BASE_YEAR_LABELS`` names its year in the tracked workbook's ``Tax_Tables``."""
        sheet = load_workbook(WORKBOOK, read_only=True, data_only=True)['Tax_Tables']
        for year, cells in BASE_YEAR_LABELS.items():
            for cell in cells:
                with self.subTest(cell=cell):
                    self.assertIn(str(year), str(sheet[cell].value))
                    self.assertFalse({str(other) for other in BASE_YEAR_LABELS if other != year}
                                     & set(re.findall(r'20\d\d', str(sheet[cell].value))))

    def test_each_branch(self) -> None:
        """Federal amounts: 2027 with published tables from 2027, else 2026; California: 2026 or 2025; else None."""
        texas_tables = NativeAnnualModel(saved_ledger.live(WORKBOOK)).tables
        unpublished = replace(texas_tables, _cells={**texas_tables._cells, 'B219': 0})
        california = recorded('ca-single')[1].tables
        first = california.state_policy.published_income_year
        self.assertIsNotNone(first)
        for name in FEDERAL_BASE_YEAR_FIELDS:
            self.assertEqual((texas_tables.base_year(name, 2026), texas_tables.base_year(name, 2027),
                              unpublished.base_year(name, 2030)), (2026, 2027, 2026))
        for name in CALIFORNIA_BASE_YEAR_FIELDS:
            self.assertIsNone(texas_tables.base_year(name, 2030))
            self.assertEqual((california.base_year(name, first - 1), california.base_year(name, first)), (2025, 2026))
        self.assertEqual(set(BASE_YEAR_FIELDS), set(FEDERAL_BASE_YEAR_FIELDS) | set(CALIFORNIA_BASE_YEAR_FIELDS))
        with self.assertRaises(ValueError):
            texas_tables.base_year('wage_growth', 2030)


class ReviewSeamTests(unittest.TestCase):
    """B19, Python side: the forced review reaches ``annual`` as a review year and the view shows its row."""

    def test_forced_review_is_written(self) -> None:
        """The seam stops the run at its year with the years before it; the row shows its rule, piece, pass and code."""
        model = NativeAnnualModel(saved_ledger.live(WORKBOOK))
        year = model.periods[4].sheet.year
        with review_seam.forced_review(model, year, 'StepBudget', 7, False, 7):
            with self.assertRaises(annual.YearNeedsReview) as caught:
                model.run(model.baseline_returns, audit=True)
        review = caught.exception
        self.assertEqual((review.year, review.rule, review.piece, review.convert, review.detail, len(review.written)),
                         (year, 'StepBudget', 7, False, 'local quote budget', 4))
        view = ledger_view.written_view(model, review.written, review)
        column = {name.split('.', 1)[1]: item.column for name, item in ledger.BY_NAME.items()
                  if item.sheet == 'Funding_Detail'}
        self.assertEqual([view.values['Funding_Detail', view.review, column[name]]
                          for name in ('year', 'status', 'review_rule', 'review_piece', 'conversion_pass',
                                       'review_detail')],
                         [float(year), 'Needs review', 'StepBudget', 7.0, 0.0, 'local quote budget'])
        self.assertEqual(model.run(model.baseline_returns, audit=True).years[0].audit,
                         review.written[0].audit)

    def test_seam_refuses_uncoded_values_and_is_absent_from_tools(self) -> None:
        """The seam takes only coded rules and details, and no module under ``tools/`` refers to it."""
        model = NativeAnnualModel(saved_ledger.live(WORKBOOK))
        year = model.periods[0].sheet.year
        for rule, detail in (('ConstantTax', 1), ('NoProgress', 0), ('NoProgress', 10)):
            with self.assertRaises(ValueError), review_seam.forced_review(model, year, rule, 1, False, detail):
                pass
        found = [str(path.relative_to(ROOT)) for path in (ROOT / 'tools').rglob('*')
                 if path.suffix in ('.py', '.bas', '.sh') and ('review_seam' in path.read_text(encoding='utf-8')
                                                               or 'forced_review' in path.read_text(encoding='utf-8'))]
        self.assertEqual(found, [])


def policy_columns() -> dict[str, str]:
    """Return the Year_Policy column of each policy name."""
    return {name.split('.', 1)[1]: item.column for name, item in ledger.BY_NAME.items() if item.sheet == 'Year_Policy'}


def policy_mismatches(model: Any, years: Any, values: Mapping[tuple[str, int, str], Any]) -> list[str]:
    """Name each Year_Policy cell whose hex differs from the fixtures' export of its year's ``YearTax`` (B10)."""
    column = policy_columns()
    found: list[str] = []
    for position, _ in enumerate(years):
        row = ledger.FIRST_ROW + position
        tax = model.periods[position].year_tax
        expected = dict(zip(policy_view.FEDERAL_FIELDS, engine_fixture.federal_values(tax)))
        state = dict(zip(parity_fields.STATE_POLICY_FIELDS, engine_policy_fixture.state_values(tax)[0]))
        kind = int(state.pop('state_kind'))
        if values['Year_Policy', row, column['state_kind']] != ledger_view.code_text('year_policy.state_kind', kind):
            found.append(f'state_kind row {row}')
        expected.update(state)
        found += [f'{name} row {row}' for name, value in expected.items()
                  if values['Year_Policy', row, column[name]].hex() != value.hex()]
    return found


def _edge(unit: str, saved: float) -> float:
    """Return the largest value above ``saved`` that ``agrees`` still accepts for ``unit``."""
    step = annual.SHORTFALL if unit in DOLLAR_UNITS else saved * RELATIVE
    low, high = saved, saved + 2 * step
    while math.nextafter(low, math.inf) < high:
        middle = (low + high) / 2
        if middle in (low, high):
            middle = math.nextafter(low, math.inf)
        if agrees(unit, saved, middle)[0]:
            low = middle
        else:
            high = middle
    return low


def draw_gap(taxable: float, traditional: float, roth: float, selected: float) -> float:
    """Return ``|V + W + Y - selected|`` in units in the last place of the largest of the four (at least 1)."""
    largest = max(abs(taxable), abs(traditional), abs(roth), abs(selected), 1.0)
    return abs(taxable + traditional + roth - selected) / math.ulp(largest)


def _ulps(value: float, count: int) -> float:
    """Return ``value`` moved up by ``count`` units in the last place."""
    for _ in range(count):
        value = math.nextafter(value, math.inf)
    return value


def _stub_plan(law: Mapping[str, float], inputs: Mapping[int, Any]) -> Any:
    """Return a stand-in for the view's plan: ``Tax_Tables`` cells and ``Inputs`` rows, the rest 0."""
    plan = ledger_view._Plan.__new__(ledger_view._Plan)
    plan.inputs, plan.law = dict(inputs), dict(law)
    return plan


def _replaced(result: Any, audit: Mapping[str, Mapping[str, Any]]) -> Any:
    """Return a year result with another audit mapping (a test-only mutant)."""
    return replace(result, audit=audit)


if __name__ == '__main__':
    unittest.main()

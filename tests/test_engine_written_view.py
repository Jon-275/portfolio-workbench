"""End-state 4 of unit K-6 (design r3/design-k6.md): the written view in Python against the v1.7.0 formulas.

``ledger_view.written_view`` gives every cell the engine writes for a base plan. Its new
fields (those ``annual``'s ``audit`` does not hold) are held here to the v1.7.0 workbook's
own formula cells, by each field's registry unit:

- ``usd_nominal`` and ``usd_real`` within $0.01 (reconcile's ``SHORTFALL``);
- ``rate`` and ``index`` within a relative 1e-12 of the larger magnitude, the worst ratio printed;
- ``age``, ``year``, ``count`` and ``flag`` exactly;
- ``text`` by text equality.

The oracle is ``annual.reconcile``'s rule as built: the run under the workbook's own request
rule (``tools/risk_engine/workbook_cent_requests.py``, through all of K-6), compared over the
years before the first yielding sale. Where the oracle cannot reach a field, the field and the
plan are counted and named, never dropped:

- the Texas Example (``workbook/retirement-model.xlsm``) holds a saved value for every field,
  ``Checks`` included (read here from its own sheet, a test-side reader);
- the 52 recorded plans (the Texas Example among them) hold the saved values of their fact columns only
  (``tests/golden/python_v170``); every other new field of those plans is counted as not compared;
- ``cash_flow.draw_search_width`` has no source in the engine (``ledger_view.NOT_SOURCED``);
- the implied portfolio return (``projection.implied_portfolio_return``) in the first plan year is blank by M2 (design B12), where v1.7.0 wrote a return.

N1 is held here by the audit keys, which must stay the 96 audited fields of
``parity_fields.FIELDS``, and by ``YearResult.ledger`` holding the new values apart; the
``price_routes`` digests, the ``precision_moves`` records and the reconcile receipts keep their own
pins in their own modules.
"""

from __future__ import annotations

import math
import re
import unittest
from collections import Counter, defaultdict
from collections.abc import Mapping
from dataclasses import fields as dataclass_fields, replace
from functools import cache
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

import engine_fixture
import engine_funding_export
import engine_policy_fixture
import parity_fields
import python_baseline
import python_baseline_model
import review_seam
from risk_engine import annual, ledger, ledger_view, policy_view, workbook_cent_requests
from risk_engine.funding import LEGAL_KINDS
from risk_engine.funding_direct import Counters, WalkNeedsReview
from risk_engine.native_annual import NativeAnnualModel
from risk_engine.scenario import load_state_runtime_scenario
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
    'ledger.funding', 'walk', 'review', 'YearResult', 'YearTax', 'TaxTables.base_year', 'formula', 'not sourced'})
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
    """Return the release ledgers' fields that ``annual``'s ``audit`` does not hold in every plan."""
    return tuple(item for sheet in RELEASE_SHEETS for item in ledger.COLUMNS[sheet]
                 if ledger_view.field_source(item.name) != 'audit')


@cache
def texas() -> tuple[Any, Any, int, dict[tuple[str, int, str], Any]]:
    """Run the Texas Example under the workbook's own request rule; return its model, view, prefix and saved cells."""
    model = NativeAnnualModel(load_state_runtime_scenario(WORKBOOK))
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
    model = python_baseline_model.model(record)
    years = tuple(model.run(model.baseline_returns, audit=True).years)
    return record, model, years, ledger_view.written_view(model, years)


def views() -> list[tuple[str, Any, tuple[Any, ...], Any]]:
    """Return each recorded plan's name, model, walk years and written view (the Texas Example among them)."""
    return [(household.name, *recorded(household.name)[1:]) for household in python_baseline.households()]


class FieldSourceTests(unittest.TestCase):
    """The field-source table: each registered field has exactly one source, of a known kind."""

    def test_every_field_has_one_known_source(self) -> None:
        """Every one of the 414 registered fields names one source kind; the not-sourced ones are named."""
        sources = {name: ledger_view.field_source(name) for name in ledger.BY_NAME}
        self.assertEqual(len(sources), 414)
        unknown = {name: kind for name, kind in sources.items() if kind not in SOURCE_KINDS}
        self.assertEqual(unknown, {})
        self.assertEqual({name for name, kind in sources.items() if kind == 'not sourced'},
                         {'cash_flow.draw_search_width'})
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

    def test_legal_kinds_are_the_code_table(self) -> None:
        """The funding record's legal kinds are the registry's code table, in order."""
        self.assertEqual(LEGAL_KINDS, tuple(ledger.CODES['funding_detail.legal_kind']))

    def test_every_unit_has_a_rule(self) -> None:
        """A registry unit with no comparison rule cannot pass unchecked."""
        self.assertLessEqual({item.unit for item in ledger.BY_NAME.values()}, UNIT_RULES)
        with self.assertRaises(AssertionError):
            agrees('furlongs', 1, 1)


class LedgerFieldsTests(unittest.TestCase):
    """``parity_fields.LEDGER_FIELDS``: the registry's 414 fields in its order, and their pinned digest."""

    DIGEST = '9eb45ba4e93396569e332b9abc5cf6f98208937563c3496b1378bc59b043f1ca'

    def test_ledger_fields_follow_the_registry(self) -> None:
        """The list is every registered field as ``sheet!column``, sheet by sheet in the registry's order."""
        import ledger_fields
        self.assertEqual(tuple(ledger.COLUMNS), ledger_fields.SHEETS)
        self.assertEqual(parity_fields.LEDGER_FIELDS,
                         tuple(f'{item.sheet}!{item.column}' for item in ledger.BY_NAME.values()))
        self.assertEqual(len(parity_fields.LEDGER_FIELDS), 414)
        self.assertEqual(len(set(parity_fields.LEDGER_FIELDS)), 414)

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
        print(f'\nTexas Example: {len(new_fields())} new fields, {sum(compared.values())} cells compared by unit '
              f'{dict(sorted(compared.items()))}, all within; {prefix} of {view.rows} years compared, '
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
        model = NativeAnnualModel(load_state_runtime_scenario(WORKBOOK))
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


class FundingDetailTests(unittest.TestCase):
    """B11 and B12 on Python's own view, over the 52 recorded plans and the Texas Example."""

    def test_funding_detail_follows_the_record(self) -> None:
        """Flags follow the legal kind, passes the walk, Short the year; the reason only on a sub-cent Unfunded year."""
        plans = [(model, years, view) for _, model, years, view in views()]
        column = {name.split('.', 1)[1]: item.column for name, item in ledger.BY_NAME.items()
                  if item.sheet == 'Funding_Detail'}
        blanks = kinds = reasons = 0
        for _, years, view in plans:
            for position, result in enumerate(years):
                row = ledger.FIRST_ROW + position

                def cell(name: str, row: int = row) -> Any:
                    """Return a Funding_Detail cell of this year."""
                    return view.values['Funding_Detail', row, column[name]]

                kind = cell('legal_kind')
                self.assertIn(kind, LEGAL_KINDS)
                kinds += 1
                self.assertEqual(cell('only_draw_is_m'), float(kind == 'mandatory'))
                self.assertEqual(cell('edge_cent'), float(kind == 'edge_cent'))
                self.assertEqual(cell('exhaustion_point'), float(kind == 'exhaustion'))
                self.assertEqual(cell('passes'), float(len(result.walk)))
                self.assertEqual(cell('short'), float(result.short))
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
            for position in range(len(years)):
                if view.values['Projection', ledger.FIRST_ROW + 1 + position, 'BP'] is None:
                    blanks += 1
        print(f'\nFunding_Detail: {kinds} years over {len(plans)} plans; reasons shown {reasons}; '
              f'M2 blanks of the implied portfolio return {blanks}')
        self.assertGreaterEqual(blanks, len(plans))

    def test_year_policy_is_what_the_quote_read(self) -> None:
        """B10: each Year_Policy row equals the fixtures' export of the year's own ``YearTax`` by hex."""
        column = {name.split('.', 1)[1]: item.column for name, item in ledger.BY_NAME.items()
                  if item.sheet == 'Year_Policy'}
        rows = 0
        base_years: Counter[Any] = Counter()
        for _, model, years, view in views():
            for position, result in enumerate(years):
                row = ledger.FIRST_ROW + position
                tax = model.periods[position].year_tax
                federal = engine_fixture.federal_values(tax)
                self.assertEqual([view.values['Year_Policy', row, column[name]].hex()
                                  for name in policy_view.FEDERAL_FIELDS], [value.hex() for value in federal])
                state = dict(zip(parity_fields.STATE_POLICY_FIELDS, engine_policy_fixture.state_values(tax)[0]))
                kind = int(state.pop('state_kind'))
                self.assertEqual(view.values['Year_Policy', row, column['state_kind']],
                                 ledger.CODES['year_policy.state_kind'][kind])
                self.assertEqual({name: view.values['Year_Policy', row, column[name]].hex() for name in state},
                                 {name: value.hex() for name, value in state.items()})
                self.assertEqual(view.values['Year_Policy', row, 'A'], float(result.year))
                for name in BASE_YEAR_FIELDS:
                    base_years[name, view.values['Year_Policy', row, column[f'{name}_base_year']]] += 1
                rows += 1
        self.assertEqual(rows, 2169)
        print(f'\nYear_Policy: {rows} rows equal the fixtures by hex; base years {dict(sorted(base_years.items(), key=str))}')

    def test_review_row(self) -> None:
        """A review year's row shows rule, piece, pass and the detail's code text; its counters are blank."""
        model = NativeAnnualModel(load_state_runtime_scenario(WORKBOOK))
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
        model = NativeAnnualModel(load_state_runtime_scenario(WORKBOOK))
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
        texas_tables = NativeAnnualModel(load_state_runtime_scenario(WORKBOOK)).tables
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
        model = NativeAnnualModel(load_state_runtime_scenario(WORKBOOK))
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
        model = NativeAnnualModel(load_state_runtime_scenario(WORKBOOK))
        year = model.periods[0].sheet.year
        for rule, detail in (('ConstantTax', 1), ('NoProgress', 0), ('NoProgress', 10)):
            with self.assertRaises(ValueError), review_seam.forced_review(model, year, rule, 1, False, detail):
                pass
        found = [str(path.relative_to(ROOT)) for path in (ROOT / 'tools').rglob('*')
                 if path.suffix in ('.py', '.bas', '.sh') and ('review_seam' in path.read_text(encoding='utf-8')
                                                               or 'forced_review' in path.read_text(encoding='utf-8'))]
        self.assertEqual(found, [])


def _replaced(result: Any, audit: Mapping[str, Mapping[str, Any]]) -> Any:
    """Return a year result with another audit mapping (a test-only mutant)."""
    return replace(result, audit=audit)


if __name__ == '__main__':
    unittest.main()

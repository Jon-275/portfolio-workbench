"""Compare the pre-cell values of the VBA report to the independent Python ledger."""

from __future__ import annotations

from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any
import unittest

import native_bootstrap
import native_funding_paths
import engine_fixture as fixture
import engine_parity as parity
import engine_year_opening as opening
from cell_numbers import SubnormalValue, is_subnormal
from parity_fields import LEDGER_FIELDS, fields_digest
from risk_engine import ledger, ledger_view
from risk_engine.annual import AnnualModel
from risk_engine.fact_fields import CODES
from risk_engine.facts import plan_facts

FIELDS = tuple(item for group in ledger.COLUMNS.values() for item in group)
NAMES = tuple(item.name for item in FIELDS)
AUDIT = tuple(label for label, _, _ in native_funding_paths.FIELDS) + ('short', 'real_shortfall')
STATUS = {'Opening balances': 3, 'Funded': 1, 'Unfunded': 2}
CHECK = {'OK': 1, 'Review': 2}
COVER = {**CODES['coverage'], 'Opening balances': 9}
HEALTH = {label: number for number, label in enumerate((
    'OK', 'Legacy budget', 'Missing ACA quote', 'Missing IRMAA MAGI',
    'Missing Medicare cost', 'Confirm HSA ownership', 'Opening balances'), 1)}
LABELS = {
    ('Projection', 'E'): CODES['phase'], ('Projection', 'F'): CODES['filing_status'],
    ('Projection', 'CH'): CODES['household'], ('Healthcare', 'Z'): CODES['filing_status'],
    ('Healthcare', 'D'): COVER, ('Healthcare', 'E'): COVER, ('Healthcare', 'T'): HEALTH,
    ('Cash_Flow', 'L'): STATUS, ('Cash_Flow', 'AM'): CHECK, ('Checks', 'I'): STATUS, ('Checks', 'J'): CHECK,
}


def expected(name: str, inputs: Any, tapes: tuple[Any, ...]) -> dict[fixture.Key, float]:
    """Index path, kind, workbook row and field. Any emitted value at a blank position is unexpected."""
    model = AnnualModel.from_facts(inputs, plan_facts(inputs),
                                   confirmed_payroll=fixture.confirmed_payroll(name, inputs))
    rows = {}
    for trial, rates in enumerate(tapes, 1):
        result = model.run(model.baseline_returns if rates is None else rates, audit=True)
        values = ledger_view.kernel_values(model, result.years)
        for j, field in enumerate(FIELDS, 1):
            for r in range(ledger_view.FIRST_ROW, ledger_view.LAST_ROW + 1):
                value = values[field.sheet, r, field.column]
                if value is None:
                    continue
                kind = 1
                if isinstance(value, str):
                    kind = 2
                    if field.name in ledger.CODES:
                        value = ledger.CODES[field.name].index(value) + ledger.CODE_BASES[field.name]
                    else:
                        value = LABELS[field.sheet, field.column][value]
                rows[trial, kind, r, j] = float(value)
    return rows


def path_rows(name: str, plan: Any, tapes: tuple[Any, ...], sample: int) -> dict[fixture.Key, float]:
    """Reprice the selected path independently and extract each year from the native funding layout."""
    rows = {}
    for h, tape in enumerate(tapes, 1):
        price = fixture.price_path(name, plan) if h == sample else None
        model = AnnualModel.from_facts(plan, plan_facts(plan, price))
        result = model.run(model.baseline_returns if tape is None else tape, audit=True)
        native = native_bootstrap._funding_row(h, model, result, 'comparison')
        for k, year in enumerate(result.years, 1):
            start = 3 + k * native_funding_paths.FIELD_COUNT
            amounts = (*native[start:start + native_funding_paths.FIELD_COUNT], year.short, year.real_shortfall)
            for j, value in enumerate(amounts, 1):
                rows[h, 0, k, j] = float(value)
    return rows


class ReportContract(unittest.TestCase):
    """Verify the pre-display rows, including absent and numeric zero positions."""

    def test_subnormal_is_available_to_kernel_only(self) -> None:
        """An exact comparison cannot authorize Excel to store a subnormal balance."""
        inputs = opening.opening_households()[opening.SIGNED_ZERO]
        model = AnnualModel.from_facts(inputs, plan_facts(inputs))
        years = model.run(model.baseline_returns, audit=True).years
        values = ledger_view.kernel_values(model, years)
        basis = ledger.BY_NAME['projection.taxable_cost_basis']
        self.assertEqual(values[basis.sheet, ledger.FIRST_ROW, basis.column], 5e-324)
        with self.assertRaisesRegex(SubnormalValue, f'{basis.sheet}!{basis.column}{ledger.FIRST_ROW}'):
            ledger_view.written_view(model, years)

    def test_audit_prices_are_path_specific(self) -> None:
        """A rate-only shock cannot detect reuse of the base price path. Use distinct inflation too."""
        name = 'texas-example'
        plan = opening.opening_households()[name]
        n = int(plan.values[53] - plan.values[8])
        tape = ((.125, -.25, .5, -.5), (-.5, .125, -.25, .5), *((0.,) * 4,) * (n - 2))
        rows = path_rows(name, plan, (None, tape, tape, None), 3)
        self.assertEqual(len(rows), n * 4 * 40)
        self.assertEqual(rows[1, 0, 1, 3], rows[2, 0, 1, 3])
        self.assertNotEqual(rows[2, 0, 1, 3], rows[3, 0, 1, 3])
        self.assertNotEqual(rows[1, 0, 1, 24], rows[2, 0, 1, 24])
        self.assertEqual(rows[1, 0, 1, 24], rows[4, 0, 1, 24])
        source = parity.loader_sources()['EngineLedger']
        audit = source.split('Public Sub EngineLedger_AuditPath(', 1)[1].split('End Sub', 1)[0]
        for forbidden in ('EngineKernel_', 'EngineYear_', 'EnginePlan_', 'EngineFacts_', 'EngineFunding_'):
            self.assertNotIn(forbidden, audit)
        self.assertIn('PostedAmounts ', audit)

    def test_numeric_and_code_keys(self) -> None:
        """Only 222 opening values. Opening search width is zero, later width is absent."""
        name = 'tx-single'
        rows = expected(name, opening.opening_households()[name], (None,))
        self.assertEqual(len(FIELDS), 414)
        self.assertEqual(sum(r == 5 and j <= 222 for _, _, r, j in rows), 222)
        self.assertEqual(rows[1, 1, 5, 112], 0.)
        self.assertNotIn((1, 1, 6, 112), rows)
        self.assertEqual(rows[1, 2, 5, 298], 0.)
        self.assertEqual(rows[1, 2, 5, 5], 1.)
        self.assertNotIn((1, 1, 6, 68), rows)
        self.assertIn('EngineLedger_Base', parity.loader_sources()['EngineLedger'])


class WrittenInCalc(unittest.TestCase):
    """Send only the plan and tape. Compare the entire returned key set before inspecting bits."""

    @classmethod
    def setUpClass(cls) -> None:
        """Use a disposable host profile."""
        scratch = TemporaryDirectory(prefix='written-rows-')
        cls.addClassCleanup(scratch.cleanup)
        cls.profile = Path(scratch.name).resolve() / 'profile'
        cls.folder = Path(scratch.name).resolve() / 'fixture'
        verdict, reason = parity.settle(parity.create_profile(cls.profile), required=parity.calc_required())
        if verdict == 'skip':
            raise unittest.SkipTest(reason)
        if verdict != 'run':
            raise AssertionError(reason)
        parity.install_profile(cls.profile, parity.loader_sources())

    def compare(self, name: str, plan: Any, tapes: tuple[Any, ...]) -> None:
        """Exercise the written ledger without sending expected cells to the host."""
        base = opening.run_household(name, plan)
        opening.write_supplied(self.folder, base, tapes)
        fixture.write_manifest(self.folder, fixture.Manifest(
            'ledger', fields_digest(LEDGER_FIELDS), {'households': 1, 'years': len(base.opened)}))
        wanted = expected(name, plan, tapes)
        result = parity.run_macro(self.profile, 'Standard.ParityFunding.ParityFunding_Run',
                                  {parity.FOLDER_VARIABLE: str(self.folder)}, done=self.folder / 'done.txt',
                                  started=self.folder / 'started.txt', limit=2700)
        self.assertEqual(result.status, 'done', result)
        actual, repeats = fixture.read_ledger(self.folder / 'actual_ledger.txt', NAMES)
        self.assertFalse(repeats)
        self.assertEqual(len(wanted.keys() ^ actual.keys()), 0,
                         sorted(wanted.keys() ^ actual.keys())[:10])
        report = parity.compare_values(wanted, actual, NAMES, subnormal_allowed=name == opening.SIGNED_ZERO)
        tiny = [(key, NAMES[key[3] - 1], x.hex()) for key, x in actual.items() if is_subnormal(x)]
        if tiny:
            self.assertEqual(name, opening.SIGNED_ZERO)
            print(f'{name}: {len(tiny)} subnormal fields {tiny}')
        if not report.exact:
            differences = [(key, NAMES[key[3] - 1], amount.hex(), actual[key].hex())
                           for key, amount in wanted.items() if amount.hex() != actual[key].hex()]
            self.fail(f'{report.summary()} {differences[:10]}')
        print(f'{name}: {report.compared} written values matched.', flush=True)

    def test_audit_path_inputs(self) -> None:
        """Use baseline, supplied, supplied with varying inflation and baseline in the same process."""
        plans = opening.opening_households()
        for name in ('texas-example', 'x-tx-single-retry', 'x-or-joint-retry'):
            with self.subTest(name=name):
                plan = plans[name]
                base = opening.run_household(name, plan)
                n = len(base.opened)
                tape = ((.125, -.25, .5, -.5), (-.5, .125, -.25, .5), *((0.,) * 4,) * (n - 2))
                tapes = (None, tape, tape, None)
                opening.write_supplied(self.folder, base, tapes)
                fixture.write_manifest(self.folder, fixture.Manifest(
                    'path-audit', fields_digest(AUDIT), {'households': 1, 'years': n}))
                (self.folder / 'sample.txt').write_text('3\n', encoding='ascii')
                target = self.folder / 'path_audit.txt'
                target.unlink(missing_ok=True)
                result = parity.run_macro(self.profile, 'Standard.ParityFunding.ParityFunding_Run',
                                          {parity.FOLDER_VARIABLE: str(self.folder)}, done=self.folder / 'done.txt',
                                          started=self.folder / 'started.txt', limit=2700)
                self.assertEqual(result.status, 'done', result)
                expected_rows = path_rows(name, plan, tapes, 3)
                actual, repeats = fixture.read_ledger(target, AUDIT)
                self.assertFalse(repeats)
                report = parity.compare_values(expected_rows, actual, AUDIT)
                self.assertTrue(report.exact, report.summary() + str(report.first))
                self.assertEqual(report.compared, n * 4 * len(AUDIT))
                print(f'{name}: {report.compared} audit values matched.', flush=True)

    def test_registered_rows(self) -> None:
        """Opening, jointly held balances, conversion history, state-specific tax and confirmed payroll."""
        plans = opening.opening_households()
        for name in ('ks-single', 'ca-joint', 'tx-single', 'payroll-fl-joint-fixed', 'x-or-joint-retry',
                     'x-tx-single-aca', 'constructed-signed-zero'):
            with self.subTest(name=name):
                plan = plans[name]
                tapes: tuple[Any, ...] = (None,)
                if name == 'ks-single':
                    plan = fixture.changed_plan(plan, name, {53: plan.values[8]})
                if name == 'x-tx-single-aca':
                    plan = fixture.changed_plan(plan, name, {8: 50, 10: 50, 53: 57})
                    flat = ((0.,) * 4,) * 7
                    tapes = (None, flat, ((.125, -.25, .5, -.5), *flat[1:]), None)
                self.compare(name, plan, tapes)

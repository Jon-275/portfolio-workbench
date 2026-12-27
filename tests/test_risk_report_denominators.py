"""Candidate FI and legacy reference inputs. No workbook host or candidate build required."""
from __future__ import annotations

from math import inf
from pathlib import Path
import re
from tempfile import TemporaryDirectory
from unittest import TestCase

from lxml import etree

import python_baseline_model
from risk_engine import ledger_view, market
from risk_engine.annual import AnnualModel
from risk_engine.facts import plan_facts
from risk_engine.plan_inputs import PlanInputs, ScenarioError
from workbook_formulas import FormulaView, X

VBA = Path(__file__).resolve().parents[1] / 'tools/vba/engine'


def entered(**edits: float) -> PlanInputs:
    """Change only the indicated entries in the recorded ordered Texas example."""
    return python_baseline_model.entered({'Plan Inputs': edits})


def view(plan: PlanInputs) -> ledger_view.View:
    """Post a real base case before preparing any display values."""
    model = AnnualModel.from_facts(plan, plan_facts(plan))
    return ledger_view.written_view(model, model.run(model.baseline_returns, audit=True).years)


class Divisors(TestCase):
    def test_required_only_for_selected_and_used_rows(self) -> None:
        """The first projection year can be retirement even for an already retired person."""
        for edits in ({'D15': 35}, {'D15': 36}, {}):
            with self.assertRaisesRegex(ScenarioError, 'B41'):
                entered(D44=0, **edits)
        for edits in ({'D15': 60}, {'D15': 36, 'D14': 35}, {'D15': 36, 'D14': 36}, {}):
            with self.assertRaisesRegex(ScenarioError, 'B62'):
                entered(D102=0, **edits)
        with self.assertRaisesRegex(ScenarioError, 'B62'):
            entered(D102=-1, D15=36)
        for age in (35, 36, 59):
            result = view(entered(D15=age, D102=0, E44=0, F102=0))
            self.assertEqual(result.values['Projection', 5, 'BK'], 1350000.)
            if age > 35:
                self.assertEqual(result.values['Projection', 5 + age - 35, 'BM'], 0.)

    def test_a_longer_market_stress_does_not_require_the_legacy_display(self) -> None:
        """The policy is for the selected base report, never a separate risk path."""
        plan = entered(D15=59, D102=0)
        specs = market.path_specs(plan, plan_facts(plan).assumptions, pairs=1)
        spec = next(s for s in specs if s.code == 2205)
        self.assertEqual(market.run_path(plan, spec, None).years[-1].age, 105)

    def test_reject_only_unrepresentable_values_and_recover(self) -> None:
        """Check tiny normal inputs, zero after indexing, and the exact annual cells."""
        for edits, where in (({'D44': 1e-304}, 'BK5'), ({'D102': 1e-304}, 'BM30'),
                             ({'D102': 1e-300, 'D41': -.9}, 'BM30')):
            with self.subTest(edits=edits), self.assertRaisesRegex(ValueError, 'Projection!' + where):
                view(entered(**edits))
        values = view(entered(D44=1e-300, D102=1e-300)).values
        self.assertEqual(values['Projection', 5, 'BK'], 54000 / 1e-300)
        self.assertEqual(values['Projection', 30, 'BM'],
                         values['Projection', 30, 'BL'] / (1e-300 * values['Projection', 30, 'G']) * 4)

    def test_selected_sheet_reader_checks_both_input_paths(self) -> None:
        """Both the direct cell reader and readiness failure must name a bad denominator."""
        from pyopenvba.exceptions import VBARuntimeError
        from pyopenvba.interpreter import Interpreter

        reader = (VBA / 'EngineSheetRead.bas').read_text('ascii')
        start = reader.index('Private Sub CheckReportDivisors(')
        helper = reader[start:reader.index('End Sub', start) + len('End Sub')]
        refuse = reader[reader.index('Private Sub Refuse('):reader.index('End Sub') + len('End Sub')]
        vm = Interpreter()
        vm.add_module((VBA / 'EngineTypes.bas').read_text('ascii'), name='EngineTypes')
        vm.add_module('Option Explicit\n' + refuse + '\n' + helper, name='EngineSheetRead')
        vm.initialise()
        for rate, amount, end, name in ((0., 1., 35., 'B41'), (.04, 0., 60., 'B62'), (.04, -1., 59., 'B62')):
            with self.assertRaisesRegex(VBARuntimeError, name):
                vm.run('CheckReportDivisors', [rate, amount, 35., 60., end])
        vm.run('CheckReportDivisors', [.04, 0., 35., 60., 59.])
        self.assertIn('CheckReportDivisors held(41, 1), held(62, 1), held(8, 1), held(10, 1), held(53, 1)', reader)
        self.assertIn('If ready = 0 Then', reader)
        self.assertIn('Range("B71").Value2', reader)
        # Other invalid plans already have a named refusal contract, independent of B71 text.
        import engine_denominators as rules
        self.assertIn(f'Case "{rules._RATE}", _', reader)
        self.assertIn(f'"{rules._REFERENCE}"', reader)
        # Two checks say it in their own words: the past returns, and the inputs no rule uses yet.
        self.assertEqual(reader.count('Then Refuse ready'), 2)
        self.assertIn('Range("B142").Value2', reader)
        self.assertIn('Range("B154").Value2\n        If VarType(ready) = vbString Then\n'
                      '            If ready <> "OK" Then Refuse ready\n', reader)

    def test_ledger_numerical_guards_in_both_engines(self) -> None:
        """Exercise actual VBA arithmetic in process with no Excel or Calc application."""
        from pyopenvba.exceptions import VBARuntimeError
        from pyopenvba.interpreter import Interpreter

        vm = Interpreter()
        for module in ('EngineMath', 'EngineTypes', 'EngineLedger'):
            vm.add_module((VBA / f'{module}.bas').read_text('ascii'), name=module)
        vm.initialise()
        for legacy in (False, True):
            column = 'BM' if legacy else 'BK'
            message = ('income as a share of the poverty line. Check Legacy Marketplace income reference' if legacy else
                       'the savings target. Check Safe withdrawal rate')
            extra = ((1., 1.e-300, 1.e-30), (1.e308, 1., 1.)) if legacy else ((1.e308, 1., 4.),)
            for amount, basis, index in ((1., 0., 1.), (1., -1., 1.), (1., 1., 0.), (1., inf, 1.),
                                         (1.e5, 1.e-307, 1.), (1., 1., inf), *extra):
                args = (amount, basis, index, legacy)
                with self.subTest(args=args), self.assertRaisesRegex(ValueError, column):
                    ledger_view._report_ratio(*args, row=6)
                with self.subTest(args=args), \
                        self.assertRaisesRegex(VBARuntimeError, re.escape(f'{message} and Inflation (CPI) in Plan Inputs.')):
                    vm.run('ReportRatio', list(args), module='EngineLedger')
            for args in ((1., 3., .7, legacy), (-0., 1.e-300, 1., legacy), (54000., 1.e-300, 1., legacy)):
                amount, basis, index, _ = args
                expected = amount / (basis * index) * 4 if legacy else amount * index / basis
                self.assertEqual(ledger_view._report_ratio(*args, row=6).hex(), expected.hex())
                self.assertEqual(vm.run('ReportRatio', list(args), module='EngineLedger').hex(), expected.hex())

    def test_candidate_formula_and_per_scenario_validation(self) -> None:
        """Apply exactly the isolated transform to real worksheet XML in memory: release formulas, current entries."""
        import engine_candidate_workbook
        import engine_denominators as rules
        from engine_candidate import gate
        from input_order import ROWS

        with FormulaView(python_baseline_model.baseline.published_workbook()) as book:
            for sheet, address in (('Inputs', 'B71'), ('Planning Metrics', 'B8')):
                root = etree.fromstring(book.archive.read(book.parts[sheet]))
                original = book.cell(sheet, address).formula
                rules.apply(root, sheet)
                node = root.find(f'.//{X}c[@r="{address}"]')
                changed = node.findtext(X + 'f')
                self.assertIsNone(node.find(X + 'v'))
                self.assertLessEqual(len(changed), 8192)
                if address == 'B71':
                    self.assertIn('B41<=0', changed)
                    self.assertIn('B53>=MAX(B10,B8+1)', changed)
                    self.assertIn('B62<=0', changed)
                    self.assertEqual(changed.count('B142'), original.count('B142'))
                else:
                    self.assertEqual(changed, gate(f'IF(Inputs!$B$41>0,{original},"")'))
                    self.assertEqual(rules.formula(sheet, address, gate(original)), changed)
                with self.assertRaises(ValueError):
                    rules.formula(sheet, address, '1')
        # The entry checks follow the visible rows of a new build, so they are applied to its draft.
        birth, retirement, last, rate, reference = (ROWS[row] for row in (8, 10, 53, 41, 62))
        with TemporaryDirectory() as folder, FormulaView(engine_candidate_workbook.author(Path(folder))) as book:
            root = etree.fromstring(book.archive.read(book.parts['Plan Inputs']))
            before = {node.get('sqref'): etree.tostring(node) for node in root.iter(X + 'dataValidation')}
            rules.apply(root, 'Plan Inputs')
            checks = {node.get('sqref'): node for node in root.iter(X + 'dataValidation')}
            changed = {a for a in before if etree.tostring(checks[a]) != before[a]}
            self.assertEqual(changed, {f'{c}{r}' for c in 'DEF' for r in (rate, reference)})
            for column in 'DEF':
                self.assertEqual(checks[f'{column}{rate}'].get('operator'), 'greaterThan')
                custom = checks[f'{column}{reference}']
                self.assertEqual(custom.get('type'), 'custom')
                self.assertIsNone(custom.get('operator'))
                self.assertEqual(custom.findtext(X + 'formula1'),
                                 f'AND(ISNUMBER({column}{reference}),{column}{reference}>=0,OR({column}{reference}>0,'
                                 f'{column}{last}<MAX({column}{retirement},$B$8-{column}{birth}+1)))')
            with self.assertRaises(ValueError):
                rules.apply(root, 'Plan Inputs')

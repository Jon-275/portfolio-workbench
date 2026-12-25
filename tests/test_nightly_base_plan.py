"""Offline controls for the K6 nightly sheet route.

A green shard needs all thirteen households, every live cell, and both saves. Changed
reader values keep their identity even when Python considers their values equal.
"""

from __future__ import annotations

from dataclasses import asdict
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

import base_population as base
import nightly_base_plan as adapter
import nightly_parity as nightly


class BaseNightly(unittest.TestCase):
    """Exercise receipt generation without starting Calc or building a workbook."""

    def setUp(self) -> None:
        """Use a disposable candidate stand-in and refuse any unmocked host call."""
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)
        self.book = self.root / 'source.xlsm'
        self.book.write_bytes(b'candidate')
        self.candidate = self.enterContext(patch.object(base.candidate, 'candidate', return_value=self.book))
        self.enterContext(patch.object(base.candidate, 'tree_hash', return_value='build-tree'))
        self.enterContext(patch.object(base.engine_quote_fixture, 'tools_tree', return_value='tools-tree'))
        self.write = self.enterContext(patch.object(base, 'write_values'))
        self.verify = self.enterContext(patch.object(base, 'verify_engine_candidate'))
        self.create = self.enterContext(patch.object(base.parity, 'create_profile',
                                                     return_value=base.parity.Outcome('done', 1)))
        self.install = self.enterContext(patch.object(base.calc_binary, 'install'))
        self.host = self.enterContext(patch.object(base.calc, 'run_commands', side_effect=AssertionError('host')))

    def test_require_the_real_route_and_remaining_time(self) -> None:
        """Stop on a missing host or timeout. Neither a partial run nor a retry can pass."""
        for shard, of, limit in ((1, 2, 20.), (2, 1, 20.), (1, 1, 0.), (1, 1, float('nan'))):
            with self.assertRaises(ValueError):
                adapter.run(shard, of, limit)
        self.candidate.assert_not_called()
        self.create.return_value = base.parity.Outcome('missing', 0, 'no host')
        self.assertEqual(adapter.run(1, 1, 10.).state, 'missing-host')
        self.host.assert_not_called()
        self.create.return_value = base.parity.Outcome('done', 1)
        self.host.side_effect = None
        self.host.return_value = base.calc.StateRun(base.parity.Outcome('timeout', 2, 'no done file'), ())
        result = adapter.run(1, 1, 10.)
        self.assertEqual(result.state, 'timeout')
        self.assertIn('no done file', result.detail)
        self.assertEqual(self.host.call_count, 1)
        self.assertLessEqual(self.create.call_args.kwargs['limit'], 10.)
        self.assertLessEqual(self.host.call_args.kwargs['limit'], 10.)
        self.assertEqual(self.write.call_args.args[0], self.book)
        self.verify.assert_called_with(self.write.call_args.args[1])
        self.install.assert_called_once()
        commands = self.host.call_args.args[3]
        self.assertEqual(commands[:4], ['save before.xlsx', 'call CalculatePlan', 'inputs loaded.txt', 'status posted'])
        self.assertEqual(commands[-2:], ['reports Conversion_Detail 5 59 1 22 conversion.txt', 'save after.xlsx'])
        self.assertEqual(len([c for c in commands if c.startswith('reports ')]), 8)

    def test_missing_calculation_or_stale_status_is_not_a_success(self) -> None:
        """A done file alone cannot certify a successful publication."""
        self.host.side_effect = None
        for log in ((), ('call CalculatePlan -> done|ok', 'status posted stale'),
                    ('call CalculatePlan -> failed|no', 'status posted current')):
            self.host.return_value = base.calc.StateRun(base.parity.Outcome('done', 1), log)
            with self.assertRaisesRegex(ValueError, 'texas-example'):
                adapter.run(1, 1, 60.)

    def test_changed_inputs_are_named_and_judged_as_read_changes(self) -> None:
        """Detect signed zero, numeric versus logical and adjacent binary64 values."""
        expected = {'Plan': [[-0.], [True]], 'Law': [[1.0000000000000002, 'same']]}
        file = self.root / 'loaded.txt'
        base.fixture.write_blocks(file, {'Plan': [[0.], [1.]], 'Law': [[1., 'same']]})
        found = nightly.Measured(compared=1, compared_by_field={'one': 1})
        self.assertEqual(adapter._loaded(found, 'ks-single', file, expected), 4)
        self.assertEqual(len(found.changed_on_read), 3)
        for location, text in zip(('Plan!R1C1', 'Plan!R2C1', 'Law!R1C1'), found.changed_on_read, strict=True):
            self.assertIn('ks-single', text)
            self.assertIn(location, text)
            self.assertIn(' -> ', text)
        suite = nightly.Suite('base-plan', 'cp3-k6', '', 'sheet', run=adapter.run)
        self.assertEqual(nightly.suite_state(suite, [dict(asdict(found), shard=1)])[0], 'read-changed')
        for wrong in (dict(reversed(list(expected.items()))), {'Plan': [[-0.]], 'Law': [[1., 'same']]}):
            base.fixture.write_blocks(file, wrong)
            with self.assertRaises(ValueError):
                adapter._loaded(nightly.Measured(), 'ks-single', file, expected)

    def test_checked_cells_come_from_live_files_and_both_saves_are_required(self) -> None:
        """Fake only host output and the saved files. Use the real recorded plan and Python price."""
        name = 'ks-single'
        inputs = base.python_baseline_model.inputs(base.baseline.read(name))
        view, _ = base.price(inputs)
        comparison = base.comparison_for(inputs)
        base.fixture.write_blocks(self.root / 'loaded.txt', base.fixture.base_blocks(inputs))
        for sheet, columns in base.candidate_layout.headers().items():
            tokens = [base.fixture.encode_cell(view.cells[sheet, row, col])
                      for row in range(5, 131) for col, _ in columns]
            (self.root / (sheet + '.txt')).write_text('\n'.join(tokens) + '\n', encoding='ascii')
        detail = self.root / 'conversion.txt'
        tokens = [base.fixture.encode_cell(value) for value in comparison.values()]
        detail.write_text('\n'.join(tokens) + '\n', encoding='ascii')
        self.enterContext(patch.object(base, 'load_plan_inputs', return_value=inputs))
        saved = self.enterContext(patch.object(base, 'check_saved', return_value=100))
        financial = self.enterContext(patch.object(base, 'financial_checks', wraps=base.financial_checks))
        found = nightly.Measured()
        report = adapter._measure(found, self.root, self.book, name, 'call CalculatePlan -> done|ok')
        self.assertEqual((report['loaded'], report['cells'], report['comparison_cells']), (3401, 60228, 1210))
        self.assertEqual((found.compared, found.differing), (61438, 0))
        self.assertEqual(sum(found.compared_by_field.values()), found.compared)
        saved.assert_called_once()
        financial.assert_called_once()
        saved.side_effect = ValueError('protection changed')
        with self.assertRaisesRegex(ValueError, 'protection changed'):
            adapter._measure(nightly.Measured(), self.root, self.book, name, 'call CalculatePlan -> done|ok')
        saved.side_effect = None
        for file in (detail, self.root / 'Projection.txt'):
            lines = file.read_text().splitlines()
            lines[0] = 't wrong'
            if file == detail:
                lines[1] = base.fixture.encode_cell(9_876_543.)
            file.write_text('\n'.join(lines) + '\n', encoding='ascii')
        bad = nightly.Measured()
        adapter._measure(bad, self.root, self.book, name, 'call CalculatePlan -> done|ok')
        self.assertEqual((bad.compared, bad.differing, len(bad.first)), (61438, 3, 3))
        self.assertEqual(bad.by_impact.get(nightly.IMPACTS[3]), 1)
        self.assertEqual(nightly.shard_state(asdict(bad))[0], 'differ')
        detail.write_text('', encoding='ascii')
        with self.assertRaises(ValueError):
            adapter._measure(nightly.Measured(), self.root, self.book, name, 'call CalculatePlan -> done|ok')

    def test_read_changes_survive_a_later_error(self) -> None:
        """Keep the named read discrepancy if the saved workbook also fails validation."""
        self.host.side_effect = None
        self.host.return_value = base.calc.StateRun(base.parity.Outcome('done', 1),
                                                   ('call CalculatePlan -> done|ok', 'status posted current'))

        def failed(found: nightly.Measured, *args: object) -> None:
            """A later error must keep the first failed evidence visible."""
            found.changed_on_read.append('texas-example Rules!R1C1: l 1 -> n')
            raise ValueError('protection changed')

        with patch.object(adapter, '_measure', side_effect=failed):
            result = adapter.run(1, 1, 60.)
        self.assertEqual(result.state, 'error')
        self.assertIn('protection changed', result.detail)
        self.assertEqual(result.counts['changed_on_read'], 1)
        self.assertIn('Rules!R1C1', result.changed_on_read[0])

    def test_the_pins_are_derived_from_checked_cases(self) -> None:
        """Only a full named matrix passes and source drift invalidates the shard."""
        self.host.side_effect = None
        self.host.return_value = base.calc.StateRun(base.parity.Outcome('done', 1),
                                                   ('call CalculatePlan -> done|ok', 'status posted current'))

        def checked(found: nightly.Measured, folder: Path, plan: Path, name: str, message: str) -> dict:
            """Stand in for already exercised comparisons to test aggregation independently."""
            found.compared += 61438
            found.compared_by_field[name] = 61438
            return dict(name=name, years={'ks': 4, 'or': 36}.get(name[:2], 60), cells=60228, loaded=3401,
                        comparison_cells=1210, differing=0, negative_zeros=0, comparison_save_changes=[],
                        types={'b': 60228},
                        by_sheet={s: 126 * len(c) for s, c in base.candidate_layout.headers().items()})

        self.enterContext(patch.object(adapter, '_measure', side_effect=checked))
        result = adapter.run(1, 1, 60.)
        self.assertEqual({key: result.counts[key] for key in adapter.PINS}, adapter.PINS)
        self.assertEqual(result.compared, 798694)
        self.assertEqual(len({call.args[1] for call in self.host.call_args_list}), 13)
        with patch.object(base, 'cases', return_value={'texas-example': {}}), self.assertRaises(ValueError):
            adapter.run(1, 1, 60.)
        with patch.object(base.candidate, 'tree_hash', side_effect=['a', 'b']), self.assertRaises(ValueError):
            adapter.run(1, 1, 60.)

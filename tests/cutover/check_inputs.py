"""Small I16 mutation controls. No live workbook or hosted workflow."""
from __future__ import annotations

from dataclasses import replace
from hashlib import sha256
import json
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
from types import MappingProxyType
from unittest import TestCase, main
from unittest.mock import Mock, patch

ROOT = Path(__file__).resolve().parents[2]
sys.path[:0] = [str(ROOT / 'tools'), str(ROOT / 'tests')]
from cutover import inputs as pins  # noqa: E402
from risk_engine.plan_inputs import Conventions, PlanInputs, RiskSettings  # noqa: E402
from risk_engine.scenario import Allocation  # noqa: E402
from state_policy import StatePolicy  # noqa: E402

HOST = {'machine': 'aarch64', 'glibc': '2.39', 'python': '3.12.3', 'fp': True, 'asimd': True}


def example() -> PlanInputs:
    """Build a typed reader result with unequal neighbors and a deliberately fixed legacy digest."""
    allocation = Allocation(('Fund A',), (0.07,), (0.15,), (0.01,), (0.02,), ((1.0,),), ((0.5,),), ((0.4,),))
    risk = RiskSettings(5, (0.7, 0.1, -0.1), 1, (-0.12,), 1000, 41, 1.0, False, 0.01, 0.5, -0.02, 0.1)
    policy = StatePolicy('XX', 'fixture', 2027, None, 'table', '')
    return PlanInputs(MappingProxyType({8: 55, 9: 56, 13: -0.0, 14: 5e-324}), {}, allocation,
                      MappingProxyType({'C1': ' A·ß ', 'C2': None}), risk, policy, Conventions(False, True, True),
                      'unchanged')


class Inputs(TestCase):
    """Use a stand-in for the formula view and the real PlanInputs shape."""

    def setUp(self) -> None:
        directory = TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.books = [('shipped', Path(directory.name, 'one.xlsm')), ('phase1/one', Path(directory.name, 'two.xlsx'))]
        for name, path in self.books:
            path.write_bytes(name.encode())
        self.plan = example()

    def capture(self, value: PlanInputs | None = None) -> dict:
        """Read both independent buffers and prove the reader cannot accidentally consume cached values."""
        books = [Mock(), Mock()]
        with patch.object(pins, 'load_workbook', side_effect=books) as opened, \
                patch.object(pins.plan_inputs, 'read_plan_inputs', side_effect=[self.plan, value or self.plan]) as read:
            result = pins.input_inventory(self.books, host_key=HOST)
        self.assertEqual([call.args[0] for call in read.call_args_list], books)
        for call, book in zip(opened.call_args_list, books, strict=True):
            self.assertEqual(call.kwargs, {'read_only': True, 'data_only': False, 'keep_links': False})
            book.close.assert_called_once_with()
        return result

    def test_exact_text_numbers_and_blank(self) -> None:
        """No value can depend on the Python float formatting in a JSON serializer."""
        record = self.capture()
        self.assertEqual(record['vba'], 'pending')
        self.assertIs(record['entry_accepted'], False)
        self.assertEqual(record['workbooks'], 2)
        case = record['cases'][1]
        self.assertEqual(case['numbers'], sum(row[1] in ('float', 'int') for row in case['entries']))
        self.assertEqual(case['entries'][0], [[], 'PlanInputs', 11])
        self.assertEqual(case['workbook_sha256'], sha256(b'phase1/one').hexdigest())
        content = [row[1:] for row in case['entries']]
        for item in [['float', (-0.0).hex()], ['float', (5e-324).hex()], ['int', hex(1000)], ['str', ' A·ß '],
                     ['bool', False], ['blank', None]]:
            self.assertIn(item, content)
        pins.compare_inputs(json.loads(json.dumps(record, sort_keys=True)), record)

    def test_neighbor_and_nested_changes(self) -> None:
        """Challenge the first source row, empty containers and fields outside the legacy digest."""
        base = self.capture()
        plan = self.plan
        for edited in (replace(plan, values={**plan.values, 8: plan.values[9]}),
                       replace(plan, values={**plan.values, 13: 0.0}),
                       replace(plan, law={'C1': ' A·ß', 'C2': None}),
                       replace(plan, state_policy=replace(plan.state_policy, sdi_source='other')),
                       replace(plan, risk=replace(plan.risk, vary_inflation=True)),
                       replace(plan, allocation=replace(plan.allocation, correlation=((0.9999999999999999,),))),
                       replace(plan, conventions=replace(plan.conventions, benefit_floor=False)),
                       replace(plan, digest='different'), replace(plan, one_offs={2030: 0.0})):
            with self.subTest(plan=edited), self.assertRaisesRegex(ValueError, 'phase1/one'):
                pins.compare_inputs(base, self.capture(edited))

    def test_map_order_and_typed_keys(self) -> None:
        """Do not sort mapping entries or conflate row 8 with text '8'."""
        old = self.capture()
        for values in (dict(reversed(self.plan.values.items())), {'8': 55, 9: 56, 13: -0.0, 14: 5e-324}):
            with self.assertRaisesRegex(ValueError, 'phase1/one'):
                pins.compare_inputs(old, self.capture(replace(self.plan, values=values)))

    def test_order_membership_and_host(self) -> None:
        """Reject missing, duplicated or reordered cases and a different host."""
        base = self.capture()
        for books in ([], self.books[:1] * 2):
            with self.assertRaises(ValueError):
                pins.input_inventory(books, host_key=HOST)
        self.books.reverse()
        with self.assertRaises(ValueError):
            pins.compare_inputs(base, self.capture())
        self.books.reverse()
        changed = self.capture()
        changed['host_key']['fp'] = 1
        with self.assertRaisesRegex(ValueError, 'host key'):
            pins.compare_inputs(base, changed)

    def test_reject_forged_evidence(self) -> None:
        """Refuse missing cases, forged summaries, ambiguous source lists and unearned VBA credit."""
        baseline = self.capture()
        for field, value in [('cases', baseline['cases'][:1]), ('workbooks', True), ('vba', 'pass'),
                             ('entry_accepted', True), ('host_key', {})]:
            with self.subTest(field=field), self.assertRaises(ValueError):
                pins.compare_inputs(baseline, {**baseline, field: value})
        with self.assertRaises(ValueError):
            pins.input_inventory(set(self.books), host_key=HOST)
        for field in ('workbook_sha256', 'values_sha256', 'fields_sha256'):
            changed = self.capture()
            changed['cases'][0][field] = 'invalid'
            with self.assertRaisesRegex(ValueError, 'shipped'):
                pins.compare_inputs(baseline, changed)

    def test_provenance_is_separate(self) -> None:
        """A later build can have new bytes but must contain the same ordered inputs."""
        previous = self.capture()
        self.books[1][1].write_bytes(b'stage P1')
        current = self.capture()
        self.assertNotEqual(previous['cases'][1]['workbook_sha256'], current['cases'][1]['workbook_sha256'])
        pins.compare_inputs(previous, current)
        current['cases'][1]['entries'].pop()
        with self.assertRaises(ValueError):
            pins.compare_inputs(previous, current)

    def test_unknown_values_fail_and_reader_closes(self) -> None:
        """A missing or unusable case is never a successful capture."""
        for value in (float('inf'), float('nan'), object()):
            with self.assertRaises(ValueError):
                self.capture(replace(self.plan, law={'A1': value}))
        book = Mock()
        with patch.object(pins, 'load_workbook', return_value=book), \
                patch.object(pins.plan_inputs, 'read_plan_inputs', side_effect=ValueError('invalid')), \
                self.assertRaisesRegex(ValueError, 'invalid'):
            pins.input_inventory(self.books, host_key=HOST)
        book.close.assert_called_once_with()


if __name__ == '__main__':
    main()

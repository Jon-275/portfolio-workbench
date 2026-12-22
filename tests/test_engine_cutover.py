"""Check the first-open workbook on the platform that built it."""
from copy import deepcopy
from unittest import TestCase

from cutover.check_example_uno import MacRoute, Uno  # noqa: F401  the build route's offline controls run here
from cutover.shipped_ledger import inspect_example
from fresh_risk_fixture import fresh_risk_workbook


class Cutover(TestCase):
    """Acceptance for the shipped plan and its initial calculation state."""

    def test_mac_qualification_receipt(self) -> None:
        """An empty optional analysis must not mask stale inputs or a prior result."""
        from mac_qualification import first_open, verify_open
        shape = [[''], [''], [61], [35], [95]]
        blocks = [['name', 'plan'], ['name', 'plan']]
        raw = [shape, blocks, [[''] * 7], [[''] * 22 for _ in range(55)], [[True], [False]]]
        good = first_open('current|none|none|none|0', raw)
        verify_open(good, ['name', 'plan'])
        for key in good:
            with self.subTest(missing=key), self.assertRaises(ValueError):
                verify_open({k: v for k, v in good.items() if k != key}, ['name', 'plan'])
        with self.assertRaisesRegex(ValueError, 'block 2, character 3'):
            verify_open(good | {'stored': ['name', 'plAn']}, ['name', 'plan'])
        for field, value in [('base', 'stale'), ('comparison', 'current'), ('market', 'missing'),
                             ('live', ['name']), ('shape', [None, None, 60, 35, 95])]:
            with self.subTest(field=field), self.assertRaises(ValueError):
                verify_open(good | {field: value}, ['name', 'plan'])
        for block, row, col in [(2, 0, 6), (3, 54, 21), (4, 0, 0)]:
            bad = deepcopy(raw)
            bad[block][row][col] = 0
            with self.assertRaises(ValueError):
                first_open('current|none|none|none|0', bad)

    def test_shipped_values_equal_python(self) -> None:
        """Read the full saved opening, active years and unused tail against entered inputs."""
        receipt = inspect_example(fresh_risk_workbook())
        self.assertEqual((receipt['positions'], receipt['differences']), (52_164, 0))
        self.assertEqual((receipt['base'], receipt['market'], receipt['conversion']), ('current', 'none', 'none'))
        self.assertEqual(receipt['last_age'] - receipt['first_age'], receipt['years'])

    def test_reconciled_runs_from_the_mac_evidence(self) -> None:
        """The site must count one audited Example and the twelve ordered Mac market cases."""
        from cutover.check_site_runs import check_site_runs

        check_site_runs(self)

    def test_saved_state_before_reopen(self) -> None:
        """The saved values must stand on their own even if Excel could repair them on open."""
        from mac_qualification import require_build, require_saved_state
        from xlsx_read import Cell, Sheet, address_parts

        with self.assertRaisesRegex(ValueError, 'Excel build'):
            require_build('16.1', '16.2')
        book = {name: Sheet(name) for name in ('Engine_State', 'Risk_Data', 'Path_Ledger')}
        for name, fields in {
            'Engine_State': {'B2': 'current', 'B5': 2, 'B8': 61, 'B9': 35, 'B10': 95, 'B101': 'current',
                             'B13': 'one', 'C13': 'two', 'B14': 'one', 'C14': 'two'},
            'Risk_Data': {'Z1': 'none'}, 'Path_Ledger': {'H3': 'none'},
        }.items():
            for ref, value in fields.items():
                row, col = address_parts(ref)
                book[name].rows.setdefault(row, {})[col] = Cell(ref, value, 'str' if type(value) is str else 'n')
        require_saved_state(book, ['one', 'two'])
        for sheet, ref in [('Engine_State', 'B2'), ('Engine_State', 'B101'), ('Engine_State', 'C13'),
                           ('Engine_State', 'B14'), ('Risk_Data', 'Z1'), ('Path_Ledger', 'H3')]:
            bad = deepcopy(book)
            row, col = address_parts(ref)
            del bad[sheet].rows[row][col]
            with self.subTest(ref=ref), self.assertRaisesRegex(ValueError, ref):
                require_saved_state(bad, ['one', 'two'])

    def test_host_probes_reach_written_fields(self) -> None:
        """A planted floating power must reach one field and an unknown operation must fail."""
        from cutover.check_host_fields import blank
        from cutover.host_fields import compare
        from cutover.host_sensitivity import Probe, experiment
        from cutover.math_calls import transform

        path = 'tools/risk_engine/annual.py'
        with self.assertRaisesRegex(ValueError, 'unlisted math.gamma'):
            transform('import math\namount = math.gamma(3.)', path)
        code = transform('from math import sqrt\namount = 2. ** 3\nroot = sqrt(4.)', path)

        def price(probe: Probe) -> dict:
            """Write the planted example into two independent columns of a blank ledger."""
            scope = {'__fm_probe__': probe}
            exec(code, scope)
            cells = blank()
            cells['Projection', 5, 'A'] = scope['amount']
            cells['Projection', 5, 'B'] = scope['root']
            return cells

        report = experiment(price, compare)
        self.assertEqual(report['fields'], ['Projection!A'])
        self.assertEqual(report['positions'], 52_164)
        self.assertEqual(report['sites'][0]['first'][0]['cell'], 'Projection!A5')

    def test_shipped_requests_are_legal(self) -> None:
        """Check the stored request against the legal points of the final pass in every year."""
        from cutover.shipped_requests import inspect_requests

        report = inspect_requests(fresh_risk_workbook())
        self.assertEqual(report['years'], 60)
        self.assertEqual(len(report['checked']), report['years'])

    def test_request_boundaries(self) -> None:
        """Accept exact capacity and a mandatory payment shown as zero, reject unrelated cents."""
        from dataclasses import replace
        from math import nextafter, inf
        from types import SimpleNamespace
        from cutover.shipped_requests import require_request
        from risk_engine.allocation import allocation_facts, exhaustion
        from risk_engine.funding_direct import Counters, Selection

        cash = SimpleNamespace(taxable_available=2_000.25, traditional_available=100.5, roth_available=0.,
                               mandatory=100.5, headroom=0., opening_traditional=100.5, requested_conversion=0.,
                               order=1, roth_access=())
        allocation = allocation_facts(cash)
        facts = SimpleNamespace(ownership=None, allocation=allocation, cash=cash)
        points = tuple(point.draw for point in exhaustion(allocation))
        capacity = Selection(2_100.75, 2_100., True, False, Counters(), points=points)
        mandatory = replace(capacity, draw=100.5)
        self.assertEqual(require_request(2027, facts, (capacity,), 2_100.75, 2_100.75), 2_100.75)
        self.assertEqual(require_request(2027, facts, (mandatory,), 100.5, 0.), 100.5)
        off_grid = replace(capacity, draw=1_234.5)
        other = replace(off_grid, convert=True, points=points + (1_234.5,))
        for passes, draw, posted in [((off_grid,), 1_234.5, 1_234.5), ((other, off_grid), 1_234.5, 1_234.5),
                                     ((capacity,), 2_100.75, nextafter(2_100.75, inf)),
                                     ((capacity,), 2_100.75, 0.), ((mandatory,), 100.5, 100.5),
                                     ((mandatory,), 0., 0.), ((mandatory,), 100.5, False)]:
            with self.subTest(draw=draw, posted=posted), self.assertRaisesRegex(ValueError, '2027'):
                require_request(2027, facts, passes, draw, posted)
        facts.ownership = object()
        with self.assertRaisesRegex(ValueError, '2027'):
            require_request(2027, facts, (capacity,), 2_100.75, 2_100.75)

    def test_visible_scenario_warnings(self) -> None:
        """A missing required age must take priority over the selected plan fill."""
        from cutover.input_formatting import inventory
        from workbook_formulas import FormulaView

        with FormulaView(fresh_risk_workbook()) as view:
            found = inventory(view)
        self.assertEqual(len(found['editable']), 294)
        self.assertEqual([len(row['warnings']) for row in found['scenarios'].values()], [3, 3, 3])

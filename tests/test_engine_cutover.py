"""Check the first-open workbook on the platform that built it, and close the cutover's own record."""
from copy import deepcopy
from hashlib import sha256
from inspect import signature
from pathlib import Path
from unittest import TestCase
from zipfile import ZipFile

from lxml import etree
from openpyxl.utils.cell import column_index_from_string, coordinate_from_string, get_column_letter

from cutover import dispositions
from cutover.check_example_calculation import LiveReport  # noqa: F401  the live Calc bridge check runs here
from cutover.check_example_uno import MacRoute, Uno  # noqa: F401  the build route's offline controls run here
from cutover.shipped_ledger import inspect_example
import fresh_risk_fixture
from fresh_risk_fixture import fresh_risk_run, fresh_risk_workbook
import release_example_run
from risk_engine.market_layout import funding_paths, trial
from test_cutover_phase_3 import WORKFLOW, commands, known_tests
from xlsx_values import sheet_parts

ROOT = Path(__file__).resolve().parents[1]
MAIN = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
# The one workflow command that runs every cutover check module, and the one module that holds no test: a
# helper of test_reconciled_runs_from_the_mac_evidence below.
CHECKS = "structure_and_reports: PYTHONPATH=tools:tests python -m unittest discover -s tests/cutover -p 'check_*.py'"
HELPERS = ('check_site_runs',)


def row_heights(workbook: Path, sheet: str) -> tuple[set[int], list[int]]:
    """Return the rows a sheet's XML holds, and those among them without a fixed height."""
    held, loose = set(), []
    with ZipFile(workbook) as archive, archive.open(sheet_parts(archive)[sheet]) as part:
        for _, row in etree.iterparse(part, events=('start',), tag=MAIN + 'row'):
            number = int(row.get('r'))
            held.add(number)
            if row.get('ht') is None or row.get('customHeight') != '1':
                loose.append(number)
    return held, loose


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
        self.assertEqual((receipt['positions'], receipt['differences']), (60_228, 0))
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
        self.assertEqual(report['positions'], 60_228)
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
        self.assertEqual(len(found['editable']), 327)
        self.assertEqual([len(row['warnings']) for row in found['scenarios'].values()], [3, 3, 3])

    def test_result_rows_have_a_fixed_height(self) -> None:
        """Every row of stored market results has a set height, in the build and in a completed run.

        Calc chooses the height of a row with none set when it opens a file, by laying out the row's text. A
        completed run stores its assumption record, 15,285 characters, twice in each row of Risk_Trials, in
        wrapped columns, so 2,033 rows with no set height took 971 seconds to open on a Mac.
        """
        for state, path in (('build', fresh_risk_workbook()), ('completed run', fresh_risk_run())):
            held, loose = row_heights(path, trial.SHEET)
            absent = sorted(set(range(trial.FIRST, trial.LAST + 1)) - held)
            with self.subTest(state=state, sheet=trial.SHEET):
                self.assertEqual((len(absent), absent[:3], len(loose), loose[:3]), (0, [], 0, []))
            held, loose = row_heights(path, funding_paths.DATA_SHEET)
            absent = sorted(set(range(funding_paths.FIRST_ROW, funding_paths.LAST_ROW + 1)) - held)
            with self.subTest(state=state, sheet=funding_paths.DATA_SHEET):
                self.assertEqual((len(absent), absent[:3], len(loose), loose[:3]), (0, [], 0, []))
            # Risk_Data keeps the same record once, beside its table of balances: Excel made that row 409 points high.
            with self.subTest(state=state, sheet='Risk_Data'):
                self.assertNotIn(8, row_heights(path, 'Risk_Data')[1])

    def test_the_result_sheet_states_the_rows_it_holds(self) -> None:
        """The range Risk_Trials states for itself reaches its last result row, in the build and in a completed run.

        A sheet's XML states its own range, and a reader that streams the sheet takes its size from it. The build
        gives every result row a set height, so the sheet holds rows to the last one, and its stated range must
        end there too, at the last column a cell of the sheet has.
        """
        for state, path in (('build', fresh_risk_workbook()), ('completed run', fresh_risk_run())):
            with ZipFile(path) as archive, archive.open(sheet_parts(archive)[trial.SHEET]) as part:
                root = etree.parse(part).getroot()
            last = max(column_index_from_string(coordinate_from_string(cell.get('r'))[0])
                       for cell in root.iter(MAIN + 'c'))
            with self.subTest(state=state):
                self.assertEqual(max(int(row.get('r')) for row in root.iter(MAIN + 'row')), trial.LAST)
                self.assertEqual(root.find(MAIN + 'dimension').get('ref'), f'A1:{get_column_letter(last)}{trial.LAST}')

    def test_the_run_limit_follows_the_measured_time(self) -> None:
        """The fixture's limit for a Calc call of the run is the guide's rule, and the script's own is no shorter."""
        measured, limit = fresh_risk_fixture.MEASURED_RUN_SECONDS, fresh_risk_fixture.RUN_TIMEOUT
        # The guide's rule for a Calc limit: the measured seconds times 2.55, rounded up to ten, never under 60.
        self.assertEqual(limit, max(60, -(-(measured * 255) // 1000) * 10))
        default = signature(release_example_run.run_release_example).parameters['timeout'].default
        self.assertEqual((default, default >= limit), (600, True))
        for seconds in fresh_risk_fixture.RUN_SECONDS:
            print(f'\ncompleted run made here in {seconds:.0f} s (slowest Calc call measured at {measured} s, '
                  f'limit {limit} s a call)')

    def test_every_cutover_check_is_run(self) -> None:
        """One workflow command runs every cutover check module, and each module but the named helper holds a test."""
        self.assertEqual(commands(WORKFLOW.read_text(encoding='utf-8')).count(CHECKS), 1)
        self.assertIn(CHECKS, dispositions.ADDED)
        modules = sorted(path.stem for path in (ROOT / 'tests' / 'cutover').glob('check_*.py'))
        tested = {test.split('.')[0] for test in known_tests()}
        self.assertEqual(tuple(module for module in modules if module not in tested), HELPERS)
        self.assertGreater(len(modules), 40)

    def test_the_closeout_count_closes(self) -> None:
        """The tests of before the closeout, less those it retired by name, plus those it added, are the tests of now."""
        current = known_tests()
        rows, counts = dispositions.CLOSEOUT_TESTS, dispositions.CLOSEOUT_COUNTS
        retired = {test: row for row in rows for test in row.tests}
        self.assertEqual(sum(len(row.tests) for row in rows), len(retired))
        self.assertEqual(sorted(set(retired) & current), [])
        for row in rows:
            self.assertTrue(row.tests and row.reason.strip())
            self.assertEqual(sorted(set(row.held_by) - current), [], row.reason)
            self.assertEqual('Not held' in row.reason, not row.held_by, row.reason)
        mapping = dispositions.transition(set(retired), current)['mapping']
        self.assertEqual({row['status'] for row in mapping.values()}, {'retired'})
        gone = {test.split('.')[0] for test in retired} - {test.split('.')[0] for test in current}
        folder = ROOT / 'tests' / 'cutover'
        self.assertEqual([name for name in sorted(gone) if (folder / f'{name}.py').exists()], [])
        for name, did in dispositions.CLOSEOUT_HELPERS.items():
            self.assertTrue(did.strip() and not (ROOT / 'tests' / f'{name}.py').exists(), name)
        added = set(dispositions.CLOSEOUT_ADDED)
        self.assertEqual((len(added), sorted(added - current)), (len(dispositions.CLOSEOUT_ADDED), []))
        not_held = sum(len(row.tests) for row in rows if not row.held_by)
        self.assertEqual({'tests': len(retired), 'modules': len(gone), 'not_held': not_held, 'added': len(added),
                          'digest': sha256('\n'.join(sorted(retired)).encode('utf-8')).hexdigest()},
                         {name: counts[name] for name in ('tests', 'modules', 'not_held', 'added', 'digest')})
        # The record is chained to the unit before it, and no command is left open.
        last = dispositions.IFERROR_COUNTS
        self.assertEqual(counts['before'], last['before'] - last['tests'] + last['added'])
        # The records after the closeout carry the count to now (dispositions.tests_now).
        self.assertEqual(len(current), dispositions.tests_now())
        self.assertEqual((dispositions.OPEN, dispositions.release_jobs()['open']), ({}, 0))

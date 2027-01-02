"""The funds of a plan on the sheet: what a person reads is what both engines do.

``test_fund_parity`` holds the macro to ``risk_engine.funds``. Here the same cases are typed into the workbook, and
``Asset_Allocation`` must give the same refusal or the same figures before anyone chooses Calculate. The rest holds what
goes stale after an edit, what is named beside a fund, and which funds the early-loss tests lower.
"""

from __future__ import annotations

import math
import re
import unittest
from collections.abc import Iterator, Mapping, Sequence
from dataclasses import replace
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any

from lxml import etree
from openpyxl import Workbook
from openpyxl.utils.cell import column_index_from_string

import cp4_gate
import engine_market_export as export
import engine_parity as parity
import fund_cases
import fund_layout as layout
import fund_list
import fund_plan
import fund_sheet
import investment_results
import saved_ledger
from fund_cases import ASSETS, BASE, CASES, LIST, Case, listed_row, own
from fund_risk import FUNDS
from fund_sheet import ERROR, enter, hold, read
from risk_engine import funds, scenario
from risk_engine.funds import Cell
from risk_engine.paths import _correlation_factor
from test_fund_width import specs, texas
from workbook_formulas import FormulaView, X

Edits = Mapping[tuple[str, str], Cell]
FEE = .0025
CLOSE = 1e-12
CHECKS = ((ASSETS, layout.PROBLEM_CELL), (ASSETS, layout.WORKING_CHECK), (ASSETS, layout.RETIREMENT_CHECK), (ASSETS, layout.FUND_CHECK),
          ('Inputs', 'B70'))
# Each figure of the plan by fund, beside the same figure of the engines.
SHOWN = ('net', 'volatility', 'ordinary', 'qualified', 'early', 'exempt')
FIGURES = tuple((ASSETS, f'{column}{row}') for column in (*(layout.PLAN_USED[key] for key in SHOWN), *layout.WORKING_COLUMNS,
                                                          *layout.RETIREMENT_COLUMNS) for row in layout.PLAN_ROWS)
TABLE = tuple((ASSETS, layout.shown_correlation(row, column)) for row in range(layout.PLAN_FUNDS) for column in range(layout.PLAN_FUNDS))
# The returns and yields the plan takes, by phase: the four accounts, then the two yields of the taxable account.
TAKEN_ROWS = ((17, 19, 21, 134, 63, 65), (18, 20, 22, 135, 64, 66))
TAKEN = tuple((ASSETS, investment_results.CELLS[row]) for rows in TAKEN_ROWS for row in rows)
# The ten funds of the parent design's test 5. Several follow one index.
ALIKE = ('VOO', 'IVV', 'SPYM', 'VTI', 'ITOT', 'SCHB', 'AGG', 'SPAB', 'SGOV', 'VBIL')
# Copies of the two contexts and the tests of whether each still holds, on cells the workbook leaves empty.
STATE = 'Engine_State'
KEPT_BASE, KEPT_MARKET, SAME_BASE, SAME_MARKET = 'ZY1:AAF1', 'ZY2:ZY2', 'ZY3', 'ZY4'
# LibreOffice counts TRUE in a cell with a percent format as the number 1. Excel does not, so these two cases are checked there.
EXCEL_ONLY = ('your return is a truth value', 'share is a truth value')
# An error typed or pasted into an entry cell of each kind.
BROKEN = {'ticker': (ASSETS, 'A7'), 'share': (ASSETS, 'C25'), 'share that is not used': (ASSETS, 'B31'), 'your return': (LIST, 'I5'),
          'your yield': (LIST, 'K5'), 'listed yield': (LIST, 'G5'), 'listed fee': (LIST, 'E5'), 'early-loss mark': (LIST, 'M5'),
          'state-tax answer': (LIST, 'P5'), 'your state-tax answer': (LIST, 'Q5')}


def solve(edits: Edits, working: Cell = 1, retirement: Cell = 2) -> funds.Assets:
    """The assets both engines take from the base cells after some edits."""
    return funds.resolve(fund_cases.raw(edits), working, retirement)


def plan_of(order: Sequence[str], shares: Mapping[str, float]) -> dict[tuple[str, str], Cell]:
    """The cells of a plan of these funds in this order, with the same shares in every account of the first two mixes."""
    cells: dict[tuple[str, str], Cell] = {(ASSETS, f'A{row}'): None for row in layout.PLAN_ROWS}
    cells |= {(ASSETS, f'A{row}'): ticker for row, ticker in zip(layout.PLAN_ROWS, order)}
    for start in layout.MIX_ROWS[:2]:
        for place in range(layout.PLAN_FUNDS):
            share = shares.get(order[place]) if place < len(order) else None
            cells |= {(ASSETS, f'{column}{start + place}'): share for column in layout.ACCOUNT_COLUMNS}
    return cells


def with_assets(plan: Any, assets: funds.Assets) -> Any:
    """A plan or scenario with other funds. Its own yearly returns stay as they are."""
    return replace(plan, early_loss=assets.early_loss, state_exempt=assets.state_exempt, allocation=replace(
        plan.allocation, asset_names=assets.names, means=assets.means, volatilities=assets.volatilities, correlation=assets.correlation,
        ordinary_yields=assets.ordinary, qualified_yields=assets.qualified, working=assets.working, retirement=assets.retirement))


def forced(first: str, second: str, value: float) -> dict[tuple[str, str], Cell]:
    """The two cells of one correlation of the locked table."""
    def cell(row: str, column: str) -> tuple[str, str]:
        """One of the two."""
        return LIST, f'{fund_list.get_column_letter(layout.CORRELATION_COLUMN + 1 + list(FUNDS).index(column))}{listed_row(row)}'

    return {cell(first, second): value, cell(second, first): value}


def taken(assets: funds.Assets) -> list[float]:
    """The returns after the plan-wide fee and the yields, as ``scenario._allocation`` works them out."""
    found = []
    for mix in (assets.working, assets.retirement):
        found += [(1 + math.fsum(x * y for x, y in zip(shares, assets.means))) * (1 - FEE) - 1 for shares in mix]
        found += [math.fsum(x * y for x, y in zip(mix[0], yields)) for yields in (assets.qualified, assets.ordinary)]
    return found


def figures(assets: funds.Assets) -> list[float]:
    """What the sheet must hold for ``FIGURES``. A row with no fund holds zeros."""
    rows = [assets.means, assets.volatilities, assets.ordinary, assets.qualified, [float(flag) for flag in assets.early_loss],
            [float(flag) for flag in assets.state_exempt], *assets.working, *assets.retirement]
    return [row[place] if place < len(row) else 0.0 for row in rows for place in range(layout.PLAN_FUNDS)]


def table(assets: funds.Assets) -> list[float | str]:
    """What the sheet must show for ``TABLE``. A row with no fund shows nothing."""
    size = len(assets.names)
    held = [place < size and assets.names[place] != funds.EMPTY for place in range(layout.PLAN_FUNDS)]
    return [assets.correlation[r][c] if held[r] and held[c] else '' for r in range(layout.PLAN_FUNDS) for c in range(layout.PLAN_FUNDS)]


def far(found: Sequence[Cell], expected: Sequence[float | str]) -> list[tuple[int, Cell, object]]:
    """Each place where a cell is not the expected text or is further from the number than ``CLOSE``."""
    def same(one: Cell, other: float | str) -> bool:
        """Whether one cell holds what it must."""
        if isinstance(other, str) or isinstance(one, str) or one is None:
            return one == other
        return abs(one - other) <= CLOSE

    return [(place, one, other) for place, (one, other) in enumerate(zip(found, expected, strict=True)) if not same(one, other)]


def changed(value: Cell) -> Cell:
    """Another value of the same kind for an entry cell, or a number for an empty one."""
    return 'other' if isinstance(value, str) else .012345 if not isinstance(value, float | int) else value + .0123


class InPython(unittest.TestCase):
    """The parent design's plans, through the resolver and the paths of the market runs."""

    def test_funds_that_follow_one_index_are_accepted_in_any_order(self) -> None:
        """Test 5 and test 6: ten funds, several alike, both ways round. One correlation forced to 0.98 cannot be."""
        shares = dict.fromkeys(ALIKE, .1)
        for order in (ALIKE, ALIKE[::-1]):
            with self.subTest(first=order[0]):
                found = solve(plan_of(order, shares))
                self.assertEqual(found.names, order)
                self.assertEqual(len(_correlation_factor(found.correlation, len(order))), len(order))
                broken = solve(plan_of(order, shares) | forced('VTI', 'VOO', .98))
                with self.assertRaisesRegex(ValueError, 'positive semidefinite'):
                    _correlation_factor(broken.correlation, len(order))

    def test_two_funds_of_one_index_are_as_risky_as_one(self) -> None:
        """Test 7: half VOO and half IVV at one return has nearly the volatility of VOO alone. It is not spread risk."""
        found = solve(plan_of(('VOO', 'IVV'), {'VOO': .5, 'IVV': .5}))
        both = math.sqrt(sum(.25 * found.volatilities[r] * found.volatilities[c] * found.correlation[r][c] for r in (0, 1) for c in (0, 1)))
        self.assertAlmostEqual(both, found.volatilities[0], delta=.001)
        self.assertGreater(found.correlation[0][1], .999)

    def test_a_fund_with_no_share_changes_no_path(self) -> None:
        """S4 and test 2: VNQ in row 11 at 0%."""
        five, six = solve({}), solve({(ASSETS, 'A11'): 'VNQ'})
        self.assertEqual((len(five.names), six.names[5]), (5, 'VNQ'))
        plans = [with_assets(texas(), assets) for assets in (five, six)]
        base = export.assumptions(plans[0])
        self.assertEqual(*(specs(plan, base, plan.early_loss) for plan in plans))

    def test_only_the_marked_funds_fall(self) -> None:
        """Test 8: with SGOV first and VTI seventh, an account of T-bills keeps its return and one of stocks falls."""
        order = ('SGOV', 'BND', 'AGG', 'VBIL', 'VGSH', 'SPAB', 'VTI')
        cells = plan_of(order, {}) | {(ASSETS, f'B{row}'): 1.0 for row in (24, 42)} | {
            (ASSETS, f'{column}{row}'): 1.0 for column in 'CDE' for row in (30, 48)}
        assets = solve(cells)
        self.assertEqual(assets.early_loss, (False,) * 6 + (True,))
        plan = with_assets(texas(), assets)
        base = export.assumptions(plan)
        at = max(int(plan.values[8]) + 1, int(plan.values[10])) - int(plan.values[8]) - 1
        found = specs(plan, base, assets.early_loss)
        for stress, loss in enumerate(plan.risk.stress_returns):
            returns = found[2001 + stress].returns[at]
            self.assertAlmostEqual(returns[0], base.returns_retired[0], places=12)
            for account in (1, 2, 3):
                self.assertAlmostEqual(returns[account], (1 + loss) / (1 + assets.means[6]) * (1 + base.returns_retired[account]) - 1, places=12)

    def test_the_analysis_report_lowers_the_same_funds(self) -> None:
        """R6: the report's loss tests follow the marks, so the order of the rows changes none of them."""
        from fresh_risk_fixture import fresh_formula_workbook
        from risk_engine.report import run_analysis
        from risk_engine.scenario import load_scenario

        scenario = saved_ledger.with_law_figures(load_scenario(fresh_formula_workbook()))
        shares = {'VTI': .5, 'BND': .3, 'SGOV': .2}
        orders = (('VTI', 'BND', 'SGOV'), ('SGOV', 'AGG', 'VBIL', 'VGSH', 'SPAB', 'BND', 'VTI'))

        def losses(assets: funds.Assets, flags: tuple[bool, ...]) -> list[float]:
            """The end of each loss test with a fixed budget."""
            changed_plan = replace(with_assets(scenario, assets), early_loss=flags)
            report = run_analysis(changed_plan, trials=1, seed=1, volatility=0, source_sha256=scenario.workbook_sha256, workbook_calculation='Test')
            return [row['fixed']['ending_balance_real'] for row in report['sequence']]

        first, second = (solve(plan_of(order, shares)) for order in orders)
        found = losses(first, first.early_loss)
        self.assertGreater(len(set(found)), 1)
        self.assertEqual(losses(second, second.early_loss), found)
        self.assertNotEqual(losses(second, (True, True, *(False,) * 5)), found)


class Reader(unittest.TestCase):
    """The Python reader of the two sheets."""

    def test_the_name_of_an_own_fund_may_be_a_formula(self) -> None:
        """S1: the macro never reads the name, so Python refuses no workbook for it. A formula in a figure is refused."""
        raw = Workbook()
        raw.create_sheet(ASSETS), raw.create_sheet(LIST)
        for (sheet, address), value in {**BASE, **own(B='="My fund"')}.items():
            raw[sheet][address] = value
        self.assertEqual(scenario.fund_cells(raw), replace(
            fund_cases.raw(own()), funds=tuple((row[0], None, *row[2:]) for row in fund_cases.raw(own()).funds)))
        raw[LIST][f'D{layout.OWN_ROWS[0]}'] = '=1/20'
        with self.assertRaisesRegex(scenario.ScenarioError, f'{LIST}!D{layout.OWN_ROWS[0]}'):
            scenario.fund_cells(raw)


class Authored(unittest.TestCase):
    """The formulas as written, with no calculation."""

    view: FormulaView

    @classmethod
    def setUpClass(cls) -> None:
        """Read the authored build once."""
        cls.view = FormulaView(cp4_gate.authored())
        cls.addClassCleanup(cls.view.close)

    def test_the_build_holds_the_listed_cells_of_the_cases(self) -> None:
        """A case is an edit of these cells, so the build must hold them too."""
        found = {place: self.view.cell(*place).value for place in BASE if place[0] == LIST or int(re.sub(r'\D', '', place[1])) >= layout.STARTER_ROW}
        self.assertEqual({place: value for place, value in found.items() if (value or None) != (BASE[place] or None)}, {})
        self.assertGreater(len(found), 32 * 32)

    def test_each_reference_to_the_sheet_reads_a_cell_that_holds_something(self) -> None:
        """R7: no formula of another sheet still reads a cell the asset classes had."""
        filled = {address for address, cell in self.view.sheet(ASSETS).items() if cell.formula or cell.value not in (None, '')}
        allowed = filled | set(layout.entry_cells()[ASSETS])
        empty: dict[str, str] = {}
        read_cells = 0
        for sheet in self.view.sheetnames:
            if sheet == ASSETS:
                continue
            for address, cell in self.view.sheet(sheet).items():
                for first, last in re.findall(ASSETS + r'!(\$?[A-Z]+\$?\d+)(?::(\$?[A-Z]+\$?\d+))?', cell.formula or ''):
                    ends = [first.replace('$', '')] + ([last.replace('$', '')] if last else [])
                    read_cells += len(ends)
                    empty |= {f'{sheet}!{address}': end for end in ends if end not in allowed}
        self.assertEqual(empty, {})
        self.assertGreater(read_cells, 500)

    def test_the_sheets_show_the_entries_and_hide_the_workings(self) -> None:
        """Each calculation column is hidden, an entry shows its decimals, and the ticker stays in view beside its figures."""
        formats = [form.get('numFmtId') for form in etree.fromstring(self.view.archive.read('xl/styles.xml')).find(X + 'cellXfs')]
        roots = {name: etree.fromstring(self.view.archive.read(self.view.parts[name])) for name in (ASSETS, LIST)}
        hidden = {name: {column for item in root.iter(X + 'col') if item.get('hidden') == '1'
                         for column in range(int(item.get('min')), int(item.get('max')) + 1)} for name, root in roots.items()}
        workings = {ASSETS: (layout.PLACE, layout.PLAN_USED['exempt']), LIST: (layout.USED['entered'], layout.STATE_CHECK)}
        for name, (first, last) in workings.items():
            with self.subTest(name):
                self.assertEqual(set(range(column_index_from_string(first), column_index_from_string(last) + 1)) - hidden[name], set())
        cells = {cell.get('r'): formats[int(cell.get('s', '0'))] for cell in roots[LIST].iter(X + 'c')}
        row, own_row = layout.LISTED_ROWS[0], layout.OWN_ROWS[0]
        self.assertEqual({column: cells[f'{column}{row}'] for column in layout.YOUR_COLUMNS}, dict.fromkeys(layout.YOUR_COLUMNS, '10'))
        self.assertEqual({column: cells[f'{column}{own_row}'] for column in 'DEFGHO'}, {**dict.fromkeys('DEFGH', '10'), 'O': '2'})
        pane, = roots[LIST].iter(X + 'pane')
        self.assertEqual((pane.get('xSplit'), pane.get('topLeftCell')), ('1', f'B{layout.FUND_ROW}'))
        for name, row in zip(layout.MY_MIXES, layout.MIX_ROWS):
            self.assertIn(name, str(self.view.cell(ASSETS, f'B{row - 2}').value))
        for text, cell in (('Your figure', f'I{fund_list.HEAD_ROW - 1}'), ('Your own funds', f'M{fund_list.HEAD_ROW - 1}'),
                           ('Treasury interest', f'P{fund_list.HEAD_ROW}'), ('Your state-tax answer', f'Q{fund_list.HEAD_ROW}')):
            self.assertIn(text, str(self.view.cell(LIST, cell).value))

    def test_no_cell_is_written_twice(self) -> None:
        """R4: one table never stands on another."""
        written: list[tuple[str, str]] = []
        fund_plan.configure_list(lambda sheet, address, *rest: written.append((sheet, address)))
        fund_plan.configure(lambda sheet, address, *rest: written.append((sheet, address)), ())
        entries = {(ASSETS, address) for address in layout.entry_cells()[ASSETS]}
        self.assertEqual({place for place in written if written.count(place) > 1} - entries, set())


class OnTheSheet(unittest.TestCase):
    """One walk through the states of the sheet in LibreOffice."""

    maxDiff = None
    found: Mapping[str, tuple[Cell, ...]]
    view: FormulaView

    @classmethod
    def setUpClass(cls) -> None:
        """Type every state in one session and keep what the sheet says of each."""
        scratch = TemporaryDirectory(prefix='fund-plan-')
        cls.addClassCleanup(scratch.cleanup)
        folder = Path(scratch.name).resolve()
        profile = folder / 'profile'
        verdict, message = parity.settle(parity.create_profile(profile), required=parity.calc_required())
        if verdict == 'skip':
            raise unittest.SkipTest(message)
        if verdict == 'fail':
            raise AssertionError(message)
        fund_sheet.install(profile)
        cls.view = FormulaView(cp4_gate.authored())
        cls.addClassCleanup(cls.view.close)
        cls.found = fund_sheet.run(profile, cp4_gate.authored(), folder / 'walk', list(cls.walk()))

    @classmethod
    def was(cls, place: tuple[str, str]) -> Cell:
        """What a cell holds between two states: the plan of the cases, or else what the build holds."""
        value = BASE.get(place, cls.view.cell(*place).value)
        return None if value == '' else value

    @classmethod
    def state(cls, label: str, edits: Edits, places: Sequence[tuple[str, str]]) -> Iterator[str]:
        """Make some edits, read some cells and put the edited cells back.

        A text the driver cannot type stays changed. Only sources beside a fund have one, and no result depends on them.
        """
        yield from (enter(place, value) for place, value in edits.items())
        yield read(label, places)
        before = {place: cls.was(place) for place in edits}
        yield from (enter(place, value) for place, value in before.items() if str(value).isascii())

    @classmethod
    def walk(cls) -> Iterator[str]:
        """Every command of the session."""
        yield enter(('Inputs', 'B131'), FEE)
        yield from (enter(place, cls.was(place)) for place in BASE if place[0] == ASSETS)
        yield from (enter((ASSETS, f'A{row}'), None) for row in layout.PLAN_ROWS if (ASSETS, f'A{row}') not in BASE)
        for number, case in enumerate(CASES):
            yield from (enter(('Inputs', cell), value) for cell, value in (('B15', case.working), ('B16', case.retirement)))
            yield from cls.state(f'case{number}', case.edits, (*CHECKS, *(() if case.refusal else (*FIGURES, *TABLE, *TAKEN))))
        yield from (enter(('Inputs', cell), value) for cell, value in (('B15', 1), ('B16', 2)))
        for number, place in enumerate(BROKEN.values()):
            yield from cls.state(f'broken{number}', {place: '=1/0'}, CHECKS)
        yield from cls.state('forced', plan_of(ALIKE, dict.fromkeys(ALIKE, .1)) | forced('VTI', 'VOO', .98), (*CHECKS, (STATE, 'AL4')))
        yield from cls.state('alike', plan_of(ALIKE, dict.fromkeys(ALIKE, .1)), (*CHECKS, (STATE, 'AL4')))
        yield from cls.notes()
        yield from cls.contexts()

    @classmethod
    def notes(cls) -> Iterator[str]:
        """What is said beside the funds, and when the loss tests change nothing."""
        noted = {**plan_of(('VTI', 'VBIL', 'VGSH', 'OWNX', 'BND'), {'VTI': .4, 'VBIL': .2, 'VGSH': .2, 'OWNX': .1, 'BND': .1}),
                 (LIST, f'I{listed_row("VTI")}'): .05, **own()}
        yield from cls.state('noted', noted, (CHECKS[0], (ASSETS, layout.NOTE_CELL), *((ASSETS, f'{layout.PRINTED}{row}') for row in layout.PLAN_ROWS)))
        yield from cls.state('unnoted', {}, (CHECKS[0], (ASSETS, layout.NOTE_CELL)))
        own_return = {**noted, (LIST, f'I{listed_row("VGSH")}'): .04}
        yield from cls.state('vgsh-return', own_return, (CHECKS[0], (ASSETS, layout.NOTE_CELL), (ASSETS, f'{layout.PRINTED}{layout.PLAN_ROW + 2}')))
        yield from cls.state('number-ticker', own(A=2800.0), ((LIST, f'{layout.STATUS_COLUMN}{layout.OWN_ROWS[0]}'),))
        taxed = {**noted, (LIST, f'Q{listed_row("VBIL")}'): 'N', (LIST, f'Q{listed_row("BND")}'): 'Y', **own(H=0.0, P='Y')}
        yield from cls.state('state-tax', taxed, (CHECKS[0], (ASSETS, layout.NOTE_CELL), *((ASSETS, f'{layout.PRINTED}{row}') for row in layout.PLAN_ROWS[:5]),
                                                  *((LIST, f'{layout.STATUS_COLUMN}{row}') for row in (listed_row('VBIL'), listed_row('VGSH'), listed_row('BND'), layout.OWN_ROWS[0]))))
        test = (STATE, 'ZY5')
        yield enter(test, f'={layout.no_loss_held("Inputs!$B$10")}')
        yield from (enter(('Inputs', cell), value) for cell, value in (('B8', 60), ('B10', 60), ('B25', 1000), ('B26', 0), ('B27', 0), ('B31', 0)))
        bills = plan_of(('SGOV', 'VTI'), {'SGOV': 1.0})
        stocks_in_roth = bills | {(ASSETS, f'D{layout.MIX_ROWS[1]}'): 0, (ASSETS, f'D{layout.MIX_ROWS[1] + 1}'): 1}
        yield from cls.state('no-stock', bills, (test,))
        yield from cls.state('stock-in-an-empty-account', stocks_in_roth, (test,))
        yield enter(('Inputs', 'B27'), 1)
        yield from cls.state('stock-in-an-account-with-money', stocks_in_roth, (test,))

    @classmethod
    def edits(cls) -> dict[str, tuple[tuple[str, str], bool]]:
        """Cells to change by label, each with whether the results depend on it."""
        names = [(ASSETS, cell) for cell in layout.MIX_NAME_CELLS] + [(LIST, f'B{row}') for row in layout.OWN_ROWS]
        history = [(LIST, f'{column}{row}') for row in layout.LISTED_ROWS for column in ('S', 'T', 'U', 'V', 'W', 'X', 'Y', 'Z', 'AA')]
        history += [(LIST, f'D{fund_list.HISTORY_ROW + offset}') for offset in (2, 3)]
        listed = [(LIST, f'{column}{row}') for row in layout.LISTED_ROWS for column in 'ACDEFGHMP']
        starters = [(ASSETS, f'{column}{row}') for row in range(layout.STARTER_ROW, layout.STARTER_ROW + len(layout.STARTERS)) for column in 'ABCDEF']
        return {f'edit{number}': edit for number, edit in enumerate(
            [(place, True) for place in (*layout.context_cells(), *listed, *starters)] + [(place, False) for place in (*names, *history)])}

    @classmethod
    def contexts(cls) -> Iterator[str]:
        """Keep both contexts, then change one cell at a time."""
        yield hold(STATE, 'B13:I13', KEPT_BASE)
        yield hold(STATE, 'BB3:BB3', KEPT_MARKET)
        yield enter((STATE, SAME_BASE), f'=SUMPRODUCT(--EXACT(B13:I13,{KEPT_BASE}))')
        yield enter((STATE, SAME_MARKET), f'=IF(EXACT(BB3,{KEPT_MARKET.split(":")[0]}),1,0)')
        same = ((STATE, SAME_BASE), (STATE, SAME_MARKET))
        yield read('kept', same)
        for label, (place, _) in cls.edits().items():
            yield from cls.state(label, {place: changed(cls.was(place))}, same)
        yield from cls.state('correlation', forced('VTI', 'BND', .1), same)
        yield read('kept-at-the-end', same)

    def test_each_case_reads_as_the_engines_answer(self) -> None:
        """S2: the first problem of the sheet is the engines' refusal, and a refused plan has no years."""
        wrong = {}
        for number, case in enumerate(CASES):
            problem, working, retired, checked, years = self.found[f'case{number}'][:5]
            if problem != case.refusal or (years == 0) != bool(case.refusal):
                wrong[case.name] = (case.refusal, problem, working, retired, checked, years)
        self.assertEqual({name: answer for name, answer in wrong.items() if name not in EXCEL_ONLY}, {})

    def test_an_accepted_plan_shows_the_figures_of_the_engines(self) -> None:
        """S8: each fund's figures, the shares of both mixes, the correlations and the returns and yields the plan takes."""
        for number, case in enumerate(CASES):
            if case.refusal:
                continue
            with self.subTest(case.name):
                assets = solve(case.edits, case.working, case.retirement)
                self.assertEqual(far(self.found[f'case{number}'][5:], [*figures(assets), *table(assets), *taken(assets)]), [])

    def test_a_cell_with_an_error_stops_the_plan(self) -> None:
        """S6: no error is read as zero, and the plan has no years."""
        for number, name in enumerate(BROKEN):
            with self.subTest(name):
                problem, *_, years = self.found[f'broken{number}']
                with self.assertRaises(funds.FundError) as refused:
                    solve({BROKEN[name]: True})  # how the Python reader gives an error to the resolver
                self.assertEqual((problem, years), (str(refused.exception), 0))

    def test_a_table_no_returns_could_have_is_named(self) -> None:
        """Test 6: the plan's own years stand, and the market runs name the table."""
        self.assertEqual((self.found['forced'][0], self.found['forced'][5]), ('', layout.DAMAGED))
        self.assertEqual((self.found['alike'][0], self.found['alike'][5]), ('', 'OK'))

    def test_what_to_know_of_a_fund_is_named(self) -> None:
        """S7 and test 18: a figure of the person's own, borrowed history, the assumed return and an own fund."""
        problem, note, *printed = self.found['noted']
        self.assertEqual(problem, '')
        for text in ('VTI: Your return (listed: 7.50%).', 'VBIL: Borrowed history: 57 months from SGOV.',
                     'VGSH: Its return is that of T-bills, probably low.', 'OWNX: Your own fund. Moves like VTI at 0.95.'):
            self.assertIn(text, str(note))
        self.assertNotIn('BND:', str(note))
        for text, line in zip(('VTI (*, your figures)', 'VBIL (*, borrowed history)', 'VGSH (*, return of T-bills)', 'OWNX (*, your own fund)', 'BND (*%)'),
                              printed):
            before, after = text.split('*')
            self.assertTrue(str(line).startswith(before) and str(line).rstrip().endswith(after), line)
        self.assertEqual(printed[5:], [''] * 5)
        self.assertEqual(self.found['unnoted'], ('', ''))
        self.assertNotIn('T-bills', str(self.found['vgsh-return'][1]) + str(self.found['vgsh-return'][2]))
        self.assertEqual(self.found['number-ticker'][0], 'Type the ticker as text. Put an apostrophe before a number.')

    def test_a_changed_state_tax_answer_is_named_on_the_sheet_and_in_print(self) -> None:
        """T9: each answer that is not the listed one, and each own fund marked Y. The listed answer is said beside the fund alone."""
        problem, note, *rest = self.found['state-tax']
        self.assertEqual(problem, '')
        left_out = 'In a taxable account its interest has no state tax.'
        for text in ('VBIL: Your state-tax answer: N (listed: Y).', 'BND: Your state-tax answer: Y (listed: N). Y is only for a fund of US Treasuries.',
                     f'Moves like VTI at 0.95. {left_out}'):
            self.assertIn(text, str(note))
        self.assertEqual(str(note).count(left_out), 1)
        for line, tag in zip(rest[:5], ('your figures', 'your figures, borrowed history', 'return of T-bills', 'your own fund, state-tax exempt', 'your figures')):
            self.assertTrue(str(line).rstrip().endswith(f', {tag})'), line)
        self.assertEqual([left_out in str(status) for status in rest[5:]], [False, True, True, True])

    def test_the_note_on_the_loss_tests_counts_accounts_with_money(self) -> None:
        """R9: stocks in an account that never holds money change no test."""
        self.assertEqual([self.found[label][0] for label in ('no-stock', 'stock-in-an-empty-account', 'stock-in-an-account-with-money')], [1, 1, 0])

    def test_each_entry_and_only_an_entry_makes_the_results_old(self) -> None:
        """S5, S9 and test 17: both contexts change with every cell an engine reads. History and names change neither."""
        for label in ('kept', 'kept-at-the-end'):
            self.assertEqual(self.found[label], (8, 1), label)
        wrong = {}
        for label, (place, read_by_an_engine) in self.edits().items():
            base, market = self.found[label]
            if (base == 8, market == 1) != (not read_by_an_engine, not read_by_an_engine):
                wrong[f'{place[0]}!{place[1]}'] = (base, market)
        self.assertEqual(wrong, {})
        self.assertEqual(self.found['correlation'][1], 0)


if __name__ == '__main__':
    unittest.main()

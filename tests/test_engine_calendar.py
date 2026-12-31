"""K6. A failed facts calendar must leave the last complete transaction intact in Calc."""

from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch

import base_population
import calc_binary
import candidate_layout
from conversion_reference import DEFAULT, DETAIL, PLACES, detail_cells
from conversion_transaction import segments
import engine_candidate_workbook as candidate
import engine_fixture as fixture
import engine_fixture_workbook as saved
import engine_parity as parity
import engine_state_calc as calc
from input_order import ENTRIES, ROWS
import market_transaction as market
from risk_engine.plan_inputs import load_plan_inputs

STATE = 'Engine_State'
RANGES = (
    f'Plan Inputs!{ENTRIES["D14"]}', '?Inputs!B14', '?Inputs!B70:B71', '?Report_Data!Q2',
    '?Engine_State!B2:B4', 'Engine_State!B6:B10', '?Engine_State!B13:I13', 'Engine_State!B14:I14',
    '?Engine_State!B101:B102', 'Engine_State!B105:J105', f'{DETAIL}!{PLACES[0]}:{PLACES[-1]}',
    *(f'{sheet}!A5:{columns[-1][0]}130' for sheet, columns in candidate_layout.headers().items()),
)
FAILURE = 'call CalculatePlan -> failed|Calculation stopped. The CPI cannot be represented. Year 2078.'
DONE = 'call CalculatePlan -> done|'
# Calc can read only the on/off protection flag. Require those flags separately on every capture.
PLAIN = 'The detailed protection settings of {} sheets could not be read, so they were protected again without them.'
BANNER = 'Results are out of date. Calculate.'


def commands() -> list[str]:
    """Exercise the same document throughout. Capture each edit before the next calculation."""
    areas = ' '.join(area.replace(' ', '_') for area in RANGES)
    return [
        'call CalculatePlan', 'phases initial', f'capture initial {areas}',
        f'plan 4 {ROWS[14]} n {fixture.encode(-.999999)}', f'capture edited {areas}',
        'call CalculatePlan', 'phases rejected', f'capture rejected {areas}',
        f'plan 4 {ROWS[14]} n {fixture.encode(.025)}', f'capture restored {areas}',
        'call CalculatePlan', 'phases retry', f'capture retry {areas}',
    ]


def install(profile: Path) -> None:
    """Add read-only phase diagnostics and sheet name aliases to the disposable test driver."""
    original = parity.install_profile

    def extend(path: Path, modules: dict[str, str]) -> None:
        """Leave the production macros and all numeric transport unchanged."""
        driver = modules['EngineStateDriver']
        capture = '        Case "capture"'
        if driver.count(capture) != 1:
            raise ValueError('Missing the Calc capture command.')
        driver = driver.replace(capture, '''        Case "phases"
            LogLine textLine & " " & CallEngine("EngineRunner", "EngineRunner_LastPhases", none)
        Case "capture"
            Dim areaIndex As Long
            For areaIndex = 2 To UBound(words)
                words(areaIndex) = Replace(words(areaIndex), "Plan_Inputs!", "Plan Inputs!")
                words(areaIndex) = Replace(words(areaIndex), "Conversion_Detail!", "Conversion Detail!")
            Next areaIndex''')
        original(path, {**modules, 'EngineStateDriver': driver})

    with patch.object(parity, 'install_profile', extend):
        calc_binary.install(profile, market=True)


def expected_rows(book: Path) -> market.Cells:
    """Independently price every base and comparison slot of the default Texas plan."""
    inputs = load_plan_inputs(book)
    view, _ = base_population.price(inputs)
    detail = detail_cells(inputs)
    if view.rows != 60 or len(view.cells) != 58968 or len(detail) != 1210 or inputs.values[14] != .025:
        raise ValueError('Expected the ordinary Texas plan and both complete report grids.')
    rows = {(s, f'{c}{r}'): v for (s, r, c), v in view.cells.items() if v is not None}
    rows.update({key: v for key, v in detail.items() if v is not None})
    return rows


class CalendarRecovery(TestCase):
    """Prove rejection occurs before either stored context or report grid changes."""

    def test_refuse_unrepresentable_cpi_and_restore(self) -> None:
        """Require exact cached statuses, no failed cleanup, and a successful retry after restoration."""
        book = candidate.candidate(build=False)
        flags = saved.read_protection(book)
        self.assertTrue(flags and all(flags.values()))
        expected = expected_rows(book)
        with TemporaryDirectory(prefix='calendar-recovery-') as temp:
            profile, folder = Path(temp) / 'profile', Path(temp) / 'captured'
            ready = parity.create_profile(profile)
            self.assertEqual(ready.status, 'done', ready)
            install(profile)
            run = calc.run_commands(profile, book, folder, commands(), limit=900)
            self.assertEqual(run.outcome.status, 'done', run.outcome)
            initial, first, failure, second, retry, third = run.results
            self.assertIn(initial, (DONE, DONE + PLAIN.format(8) + '  ' + PLAIN.format(2)))
            self.assertIn(retry, (DONE, DONE + PLAIN.format(2)))
            self.assertEqual(failure, FAILURE)
            self.assertEqual((first, second, third), (
                'phases initial base=done;compare=done', 'phases rejected base=failed;compare=not run',
                'phases retry base=skipped;compare=done'))
            initial_live: tuple[str | float, ...] = ()
            edited_live: tuple[str | float, ...] = ()
            for tag in ('initial', 'edited', 'rejected', 'restored', 'retry'):
                stale = tag in ('edited', 'rejected')
                lines = (folder / (tag + '.txt')).read_text('ascii').splitlines()
                protection, cells = market.parse(lines, RANGES)
                self.assertEqual(protection, 'protected ' + '1' * len(flags), tag)
                live = tuple(cells[STATE, c + '13'] for c in 'BCDEFGHI')
                self.assertTrue(all(isinstance(x, str) and x for x in live))
                if tag == 'initial':
                    initial_live = live
                    for col, chunk in zip('BCDEFGHI', live, strict=True):
                        expected[STATE, col + '14'] = expected[STATE, col + '105'] = chunk
                    expected[STATE, 'J105'] = ''.join(segments(DEFAULT))
                elif tag == 'edited':
                    edited_live = live
                    self.assertNotEqual(edited_live, initial_live)
                self.assertEqual(live, edited_live if stale else initial_live, tag)
                rate = -.999999 if stale else .025
                status = 'stale' if stale else 'current'
                snapshot = expected | {
                    ('Plan Inputs', ENTRIES['D14']): rate, ('Inputs', 'B14'): rate, ('Inputs', 'B70'): 61.,
                    ('Inputs', 'B71'): 'OK', ('Report_Data', 'Q2'): 0. if stale else 61.,
                    (STATE, 'B2'): status, (STATE, 'B4'): 61., (STATE, 'B8'): 61.,
                    (STATE, 'B9'): 35., (STATE, 'B10'): 95., (STATE, 'B101'): status,
                    **{(STATE, c + '13'): v for c, v in zip('BCDEFGHI', live, strict=True)},
                }
                if stale:
                    snapshot[STATE, 'B3'] = snapshot[STATE, 'B102'] = BANNER
                market.identical(tag, snapshot, cells)

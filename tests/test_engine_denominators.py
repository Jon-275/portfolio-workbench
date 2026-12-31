"""K6. Inspect denominator edits on a single disposable copy before and after Calculate."""
from __future__ import annotations

from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch

import engine_candidate_workbook as candidate
import engine_parity as parity
import calc_binary
import engine_fixture as fixture
import engine_state_calc as calc
from input_order import ENTRIES, ROWS
import market_transaction as market
from reader_refusal_census_cases import RATE, REFERENCE
from risk_engine import ledger

# The inactive columns stay at zero throughout. The active profile retires at 60.
STEPS = (
    ('initial', {'E41': 0., 'F62': 0.}, 95, .04, 84600., 'OK'),
    ('rate', {'D41': 0.}, 95, 0., 84600., RATE),
    ('working', {'D41': .04, 'D53': 59., 'D62': 0.}, 59, .04, 0., 'OK'),
    ('retirement', {'D53': 60.}, 60, .04, 0., REFERENCE),
    ('recovered', {'D62': 84600.}, 60, .04, 84600., 'OK'),
)
INDEX = ledger.PROJECTION_INFLATION_INDEX.column + '30'
TARGET = ledger.PROJECTION_FI_TARGET.column + '5'
MAGI = ledger.PROJECTION_ACA_MAGI.column + '30'
WORKING = ledger.PROJECTION_MAGI_TO_FPL.column + '29'
RETIRED = ledger.PROJECTION_MAGI_TO_FPL.column + '30'
PLACES = (ENTRIES['D53'], f"{ENTRIES['D41']}:{ENTRIES['E41']}", ENTRIES['D62'], ENTRIES['F62'])
AREAS = ('?Summary!B8', *(f'Plan Inputs!{area}' for area in PLACES),
         '?Inputs!B70:B71', '?Engine_State!B2', 'Engine_State!B14:I14',
         '?Planning Metrics!B8', '?Planning Metrics!B17', '?Planning Metrics!B23',
         f'Projection!{INDEX}', f'Projection!{TARGET}:{RETIRED}')


class DenominatorTransitions(TestCase):
    """Inspect the real formulas and the corresponding published ledger in memory."""

    def test_edited_plan_withholds_both_undefined_results_and_recovers(self) -> None:
        book = candidate.candidate(build=False)
        with TemporaryDirectory(prefix='denominators-') as temp:
            profile, folder = Path(temp) / 'profile', Path(temp) / 'captured'
            ready = parity.create_profile(profile)
            self.assertEqual(ready.status, 'done', ready)
            install(profile)
            run = calc.run_commands(profile, book, folder, commands(), limit=750)
            self.assertEqual(run.outcome.status, 'done', run.outcome)
            previous: market.Cells = {}
            flags = ''
            for line, (tag, _, end, rate, reference, prompt) in zip(run.results, STEPS, strict=True):
                valid = prompt == 'OK'
                if valid:
                    market.check_success(line, 'CalculatePlan')
                else:
                    self.assertEqual(line, f'call CalculatePlan -> failed|Calculation stopped. {prompt}')
                for name in ([tag] if valid else [tag + '-edit', tag]):
                    with self.subTest(step=name):
                        data = (folder / (name + '.txt')).read_text('ascii').splitlines()
                        protection, cells = market.parse(data, AREAS)
                        flags = flags or protection
                        self.assertEqual(protection, flags)
                        for address, expected in (('E41', 0.), ('F62', 0.), ('D53', end),
                                                  ('D41', rate), ('D62', reference)):
                            self.assertEqual(cells['Plan Inputs', ENTRIES[address]], expected)
                        self.assertEqual(cells['Inputs', 'B71'], prompt)
                        self.assertEqual(cells['Inputs', 'B70'], end - 34 if valid else 0)
                        self.assertEqual(cells['Engine_State', 'B2'], 'current' if valid else 'invalid')
                        if valid:
                            self.assertRegex(cells['Summary', 'B8'], r'^(Base plan covers spending and taxes through age |First shortfall at age )')
                        else:
                            self.assertNotIn(('Summary', 'B8'), cells)
                        committed = {k: v for k, v in cells.items() if k[0] == 'Projection'
                                     or k[0] == 'Engine_State' and k[1].endswith('14')}
                        if valid:
                            self.assertTrue(all(cells['Engine_State', c + '14'] for c in 'BCDEFGHI'))
                            self.assertEqual(cells['Planning Metrics', 'B8'], 54000. / rate)
                            self.assertEqual(cells['Projection', TARGET], cells['Planning Metrics', 'B8'])
                            self.assertEqual(cells['Projection', WORKING], 0.)
                            if end < 60:
                                self.assertNotIn(('Projection', RETIRED), cells)
                            else:
                                magi, index = cells['Projection', MAGI], cells['Projection', INDEX]
                                if not isinstance(magi, float) or not isinstance(index, float):
                                    self.fail('Expected numeric income and inflation index.')
                                ratio = magi / (reference * index) * 4
                                self.assertGreater(ratio, 0.)
                                self.assertEqual(cells['Projection', RETIRED], ratio)
                            previous = committed
                        else:
                            self.assertTrue(previous)
                            market.identical(name, previous, committed)
                            for address in ('B8', 'B17', 'B23'):
                                self.assertNotIn(('Planning Metrics', address), cells)


def commands() -> list[str]:
    """The unmodified plan command recalculates after each edit, before CalculatePlan runs."""
    script = []
    ranges = ' '.join(area.replace(' ', '_') for area in AREAS)
    for tag, edits, _, _, _, prompt in STEPS:
        for address, value in edits.items():
            column = 4 + 'DEF'.index(address[0])
            script.append(f'plan {column} {ROWS[int(address[1:])]} n {fixture.encode(value)}')
        if prompt != 'OK':
            script.append(f'capture {tag}-edit {ranges}')
        script.extend(('call CalculatePlan', f'capture {tag} {ranges}'))
    return script


def install(profile: Path) -> None:
    """Allow spaced sheet names in the existing capture command. Keep workbook code untouched."""
    base = parity.install_profile

    def aliases(path: Path, modules: dict[str, str]) -> None:
        """Translate only the two capture sheet names containing spaces."""
        driver = modules['EngineStateDriver']
        anchor = '        Case "capture"'
        if driver.count(anchor) != 1:
            raise ValueError('Missing the Calc capture command.')
        extra = '''
            Dim areaIndex As Long
            For areaIndex = 2 To UBound(words)
                words(areaIndex) = Replace(words(areaIndex), "Plan_Inputs!", "Plan Inputs!")
                words(areaIndex) = Replace(words(areaIndex), "Planning_Metrics!", "Planning Metrics!")
            Next areaIndex'''
        base(path, {**modules, 'EngineStateDriver': driver.replace(anchor, anchor + extra)})

    with patch.object(parity, 'install_profile', aliases):
        calc_binary.install(profile, market=True)

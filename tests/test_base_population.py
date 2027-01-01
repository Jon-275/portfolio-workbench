"""Joined reader and publication evidence for the example and twelve state cases."""

from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import base_population as population
from engine_fixture import encode_cell


class Population(unittest.TestCase):
    def test_coverage(self) -> None:
        """No substituted or duplicated case may stand in for a missing state/profile."""
        self.assertEqual(set(population.cases()), {'texas-example'} | {
            state + '-' + profile for state in ('ca', 'tx', 'fl', 'ks', 'mo', 'or') for profile in ('single', 'joint')})
        # Each case is compared with the start age of required withdrawals it enters, or with a blank.
        entered = {name: population.recorded_inputs(name).values[67] for name in population.cases()}
        self.assertEqual(entered, dict.fromkeys(population.cases())
                         | {'ks-single': 73, 'ks-joint': 73, 'or-single': 75, 'or-joint': 75})

    def test_checks_detect_missing_cases_and_bad_cells(self) -> None:
        """A complete run covers every ledger and loaded field, including the opening."""
        reports = [dict(name=name, cells=58968, years={'ks': 4, 'or': 36}.get(name[:2], 60),
                        loaded=3411, comparison_cells=1210 if population.compares() else 0,
                        by_sheet={s: 126 * len(c) for s, c in population.candidate_layout.headers().items()},
                        types={'n': 58968}, differing=0) for name in population.cases()]
        population.require_full(reports)
        for changed in (reports[:-1], [*reports[:-1], reports[0]],
                        *([dict(reports[0], **patch), *reports[1:]] for patch in (
                            dict(comparison_cells=1209), dict(cells=52163), dict(years=61), dict(differing=1), dict(loaded=2356),
                            dict(by_sheet={}), dict(types={'n': 1})))):
            with self.assertRaises(ValueError):
                population.require_full(changed)

    def test_published_returns_and_funding_identity(self) -> None:
        """Check actual amounts independently of the rectangle test, including false blanks and reasons."""
        inputs = population.python_baseline_model.inputs(population.baseline.read('texas-example'))
        view, path = population.price(inputs)
        receipt = population.financial_checks(view.cells, path)
        self.assertEqual(receipt['blank_returns'], 1)
        self.assertEqual(sum(receipt['legal'].values()), len(path.years))
        names = {name.split('.', 1)[1]: field.column for name, field in population.ledger.BY_NAME.items()
                 if field.sheet == 'Funding_Detail'}
        for key, wrong in [(('Projection', 6, 'BP'), 0.), (('Projection', 7, 'BP'), 5.),
                           (('Funding_Detail', 5, names['shortfall_reason']), 'between whole dollars'),
                           (('Funding_Detail', 5, names['local_quotes_all_passes']), -1.)]:
            with self.subTest(key=key), self.assertRaises(ValueError):
                population.financial_checks({**view.cells, key: wrong}, path)

    def test_published_shape_is_literal(self) -> None:
        shape = {('Engine_State', f'B{i}'): (v, None) for i, v in enumerate((61, 35, 95), 8)}
        population.check_shape(shape, 60, 35, 95)
        for row, wrong in ((6, (None, 'IF(FALSE,0,"")')), (7, ('', None)), (8, (61, '60+1')),
                           (9, (34, None)), (10, ('95', None))):
            with self.assertRaises(ValueError):
                population.check_shape({**shape, ('Engine_State', f'B{row}'): wrong}, 60, 35, 95)

    def test_checked_cells(self) -> None:
        """Check types as well as amounts and read every blank and every trailing element."""
        keys = [('Example', 5, 'A'), ('Example', 5, 'B'), ('Example', 5, 'C')]
        expected = dict(zip(keys, (0., '0', None), strict=True))
        good = [encode_cell(v) for v in expected.values()]
        with TemporaryDirectory() as temp:
            file = Path(temp) / 'sample.txt'
            file.write_text('\n'.join(good) + '\n')
            self.assertEqual(population.rectangle(file, keys, expected), expected)
            for spoiled in (good[::-1], good[:-1], good + ['b'], [good[1], good[0], 'b'],
                            [encode_cell(-0.), good[1], 'b']):
                file.write_text('\n'.join(spoiled) + '\n')
                with self.assertRaises(ValueError):
                    population.rectangle(file, keys, expected)

    def test_whole_copy(self) -> None:
        """Formula caches may change. Changed formulas, unrelated values and new cells must fail."""
        key = ('Other', 'Z9')
        original = {key: (12., 'A1+1'), ('Other', 'A1'): (11., None)}
        cached = {**original, key: (42., 'A1+1')}
        self.assertEqual(population.unchanged(original, cached, set()), 2)
        for after in ({**cached, key: (12., 'A1+2')}, {**cached, ('Other', 'A1'): (11.5, None)},
                      {**cached, ('Other', 'X3'): (2., None)}, {}):
            with self.assertRaises(ValueError):
                population.unchanged(original, after, set())

    def test_only_the_two_phase_runner_extends_the_permitted_cells(self) -> None:
        """A partially connected runner cannot silently select the earlier baseline."""
        phase = 'Public Function EngineRunner_LastPhases() As String'
        call = 'note = EngineCompare_Block(kinds, values, ledgers)'
        self.assertFalse(population.compares('Public Sub CalculatePlan()'))
        self.assertTrue(population.compares(phase + '\n    ' + call))
        for broken in (phase, call, phase + '\n    ' + call + '\n    ' + call):
            with self.assertRaises(ValueError):
                population.compares(broken)

    def test_conversion_state_and_preserved_prior(self) -> None:
        """An empty amount, cached formula, one-bit change, wrong context or false-current state fails."""
        state, detail = 'Engine_State', 'Conversion Detail'
        desired = {(detail, f'{col}{row}'): None for row in range(5, 60) for col in 'ABCDEFGHIJKLMNOPQRSTUV'}
        desired.update({(detail, 'C5'): 'Funded', (detail, 'A5'): 1.})
        cells = {key: (value, None) for key, value in desired.items()}
        cells[state, 'B101'] = ('current', 'status')
        cells[state, 'B2'] = ('current', 'base')
        key = ''.join(f'vn{v:.14E}|' for v in (0., 0., 250000.))
        for col in 'BCDEFGHIJ':
            value = key if col == 'J' else 'chunk' + col
            cells[state, col + '105'] = (value, None)
            cells[state, col + '104'] = (value, 'context')
            if col != 'J':
                cells[state, col + '14'] = (value, None)
        zero = (None, None)
        before = {(state, 'B101'): ('none', 'status')}
        population.empty_comparison(before, desired)
        prior = population.check_comparison(cells, desired, 'current')
        self.assertEqual(len(prior), 1219)
        changed = []
        rounded = {**cells, (detail, 'A5'): (1.0000000000000002, None)}
        population.check_comparison(rounded, desired, 'current', calc_changes=changed)
        self.assertEqual(changed, [f'{detail}!A5: 1.0 saved as 1.0000000000000002'])
        for k, wrong in (((detail, 'A5'), (1.0000000000000002, None)), ((detail, 'C5'), zero),
                         ((detail, 'A56'), (0., None)), ((detail, 'C5'), ('Funded', 'x')),
                         ((state, 'J105'), ('unrelated', None)), ((state, 'C105'), ('chunkC', 'x')),
                         ((state, 'B101'), ('stale', 'status'))):
            with self.subTest(key=k), self.assertRaises(ValueError):
                population.check_comparison({**cells, k: wrong}, desired, 'current')
        with self.assertRaises(ValueError):
            population.empty_comparison({**before, (detail, 'B22'): (1., None)}, desired)
        cells[state, 'B101'] = ('stale', 'status')
        cells[state, 'B2'] = ('none', 'base')
        cells[state, 'C14'] = zero
        cells[state, 'C104'] = ('changed', 'context')
        self.assertEqual(population.check_comparison(cells, desired, 'stale', prior), prior)
        with self.assertRaises(ValueError):
            population.check_comparison({**cells, (state, 'C105'): ('changed', None)}, desired, 'stale', prior)

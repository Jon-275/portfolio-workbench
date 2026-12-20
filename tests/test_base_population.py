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

    def test_checks_detect_missing_cases_and_bad_cells(self) -> None:
        """A complete run covers every ledger and loaded field, including the opening."""
        reports = [dict(name=name, cells=52164, years={'ks': 4, 'or': 36}.get(name[:2], 60),
                        loaded=2357, by_sheet={s: 126 * len(c) for s, c in population.candidate_layout.headers().items()},
                        types={'n': 52164}, differing=0) for name in population.cases()]
        population.require_full(reports)
        for changed in (reports[:-1], [*reports[:-1], reports[0]],
                        *([dict(reports[0], **patch), *reports[1:]] for patch in (
                            dict(cells=52163), dict(years=61), dict(differing=1), dict(loaded=2356),
                            dict(by_sheet={}), dict(types={'n': 1})))):
            with self.assertRaises(ValueError):
                population.require_full(changed)

    def test_published_returns_and_funding_identity(self) -> None:
        """Check actual amounts independently of the rectangle test, including false blanks and reasons."""
        inputs = population.saved_ledger.plan_inputs(population.baseline.read('texas-example'))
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

"""Independent visible-selector, summary and active-year controls. No host started here."""
from unittest import TestCase

import conversion_transaction_visible as visible
import engine_fixture as fixture


class Visible(TestCase):
    @classmethod
    def setUpClass(cls):
        cls.cases = visible.cases()
        cls.answers = {name: visible.reference(name) for name in cls.cases}

    def test_all_originals_and_one_nonzero_active_conversion(self):
        self.assertEqual(set(self.cases), {'texas-example', 'active-positive', *(f'{state}-{filing}'
            for state in ('ca', 'fl', 'ks', 'or', 'mo', 'tx') for filing in ('single', 'joint'))})
        for name, answer in self.answers.items():
            with self.subTest(name=name):
                detail = answer.detail
                self.assertEqual(detail['A58'], answer.visible['B6'] + 4)
                self.assertEqual(detail['B58'], answer.visible['B8'])
                self.assertEqual(detail['C58'], answer.visible['B9'])
                amount = 10000. if name == 'active-positive' else 0.
                for actual in (answer.request[1], detail['A57'], detail['B57'], answer.visible['B16'],
                               answer.visible['B24'], answer.visible['C24']):
                    self.assertEqual(float(actual).hex(), amount.hex())
                self.assertEqual(answer.visible['B17'], answer.visible['B25'])
                self.assertEqual(answer.visible['B38'] + answer.visible['B39'], 51.)
                self.assertTrue(all(f'{col}{row}' in answer.visible for col in 'BCD' for row in range(24, 30)))
        active = self.answers['active-positive']
        self.assertEqual(active.visible['B17'], active.detail['Q57'])
        self.assertEqual(active.visible['C31'], 'Funded')
        self.assertTrue(all(active.visible[f'D{i}'] == 0 for i in range(24, 30)))
        self.assertNotEqual(active.visible['B10'], self.answers['texas-example'].visible['B10'])

    def test_mutants_cannot_hide_in_equal_setup_and_summary(self):
        answer = self.answers['active-positive']
        cells = visible.expected_cells(answer, [f'context-{i}' for i in range(8)])
        detail = [fixture.encode_cell(answer.detail.get(p)) for p in visible.cv.PLACES]
        visible.check(answer, cells, detail)
        for place in ('B6', 'B8', 'B9', 'B10', 'B11', 'B16', 'B17', 'B24', 'D29', 'C31', 'B35', 'B37', 'B38', 'B40'):
            with self.subTest(place=place), self.assertRaises(ValueError):
                visible.check(answer, {**cells, (visible.cv.TARGET, place): 'wrong'}, detail)
        for place in ('A57', 'B57', 'Q57', 'A58', 'B58', 'C58', 'G59', 'R59'):
            changed = detail[:]
            changed[visible.cv.PLACES.index(place)] = fixture.encode_cell(-7.)
            with self.subTest(place=place), self.assertRaises(ValueError):
                visible.check(answer, cells, changed)
        with self.assertRaises(ValueError):
            visible.check(answer, {**cells, (visible.cv.STATE, 'C103'): 'vn0.00000000000000E+00|'}, detail)
        with self.assertRaises(ValueError):
            visible.check(answer, {**cells, (visible.cv.STATE, 'E14'): 'old'}, detail)

    def test_context_precision_precedes_pricing(self):
        from engine_context import segment
        self.assertIsNone(segment(20000.000000000004))
        self.assertIsNone(segment(1000000000000.0001))
        self.assertIsNotNone(segment(1000000000001.))
        self.assertNotEqual(segment(False), segment(0.))

    def test_texas_refusals_leave_active_column_and_independent_grid(self):
        answers = visible.questions('texas-example')
        for tag, message in (('text', 'Enter a nonnegative amount'), ('above', 'B21 exceeds $1 trillion')):
            answer = answers[tag]
            self.assertEqual(answer.visible['C31'], message)
            for row in range(24, 30):
                key = f'B{row}'
                self.assertEqual(answer.visible[key], answers['active'].visible[key])
                self.assertNotIn(f'C{row}', answer.visible)
                self.assertNotIn(f'D{row}', answer.visible)
            self.assertEqual(answer.visible['B38'] + answer.visible['B39'], 51.)
        last = answers['last']
        self.assertEqual((last.visible['B9'], last.visible['B6'], last.detail['A58']), (95, 61, 65))
        self.assertNotIn('B35', last.visible)
        self.assertEqual(last.visible['C31'], 'Funded')
        script = visible.commands(answers)
        self.assertEqual(script.count(visible.cv.PUBLIC), 4)
        positive = visible.commands(visible.questions('active-positive'))
        self.assertEqual(positive[0], visible.cv.calc.command(('set', visible.cv.TARGET, 'B21', 10000)))
        self.assertIn('reports Conversion_Detail 5 59 1 22 active-detail.txt', positive)

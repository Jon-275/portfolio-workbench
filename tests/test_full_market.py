"""Challenge the typed full-batch transport without Excel or Calc."""
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch

import engine_fixture as fixture
import market_full as full
import parity_fields


class Transport(TestCase):
    def test_digest_and_layout(self) -> None:
        """The full mode describes the physical worksheet blocks, independent of record mode."""
        self.assertEqual(parity_fields.mode_fields('full'), full.FULL_FIELDS)
        self.assertNotEqual(full.FULL_FIELDS, parity_fields.RECORD_FIELDS)
        self.assertEqual(full.FULL_FIELDS[3], 'Risk_Data!Z9:Z14')
        self.assertEqual((full.ORIGINAL_SIZE, full.SIZE), (595820, 595823))
        self.assertEqual(full.MODES, ('normal', 'no-reuse', 'no-facts-reuse'))

    def test_only_a_complete_exact_answer_can_pass(self) -> None:
        """Old, partial, duplicate, imprecise or mistyped answers fail, including tail leaks."""
        with TemporaryDirectory() as tmp:
            folder = Path(tmp)
            numbers = {(1, 1, 0, 1): 1.25}
            texts = {(7, 1, 0, 1): 'mixed CASE'}
            line = fixture.ledger_line((1, 1, 0, 1), 1.25)
            good = {'done': 'done\n', 'answered': '5\n', 'numbers': line, 'texts': '7 1 1 mixed CASE\n'}
            with patch.object(full, '_expected', return_value=(numbers, texts)):
                for name, value in [('done', 'failed'), ('answered', '6'), ('numbers', ''), ('numbers', line * 2),
                                    ('numbers', fixture.ledger_line((1, 1, 0, 1), 1.2500000000000002)),
                                    ('texts', '7 1 1 mixed case\n'), ('texts', good['texts'] * 2),
                                    ('texts', good['texts'] + '1 2033 285 extra\n'), ('error', 'failed')]:
                    for label, body in {**good, name: value}.items():
                        (folder / f'{label}.txt').write_text(body, encoding='ascii')
                    with self.subTest(name=name, value=value), self.assertRaises(ValueError):
                        full.verify(folder, 5, None)
                (folder / 'error.txt').unlink()
                self.assertEqual(full.verify(folder, 5, None), 595823)


class RankPersistence(TestCase):
    """A valid save can change both the ending cents and which tied trial sorts first."""

    def test_raw_selection_survives_a_real_half_cent_crossing(self) -> None:
        import python_baseline
        from risk_engine.plan_inputs import load_plan_inputs
        from risk_engine.report import ending_cents
        from v170_precision import saved_precision

        plan = load_plan_inputs(python_baseline.WORKBOOK, overrides={
            'Plan Inputs': {'D15': 36}, 'Risk_Settings': {'B29': 2, 'B30': 19, 'B31': 1.77866056326401e-06}})
        numbers, labels = full._expected(plan)
        endings = [numbers[1, i, 0, 6] for i in (1, 2)]
        self.assertEqual(list(map(ending_cents, endings)), [6737232, 6737231])
        self.assertEqual([ending_cents(saved_precision(x)) for x in endings], [6737232, 6737232])
        self.assertEqual([numbers[6, i, 0, 1] for i in (1, 2, 3)], [2, 1, 1])
        self.assertEqual([numbers[4, i, 0, 1] for i in (4, 5, 6)], [2, 1, 1])
        with TemporaryDirectory() as tmp:
            folder = Path(tmp)
            (folder / 'done.txt').write_text('done')
            (folder / 'answered.txt').write_text('2')
            (folder / 'texts.txt').write_text(''.join(f'{slot} {row} {col} {value}\n'
                                                      for (slot, row, _, col), value in labels.items()))
            for bad in (None, 1., 0., 1.5, 3., 2.):
                changed = dict(numbers)
                if bad is None:
                    del changed[4, 4, 0, 1]
                else:
                    changed[4, 4, 0, 1] = bad
                (folder / 'numbers.txt').write_text(''.join(fixture.ledger_line(k, v) for k, v in changed.items()))
                if bad == 2.:
                    self.assertEqual(full.verify(folder, 2, plan), 595823)
                else:
                    with self.subTest(bad=bad), self.assertRaises(ValueError):
                        full.verify(folder, 2, plan)

    def test_only_current_committed_ids_select_the_twenty_columns(self) -> None:
        from zipfile import ZipFile
        from lxml import etree
        import engine_market_ranks as ranks
        import python_baseline
        from workbook_formulas import X
        from xlsx_values import sheet_parts

        with ZipFile(python_baseline.WORKBOOK) as book:
            data = book.read(sheet_parts(book)['Risk_Data'])
        root = etree.fromstring(data)
        cells = {c.get('r'): c for c in root.iter(X + 'c')}
        # Parent replaces the release Z1 before running this candidate-only transformation.
        cells['Z1'].find(X + 'f').text = 'AND(Z41:Z43)'
        ranks.apply(root)
        cells = {c.get('r'): c for c in root.iter(X + 'c')}
        self.assertEqual(len(ranks.rank_checks()), 3)
        for i, check in enumerate(ranks.rank_checks()):
            z = f'$Z${i+12}'
            self.assertFalse(len(cells[f'Z{i+12}']))
            for token in (f'ISNUMBER({z})', f'SIGN({z}-INT({z}))=0', f'{z}>=1', f'{z}<=$Z$10',
                          f'Funding_Path_Data!$A${i+8}', 'Risk_Trials!$A$8:$A$1007', 'ISFORMULA', 'IFERROR'):
                self.assertIn(token, check)
            for column in 'GHIJKLMNOPQRSTUVWXYZ':
                formula = cells[f'A{column}{i+5}'].findtext(X + 'f')
                self.assertTrue(formula.startswith('IF($Z$1="current",'))
                self.assertEqual(formula.count(z), 2)
                self.assertNotIn('MATCH(', formula)
        self.assertFalse(any('Risk_Trials!$KA$' in (f.text or '') for f in root.iter(X + 'f')))
        for address in ('AG5', 'AX6', 'AZ7', 'Z12', 'Z14'):
            dirty = etree.fromstring(data)
            dirty.find(f'.//{X}c[@r="Z1"]/{X}f').text = 'AND(Z41:Z43)'
            if address.startswith('Z'):
                etree.SubElement(dirty.find(f'.//{X}row[@r="{address[1:]}"]'), X + 'c', r=address)
            else:
                dirty.find(f'.//{X}c[@r="{address}"]/{X}f').text = '1'
            with self.subTest(address=address), self.assertRaises(ValueError):
                ranks.apply(dirty)

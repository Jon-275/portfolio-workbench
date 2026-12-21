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
        self.assertEqual(full.SIZE, 595820)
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
                self.assertEqual(full.verify(folder, 5, None), 595820)

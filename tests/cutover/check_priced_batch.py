"""K9-1 market reference move. Fixtures use one synthetic opening and one typed tape."""
from __future__ import annotations

from hashlib import sha256
import json
from types import SimpleNamespace
from unittest import TestCase

from openpyxl.utils.cell import get_column_letter

from risk_engine import market_batch as batch
from risk_engine.market_layout import funding_paths as funding, trial


class PricedBatch(TestCase):
    """Retain the exact tapes and positioned results without the formula generators."""

    def test_layout(self) -> None:
        """The pre-move record fields and the order of all 38 audit units are fixed."""
        labels = json.dumps([trial.FIELDS, funding.FIELDS], ensure_ascii=False)
        self.assertEqual(sha256(labels.encode()).hexdigest(),
                         '62624ab676d95679d874d75c1390fa2a35637b89f7a3735ff4636153d9076158')
        self.assertEqual((trial.SHEET, trial.FIRST, trial.LAST, trial.SIGNATURE), ('Risk_Trials', 8, 2040, 'JZ'))
        self.assertEqual((funding.DATA_SHEET, funding.FIRST_ROW, funding.LAST_ROW, funding.SIGNATURE),
                         ('Funding_Path_Data', 8, 10, 'GBH'))
        for record in (trial, funding):
            self.assertEqual(record.SIGNATURE, get_column_letter(record.SIGNATURE_COLUMN))

    def test_positioned_tape(self) -> None:
        """Original one-year fingerprints depend on the saved position and trial code."""
        tape = batch.MarketTapeReceipt()
        tape.record(0, 1, ((2027, 1.03),), ((.01, -.02, 0., .03),))
        self.assertEqual(tape.fingerprints(1), {
            'return_tape_sha256': 'e9f1b9408a592d88c5ade31ad1ce763aa1cadfd5e635f9ac19e015df0885a161',
            'inflation_tape_sha256': '839e16584ecaad18c7b7eb0ee8be9c2740f03e7772c59dcfa628d81feda766d2',
        })

    def test_opening_positions(self) -> None:
        """The opening includes all balances and its closing total with no cash flows."""
        opening = SimpleNamespace(year=2026, taxable=1., traditional=2., roth=(3., 4.), hsa=5.)
        row = batch._opening_year(SimpleNamespace(opening_age=45, opening_facts=opening))
        self.assertEqual(len(row), 38)
        self.assertEqual(row, (2026, 45, 1, *(0,) * 20, 1., 2., 7., 5., 15., *(0,) * 10))

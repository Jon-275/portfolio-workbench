"""Exercise the market reference writer with a small synthetic plan and no workbook host."""
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from unittest import TestCase
from unittest.mock import patch

from openpyxl import Workbook, load_workbook
from openpyxl.workbook.defined_name import DefinedName

import example_market as example
from risk_engine.market_batch import MarketTapeReceipt, RunSettings
from state_catalog import NATIVE_CONTEXT, NATIVE_SCHEMA

KEY = NATIVE_CONTEXT + 'synthetic'
STAMP = 46544.25


def draft(path: Path, edit: tuple[str, str, object] | None = None) -> None:
    """A current one-year base, no trial payload and an available live market key."""
    book = Workbook()
    del book['Sheet']
    for sheet in ('Engine_State', 'Risk_Data', 'Market_Paths', 'Risk_Trials', 'Funding_Path_Data', 'Path_Ledger'):
        book.create_sheet(sheet)
    for cell, value in {'B2': 'current', 'B5': 1, 'B8': 2, 'B9': 45, 'B10': 46, 'B13': 'a', 'B14': 'a'}.items():
        book['Engine_State'][cell] = value
    for cell, value in {'Z1': 'none', 'Z2': NATIVE_SCHEMA, 'Z5': 'incomplete', 'AB3': 0}.items():
        book['Risk_Data'][cell] = value
    book['Path_Ledger']['H3'] = 'none'
    for name, ref, value in [('Engine_LiveMarketContext', '$BB$3', KEY), ('Engine_MarketReady', '$AL$3', 'OK')]:
        book['Market_Paths'][ref] = value
        book.defined_names.add(DefinedName(name, attr_text=f'Market_Paths!{ref}'))
    if edit:
        sheet, cell, value = edit
        book[sheet][cell] = value
    book.save(path)
    book.close()


def rows() -> dict:
    """A single pair, the 33 stress positions and three histories sharing the same rank."""
    trials = {}
    for row, code in enumerate((1, 1001, *range(2001, 2014), *range(2101, 2114), *range(2201, 2208)), 8):
        trials.update({f'A{row}': code, f'B{row}': KEY, f'C{row}': 1, f'G{row}': 1.0000000000000002,
                       f'AB{row}': int(STAMP), f'JZ{row}': KEY})
    paths = {f'{col}{row}': value for col, value in [('A', 1), ('B', KEY), ('C', 1), ('GBH', KEY)]
             for row in (8, 9, 10)}
    return {'Risk_Trials': trials, 'Funding_Path_Data': paths, 'Risk_Data': {
        'Z6': 'complete', 'Z7': STAMP, 'Z8': KEY, 'Z9': 'Updated', 'Z10': 1, 'Z11': 13}}


class WriteMarket(TestCase):
    """The adapter calls the market engine once per input and writes a separate package."""

    def setUp(self) -> None:
        """Provide just the fields used outside the actual pricing functions."""
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.source, self.dest = (Path(temp.name) / name for name in ('in.xlsx', 'out.xlsx'))
        settings = SimpleNamespace(pairs=1, seed=13, volatility=.9, vary_inflation=True,
                                   inflation_sd=.01, persistence=.1, inflation_lower=-.02, inflation_upper=.05)
        inputs = SimpleNamespace(risk=settings, values={8: 45, 53: 46})
        self.enterContext(patch.object(example, 'read_plan_inputs', return_value=inputs))
        self.enterContext(patch.object(example, 'plan_facts'))
        self.model = self.enterContext(patch.object(example.NativeAnnualModel, 'from_facts'))
        self.price = self.enterContext(patch.object(example, 'build_captures', return_value=rows()))

    def test_reference(self) -> None:
        """Keep exact amounts, both signatures, first and last stress, all ranks and the timestamp."""
        draft(self.source)
        tape = MarketTapeReceipt()
        result = example.write_market(self.source, self.dest, timestamp=STAMP, tape=tape)
        self.price.assert_called_once_with(self.model.return_value, RunSettings(1, 13, .9, True, .01, .1, -.02, .05),
                                           46, KEY, STAMP, progress=None, tape=tape)
        self.assertEqual((result.outcomes, result.rank_ids), (35, (1, 1, 1)))
        book = load_workbook(self.dest, read_only=True, data_only=True)
        try:
            for name, cells in rows().items():
                for address, expected in cells.items():
                    self.assertEqual(book[name][address].value, expected, f'{name}!{address}')
            self.assertEqual(tuple(book['Risk_Data'][f'Z{row}'].value for row in (12, 13, 14)), result.rank_ids)
        finally:
            book.close()

    def test_selectors_follow_replay_order(self) -> None:
        """Publish the three saved rank IDs without sorting or recomputing rounded returns."""
        draft(self.source)
        example.read_plan_inputs.return_value.risk.pairs = 3
        self.price.return_value['Funding_Path_Data'].update(A8=3, A9=1, A10=2)
        example.write_market(self.source, self.dest, timestamp=STAMP)
        book = load_workbook(self.dest, read_only=True, data_only=False)
        try:
            self.assertEqual(tuple(book['Risk_Data'][f'Z{row}'].value for row in (12, 13, 14)), (3, 1, 2))
        finally:
            book.close()

    def test_unclean_base(self) -> None:
        """A stale base, a wrong key or any previous result blocks pricing."""
        for edit in [('Engine_State', 'B2', 'stale'), ('Engine_State', 'B14', 'other'),
                     ('Market_Paths', 'AL3', 'invalid'), ('Market_Paths', 'BB3', None),
                     ('Risk_Trials', 'JZ2040', 1), ('Risk_Data', 'Z12', 1),
                     ('Funding_Path_Data', 'GBH10', 1), ('Path_Ledger', 'K3', 1)]:
            with self.subTest(edit=edit):
                draft(self.source, edit)
                with self.assertRaises(ValueError):
                    example.write_market(self.source, self.dest, timestamp=STAMP)
                self.assertFalse(self.dest.exists())
        self.price.assert_not_called()

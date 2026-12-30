"""Empty market release evidence and failed-run restoration at the engine transition."""
from pathlib import Path
from unittest import TestCase

import check_workbook_commit as audit
from xlsx_read import Cell, Sheet, address_parts


def saved() -> dict[str, Sheet]:
    """Sparse synthetic snapshot using the same data-only reader as the commit check."""
    book = {name: Sheet(name) for name in ('Risk_Data', 'Summary', 'Risk Results', 'Risk_Trials',
                                          'Funding_Path_Data', 'Path_Ledger')}
    for sheet, entries in [('Risk_Data', {'Z1': 'none', 'Z5': 'incomplete', 'AB3': 0, 'BB2': None}),
                           ('Summary', {'B31': audit.NOT_RUN, 'K24': None}),
                           ('Risk Results', {'B3': audit.NOT_RUN, 'N5': None}),
                           ('Path_Ledger', {'H3': 'none'})]:
        for address, value in entries.items():
            row, col = address_parts(address)
            book[sheet].rows.setdefault(row, {})[col] = Cell(address, value, 'str', 'formula')
    return book


class EmptyMarket(TestCase):
    """Check the fresh market boundary without creating a package or running a host."""

    def test_engine(self) -> None:
        """An empty status alone cannot certify partial output."""
        audit._audit_empty_results(saved(), engine=True)
        for name, ref in [('Risk_Data', 'Z1'), ('Risk_Data', 'Z14'), ('Risk_Trials', 'JZ2040'),
                          ('Funding_Path_Data', 'GBH10'), ('Path_Ledger', 'K3'), ('Path_Ledger', 'H131')]:
            book = saved()
            row, col = address_parts(ref)
            book[name].rows.setdefault(row, {})[col] = Cell(ref, 'missing', 'str', 'formula' if ref == 'Z1' else None)
            with self.subTest(ref=ref), self.assertRaises(ValueError):
                audit._audit_empty_results(book, engine=True)

    def test_writer(self) -> None:
        """After checking the physical key, only the safe market statuses confirm clearing."""
        source = (Path(audit.ROOT) / 'tools/vba/engine/EngineWriter.bas').read_text('ascii')
        body = source.split('Private Sub RequireMarketCleared()', 1)[1].split('End Sub', 1)[0]
        self.assertIn('If Not IsEmpty(NamedContext().Value2) Then Refuse', body)
        self.assertIn('If status <> "none" And status <> "missing" And status <> "stale" And status <> "invalid" Then Refuse', body)

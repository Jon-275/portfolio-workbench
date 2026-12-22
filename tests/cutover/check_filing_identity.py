"""Focused offline controls for the engine filing and market identity check."""
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch

from filing_risk_identity import FILING_SELECTOR_FORMULAS, FilingRiskIdentity
import input_order
import native_filing_identity_acceptance as filing
import state_catalog
from xlsx_read import Cell, Sheet, address_parts


class FilingIdentity(TestCase):
    """Use sparse cells to exercise the ordered editor and stale cache mutations."""

    def test_selection(self) -> None:
        """A different inactive return is harmless. A stale active selector is refused."""
        inputs, editor = Sheet('Inputs'), Sheet(input_order.SHEET)
        for key, value in [('B4', 1), ('D137', 'Single'), ('D138', 'MFJ'), ('D139', 'Single'),
                           ('D140', 2025), ('D141', 2026), ('E139', 'MFJ')]:
            address = input_order.ENTRIES[key]
            r, c = address_parts(address)
            editor.rows.setdefault(r, {})[c] = Cell(address, value, 'n')
            r, c = address_parts(key)
            inputs.rows.setdefault(r, {})[c] = Cell(key, value, 'n', input_order.relay(key)[1:])
        for r, formula in FILING_SELECTOR_FORMULAS:
            inputs.rows[r][2] = Cell(f'B{r}', inputs[f'D{r}'].value, 'n', formula[1:])
            for col, index in (('E', 5), ('F', 6)):
                key = f'{col}{r}'
                inputs.rows[r].setdefault(index, Cell(key, None, 'n', input_order.relay(key)[1:]))
        self.assertEqual(filing.selected(inputs, editor).values, ('Single', 'MFJ', 'Single', 2025, 2026))
        inputs.rows[139][2] = Cell('B139', 'MFJ', 'str', inputs['B139'].formula)
        with self.assertRaisesRegex(ValueError, 'Inputs!B139 saved filing'):
            filing.selected(inputs, editor)

    def test_context(self) -> None:
        """Require both fresh and stored contexts to use the selected filing tail."""
        identity = FilingRiskIdentity(1, 'Single', 'MFJ', 'Single', 2025, 2026)
        prefix = state_catalog.NATIVE_CONTEXT + 'n1.00000000000000E+00|fixture|'
        context = prefix + identity.state_catalog_context_suffix('CA')
        filing.check_context(identity, context, context)
        for live, stored in [(context, 'other'), (prefix, prefix), (context[1:], context[1:]),
                             (context.replace('tSingle|', 'tMFJ|'), context)]:
            with self.assertRaises(ValueError):
                filing.check_context(identity, live, stored)

    def test_rejection(self) -> None:
        """Refusal requires the expected cause and no published file."""
        with TemporaryDirectory() as folder:
            path = Path(folder) / 'refused.xlsx'
            with patch.object(filing, 'refresh', side_effect=ValueError('opening-year return')):
                filing.refused(Path('case'), path, 'office', 'opening-year return')
                path.touch()
                with self.assertRaises(AssertionError):
                    filing.refused(Path('case'), path, 'office', 'opening-year return')

"""Check the new technical worksheet parts without building a workbook."""
from unittest import TestCase

from lxml import etree

import engine_candidate
import engine_context
import engine_view_layout
from workbook_formulas import X


class EngineViews(TestCase):
    """Apply the same workbook view to every technical sheet generated from scratch."""

    def _view(self, part: bytes) -> etree._Element:
        """Verify the single view, its position in the XML and display settings."""
        root = etree.fromstring(part)
        order = [engine_candidate.WORKSHEET_ORDER.index(etree.QName(node).localname) for node in root]
        self.assertEqual(order, sorted(order))
        self.assertEqual(len(root.findall(X + 'sheetViews')), 1)
        view, = root.findall(f'{X}sheetViews/{X}sheetView')
        self.assertEqual(view.get('workbookViewId'), '0')
        self.assertEqual(view.get('zoomScale'), '100')
        self.assertEqual(view.get('showGridLines'), '0')
        return view

    def test_result_and_state(self) -> None:
        """The state and ledger outputs need a view even with no stored results."""
        closure = engine_context.Closure((), frozenset(), (), (), {}, {})
        layout = engine_context.StateLayout({'B1': 'test'}, {}, closure, 0, 0)
        for name in ('Year_Policy', 'Funding_Detail', 'Engine_State'):
            with self.subTest(sheet=name):
                part = (engine_candidate.state_sheet(layout) if name == 'Engine_State'
                        else engine_candidate.result_sheet(name))
                self._view(part)

    def test_path(self) -> None:
        """The opening selection stays below the six frozen header rows."""
        styles = dict.fromkeys(('title', 'header', 'request', 'marker', 'money', 'integer', 'grey'), 1)
        view = self._view(engine_view_layout.worksheet(styles, split_checks=True))
        self.assertEqual([child.tag for child in view], [X + 'pane', X + 'selection'])
        self.assertEqual(dict(view[0].attrib), dict(ySplit='6', topLeftCell='A7', activePane='bottomLeft',
                                                    state='frozen'))
        self.assertEqual(dict(view[1].attrib), dict(pane='bottomLeft', activeCell='A7', sqref='A7'))

"""Release structure controls for the single engine workbook."""
from unittest import TestCase
from xml.etree import ElementTree as ET

import formula_split
import model_acceptance
from model_acceptance import check_core_properties, engine_layout


class ReleaseStructure(TestCase):
    """Preserve the metadata boundary and refuse a partly assembled engine workbook."""

    def test_version_only(self) -> None:
        """The product version is a required technical field, with no author or timestamps."""
        namespace = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties'

        def core(body: str) -> ET.Element:
            """Build a small core-properties element in its actual namespace."""
            return ET.fromstring(f'<coreProperties xmlns="{namespace}">{body}</coreProperties>')

        version = '<version>1.9.0</version>'
        check_core_properties(core(version), engine=True)
        check_core_properties(core(''), engine=False)
        for bad in ('', version * 2, version + '<creator>Example</creator>', '<version>1.7.0</version>',
                    '<version xmlns="">1.9.0</version>', '<version extra="name">1.9.0</version>'):
            with self.subTest(bad=bad), self.assertRaises(AssertionError):
                check_core_properties(core(bad), engine=True)
        with self.assertRaises(AssertionError):
            check_core_properties(core(version), engine=False)

    def test_sheet_families(self) -> None:
        """Each engine-only sheet must be present and the formula solver must be absent."""
        tabs = {'Engine_State', 'Year_Policy', 'Funding_Detail', 'Path_Ledger', 'Plan Inputs', 'Inputs',
                'Risk_Data', 'Risk_Trials', 'Conversion Detail', 'Funding_Path_Data',
                'Projection', 'Roth_Access', 'Checks', 'Cash_Flow', 'Healthcare'}
        self.assertTrue(engine_layout(tabs))
        self.assertFalse(engine_layout({'Inputs', 'Funding_Calc'}))
        self.assertFalse(engine_layout({'Inputs', 'Funding_Calc', 'Targeting_Calc'}))
        for bad in [tabs | {'Funding_Calc'}, tabs | {'Targeting_Calc'}, tabs | {'Funding_Paths'}, *(tabs - {name} for name in tabs)]:
            with self.subTest(change=tabs ^ bad), self.assertRaises(AssertionError):
                engine_layout(bad)

    def test_summary_action_area(self) -> None:
        """Keep the old metrics block empty except for the engine's literal instructions and its helper cells."""
        from model_acceptance import check_summary_notes, q

        root = ET.Element(q('worksheet'))
        check_summary_notes(root, engine=False)
        notes = {}
        for row in (3, 4, 7, 9, 12, 13, 14, 15, 17, 18, 21, 22):
            notes[row] = ET.SubElement(root, q('c'), r=f'M{row}', t='inlineStr')
            ET.SubElement(ET.SubElement(notes[row], q('is')), q('t')).text = 'Instruction'
        # The helper cells of the sheet's long formulas stand in the area since cutover unit K9-6: formulas in
        # exactly the cells the check names, a run down the helper column from its first cell, and on an engine
        # layout only. A formula more, a formula fewer or a cell of the run without a formula is refused.
        first, last = model_acceptance.SUMMARY_HELPERS.split(':')
        self.assertEqual(first, formula_split.HELPER_CELLS['Summary'])
        self.assertEqual((first[0], last[0], first[1:]), ('O', 'O', '1'))
        after = int(last[1:]) + 1
        with self.assertRaisesRegex(AssertionError, 'Missing Summary helper'):
            check_summary_notes(root, engine=True)
        helpers = [ET.SubElement(root, q('c'), r=f'O{row}', t='str') for row in range(1, after)]
        for helper in helpers:
            ET.SubElement(helper, q('f')).text = 'IF(Risk_Data!$Z$1="current","shown","")'
        check_summary_notes(root, engine=True)
        with self.assertRaises(AssertionError):
            check_summary_notes(root, engine=False)
        for address in ('N3', 'O50', 'M8', 'M3'):
            extra = ET.SubElement(root, q('c'), r=address)
            with self.subTest(extra=address), self.assertRaisesRegex(AssertionError, f'Summary cell {address}'):
                check_summary_notes(root, engine=True)
            root.remove(extra)
        for moved, why in ((f'O{after}', 'below the run'), ('N3', 'another column'), ('O50', 'far from the run')):
            helpers[-1].set('r', moved)
            with self.subTest(why=why), self.assertRaisesRegex(AssertionError, f'Unexpected Summary cell {moved}'):
                check_summary_notes(root, engine=True)
        helpers[-1].set('r', last)
        stray = ET.SubElement(root, q('c'), r=f'O{after}', t='str')
        ET.SubElement(stray, q('f')).text = 'Inputs!B1'
        with self.assertRaisesRegex(AssertionError, f'Unexpected Summary cell O{after}'):
            check_summary_notes(root, engine=True)
        root.remove(stray)
        for gone in (helpers[-1], helpers[2]):
            place = list(root).index(gone)
            root.remove(gone)
            missing = f"Missing Summary helper.*{gone.get('r')}"
            with self.subTest(gone=gone.get('r')), self.assertRaisesRegex(AssertionError, missing):
                check_summary_notes(root, engine=True)
            root.insert(place, gone)
        check_summary_notes(root, engine=True)
        formula = helpers[1][0]
        helpers[1].remove(formula)
        with self.assertRaisesRegex(AssertionError, 'Unexpected Summary cell O2'):
            check_summary_notes(root, engine=True)
        helpers[1].append(formula)
        check_summary_notes(root, engine=True)
        ET.SubElement(notes[3], q('f')).text = 'Inputs!B1'
        with self.assertRaisesRegex(AssertionError, 'M3'):
            check_summary_notes(root, engine=True)
        root.remove(notes[3])
        with self.assertRaisesRegex(AssertionError, 'Missing Summary instructions'):
            check_summary_notes(root, engine=True)

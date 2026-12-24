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

        version = '<version>1.8.0</version>'
        check_core_properties(core(version), engine=True)
        check_core_properties(core(''), engine=False)
        for bad in ('', version * 2, version + '<creator>Example</creator>', '<version>1.7.0</version>',
                    '<version xmlns="">1.8.0</version>', '<version extra="name">1.8.0</version>'):
            with self.subTest(bad=bad), self.assertRaises(AssertionError):
                check_core_properties(core(bad), engine=True)
        with self.assertRaises(AssertionError):
            check_core_properties(core(version), engine=False)

    def test_sheet_families(self) -> None:
        """Each engine-only sheet must be present and the formula solver must be absent."""
        tabs = {'Engine_State', 'Year_Policy', 'Funding_Detail', 'Path_Ledger', 'Plan Inputs', 'Inputs',
                'Risk_Data', 'Risk_Trials', 'Conversion Detail', 'Funding_Path_Data', 'Funding_Paths',
                'Projection', 'Roth_Access', 'Checks', 'Cash_Flow', 'Healthcare'}
        self.assertTrue(engine_layout(tabs))
        self.assertFalse(engine_layout({'Inputs', 'Funding_Calc'}))
        self.assertFalse(engine_layout({'Inputs', 'Funding_Calc', 'Targeting_Calc'}))
        for bad in [tabs | {'Funding_Calc'}, tabs | {'Targeting_Calc'}, *(tabs - {name} for name in tabs)]:
            with self.subTest(change=tabs ^ bad), self.assertRaises(AssertionError):
                engine_layout(bad)

    def test_summary_action_area(self) -> None:
        """Keep the old metrics block empty except for the engine's literal instructions."""
        from model_acceptance import check_summary_notes, q

        root = ET.Element(q('worksheet'))
        check_summary_notes(root, engine=False)
        notes = {}
        for row in (3, 4, 7, 9, 12, 13, 14, 15, 17, 18, 21, 22):
            notes[row] = ET.SubElement(root, q('c'), r=f'M{row}', t='inlineStr')
            ET.SubElement(ET.SubElement(notes[row], q('is')), q('t')).text = 'Instruction'
        check_summary_notes(root, engine=True)
        with self.assertRaises(AssertionError):
            check_summary_notes(root, engine=False)
        for address in ('N3', 'O50', 'M8', 'M3'):
            extra = ET.SubElement(root, q('c'), r=address)
            with self.assertRaises(AssertionError):
                check_summary_notes(root, engine=True)
            root.remove(extra)
        # The helper cells of the sheet's long formulas stand in the area since cutover unit K9-6: formulas in one
        # unbroken run down the helper column from its first cell, and on an engine layout only.
        self.assertEqual(model_acceptance.SUMMARY_HELPERS, formula_split.HELPER_CELLS['Summary'])
        helpers = [ET.SubElement(root, q('c'), r=f'O{row}', t='str') for row in (1, 2, 3)]
        for helper in helpers:
            ET.SubElement(helper, q('f')).text = 'IF(Risk_Data!$Z$1="current","shown","")'
        check_summary_notes(root, engine=True)
        with self.assertRaises(AssertionError):
            check_summary_notes(root, engine=False)
        for moved, why in (('O5', 'a gap in the run'), ('N3', 'another column'), ('O50', 'far from the run')):
            helpers[2].set('r', moved)
            with self.subTest(why=why), self.assertRaisesRegex(AssertionError, 'Summary'):
                check_summary_notes(root, engine=True)
        helpers[2].set('r', 'O3')
        helpers[1].remove(helpers[1][0])
        with self.assertRaisesRegex(AssertionError, 'Unexpected Summary cell O2'):
            check_summary_notes(root, engine=True)
        for helper in helpers:
            root.remove(helper)
        ET.SubElement(notes[3], q('f')).text = 'Inputs!B1'
        with self.assertRaises(AssertionError):
            check_summary_notes(root, engine=True)
        root.remove(notes[3])
        with self.assertRaises(AssertionError):
            check_summary_notes(root, engine=True)

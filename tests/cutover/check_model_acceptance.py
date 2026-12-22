"""Release structure controls for the single engine workbook."""
from unittest import TestCase
from xml.etree import ElementTree as ET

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
        for bad in [tabs | {'Funding_Calc'}, *(tabs - {name} for name in tabs)]:
            with self.subTest(change=tabs ^ bad), self.assertRaises(AssertionError):
                engine_layout(bad)

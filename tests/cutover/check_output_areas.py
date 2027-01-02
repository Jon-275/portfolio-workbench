"""Synthetic pre-calculation packages for the C0 output and context inventory."""

import json
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from zipfile import ZipFile

from openpyxl.utils import absolute_coordinate
from workbook_formulas import FormulaView, R, X

from cutover.output_areas import inventory


class EmptyOutputs(TestCase):
    """Construct the reviewed layout independently, leaving nearly all positions implicit."""

    def setUp(self) -> None:
        """Build the compact name definitions and the only three nonempty support cells."""
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.path = Path(folder.name) / 'areas.zip'
        ends = dict(Projection='DJ', Cash_Flow='AM', Healthcare='AH', Roth_Access='AP', Checks='M',
                    Year_Policy='FW', Funding_Detail='AU')
        outputs = {name: f'{name}!A5:{end}130' for name, end in ends.items()}
        outputs.update(Conversion_Detail="'Conversion Detail'!A5:V59", Path_Ledger='Path_Ledger!A7:H131',
                       MarketIDs='Risk_Trials!A8:A2040', MarketTrials='Risk_Trials!B8:JZ2040',
                       MarketPathIDs='Funding_Path_Data!A8:A10', MarketPaths='Funding_Path_Data!B8:GBH10',
                       MarketHeader='Risk_Data!Z6:Z7', MarketDetails='Risk_Data!Z9:Z14')
        names = {'Engine_Out_' + k: v for k, v in outputs.items()}
        names.update(Engine_BaseContext='Engine_State!B14:I14', Engine_ConversionContext='Engine_State!B105:J105',
                     Engine_MarketContext='Risk_Data!Z8', Engine_ViewContext='Path_Ledger!K3:N3')
        self.names = {}
        self.sheets = {}
        for key, ref in names.items():
            owner, addresses = ref.split('!')
            self.names[key] = owner + '!' + absolute_coordinate(addresses)
            self.sheets[owner.strip("'")] = ''
        self.sheets['Fund_List'] = ''
        self.sheets['Risk_Trials'] = '<row r="7"><c r="JZ7"><f>1</f></c></row>'
        self.sheets['Projection'] = '<row r="5"><c r="A5" s="0"/></row>'
        self.sheets['Path_Ledger'] = ('<row r="3"><c r="B3" s="1"><v>1</v></c>'
                                      '<c r="H3"><f>1</f></c></row>')

    def inspect(self, *, extra: str = '', unprotected: str = '', columns: str = '') -> dict:
        """Write a sparse archive, then exercise the real FormulaView on that fixture."""
        with ZipFile(self.path, 'w') as archive:
            tabs, rels = [], []
            for index, (name, body) in enumerate(self.sheets.items()):
                tabs.append(f'<sheet name="{name}" r:id="s{index}"/>')
                rels.append(f'<Relationship Id="s{index}" Target="s{index}.xml" Type="{R[1:-1]}/worksheet"/>')
                lock = '' if name == unprotected else '<sheetProtection sheet="1"/>'
                prefix = columns if name == 'Risk_Data' else ''
                archive.writestr(f'xl/s{index}.xml', f'<worksheet xmlns="{X[1:-1]}">{prefix}'
                                 f'<sheetData>{body}</sheetData>{lock}</worksheet>')
            names = ''.join(f'<definedName name="{k}">{v}</definedName>' for k, v in self.names.items())
            archive.writestr('xl/workbook.xml', f'<workbook xmlns="{X[1:-1]}" xmlns:r="{R[1:-1]}">'
                             f'<sheets>{"".join(tabs)}</sheets><definedNames>{names}{extra}</definedNames></workbook>')
            archive.writestr('xl/_rels/workbook.xml.rels', '<Relationships>' + ''.join(rels) + '</Relationships>')
            archive.writestr('xl/styles.xml', f'<styleSheet xmlns="{X[1:-1]}">'
                             '<cellStyleXfs><xf/></cellStyleXfs><cellXfs><xf/>'
                             '<xf applyProtection="1"><protection locked="0"/></xf></cellXfs></styleSheet>')
        with FormulaView(self.path) as view:
            return inventory(view)

    def test_two_populations(self) -> None:
        """Implicit blanks count toward full rectangles without absorbing the adjacent signatures."""
        record = self.inspect()
        self.assertEqual(json.loads(json.dumps(record)), record)
        self.assertEqual((record['output_positions'], record['context_positions']), (657000, 22))
        self.assertEqual((len(record['outputs']), len(record['contexts'])), (15, 4))
        self.assertEqual((len(record['output_sheets']), len(record['protected_sheets'])), (12, 13))
        got = record['outputs'] | record['contexts']
        self.assertEqual({k: v['target'] for k, v in got.items()}, self.names)
        self.assertEqual(got['Engine_Out_MarketTrials']['positions'], 579405)
        self.assertEqual(got['Engine_MarketContext']['positions'], 1)

    def test_forbidden_content(self) -> None:
        """Neither a zero, a formula nor a stored empty string is an unused position."""
        for sheet, address, content in [('Risk_Data', 'Z8', '<v>0</v>'), ('Engine_State', 'I14', '<f/>'),
                                        ('Engine_State', 'B105', '<is><t/></is>'),
                                        ('Path_Ledger', 'N3', '<v/>'), ('Risk_Data', 'Z14', '<f>""</f>'),
                                        ('Funding_Path_Data', 'GBH10', '<v>1</v>'),
                                        ('Risk_Trials', 'JZ2040', '<v>1</v>')]:
            row = address.lstrip('ABCDEFGHIJKLMNOPQRSTUVWXYZ')
            with self.subTest(address=address), self.assertRaisesRegex(ValueError, sheet + '!' + address):
                self.sheets[sheet] = f'<row r="{row}"><c r="{address}">{content}</c></row>'
                self.inspect()
            self.sheets[sheet] = ''
        for kind in ('s', 'str', 'inlineStr'):
            self.sheets['Risk_Data'] = f'<row r="6"><c t="{kind}" r="Z6"/></row>'
            with self.subTest(kind=kind), self.assertRaises(ValueError):
                self.inspect()

    def test_names_and_overlap(self) -> None:
        """Check exact workbook bindings even when duplicate XML names collapse to a single dict key."""
        for name, scope in [('Engine_Out_Unexpected', ''), ('Engine_Out_MarketHeader', ''),
                            ('engine_basecontext', ' localSheetId="0"')]:
            extra = f'<definedName name="{name}"{scope}>Risk_Data!$Z$6:$Z$7</definedName>'
            with self.subTest(name=name), self.assertRaises(ValueError):
                self.inspect(extra=extra)
        for changed in ('Risk_Data!$Z$7:$Z$8', 'Risk_Data!$Y$6:$Y$7', 'Risk_Data!Z6:Z7'):
            self.names['Engine_Out_MarketHeader'] = changed
            with self.subTest(changed=changed), self.assertRaises(ValueError):
                self.inspect()

    def test_protection_and_indirect_formula(self) -> None:
        """A missing output cell must not inherit an unlocked style or lie inside an array formula."""
        with self.assertRaises(ValueError):
            self.inspect(unprotected='Engine_State')
        with self.assertRaises(ValueError):
            self.inspect(columns='<cols><col min="26" max="26" style="1"/></cols>')
        for row in ('<row r="6" s="1"/>', '<row r="6"><c r="Z6" s="1"/></row>',
                    '<row r="5"><c r="Z5"><f t="array" ref="Z5:Z6">1</f></c></row>'):
            self.sheets['Risk_Data'] = row
            with self.subTest(row=row), self.assertRaises(ValueError):
                self.inspect()

"""Small synthetic packages for the Appendix navigation boundary."""

from hashlib import sha256
import json
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from cutover.navigation import HEADINGS, ROUTES, inventory
from xlsx_read import REL, q


class Navigation(TestCase):
    """Verify the exact approved census independently of any local workbook."""

    def setUp(self) -> None:
        """Use a nonstandard worksheet path and a separate Annual Detail sheet."""
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.path = Path(folder.name) / 'synthetic.zip'
        self.retire: set[str] = set()
        self.links = {key: route[0] for key, route in ROUTES.items()}
        self.labels = dict(HEADINGS)
        self.targets = {}
        for ref, (location, title, detail) in ROUTES.items():
            self.labels[ref] = title
            if detail:
                self.labels['E' + ref[1:]] = detail
            name, cell = location.split('!')
            self.targets[name.strip("'")] = cell
        self.relationships = ET.Element('Relationships')

    def package(self) -> Path:
        """Write the OOXML parts used by the reader and no other workbook features."""
        sheets = ET.Element(q('workbook'))
        tabs = ET.SubElement(sheets, q('sheets'))
        rels = ET.Element('Relationships')
        with ZipFile(self.path, 'w') as archive:
            for i, (name, landing) in enumerate({'Appendix': '', **self.targets}.items()):
                tab = ET.SubElement(tabs, q('sheet'), name=name)
                tab.set(f'{{{REL}}}id', f'r{i}')
                part = f'worksheets/page{i}.xml'
                ET.SubElement(rels, 'Relationship', Id=f'r{i}', Type=f'{REL}/worksheet', Target=part)
                ws = ET.Element(q('worksheet'))
                data = ET.SubElement(ws, q('sheetData'))
                rows = {}
                cells = self.labels if not i else {landing: name}
                for address, text in cells.items():
                    r = address.lstrip('ABCDEFGHIJKLMNOPQRSTUVWXYZ')
                    if r not in rows:
                        rows[r] = ET.SubElement(data, q('row'), r=r)
                    cell = ET.SubElement(rows[r], q('c'), r=address, t='inlineStr')
                    ET.SubElement(ET.SubElement(cell, q('is')), q('t')).text = text
                if not i:
                    links = ET.SubElement(ws, q('hyperlinks'))
                    for ref, location in self.links.items():
                        ET.SubElement(links, q('hyperlink'), ref=ref, location=location)
                archive.writestr('xl/' + part, ET.tostring(ws))
            archive.writestr('xl/workbook.xml', ET.tostring(sheets))
            archive.writestr('xl/_rels/workbook.xml.rels', ET.tostring(rels))
            archive.writestr('xl/worksheets/_rels/page0.xml.rels', ET.tostring(self.relationships))
        return self.path

    def remove_routes(self) -> None:
        """Remove the approved sheet and both texts for its link."""
        for ref in self.retire:
            del self.targets[self.links.pop(ref).split('!')[0].strip("'")]
            del self.labels[ref], self.labels['E' + ref[1:]]

    def test_approved_records(self) -> None:
        """Use independent digests of the reviewed JSON, including every caption."""
        before = inventory(self.package())
        self.assertEqual(before['links'], 18)
        self.assertEqual(before['retire'], {})
        # The pin moved with cutover unit K9-4 (the nine entries of the trial model left the reviewed index) and
        # with unit K9-5 (the conversion calculation left it and the entries below moved up two rows), and with task
        # cp6-u3 (the four engine sheets joined it).
        pin = 'dc74bf8b25f61daa5936f33bac73a9de8900af81a07ba0294869f7683c7a5259'
        self.assertEqual(sha256(json.dumps(before['all_entries'], sort_keys=True).encode()).hexdigest(), pin)
        after = inventory(self.package(), removed=True)
        self.assertEqual((after['links'], after['all_entries'], after['retire']), (18, before['all_entries'], {}))
        self.assertEqual(json.loads(json.dumps(after)), after)
        # A package that still holds a retired sheet is refused, linked or not.
        for sheet in ('Targeting_Calc', 'Funding_Calc'):
            self.targets[sheet] = 'A1'
            with self.subTest(sheet=sheet), self.assertRaisesRegex(ValueError, 'retired worksheet'):
                inventory(self.package())
            del self.targets[sheet]

    def test_drift_and_orphans(self) -> None:
        """Refuse changed titles, explanations, missing links, moved captions and dangling labels."""
        for ref in ('B26', 'E32', 'B35', 'B3', 'E25', 'B59'):
            original = self.labels.copy()
            with self.subTest(ref=ref), self.assertRaises(ValueError):
                self.labels[ref] = 'Drift'
                inventory(self.package())
            self.labels = original
        for target in ("'Risk_Trials'!B1", "Summary!B3", ''):
            self.links['B32'] = target
            with self.subTest(target=target), self.assertRaises(ValueError):
                inventory(self.package())
        del self.links['B32']
        with self.assertRaises(ValueError):
            inventory(self.package())

    def test_stale_text_or_dead_target_after_removal(self) -> None:
        """A moved old caption and an absent landing cell each invalidate the remaining index."""
        self.remove_routes()
        self.labels['E59'] = 'The funding trials for the conversion comparison.'
        with self.assertRaises(ValueError):
            inventory(self.package(), removed=True)
        del self.labels['E59']
        self.targets['Annual Detail'] = 'B3'
        with self.assertRaises(ValueError):
            inventory(self.package(), removed=True)

    def test_unreferenced_external_hyperlink(self) -> None:
        """A relationship with no inline hyperlink is still an unexpected external route."""
        ET.SubElement(self.relationships, 'Relationship', Id='rOutside', Type=f'{REL}/hyperlink',
                      TargetMode='External', Target='https://example.org/')
        with self.assertRaisesRegex(ValueError, 'relationship'):
            inventory(self.package())

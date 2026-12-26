"""Read the actual button shapes and their sheet independently of the candidate generator."""
from pathlib import Path, PurePosixPath
from tempfile import TemporaryDirectory
from unittest import TestCase
from zipfile import ZipFile

from lxml import etree

import check_workbook_commit as audit
import engine_candidate
import formula_split
import input_record
from vba_modules import ENGINE, sources

EXPECTED = [('Calculate plan', '[0]!CalculatePlan'), ('Cancel', '[0]!CancelCalculate'),
            ('Run market risk', '[0]!CalculateMarket'), ('View path', '[0]!ViewPath')]
ROWS = {'Calculate plan': (5, 6), 'Run market risk': (8, 8), 'Cancel': (10, 11), 'View path': (19, 20)}


def inspect(test: TestCase, sheet: etree._Element, drawing: etree._Element, settings: etree._Element, *,
            split: bool = False) -> None:
    """Four full-width controls in their own gutter to the right of the chart, inputs and navigation.

    M is the last column a reader sees. ``split`` says the sheet went through the build's last pass, which
    puts the helper cells of the sheet's long formulas in one hidden column right of it (``formula_split``,
    cutover unit K9-6).
    """
    last = sheet.find('{*}dimension').get('ref').split(':')[-1][:1]
    beyond = [c for c in sheet.iterfind('.//{*}c') if c.get('r')[:1] > 'M']
    cols = {int(c.get('min')): c for c in sheet.find('{*}cols')}
    if split:
        helpers = formula_split.HELPER_CELLS['Summary'][:1]
        test.assertEqual(last, helpers)
        test.assertTrue(beyond)
        test.assertEqual([c.get('r') for c in beyond if c.get('r')[:1] != helpers or c.find('{*}f') is None], [])
        test.assertEqual([(c.get('min'), c.get('max'), c.get('hidden')) for c in cols.values() if int(c.get('max')) > 13],
                         [('15', '15', '1')])
    else:
        test.assertEqual((last, beyond), ('M', []))
    test.assertGreaterEqual(float(cols[13].get('width')), 34)
    test.assertNotIn(cols[13].get('hidden'), ('1', 'true'))
    rows = {int(r.get('r')): r for r in sheet.find('{*}sheetData')}
    text = {c.get('r'): c.findtext('{*}is/{*}t') for c in sheet.iterfind('.//{*}c')}
    links = {n.get('ref'): n.get('location') for n in sheet.iterfind('.//{*}hyperlink')}
    test.assertEqual(links['K20'], "'Risk Results'!B55")
    test.assertEqual(links['K4'], 'Summary!M3')
    test.assertEqual(links['M17'], 'Path_Ledger!B3')
    test.assertEqual(links['M21'], 'Path_Ledger!A1')
    test.assertEqual(settings.find('.//{*}hyperlink[@ref="E8"]').get('location'), 'Summary!M8')
    for addr in ('M4', 'M7', 'M9', 'M12', 'M14', 'M15', 'M18', 'M22'):
        cell = sheet.find(f'.//{{*}}c[@r="{addr}"]')
        test.assertEqual(cell.get('t'), 'inlineStr')
        test.assertIsNone(cell.find('{*}f'))
        test.assertEqual(cell.get('s'), sheet.find('.//{*}c[@r="K22"]').get('s'))
    test.assertEqual(text['M4'], 'These buttons require macros.')
    test.assertEqual(text['M9'], 'Requires a current plan.')
    test.assertEqual(text['M14'], 'Use a current market run.')
    test.assertIn('B3', text['M17'])
    test.assertIn('code', text['M17'])
    test.assertIn('Summary', text['M18'])
    test.assertIn('status', text['M22'])
    test.assertTrue(all(rows[n].get('hidden') not in ('1', 'true') for n in range(3, 23)))
    chart, = drawing.findall('{*}twoCellAnchor')
    test.assertLessEqual(int(chart.findtext('{*}to/{*}col')), 9)
    targets = []
    runner = sources(ENGINE)['EngineRunner']
    for anchor in drawing.findall('{*}oneCellAnchor'):
        shape = anchor.find('{*}sp')
        label = shape.findtext('{*}txBody//{*}t')
        first, last = ROWS[label]
        info = shape.find('{*}nvSpPr/{*}cNvPr')
        test.assertEqual(info.get('name'), label)
        test.assertTrue(info.get('descr'))
        test.assertNotIn(info.get('hidden'), ('1', 'true'))
        test.assertEqual(anchor.find('{*}clientData').get('fPrintsWithSheet'), '0')
        position = {etree.QName(v.tag).localname: int(v.text) for v in anchor.find('{*}from')}
        test.assertEqual((position['col'], position['row']), (12, first - 1))
        size = anchor.find('{*}ext')
        test.assertGreaterEqual(int(size.get('cx')), 170 * 9525)
        test.assertGreaterEqual(int(size.get('cy')), 30 * 9525)
        test.assertGreaterEqual(min(position['colOff'], position['rowOff']), 0)
        test.assertLessEqual(position['colOff'] + int(size.get('cx')), 34 * 7 * 9525)
        span = range(first, last + 1)
        test.assertLessEqual(position['rowOff'] + int(size.get('cy')), sum(float(rows[r].get('ht')) * 12700 for r in span))
        test.assertFalse(any(f'M{r}' in text for r in span))
        macro = shape.get('macro')
        test.assertEqual(runner.count('Public Sub ' + macro.removeprefix('[0]!') + '()'), 1)
        targets.append((label, macro))
    test.assertEqual(sorted(targets), EXPECTED)


def check_candidate(test: TestCase, path: Path) -> None:
    test.assertEqual(audit.summary_actions(path), EXPECTED)
    test.assertEqual(audit.ENGINE_ACTIONS, EXPECTED)
    with ZipFile(path) as archive:
        parts = audit.sheet_parts(archive)
        inspect(test, *(etree.fromstring(archive.read(part)) for part in
                        (parts['Summary'], 'xl/drawings/drawing1.xml', parts['Risk_Settings'])), split=True)
        workbook = etree.fromstring(archive.read('xl/workbook.xml'))
        print_ranges = [n.text for n in workbook.iterfind('.//{*}definedName[@name="_xlnm.Print_Area"]')
                        if 'Summary!' in (n.text or '')]
        test.assertEqual(print_ranges, ['Summary!$B$2:$I$192'])


def exercise(test: TestCase, tracked: Path) -> None:
    """Use release XML, without starting a spreadsheet application or modifying the tracked workbook."""
    with ZipFile(tracked) as archive:
        parts = audit.sheet_parts(archive)
        summary = etree.fromstring(archive.read(parts['Summary']))
        # The builder takes a sheet that ends where today's report ends. The v1.7.0 report ends sooner, and is refused as it stands.
        with test.assertRaisesRegex(ValueError, 'action area must be empty'):
            engine_candidate._action_panel(summary)
        summary.find('{*}dimension').set('ref', f'A1:K{input_record.LAST_ROW}')
        settings = etree.fromstring(archive.read(parts['Risk_Settings']))
        data = archive.read('xl/drawings/drawing1.xml')
        sheet_part = PurePosixPath(parts['Summary'])
        rels = str(sheet_part.parent / '_rels' / (sheet_part.name + '.rels'))
        package = {part: archive.read(part) for part in ('xl/workbook.xml', 'xl/_rels/workbook.xml.rels', rels, str(sheet_part))}
    # The tracked v1.7.0 drawing still runs the old macros, and the builder refuses it as it stands. The
    # draft's drawing has none: it is the tracked one less its two buttons.
    with test.assertRaisesRegex(ValueError, 'Unexpected macro in the draft drawings'):
        engine_candidate._buttons(data, engine_candidate.CandidateReport(), summary=True)
    plain = etree.fromstring(data)
    old = [anchor for anchor in plain if any(node.get('macro') for node in anchor.iter())]
    test.assertEqual(len(old), 2)
    for anchor in old:
        plain.remove(anchor)
    report = engine_candidate.CandidateReport()
    drawing = etree.fromstring(engine_candidate._buttons(etree.tostring(plain), report, summary=True))
    test.assertEqual(sorted(report.buttons_added), [label for label, _ in EXPECTED])
    test.assertEqual(engine_candidate._buttons(etree.tostring(plain), engine_candidate.CandidateReport(), summary=False),
                     etree.tostring(plain))
    engine_candidate._action_panel(summary)
    engine_candidate._market_link(settings)
    inspect(test, summary, drawing, settings)
    test.assertEqual(audit.summary_actions(tracked), [('Cancel', '[0]!CancelMarketRisk'),
                                                     ('Run market risk', '[0]!RunMarketRisk')])
    for altered in (data.replace(b'RunMarketRisk', b'EngineTest_Run'), data.replace(b'CancelMarketRisk', b'CalculatePlan')):
        for summary_drawing in (True, False):
            with test.assertRaises(ValueError):
                engine_candidate._buttons(altered, engine_candidate.CandidateReport(), summary=summary_drawing)
    with test.assertRaises(ValueError):
        engine_candidate._action_panel(summary)

    # Exercise the actual package audit independent of the button builder.
    with TemporaryDirectory() as directory:
        path = Path(directory) / 'buttons.xlsx'
        def actions(content: bytes, extra: bytes | None = None) -> list[tuple[str, str]]:
            with ZipFile(path, 'w') as out:
                for name, body in package.items():
                    out.writestr(name, body)
                out.writestr('xl/drawings/drawing1.xml', content)
                if extra:
                    out.writestr('xl/drawings/drawing2.xml', extra)
            return audit.summary_actions(path)

        generated = etree.tostring(drawing)
        test.assertEqual(actions(generated), EXPECTED)
        test.assertEqual(audit.ENGINE_ACTIONS, EXPECTED)
        test.assertNotEqual(actions(generated.replace(b'[0]!ViewPath', b'[0]!EngineTest_Run')), audit.ENGINE_ACTIONS)
        with test.assertRaises(ValueError):
            actions(generated.replace(b'name="Cancel"', b'name="Cancel" hidden="1"'))
        with test.assertRaises(ValueError):
            actions(generated, data)

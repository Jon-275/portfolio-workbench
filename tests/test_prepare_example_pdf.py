"""Cover the chart age labels and table cells in the tagged example PDF."""

from contextlib import nullcontext
from copy import deepcopy
from hashlib import sha256
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from lxml import etree
from pypdf import PdfWriter

import input_record
from prepare_example_pdf import attach, data_table, element, kids, verify_age_axis
import prepare_report_print
import release_workbook
from prepare_report_print import CHART, DRAWING, sparse_age_labels, verify_report_source


MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
AGES = ('35', '50', '65', '80', '95')


class ExamplePdfTests(unittest.TestCase):
    def check_axis(self, labels: tuple[str, ...], *, wrapped: bool = False) -> None:
        """Supply the glyph geometry reported by the PDF parser."""
        glyphs = []
        for marker, label in enumerate(labels):
            for offset, digit in enumerate(label):
                glyphs.append({'text': digit, 'mcid': marker,
                               'top': 405 + (10 * offset if wrapped else 0),
                               'x0': 105 + 60 * marker + (0 if wrapped else 4 * offset)})
        page = SimpleNamespace(width=612, lines=[{'width': 400, 'height': 0, 'top': 400}], chars=glyphs)
        with patch('prepare_example_pdf.pdfplumber.open', return_value=nullcontext(SimpleNamespace(pages=[page]))):
            verify_age_axis(Path('example.pdf'), AGES)

    def test_readable_age_labels(self) -> None:
        """Accept whole labels at the expected chart ages."""
        self.check_axis(AGES)

    def test_dense_age_labels(self) -> None:
        """Reject the extra categories emitted by a dense chart."""
        with self.assertRaisesRegex(ValueError, 'unexpected age labels'):
            self.check_axis(('35', '36', *AGES[1:]))

    def test_wrapped_age_labels(self) -> None:
        """Reject whole label text when its digits are stacked vertically."""
        with self.assertRaisesRegex(ValueError, 'wrapped age label'):
            self.check_axis(AGES, wrapped=True)

    def test_single_mac_chart_keeps_readable_ages_and_saved_series(self) -> None:
        """Convert Excel's numeric age cache without changing cached dollar values."""
        chart = etree.Element(CHART + 'plotArea')
        axis = etree.SubElement(chart, CHART + 'catAx')
        etree.SubElement(etree.SubElement(axis, CHART + 'txPr'), DRAWING + 'bodyPr', rot='-2700000')
        etree.SubElement(chart, CHART + 'legend')
        for index in range(4):
            series = etree.SubElement(chart, CHART + 'ser')
            etree.SubElement(series, CHART + 'idx', val=str(index))
            for field, start in (('cat', 62), ('val', 500)):
                reference = etree.SubElement(etree.SubElement(series, CHART + field), CHART + 'numRef')
                etree.SubElement(reference, CHART + 'f').text = 'Report_Data!RMChartPortfolioAge'
                cache = etree.SubElement(reference, CHART + 'numCache')
                etree.SubElement(cache, CHART + 'formatCode').text = 'General'
                for index in range(34):
                    point = etree.SubElement(cache, CHART + 'pt', idx=str(index))
                    etree.SubElement(point, CHART + 'v').text = str(start + index)

        for horizontal in (True, False):
            with self.subTest(horizontal=horizontal):
                print_chart = deepcopy(chart)
                sparse_age_labels(print_chart, numeric_age=True, horizontal_ages=horizontal)
                body = print_chart.find(f'{CHART}catAx/{CHART}txPr/{DRAWING}bodyPr')
                self.assertEqual(body.get('rot'), '0' if horizontal else '-2700000')
                self.assertEqual(body.get('vert'), 'horz' if horizontal else None)
                band = print_chart.find(f'{CHART}legend/{CHART}legendEntry/{CHART}delete')
                self.assertEqual(band.get('val'), '1')
                for series in print_chart.findall(CHART + 'ser'):
                    labels = series.findall(f'.//{CHART}strLit/{CHART}pt/{CHART}v')
                    self.assertEqual([label.text for label in labels if label.text.strip()], ['62', '77', '92', '95'])
                    values = series.findall(f'.//{CHART}numLit/{CHART}pt/{CHART}v')
                    self.assertEqual([int(value.text) for value in values], list(range(500, 534)))

    def excel_chart(self, *, run: bool = True) -> etree._Element:
        """Read the chart part Excel for Mac wrote for an engine workbook, cut to six ages with fictional balances."""
        names = ('RiskFloor', 'RiskBand', 'PortfolioBalance', 'RiskMedian')
        ages, balances = (''.join(f'<c:pt idx="{index}"><c:v>{start + index}</c:v></c:pt>' for index in range(6))
                          for start in (90, 500))
        series = [
            f'<c:ser><c:idx val="{index}"/><c:order val="{index}"/><c:cat><c:numRef><c:f>Report_Data!RMChartPortfolioAge'
            f'</c:f><c:numCache><c:formatCode>0</c:formatCode><c:ptCount val="6"/>{ages}</c:numCache></c:numRef></c:cat>'
            f'<c:val><c:numRef><c:f>Report_Data!RMChart{name}</c:f><c:numCache><c:formatCode>General</c:formatCode>'
            f'<c:ptCount val="6"/>{balances if run or name == "PortfolioBalance" else ""}</c:numCache></c:numRef></c:val>'
            '</c:ser>' for index, name in enumerate(names)]
        return etree.fromstring(
            f'<c:chartSpace xmlns:c="{CHART[1:-1]}" xmlns:a="{DRAWING[1:-1]}"><c:chart><c:plotArea><c:areaChart>'
            f'{series[0]}{series[1]}</c:areaChart><c:lineChart>{series[2]}{series[3]}</c:lineChart><c:catAx>'
            '<c:txPr><a:bodyPr rot="0" anchorCtr="1"/></c:txPr><c:tickLblSkip val="15"/></c:catAx></c:plotArea>'
            '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend></c:chart></c:chartSpace>')

    def test_the_chart_of_an_engine_save_prints_its_numeric_ages(self) -> None:
        """The engine route turns the numeric axis on. Without it the same chart is refused."""
        with TemporaryDirectory() as folder:
            source, reference = Path(folder) / 'save.xlsm', Path(folder) / 'run.xlsx'
            for engine in (True, False):
                printed = Path(folder) / f'print-{engine}.xlsx'
                with ZipFile(source, 'w') as saved:
                    for name, text in {
                        'xl/workbook.xml': f'<workbook xmlns="{MAIN}"><sheets><sheet name="Summary"/></sheets></workbook>',
                        'xl/_rels/workbook.xml.rels': '<Relationships/>', '[Content_Types].xml': '<Types/>',
                        'xl/worksheets/sheet1.xml': f'<worksheet xmlns="{MAIN}"><pageSetup/></worksheet>',
                        '_rels/.rels': '<Relationships/>', 'docProps/app.xml': '<Properties/>',
                        'docProps/core.xml': '<core><by>someone@example.com</by></core>', 'xl/calcChain.xml': '<calcChain/>',
                        prepare_report_print.PORTFOLIO_CHART: etree.tostring(self.excel_chart()),
                    }.items():
                        saved.writestr(name, text)
                with (patch.object(prepare_report_print, 'verify_report_source', return_value='Texas scope'),
                      patch.object(prepare_report_print, 'engine_parts', return_value=['Engine_State'] * engine),
                      patch.object(prepare_report_print, 'sheet_parts',
                                   return_value={'Summary': 'xl/worksheets/sheet1.xml'})):
                    options = dict(calc_export=True, state_catalog_desktop=reference)
                    arguments = source, printed, 'Summary', 'letter', None, False
                    if not engine:
                        with self.assertRaisesRegex(ValueError, 'unexpected age category references'):
                            prepare_report_print.project(*arguments, **options)
                        continue
                    prepare_report_print.project(*arguments, **options)
                with ZipFile(printed) as copy:
                    # The print is made from the cleaned copy, not from the save.
                    self.assertNotIn('xl/calcChain.xml', copy.namelist())
                    self.assertNotIn(b'someone', copy.read('docProps/core.xml'))
                    chart = etree.fromstring(copy.read(prepare_report_print.PORTFOLIO_CHART))
                # Calc splits the digits of each age on a level axis with this many years.
                self.assertEqual(chart.find(f'.//{CHART}catAx/{CHART}txPr/{DRAWING}bodyPr').get('rot'), '-2700000')
                for series in chart.iter(CHART + 'ser'):
                    labels = [node.text for node in series.findall(f'.//{CHART}strLit/{CHART}pt/{CHART}v')]
                    self.assertEqual((labels[0], labels[-1], ''.join(labels[1:-1]).strip()), ('90', '95', ''))
                    values = [node.text for node in series.findall(f'.//{CHART}numLit/{CHART}pt/{CHART}v')]
                    self.assertEqual(values, [str(value) for value in range(500, 506)])

    def test_a_save_without_a_market_run_has_no_chart_to_print(self) -> None:
        """Excel leaves three of the four series empty until the market has run."""
        with self.assertRaisesRegex(ValueError, 'saved chart values are incomplete'):
            sparse_age_labels(self.excel_chart(run=False), numeric_age=True, horizontal_ages=True)

    def test_single_report_rejects_unqualified_bytes(self) -> None:
        """Keep the Single option bound to the audited workbook and reference."""
        with TemporaryDirectory() as folder:
            workbook, reference = (Path(folder, filename) for filename in ('other.xlsm', 'other.json'))
            workbook.write_bytes(b'other workbook')
            reference.write_bytes(b'other reference')
            with self.assertRaisesRegex(ValueError, 'qualified Single Mac save'):
                verify_report_source(workbook, single_reference=reference)
            with self.assertRaisesRegex(ValueError, 'Choose one'):
                verify_report_source(workbook, single_reference=reference, florida_candidate=True)

    def test_missing_trailing_risk_table_cell(self) -> None:
        """Restore an empty unpaid amount without shifting existing cells."""
        writer = PdfWriter()
        page = writer.add_blank_page(width=612, height=792).indirect_reference
        for columns in (4, 5):
            with self.subTest(columns=columns):
                header = element(writer, '/TR', page)
                attach(header, [element(writer, '/TD', page).indirect_reference for _ in range(columns)])
                row = element(writer, '/TR', page)
                existing = [element(writer, '/TD', page).indirect_reference for _ in range(columns - 1)]
                attach(row, existing)

                table = data_table(writer, page, [header.indirect_reference, row.indirect_reference], columns)

                cells = kids(row)
                self.assertEqual(len(cells), columns)
                self.assertEqual(cells[:-1], existing)
                blank = cells[-1].get_object()
                self.assertEqual(blank['/S'], '/TD')
                self.assertEqual(blank.raw_get('/P'), row.indirect_reference)
                self.assertNotIn('/K', blank)
                self.assertEqual(row.raw_get('/P'), table)
                self.assertTrue(all(ref.get_object()['/S'] == '/TH' and
                                    ref.get_object()['/A']['/Scope'] == '/Column' for ref in kids(header)))


class ReleasePdfTieTests(unittest.TestCase):
    """The PDF's plan content comes from the empty release and its market content from a run of it (R1)."""

    RECORD = 'native-risk-v6|n1|tTX|'

    def book(self, folder: Path, name: str, *, status: str, run: bool, plan: object = 1_234_567,
             prepared: str = 'Prepared Dec 12, 2026', note: str = '', seed: int = 2026, record: str = RECORD,
             chart: float = 43_000, last: str = '') -> Path:
        """Write a small workbook with the cells the tie reads."""
        from openpyxl import Workbook

        book = Workbook()
        book.remove(book.active)
        summary = book.create_sheet('Summary')
        summary['B6'] = f'Retire at age 60 • {prepared}'
        summary['B8'] = plan
        summary['B31'] = note
        summary[f'D{input_record.LAST_ROW}'] = last
        book.create_sheet('Report_Data')['AE2'] = chart
        results = book.create_sheet('Risk_Data')
        results['Z1'] = status
        if run:
            for address, value in {'Z6': 'complete', 'Z8': record, 'Z10': 1000, 'Z11': seed}.items():
                results[address] = value
        book.create_sheet('Market_Paths')['BB3'] = self.RECORD
        settings = book.create_sheet('Risk_Settings')
        settings['B29'], settings['B30'] = 1000, 2026
        path = folder / f'{name}.xlsx'
        book.save(path)
        return path

    def test_run_must_be_a_run_of_the_release_with_its_plan_figures(self) -> None:
        """Only market cells may differ; the run must use the release's assumptions, count and seed."""
        from example_pdf_acceptance import check_run_of_release

        with TemporaryDirectory() as directory, patch('example_pdf_acceptance.market_cells',
                                                      return_value={('Summary', 'B31')}):
            folder = Path(directory)
            release = self.book(folder, 'release', status='missing', run=False, note='Market risk has not been run.')
            run = self.book(folder, 'run', status='current', run=True, prepared='Prepared Dec 14, 2026',
                            note='Risk results are current. Run 2026-12-14 08:00')
            self.assertGreater(check_run_of_release(release, run), 0)
            for name, options, error in (
                ('moved-plan', {'plan': 1_234_568}, 'Summary!B8 differs'),
                ('moved-last-row', {'last': 'Not included'}, 'Summary!D192 differs'),
                ('other-seed', {'seed': 7}, 'pair count or seed'),
                ('other-inputs', {'record': 'native-risk-v6|n1|tOR|'}, 'different assumptions'),
                ('not-run', {'status': 'stale'}, 'not complete'),
            ):
                with self.subTest(case=name):
                    changed = self.book(folder, name, **{'status': 'current', 'run': True, **options})
                    with self.assertRaisesRegex(AssertionError, error):
                        check_run_of_release(release, changed)
            shipped_run = self.book(folder, 'shipped-run', status='current', run=True)
            with self.assertRaisesRegex(AssertionError, 'empty market results'):
                check_run_of_release(shipped_run, run)

    def test_h2_moved_figures_are_named_with_both_values(self) -> None:
        """Every Summary and chart figure where the H2 run differs from the run with H2 undone is named."""
        from example_pdf_acceptance import h2_moved_figures

        with TemporaryDirectory() as directory:
            folder = Path(directory)
            options = {'status': 'current', 'run': True}
            undone = self.book(folder, 'undone', note='Median $2,463,935 • Run 2026-12-14 08:00', **options)
            h2 = self.book(folder, 'h2', note='Median $2,463,967 • Run 2026-12-16 21:29', chart=43_010.5, **options)
            self.assertEqual(h2_moved_figures(h2, undone),
                             [('Summary', 'B31', 'Median $2,463,967 • Run VOLATILEDATE', 'Median $2,463,935 • Run VOLATILEDATE'),
                              ('Report_Data', 'AE2', '43,010.50', '43,000.00')])
            self.assertEqual(h2_moved_figures(undone, undone), [])

    def test_the_tracked_release_selects_the_pdf_comparison(self) -> None:
        """Only the old PDF uses H2 undone. The workflow supplies a fresh engine build in both cases."""
        import example_pdf_acceptance

        moved = [('Summary', 'E72', '$2,463,967', '$2,463,935')]
        fresh = Path('fresh.xlsm')
        argv = [str(fresh), 'example.pdf', '--run', 'h2.xlsx', '--run-h2-undone', 'undone.xlsx']
        with TemporaryDirectory() as folder, patch('builtins.print') as printed:
            tracked = Path(folder) / 'tracked.xlsm'
            tracked.write_bytes(b'fictional published release')
            digest = sha256(tracked.read_bytes()).hexdigest()
            for receipt, expected in (
                (release_workbook.ReleaseWorkbookReceipt(False, state_catalog_preflight=True), 'undone.xlsx'),
                (release_workbook.EngineReleaseReceipt('v1.8.0'), 'h2.xlsx'),
            ):
                printed.reset_mock()
                with self.subTest(expected=expected), patch.object(release_workbook, 'WORKBOOK', str(tracked)), \
                        patch.dict(release_workbook.APPROVED_WORKBOOKS, {digest: receipt}), \
                        patch.object(example_pdf_acceptance, 'check_run_of_release', side_effect=[5, 0]) as tie, \
                        patch.object(example_pdf_acceptance, 'h2_moved_figures', return_value=moved), \
                        patch.object(example_pdf_acceptance, 'check') as compare:
                    example_pdf_acceptance.main(argv)
                    self.assertEqual([call.args for call in tie.call_args_list],
                                     [(fresh, Path('h2.xlsx')), (fresh, Path('undone.xlsx'))])
                    self.assertEqual([call.kwargs['rules_undone'] for call in tie.call_args_list], [False, True])
                    compare.assert_called_once_with(Path(expected), Path('example.pdf'), volatile=True)
                    report = '\n'.join(str(call.args[0]) for call in printed.call_args_list)
                    self.assertIn('PASS the run matches the release on 5 plan cells and uses its assumption record.', report)
                    self.assertIn("PASS the run with H2 undone uses the release's assumption record, pair count and seed. "
                                  "No plan cell is compared", report)
                    self.assertNotIn('on 0 plan cells', report)
                    self.assertIn('1 market figure differs between the run with H2 and the run with H2 undone.', report)
                    self.assertIn('Summary!E72 $2,463,967 with H2, $2,463,935 with H2 undone', report)
                    self.assertEqual('v1.7.0 workbook' in report, expected == 'undone.xlsx')
                    self.assertIn('held to the run with H2' + (' undone' if expected == 'undone.xlsx' else '') + '.', report)
            with patch.object(release_workbook, 'WORKBOOK', str(tracked)), \
                    patch.object(example_pdf_acceptance, 'check_run_of_release') as tie:
                with self.assertRaisesRegex(ValueError, 'approved synthetic artifact'):
                    example_pdf_acceptance.main(argv)
                tie.assert_not_called()

    def test_identical_runs_are_refused(self) -> None:
        """Passing the H2-undone run as both runs would hide every figure H2 moves, so it is refused."""
        import example_pdf_acceptance

        with patch.object(example_pdf_acceptance, 'check_run_of_release', return_value=5), \
                patch.object(example_pdf_acceptance, 'h2_moved_figures', return_value=[]), \
                patch.object(example_pdf_acceptance, 'check') as compare, patch('builtins.print'):
            with self.assertRaisesRegex(AssertionError, 'no market figure differs'):
                example_pdf_acceptance.main(['release.xlsm', 'example.pdf', '--run', 'undone.xlsx',
                                             '--run-h2-undone', 'undone.xlsx'])
        compare.assert_not_called()

    def test_release_run_can_undo_h2(self) -> None:
        """The independent run with H2 undone prices the whole reference on the rules before H2 and before the 2027 surcharge."""
        import h2_undone
        import release_example_run
        import v170_surcharge
        from risk_engine import quote
        from risk_engine.annual import AnnualModel

        seen, set_up = [], AnnualModel._set_up
        with TemporaryDirectory() as directory, \
                patch.object(release_example_run, 'refresh',
                             side_effect=lambda *_, **__: seen.append((quote.pooled_sale is h2_undone.whole_income_sale,
                                                                        AnnualModel._set_up is not set_up))):
            release_example_run.run_release_example(Path('release.xlsm'), Path(directory) / 'h2.xlsx')
            release_example_run.run_release_example(Path('release.xlsm'), Path(directory) / 'undone.xlsx',
                                                    h2_rule_undone=True)
        self.assertEqual(seen, [(False, False), (True, True)])
        self.assertIs(AnnualModel._set_up, set_up)
        # This release corrected the 2026 tier 4 amount by 1.20 a year; the rule before it has the older amount in both tables.
        yearly = {'E89': 0.0, 'E90': 1148.4, 'E91': 2886.0, 'E92': 4620.0, 'E93': 6356.4, 'E94': 6936.0}
        for tier_4 in (6356.4, 6355.200000000001):
            self.assertEqual(v170_surcharge.yearly_amounts({**yearly, 'E93': tier_4}), tuple(yearly.values()))
        self.assertIsNot(quote.pooled_sale, h2_undone.whole_income_sale)

    def test_volatile_dates_are_masked_only_when_asked(self) -> None:
        """Run times and the preparation date may differ between two runs of one release."""
        from example_pdf_acceptance import words

        first, second = 'Run 2026-12-12 12:29 • Prepared Dec 12, 2026', 'Run 2026-12-14 08:00 • Prepared Dec 14, 2026'
        self.assertEqual(words(first, volatile=True), words(second, volatile=True))
        self.assertNotEqual(words(first), words(second))


if __name__ == '__main__':
    unittest.main()

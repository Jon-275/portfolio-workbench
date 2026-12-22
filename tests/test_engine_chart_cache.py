"""The unpriced engine candidate must not inherit the release example's plotted data."""

from pathlib import Path
import unittest
from zipfile import ZipFile

from lxml import etree

import ledger_fields
from workbook_formulas import FormulaView

SUMMARY = 'xl/charts/chart1.xml'
RELEASE = Path(__file__).resolve().parents[1] / 'workbook' / 'retirement-model.xlsm'
SOURCES = ('RiskFloor', 'RiskBand', 'PortfolioBalance', 'RiskMedian')


def check_candidate(path: Path) -> None:
    """Check the packaged chart and all its live sources outside the XML transform."""
    with FormulaView(path) as book:
        chart = etree.fromstring(book.archive.read(SUMMARY))
        expected = [f"'Report_Data'!RMChart{name}" for series in SOURCES for name in ('PortfolioAge', series)]
        if [f.text for f in chart.findall('.//{*}f')] != expected:
            raise AssertionError('Unexpected summary chart bindings.')
        for tag in ('numCache', 'strCache', 'pt'):
            if chart.findall('.//{*}' + tag):
                raise AssertionError(f'Stale summary chart {tag}.')
        for name, col in zip(('PortfolioAge', *SOURCES), ('A', 'AF', 'AG', 'AE', 'AH'), strict=True):
            target = book.local_names['Report_Data', 'RMChart' + name]
            if f'${col}$2' not in target or '$Q$2' not in target:
                raise AssertionError(f'Unexpected chart range for {name}.')
            for r in range(2, 128):
                formula = book.cell('Report_Data', f'{col}{r}').formula or ''
                if not formula.startswith('IF(Engine_BaseStatus="current",') or not formula.endswith(',NA())'):
                    raise AssertionError(f'Unprotected base series at {col}{r}.')
                if name.startswith('Risk') and 'Risk_Data!$Z$1="current"' not in formula:
                    raise AssertionError(f'Unprotected market series at {col}{r}.')


class SummaryChartCache(unittest.TestCase):
    """Exercise the chart transformation on a priced workbook and on malformed series."""

    @classmethod
    def setUpClass(cls) -> None:
        """Read only the chart part from the tracked example."""
        with ZipFile(RELEASE) as source:
            cls.original = source.read(SUMMARY)

    def test_only_the_series_caches_are_removed(self) -> None:
        """Keep four ordered series, eight source formulas, labels, axes and formatting."""
        import engine_chart_cache as cache

        self.assertEqual(cache.SUMMARY_CHART, SUMMARY)
        before = etree.fromstring(self.original)
        self.assertTrue(before.findall('.//{*}numCache/{*}pt'))
        self.assertTrue(before.findall('.//{*}strCache/{*}pt'))
        for node in before.findall('.//{*}numCache') + before.findall('.//{*}strCache'):
            node.getparent().remove(node)
        clean = cache.clear_summary(self.original)
        self.assertEqual(etree.tostring(etree.fromstring(clean)), etree.tostring(before))
        self.assertEqual(cache.clear_summary(clean), clean)

    def test_unexpected_sources_are_refused(self) -> None:
        """A removed series, stale range or literal series cannot silently survive."""
        from engine_chart_cache import clear_summary

        for tag in ('series', 'age', 'balance', 'literal', 'duplicate'):
            with self.subTest(tag=tag):
                root = etree.fromstring(self.original)
                series = root.findall('.//{*}ser')[2]
                if tag == 'series':
                    series.getparent().remove(series)
                elif tag in ('age', 'balance'):
                    start = ledger_fields.ref('projection.primary_age', ledger_fields.FIRST_ROW)
                    end = ledger_fields.ref('projection.primary_age', ledger_fields.FIRST_ROW + 60)
                    series.findall('.//{*}f')[int(tag == 'balance')].text = start + ':' + end.split('!')[1]
                elif tag == 'literal':
                    ref = series.find('{*}val/{*}numRef')
                    ref.tag = ref.tag.replace('numRef', 'numLit')
                else:
                    etree.SubElement(series, series.find('{*}cat').tag)
                with self.assertRaises(ValueError):
                    clear_summary(etree.tostring(root))

"""The product is called PortfolioWorkbench wherever a person meets its name.

The owner chose the name on 28 December 2026, for the workbook file, the repository and the website too. A record of an earlier
release keeps the name it was made under: Git holds the v1.7.0 workbook as ``workbook/retirement-model.xlsm``.
"""
from pathlib import Path
import re
import subprocess
from unittest import TestCase, main

import build_site
import check_public_release
import start_here
import workbook_ci_receipt

ROOT = Path(__file__).resolve().parents[1]
NAME = 'PortfolioWorkbench'
OLD = re.compile(r'Retirement planner(?! for Excel)', re.IGNORECASE)
# Every file that shows a person the name: the first sheet, the message box, the front page and the site.
SHOWN = ('tools/start_here.py', 'tools/vba/engine/EngineRunner.bas', 'README.md', 'site/index.html', 'AGENTS.md', 'contracts/README.md')

OLD_NAMES = re.compile(r'retirement-model\\?\.xlsm|Jon-275/financial-model|jon-275\.github\.io/financial-model')
# Dated records, and the code that reads the v1.7.0 publication from Git or names it in a record.
RECORDS = re.compile(r'(CHANGELOG\.md|changes/|docs/releases/|docs/development/|contracts/fixtures/|tests/golden/'
                     r'|tests/(prepare_history|fresh_risk_fixture|python_baseline|cutover/dispositions|test_product_name)\.py'
                     r'|tests/reference/table_differences\.json|\.devloop/)')


class ProductName(TestCase):
    """One name, in every place that shows it."""

    def test_the_first_sheet_is_headed_by_the_name(self) -> None:
        self.assertEqual(start_here.CONTENT['B3'][0], NAME)

    def test_each_place_shows_the_name_and_not_the_old_one(self) -> None:
        for path in SHOWN:
            with self.subTest(path=path):
                text = (ROOT / path).read_text(encoding='utf-8')
                self.assertIn(NAME, text)
                self.assertIsNone(OLD.search(text))

    def test_the_site_shows_the_name_in_its_title_brand_and_foot(self) -> None:
        text = (ROOT / 'site/index.html').read_text(encoding='utf-8')
        for part in (f'<title>{NAME} |', f'content="{NAME}: ', f'aria-label="{NAME} home"', f'</span>{NAME}</a>', f'<span>{NAME} ·'):
            with self.subTest(part=part):
                self.assertIn(part, text)

    def test_the_file_the_repository_and_the_site_have_the_name(self) -> None:
        self.assertEqual(build_site.DOWNLOAD_SOURCES['portfolioworkbench-model.xlsm'], 'workbook/portfolioworkbench-model.xlsm')
        self.assertEqual(sorted(path.name for path in (ROOT / 'workbook').glob('*.xlsm')), ['portfolioworkbench-model.xlsm'])
        self.assertEqual(workbook_ci_receipt.REPOSITORY, 'Jon-275/portfolio-workbench')
        self.assertEqual(check_public_release.PAGES, 'https://jon-275.github.io/portfolio-workbench')

    def test_only_a_record_holds_an_old_name(self) -> None:
        files = subprocess.check_output(['git', 'ls-files', '-z'], cwd=ROOT, text=True).split('\0')[:-1]
        found = []
        for path in files:
            if RECORDS.match(path) or not (ROOT / path).is_file():
                continue
            text = (ROOT / path).read_bytes()
            if b'\0' not in text and OLD_NAMES.search(text.decode('utf-8')):
                found.append(path)
        self.assertEqual(found, [])


if __name__ == '__main__':
    main()

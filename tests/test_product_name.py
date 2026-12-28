"""The product is called PortfolioWorkbench wherever a person meets its name.

The owner chose the name on 28 December 2026. The file name, the repository name and the notes of earlier releases keep theirs.
"""
from pathlib import Path
import re
from unittest import TestCase, main

import start_here

ROOT = Path(__file__).resolve().parents[1]
NAME = 'PortfolioWorkbench'
OLD = re.compile(r'Retirement planner(?! for Excel)', re.IGNORECASE)
# Every file that shows a person the name: the first sheet, the message box, the front page and the site.
SHOWN = ('tools/start_here.py', 'tools/vba/engine/EngineRunner.bas', 'README.md', 'site/index.html', 'AGENTS.md', 'contracts/README.md')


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


if __name__ == '__main__':
    main()

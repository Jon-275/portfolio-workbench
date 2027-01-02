"""The figures the guides quote are held by a fixture, so none can go out of date unseen.

``SECTIONS`` is the shared list: a guide, its section and the fixture that holds the section's figures. It is not a scan of
every document. It has the two sections of the worked year and every section of the guides in ``GUIDES``. A fixture is a JSON
object whose ``figures`` each have the ``text`` as printed. The test of a fixture against the engine is the fixture's own:
``test_docs_worked_year`` and ``test_docs_guides``.
"""
from __future__ import annotations

import json
import re
import unittest
from collections.abc import Iterator
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
METHODS, WORKED_YEAR = 'docs/model-methods.md', 'tests/worked_year.json'
GUIDE_FIGURES = 'tests/guide_figures.json'
# The guides of which every section is listed: the reference pages, and a page for each thing a person wants to do.
GUIDES = ('docs/getting-started.md', 'docs/investing-early.md', 'docs/model-guide.md', 'docs/input-reference.md', 'docs/macro-runner.md',
          'docs/risk-analysis.md', 'docs/workbook-schedules.md',
          *sorted(f'docs/use-cases/{page.name}' for page in (ROOT / 'docs/use-cases').glob('*.md')))
# A dollar amount, a percentage, or a number with four or more decimals.
FIGURE = re.compile(r'\$\d+(?:,\d{3})*(?:\.\d+)?|\d+(?:,\d{3})*(?:\.\d+)?%|\d+\.\d{4,}')


def headings(guide: str) -> list[str]:
    """Return the second-level headings of a guide."""
    return re.findall(r'^## (.+)$', (ROOT / guide).read_text(encoding='utf-8'), flags=re.M)


# Guide, section heading, fixture.
SECTIONS = ((METHODS, 'One year, step by step', WORKED_YEAR), (METHODS, 'How a withdrawal is found', WORKED_YEAR),
            *((guide, heading, GUIDE_FIGURES) for guide in GUIDES for heading in headings(guide)))


def section(guide: str, heading: str) -> str:
    """Return the text of a guide's second-level section, without its heading."""
    text = (ROOT / guide).read_text(encoding='utf-8')
    found = re.search(rf'^## {re.escape(heading)}\n(.*?)(?=^## |\Z)', text, flags=re.M | re.S)
    if found is None:
        raise AssertionError(f'{guide} has no section {heading!r}.')
    return found.group(1)


def figures(text: str) -> Iterator[str]:
    """Yield each figure a text quotes. Link targets are not read."""
    yield from FIGURE.findall(re.sub(r'\]\([^)]*\)', ']', text))


class QuotedFigures(unittest.TestCase):
    """Hold each figure of the listed sections to its fixture, and each fixture to the sections."""

    def test_each_quoted_figure_is_in_the_fixture_of_its_section(self) -> None:
        """A figure in a section and not in its fixture is one that no test compares with the engine."""
        for guide, heading, fixture in SECTIONS:
            with self.subTest(guide=guide, section=heading):
                held = {figure['text'] for figure in json.loads((ROOT / fixture).read_text(encoding='utf-8'))['figures']}
                self.assertEqual(sorted(set(figures(section(guide, heading))) - held), [])

    def test_no_guide_quotes_a_figure_before_its_first_section(self) -> None:
        """The words above the first section belong to no section, so a figure there would be held by nothing."""
        for guide in GUIDES:
            with self.subTest(guide=guide):
                opening = (ROOT / guide).read_text(encoding='utf-8').partition('\n## ')[0]
                self.assertEqual(list(figures(opening)), [])


if __name__ == '__main__':
    unittest.main()

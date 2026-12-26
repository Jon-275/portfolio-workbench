"""The figures the guides quote are held by a fixture, so none can go out of date unseen.

``SECTIONS`` is the shared list: a guide, its section and the fixture that holds the section's figures. It is not a scan of
every document. Task cp6-d1 lists the two sections of the worked year; cp6-u4 adds the guides it edits. A fixture is a JSON
object whose ``figures`` each have the ``text`` as printed. The test of a fixture against the engine is the fixture's own,
here ``test_docs_worked_year``.
"""
from __future__ import annotations

import json
import re
import unittest
from collections.abc import Iterator
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
METHODS, WORKED_YEAR = 'docs/model-methods.md', 'tests/worked_year.json'
# Guide, section heading, fixture.
SECTIONS = ((METHODS, 'One year, step by step', WORKED_YEAR), (METHODS, 'How a withdrawal is found', WORKED_YEAR))
# A dollar amount, a percentage, or a number with four or more decimals.
FIGURE = re.compile(r'\$\d+(?:,\d{3})*(?:\.\d+)?|\d+(?:,\d{3})*(?:\.\d+)?%|\d+\.\d{4,}')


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


if __name__ == '__main__':
    unittest.main()

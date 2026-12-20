"""B7b, Python side (unit K-6a): the census of the product reader's refusals is complete and every site is mapped once.

The census is regenerated from the source on every run, so a refusal added to ``plan_inputs``
or ``scenario`` without a census entry fails here. Each site carries exactly one mapping of
``reader_refusal_census.MAPPINGS``; an ``unmatched`` site is counted and named in the output,
never dropped. The tests that set a plan both ways for each mapped site need the candidate's
``EngineSheetRead`` (unit K-6d); until then every site is ``unmatched`` and the count says so.
"""

from __future__ import annotations

import unittest
from collections import Counter

import reader_refusal_census as census


class ReaderRefusalCensusTests(unittest.TestCase):
    """The committed census against the source, and its mappings."""

    def test_census_is_the_source(self) -> None:
        """Every refusal site of the reader modules is in the census with its count, and nothing else is."""
        found = Counter(census.sites())
        self.assertEqual({site: entry['count'] for site, entry in census.census().items()}, dict(found))

    def test_each_site_has_one_mapping_with_a_reason(self) -> None:
        """Each site names one known mapping and a reason; the unmatched ones are counted and named."""
        mapped = census.census()
        for site, entry in mapped.items():
            with self.subTest(site=site):
                self.assertIn(entry['mapping'], census.MAPPINGS)
                self.assertTrue(entry['reason'].strip())
        tally = census.tally(mapped)
        unmatched = sorted(site for site, entry in mapped.items() if entry['mapping'] == 'unmatched')
        print(f'\nreader refusal census: {sum(entry["count"] for entry in mapped.values())} sites, {len(mapped)} '
              f'distinct, by mapping {dict(sorted(tally.items()))}; unmatched ({len(unmatched)}), mapped by K-6d: '
              f'{unmatched}')


if __name__ == '__main__':
    unittest.main()

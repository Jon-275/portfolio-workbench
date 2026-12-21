"""B7b. Map every call site and prove each reachable refusal against the Python reader."""

from collections import Counter
from pathlib import Path
import unittest

import reader_refusal_census as census


class ReaderRefusalCensusTests(unittest.TestCase):
    def test_census_is_the_source(self):
        sites = census.sites()
        self.assertEqual(len(set(sites)), len(sites))
        self.assertEqual(Counter(sites), {site: entry['count'] for site, entry in census.census().items()})
        self.assertEqual(sum(site.startswith('plan_inputs:_entered:') for site in sites), 13)
        self.assertEqual(sum(site.startswith('scenario:_risk_inputs:_number:') for site in sites), 3)

    def test_every_site_has_a_witness_or_a_specific_reason(self):
        from reader_refusal_census_cases import PROBES
        mapped = census.census()
        names = {case.name for case in PROBES}
        self.assertEqual(len(names), len(PROBES))
        self.assertFalse([k for k, v in mapped.items() if v['mapping'] == 'unmatched'])
        for site, item in mapped.items():
            with self.subTest(site=site):
                self.assertIn(item['mapping'], census.MAPPINGS)
                self.assertGreater(len(item['reason']), 18)
                if item['mapping'] == 'unreachable':
                    self.assertNotIn('case', item)
                else:
                    self.assertIn(item['case'], names)
        print('Reader guard sites', census.tally(mapped))

    def test_python_reader_reaches_each_mapped_site(self):
        from reader_refusal_census_cases import PROBES, prove_python
        found = prove_python(census.ROOT / 'workbook' / 'retirement-model.xlsm')
        self.assertEqual(set(found), {case.name for case in PROBES})
        for site, item in census.census().items():
            if 'case' in item:
                self.assertIn(site, found[item['case']], site)


if __name__ == '__main__':
    unittest.main()

"""B7b. Map every call site and prove each reachable refusal against the Python reader."""

from collections import Counter, defaultdict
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



class ReaderProofControls(unittest.TestCase):
    """Offline edits to captured outcomes cannot satisfy the live gate."""

    @staticmethod
    def samples(cases):
        import reader_refusal_census_live as live

        lines = ['run 0 0 -> done|complete']
        for case in cases:
            action = 'run 101 0' if case.route == 'market' else 'run 1 0'
            stopped = f'{action} -> failed|Calculation stopped. '
            accepted = stopped + live.READ[case.route]
            lines.append(accepted if case.vba == live.VALID else stopped + case.vba)
            state = '61|stale|OK'
            if case.vba == live.INVALID:
                state = '0|invalid|Extend or correct the plan'
            if case.route == 'market':
                state = '61|current|' + ('Review risk assumptions' if case.vba == live.MARKET else 'OK')
            lines.extend((f'proof {case.name}|{state}', accepted, f'proof restore-{case.name}|61|current|OK'))
        return lines

    def test_every_dropped_check_and_wrong_failure_is_detected(self):
        import reader_refusal_census_live as live

        rows = self.samples(live.PROBES)
        live.verify(rows)
        for i, case in enumerate(live.PROBES):
            start = 1 + i * 4
            for offset, bad in [(0, rows[start + 2]), (0, 'failed|Wrong reason'), (2, 'failed|no recovery'),
                                (3, rows[start + 3].replace('current', 'invalid'))]:
                if bad == rows[start + offset]:
                    continue
                with self.subTest(name=case.name, edit=offset), self.assertRaises(ValueError):
                    live.verify([*rows[:start + offset], bad, *rows[start + offset + 1:]])
        for altered in (rows[:-1], rows + rows[:1], [row.replace('|0|invalid|', '|61|invalid|') for row in rows],
                        [row.replace('|Review risk assumptions', '|OK') for row in rows]):
            with self.assertRaises(ValueError):
                live.verify(altered)

    def test_splits_require_complete_distinct_commands_and_identical_candidate(self):
        import reader_refusal_census_live as live
        from tempfile import TemporaryDirectory
        from shutil import copyfile

        book = census.ROOT / 'workbook/retirement-model.xlsm'
        with TemporaryDirectory() as scratch:
            groups = [Path(scratch) / name for name in ('market', 'base')]
            for group, cases in zip(groups, (live.PROBES[:10], live.PROBES[10:]), strict=True):
                path = group / 'cases'
                path.mkdir(parents=True)
                if cases[0].name == 'logical':
                    live.logical_copy(book, path / book.name)
                else:
                    copyfile(book, path / book.name)
                (group / 'state.bas').write_text(live.instrument(live.calc.DRIVER.read_text('ascii')), encoding='ascii')
                (path / 'started.txt').write_text('started')
                (path / 'done.txt').write_text('done')
                (path / 'commands.txt').write_text('\n'.join([book.name, *live.commands(book, cases)]))
                (path / 'results.txt').write_text('\n'.join(self.samples(cases)))
            live.validate_groups(book, groups)
            for bad in (groups[:1], groups + groups[:1]):
                with self.assertRaises(ValueError):
                    live.validate_groups(book, bad)
            for file in ('started.txt', 'done.txt', 'commands.txt', 'results.txt', book.name):
                target = groups[0] / 'cases' / file
                before = target.read_bytes()
                target.write_bytes(before + b'bad')
                with self.subTest(changed=file), self.assertRaises(ValueError):
                    live.validate_groups(book, groups)
                target.write_bytes(before)

    def test_unmatched_or_misclassified_site_cannot_pass(self):
        from unittest.mock import patch

        mapped = census.census()
        changed = next(site for site, item in mapped.items() if item.get('case') == 'age')
        witnessed = defaultdict(set)
        for site, item in mapped.items():
            if 'case' in item:
                witnessed[item['case']].add(site)
        with patch('reader_refusal_census_cases.prove_python', return_value=witnessed):
            self.assertEqual(census.check(Path('unused'))['unmatched'], 0)
        for edit in ({'mapping': 'unmatched'}, {'mapping': 'unreachable'}, {'mapping': 'vba'}, {'case': 'end'}):
            with self.subTest(edit=edit), patch.object(census, 'census', return_value={
                    **mapped, changed: {**mapped[changed], **edit}}), patch(
                    'reader_refusal_census_cases.prove_python', return_value=witnessed), self.assertRaises(ValueError):
                census.check(Path('unused'))


if __name__ == '__main__':
    unittest.main()

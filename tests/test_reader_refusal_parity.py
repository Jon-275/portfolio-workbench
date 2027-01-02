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
        self.assertEqual(sum(site.startswith('plan_inputs:_entered:') for site in sites), 16)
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
        import cp4_gate
        from reader_refusal_census_cases import PROBES, prove_python
        found = prove_python(cp4_gate.authored())
        self.assertEqual(set(found), {case.name for case in PROBES})
        for site, item in census.census().items():
            if 'case' in item:
                self.assertIn(site, found[item['case']], site)

    def test_a_saved_error_in_a_fund_the_plan_does_not_use_is_refused(self) -> None:
        """The probes cannot enter an error value. In a fund of the plan the fund's own sentence names it, elsewhere the cell."""
        import cp4_gate
        from contextlib import closing
        from openpyxl import load_workbook
        from risk_engine import plan_inputs
        from risk_engine.scenario import ScenarioError
        with closing(load_workbook(cp4_gate.authored(), read_only=True, keep_links=False)) as book:
            for address, text in (('I5', 'VTI has a return that is not a number.'),
                                  ('I6', 'Fund_List!I6: formula error or expected a literal value.'),
                                  ('D6', 'Fund_List!D6: formula error or expected a literal value.')):
                view = plan_inputs._Book(book, {'Fund_List': {address: '#N/A'}})
                view['Fund_List'].entries[address].data_type = 'e'
                with self.subTest(cell=address), self.assertRaises(ScenarioError) as refused:
                    plan_inputs.read_plan_inputs(view)
                self.assertEqual(str(refused.exception), text)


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
            if case.mapping == 'invalid':
                state = '0|invalid|Market risk needs a plan with at least one year after the opening year. Check Plan through age and any message on Plan Inputs.'
            if case.name == 'selector':
                state = '0|invalid|Check Medicare return history inputs'
            if case.name == 'taxable':
                state = '0|invalid|Check tax inputs'
            if case.name == 'cap':
                state = '61|invalid|OK'
            if case.route == 'market':
                state = '61|current|' + ('Review risk assumptions' if case.vba == live.MARKET else 'OK')
            lines.extend((f'proof {case.name}|{state}', accepted, f'proof restore-{case.name}|61|current|OK'))
        return lines

    def test_blank_restoration_reprotects_before_the_next_read(self) -> None:
        """A protected overflow row needs explicit clearing and a fresh read of its empty type."""
        import reader_refusal_census_live as live

        code = live.instrument(live.calc.DRIVER.read_text('ascii'))
        body = code.split('Private Sub SetCell', 1)[1].split('End Sub', 1)[0]
        sequence = ['wasProtected = sheet.isProtected()', 'If wasProtected Then sheet.unprotect("")',
                    'cell.clearContents(23)', 'If wasProtected Then sheet.protect("")',
                    'If sheet.isProtected() <> wasProtected Then Err.Raise']
        self.assertEqual([body.index(item) for item in sequence], sorted(body.index(item) for item in sequence))
        self.assertIn('valid = cell.getType() = 0', code)
        self.assertIn('SetCell words\n            VerifyEdit words', code)

    def test_exact_calc_refusal_precedence_and_active_cap_address(self):
        import reader_refusal_census_live as live

        cases = {case.name: case for case in live.PROBES}
        self.assertEqual(cases['cap'].edits, {'D28': 1000000000001})
        self.assertTrue(cases['cap'].python.startswith('InputAboveCap: Inputs!D25 '))
        for name, refusal, proof, wrong, bad_proof in (
                ('logical', 'Enter a number at Risk_Settings!B5', '61|current|OK',
                 'Check the market assumptions.', '61|current|Review risk assumptions'),
                ('selector', 'Choose an investment mix from the list on Plan Inputs.', '0|invalid|Check Medicare return history inputs',
                 'Check the active plan inputs.', '0|invalid|OK'),
                ('taxable', 'Check the active plan inputs.', '0|invalid|Check tax inputs',
                 'Check taxable basis at Inputs!B25/B51.', '0|invalid|Market risk needs a plan with at least one year after the opening year. Check Plan through age and any message on Plan Inputs.'),
                ('cap', 'InputAboveCap: Inputs!B25 is above the cap.', '61|invalid|OK',
                 'InputAboveCap: an Inputs money row is above the cap or not a number.', '61|stale|OK')):
            with self.subTest(case=name):
                case = cases[name]
                rows = self.samples([case])
                prefix = 'run 101 0' if name == 'logical' else 'run 1 0'
                rows[1] = f'{prefix} -> failed|Calculation stopped. {refusal}'
                rows[2] = f'proof {name}|{proof}'
                live.verify(rows, [case])
                with self.assertRaises(ValueError):
                    live.verify([rows[0], rows[1].replace(refusal, wrong), *rows[2:]], [case])
                if bad_proof:
                    with self.assertRaises(ValueError):
                        live.verify([*rows[:2], f'proof {name}|{bad_proof}', *rows[3:]], [case])

    def test_every_refusal_rejects_a_false_row_count_or_state(self) -> None:
        """A correct message cannot excuse publishing results for the wrong plan."""
        import reader_refusal_census_live as live

        for case in live.PROBES:
            rows = self.samples([case])
            live.verify(rows, [case])
            parts = rows[2].split('|')
            for index, wrong in [(1, '60'), (2, 'running')]:
                altered = parts.copy()
                altered[index] = wrong
                with self.subTest(case=case.name, index=index), self.assertRaises(ValueError):
                    live.verify([*rows[:2], '|'.join(altered), *rows[3:]], [case])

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
        import cp4_gate

        book = cp4_gate.authored()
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

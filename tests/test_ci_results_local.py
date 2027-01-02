"""Preview result controls use the actual workflow selectors and no workbook hosts."""
from __future__ import annotations

import hashlib
import io
import json
import os
from pathlib import Path
import shlex
import sys
from tempfile import TemporaryDirectory
from typing import Any
import unittest
from unittest.mock import patch

import ci_job_local as jobs
import ci_results_local as results
from ci_results_local import SKIPS, STEPS, check_results

MATRIX = {
    'cutover': (1,), 'package': (22, 12, 9, 2), 'base': (2, 2), 'ledgers': (14,), 'conversion': (3, 1, 1),
    'market': (5, 4, 6, 4, 1, 1, 2), 'market-kernel': (18, 1), 'market-paths': (16, 1, 1, 10, 2),
    'recovery': (32, 1, 1, 13, 1),
    'reader-0': (2,), 'reader-1': (2,), 'reader-2': (2,), 'reader-3': (2,),
    'grid-0': (1, 1), 'grid-1': (1,), 'grid-2': (1,), 'grid-3': (1,),
}
EXCEL = ('logical-value-replaced-by-its-text-turns-stale seventeen-digit-entry-makes-context-error '
         'pasted-17-digit-input-is-invalid save-and-reopen-stays-current second-workbook-open-and-active')


def node_output() -> str:
    """Synthesize the Linux Node 24 transcript in declaration order, without running Node."""
    source = Path(__file__).with_name('gemini_review.test.mjs').read_text(encoding='utf-8')
    cases = [line.split("'")[1] for line in source.splitlines() if line.startswith("test('")]
    return (''.join(f'✔ {name} ({i}.123456ms)\n' for i, name in enumerate(cases))
            + 'ℹ tests 36\nℹ suites 0\nℹ pass 36\nℹ fail 0\nℹ cancelled 0\n'
              'ℹ skipped 0\nℹ todo 0\nℹ duration_ms 1000.25\n')


def summary(n: int, skips: tuple[int, ...] = ()) -> str:
    """Write a default unittest footer and ordinal progress marks."""
    progress = ''.join('s' if i in skips else '.' for i in range(1, n + 1))
    status = f'OK (skipped={len(skips)})' if skips else 'OK'
    return f'{progress}\n{"-" * 70}\nRan {n} test{"" if n == 1 else "s"} in 0.062s\n\n{status}\n'


def arm(part: str) -> str:
    """Include the lane-specific prints that accompany a real command."""
    raw = ''.join(map(summary, MATRIX[part]))
    if part == 'cutover':
        return ('KS preview ks-single seed 2026 vary on: normal 5 pairs, 2 legs, 43 outcomes, '
                '3 replays, 595823 positions per leg, ordered tape verified.\n') + raw
    if part == 'conversion':
        alone = 'alone: 3 inputs, 15074 matched by hex.\nalone alone elapsed 30.12s\n'
        fresh = ''.join(f'one-request: 1 inputs, 195 matched by hex.\none-request {row} elapsed 1.23s\n'
                        for row in (1, 26, 53))
        result = ('K8a isolation 77bd054b9dfbea5810ea317cacb0f8d3c9794854ad2c4908704f04dc79d7100f probe '
                  'e61ea233c31e6437a7ce2df01eea9509b9bcf89db1a6f57b78e0d3e12a8a80d2 census (225, 215). '
                  '56 standalone rows, signed-zero TX and SEPP, three first solves matched by hex.\n')
        live = '26 live comparison checks, 31460 detail slots, one base and one market batch in 871.2s.\n'
        return summary(3) + alone + fresh + result + summary(1) + live + summary(1)
    if part.startswith('reader-'):
        return raw + f'Reader group {part[-1]}: {results.READER_GROUPS[int(part[-1])]} edits and restores verified.\n'
    if part.startswith('grid-'):
        n = int(part[-1])
        return ''.join(f'Partial worker {n}/4, limit {value}, households {list(range(n + 1, 14, 4))}.\n'
                       for value in (250000., .49, 0.)) + raw
    if part == 'recovery':
        return (summary(32) + 'Excel evidence required separately for ' + EXCEL + '\n'
                'Reader mapping only here. Four independent live groups are required.\n'
                + ''.join(map(summary, (1, 1, 13, 1))))
    return raw


class Results(unittest.TestCase):
    def setUp(self) -> None:
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.log = Path(folder.name) / 'combined.log'
        scope = jobs.Scope('1' * 40, '2' * 40, 'full')
        plans = jobs.plan(jobs.read(), scope, list(jobs.JOBS))
        self.steps = [(i.job, i.part, s) for i in plans for s in i.steps if 'run' in s and s['run'] not in jobs.SETUP]
        self.parts = {part: s for job, part, s in self.steps if job == jobs.ENGINE}

    def engine(self, part: str, raw: str) -> dict[str, Any]:
        self.log.write_text(raw)
        return check_results(jobs.ENGINE, part, self.parts[part], self.log)

    def test_every_matrix_arm_requires_exactly_its_own_passing_tests(self) -> None:
        self.assertEqual(self.parts.keys(), MATRIX.keys())
        proof = arm('cutover')
        self.assertEqual(self.engine('cutover', proof)['commands'][0]['reviewed_cases'],
                         ['test_cutover_market_preview.CandidateInCalc.test_original_and_observed_match'])
        self.assertRaises(ValueError, self.engine, 'grid-1', proof)
        witness = proof.splitlines(keepends=True)[0]
        self.engine('cutover', 'setup warning\n' + proof)
        for bad in (summary(1), witness + proof, 'REJECTED: ' + proof, proof + 'later failure\n',
                    summary(1) + witness, '.' + witness + summary(1)[2:],
                    proof.replace('\n.\n', '\n. more text\n'),
                    proof.replace('43 outcomes', '42 outcomes'), proof.replace('2 legs', '1 leg'),
                    proof.replace('vary on', 'vary off'), proof.replace('ordered tape verified.', '')):
            with self.subTest(transcript=bad), self.assertRaises(ValueError):
                self.engine('cutover', bad)
        for part, counts in MATRIX.items():
            raw = arm(part)
            with self.subTest(part=part):
                result = self.engine(part, raw)
                self.assertEqual(result['kind'], 'unittest')
                self.assertEqual(result['ran'], sum(counts))
                self.assertEqual(result['passed'], sum(counts))
                self.assertEqual([c['ran'] for c in result['commands']], list(counts))
                self.assertEqual(result['log_sha256'], hashlib.sha256(raw.encode()).hexdigest())
                self.assertEqual(json.loads(json.dumps(result)), result)
                for n in counts:
                    for bad in ('', summary(0), summary(n + 1), summary(n, (1,)), summary(n, tuple(range(1, n + 1)))):
                        with self.assertRaises(ValueError):
                            self.engine(part, raw.replace(summary(n), bad, 1))

    def test_live_unittest_results_for_dummy_cases(self) -> None:
        class StandIn(unittest.TestCase):
            def test_pass(self) -> None:
                pass

            @unittest.skip('not run')
            def test_skip(self) -> None:
                pass

            @unittest.expectedFailure
            def test_xfail(self) -> None:
                self.fail('known')

        for method in ('test_pass', 'test_skip', 'test_xfail'):
            stream = io.StringIO()
            result = unittest.TextTestRunner(stream=stream).run(unittest.TestSuite([StandIn(method)]))
            self.assertTrue(result.wasSuccessful())
            raw = arm('grid-1').replace(summary(1), stream.getvalue())
            if method == 'test_pass':
                self.assertEqual(self.engine('grid-1', raw)['passed'], 1)
            else:
                with self.assertRaises(ValueError):
                    self.engine('grid-1', raw)

    def test_malformed_duplicated_or_inconsistent_transcripts(self) -> None:
        good = summary(14)
        for bad in ('', 'OK\n', 'true\n', good * 2, good + 'FAILED (errors=1)\n', good + 'Ran 1 test in 0.1s\n',
                    good.replace('14 tests', '14 test'), good.replace('0.062s', 'nan'), good.replace('OK', 'FAILED'),
                    good.replace('OK', 'OK (unexpected successes=1)'), good.replace('OK', 'OK (expected failures=1)'),
                    good.replace('OK', 'OK (skipped=11)'), good.replace('..', '.s'), good.replace('..', '.x'),
                    good.replace('..', '.'), good.replace('---', ''), good.removesuffix('OK\n')):
            with self.subTest(raw=bad), self.assertRaises(ValueError):
                self.engine('ledgers', bad)
        self.assertEqual(self.engine('ledgers', good.replace('..', '.printed\n.', 1))['passed'], 14)

    def test_group_ownership_and_disclosed_exclusions(self) -> None:
        for part, source in [('grid-1', 'grid-2'), ('reader-1', 'reader-3')]:
            for bad in (arm(source), ''.join(map(summary, MATRIX[part])), arm(part) + arm(part).splitlines()[-1] + '\n'):
                with self.assertRaises(ValueError):
                    self.engine(part, bad)
        for part, before, after in [('grid-3', '0.49', '0.4'), ('grid-0', '[1, 5, 9, 13]', '[5, 9, 13]'),
                                    ('reader-0', '16 edits', '15 edits'), ('reader-1', '16 edits', '15 edits'),
                                    ('reader-2', '15 edits', '14 edits'), ('reader-3', '15 edits', '14 edits'),
                                    ('recovery', EXCEL, 'partial'),
                                    ('recovery', 'Reader mapping only', 'Nothing')]:
            with self.assertRaises(ValueError):
                self.engine(part, arm(part).replace(before, after))
        self.assertEqual(self.engine('recovery', arm('recovery'))['excluded'], EXCEL.split())

    def test_identical_conversion_footers_need_independent_numerical_witnesses(self) -> None:
        import conversion_isolation as isolation

        raw = arm('conversion')
        # Check the printed tree and probe independently, without executing the host fixture.
        # The digest leaves out the approval registry, the one tool that the release commit changes.
        tree = isolation.fixture.quote.calculation_tools()
        listing = '100644 blob 1\tbuild_site.py\n100644 blob {}\trelease_workbook.py\n'
        digest = isolation.fixture.quote.calculation_tools(listing.format(2))
        self.assertEqual(isolation.fixture.quote.calculation_tools(listing.format(3)), digest)
        self.assertNotEqual(isolation.fixture.quote.calculation_tools(listing.format(2).replace('blob 1', 'blob 4')), digest)
        modules = isolation.parity.loader_sources()
        patched = isolation.sources(modules)
        isolation.conversion_state.check_fresh(patched)
        probe = hashlib.sha256(patched['ParityConversion'].encode()).hexdigest()
        self.assertIn(f'K8a isolation {tree} probe {probe} census {isolation.conversion_state.check(modules)}.', raw)
        with self.assertRaises(ValueError):
            self.engine('conversion', raw.replace(tree, '421fb1ebf635110f1b9a482fa72116b41c1775df'))
        with self.assertRaises(ValueError):
            self.engine('conversion', raw.replace(tree, '50cfff4fb1f34dd9fc7ebdf8f906feddba494bd7'))
        with self.assertRaises(ValueError):
            self.engine('conversion', raw.replace(tree, '0411faec2578ab8a5653da1e0b376c7a9517f848'))
        with self.assertRaises(ValueError):
            self.engine('conversion', raw.replace(tree, '5a57385059f82167c1c435299d7657e405b56403'))
        with self.assertRaises(ValueError):
            self.engine('conversion', raw.replace(tree, '241baa4da7e98024292d7205793d9585b3b9d08c'))
        with self.assertRaises(ValueError):
            self.engine('conversion', raw.replace(tree, 'd384689632e0964155abfb57edf2681435362cd1'))
        with self.assertRaises(ValueError):
            self.engine('conversion', raw.replace(tree, '1c6913186ab9b2278c72916586020765aec4b5bc'))
        with self.assertRaises(ValueError):
            self.engine('conversion', raw.replace(tree, 'ec12324da0afd56542dd6f46225af3d8bc3054fa'))
        with self.assertRaises(ValueError):
            self.engine('conversion', raw.replace(tree, '4702b98f79a7ef77025f6784e3eb22fc6e9012d0'))
        with self.assertRaises(ValueError):
            self.engine('conversion', raw.replace(tree, '8f3d580b6899b014384d5767a6cfbb25d71fa35b'))
        with self.assertRaises(ValueError):
            self.engine('conversion', raw.replace(tree, '16d0dea169775b7ecdbf197670caded0df53d811'))
        with self.assertRaises(ValueError):
            self.engine('conversion', raw.replace(tree, '57d2f65a45294616b07eba3329a923ab805b14af'))
        with self.assertRaises(ValueError):
            self.engine('conversion', raw.replace(tree, '2cb272e537329eab9c35e66737d966d7e4267e89'))
        with self.assertRaises(ValueError):
            self.engine('conversion', raw.replace(tree, 'c39d77812124457f8cda450aad0239b5c68c56c9'))
        with self.assertRaises(ValueError):
            self.engine('conversion', raw.replace(tree, 'e83f001d30f44044e99cd77e26cb6deed513e37d'))
        with self.assertRaises(ValueError):
            self.engine('conversion', raw.replace(tree, 'e2db829540f78b595cc7ad0b3d41be3810842c5a'))
        with self.assertRaises(ValueError):
            self.engine('conversion', raw.replace(tree, 'e6ccbe0697b0215c3eb3c58a0bc81b6e4c41de5e'))
        with self.assertRaises(ValueError):
            self.engine('conversion', raw.replace(tree, '5e03e23e6fec3b4d0336b782fa7e236df4bb3f44'))
        with self.assertRaises(ValueError):
            self.engine('conversion', raw.replace(tree, '78e4e87ee2cc9a43d3126d1984ef6f23b2f7ae6f'))
        with self.assertRaises(ValueError):
            self.engine('conversion', raw.replace(tree, '037855c917327b2ad501acdb4f8099bac178e030'))
        with self.assertRaises(ValueError):
            self.engine('conversion', raw.replace(tree, '04b1fa5ab5fe24cd011ae7d510e9c121ca578fb1'))
        with self.assertRaises(ValueError):
            self.engine('conversion', raw.replace(tree, '6194e87bc60910d1d55c617a6de157ddc75c4311'))
        with self.assertRaises(ValueError):
            self.engine('conversion', raw.replace(tree, 'c06a7d14c1dcd4f57316262fedca639a0e70a20d'))
        with self.assertRaises(ValueError):
            self.engine('conversion', raw.replace('225, 215', '239, 212'))
        for original in ('15074', '195 matched', '26 elapsed', '53 elapsed', '77bd054b', 'e61ea233',
                         '225, 215', '56 standalone', '26 live', '31460'):
            self.assertIn(original, raw)
            with self.subTest(original=original), self.assertRaises(ValueError):
                self.engine('conversion', raw.replace(original, 'other', 1))
        for bad in (summary(3) + summary(1) * 2, raw + 'alone: 3 inputs, 15074 matched by hex.\n',
                    raw.replace('26 elapsed', '1 elapsed')):
            with self.assertRaises(ValueError):
                self.engine('conversion', bad)
        # A child can flush stdout after unittest writes the footer to stderr.
        a, b, c = raw.split(summary(1))
        self.assertEqual(self.engine('conversion', summary(3) + summary(1) + a.removeprefix(summary(3))
                                     + summary(1) + b + c)['passed'], 5)

    def test_unreviewed_dispatch_or_flags_cannot_reuse_good_logs(self) -> None:
        step = self.parts['base']
        self.log.write_text(arm('base'))
        for change in ({'run': 'true'}, {'run': step['run'].replace('LiveTransaction', 'BaseTransaction')},
                       {'env': {}}, {'env': dict(step['env'], PART='ledgers')}):
            with self.assertRaises(ValueError):
                check_results(jobs.ENGINE, 'base', {**step, **change}, self.log)
        with self.assertRaises(ValueError):
            check_results(jobs.ENGINE, 'cutover', dict(step, env=dict(step['env'], PART='cutover')), self.log)

    def test_linux_progress_can_be_interrupted_but_must_retain_order(self) -> None:
        """Replay the warning and buffered writes from the native ARM structure job."""
        job, part, step = next(t for t in self.steps if 'test_engine_fixture.py' in t[-1]['run'])
        calls = results._commands(job, part, step)
        logs = [summary(n, next((pos for file, (pos, _) in SKIPS.items() if f"'{file}'" in line), ()))
                for line, n in calls]

        def replay(name: str, marks: str) -> None:
            """Change only one command's progress while preserving all real selector counts."""
            index, = [i for i, (line, _) in enumerate(calls) if f"'{name}'" in line
                      and (name != 'test_conversion_matrix.py' or line.endswith('-k Offline'))]
            output = marks + '\n' + logs[index].split('\n', 1)[1]
            self.log.write_text(''.join([*logs[:index], output, *logs[index + 1:]]))
            check_results(job, part, step, self.log)

        area = "'Annual Detail'!$B$2:INDEX('Annual Detail'!$J$5:$J$131,MAX(1,Report_Data!$Q$2+1))."
        warning = ('/venv/lib/python3.12/site-packages/openpyxl/reader/workbook.py:118: '
                   f'UserWarning: Print area cannot be set to Defined name: {area}\n'
                   '  warn(f"Print area cannot be set to Defined name: {defn.value}.")\n')
        trace = 'ResourceWarning: Enable tracemalloc to get the object allocation traceback\n'
        resource = ('/usr/lib/python3.12/subprocess.py:1127: ResourceWarning: subprocess 31200 is still running\n'
                    '  _warn("subprocess %s is still running" % self.pid,\n' + trace)
        limit = "Limit 0.0, 234 comparisons, 234 values: {'matched': 9, 'allowance differs': 30}\n"
        start = 'Starting texas-example at 0.\n'
        replay('test_conversion_matrix.py', '.' * 7 + start + '.')
        with self.assertRaises(ValueError):
            replay('test_conversion_matrix.py', '.' * 6 + start + '..')
        fixture = 'test_engine_fixture.py'
        actual = '.' * 8 + warning + '.' * 18 + 's......'
        replay(fixture, actual)
        replay(fixture, 'EngineTypes (kernel): 0 findings.\nstrata 90\n' + actual)
        for bad in (actual.replace(area, area + 's'), actual.replace(area, ''),
                    's' + limit + actual, 'F' + start + actual):
            with self.subTest(bad=bad), self.assertRaises(ValueError):
                replay(fixture, bad)
        replay('test_engine_parity.py', '.' * 11 + 's' * 13 + '.' * 16 + resource + '.' + resource + '.' * 14)
        replay('test_nightly_parity_workflow.py', '...' + limit + '.' * 17 + 's' + '.' * 23)
        with self.assertRaises(ValueError):
            replay('test_nightly_parity_workflow.py', '..' + limit + '.' * 18 + 's' + '.' * 23)
        for bad in (actual[1:], '.' + actual, actual.replace('.s.', 's..'), actual.replace('s.', 'Fs'),
                    actual.replace('  warn(', '  partial('), actual.replace(warning, 'unrecognized\n'), actual.replace(warning, limit),
                    actual.replace(warning, '\n'), actual + '\n.', 's' + warning + '.' * 33, actual + 's'):
            with self.subTest(bad=bad), self.assertRaises(ValueError):
                replay(fixture, bad)

        # A buffered, unterminated field census can flush just before the remaining dots.
        name = 'test_engine_written_view.py'
        census = 'nonzero compared cells by new field: checks.taxable_basis_reconciliation 0/663'
        xml = ('/usr/lib/python3.12/xml/etree/ElementTree.py:1284: ResourceWarning: unclosed file '
               "<_io.BufferedReader name='/tmp/job-jlbff14n/work/workbook/portfolioworkbench-model.xlsm'>\n"
               "  self._parser.feed(data)\n" + trace)
        field_marks = '.' * 11 + xml + '.' * 17 + '\n' + census + '.' * 7
        with patch.object(results, 'FIELD_CENSUS', hashlib.sha256(census.encode()).hexdigest()):
            replay(name, field_marks)
            complete = '.' * 35
            replay(name, complete + '\n' + census)
            replay(name, census + '\n' + complete)
            for bad in (complete + '\n' + census + 's', complete + '\n' + census.replace('663', '664'),
                        'E' + census + '\n' + complete, census + '\n' + field_marks):
                with self.subTest(bad=bad), self.assertRaises(ValueError):
                    replay(name, bad)
            for bad in (field_marks[1:], field_marks + '.', field_marks.replace('663', '664'),
                        field_marks.replace(xml, 'message\n'), field_marks[:-1] + 's', field_marks[1:] + '.'):
                with self.subTest(bad=bad), self.assertRaises(ValueError):
                    replay(name, bad)

    def test_structure_exclusions_are_explicit_and_position_specific(self) -> None:
        job, part, step = next(t for t in self.steps if 'test_excel_digits_record.py' in t[-1]['run'])
        body = ''.join(map(summary, (19, 11, 1, 11)))
        self.log.write_text(body + summary(10, (5, 7)))
        report = check_results(job, part, step, self.log)
        self.assertEqual((report['ran'], report['passed'], report['skipped']), (52, 50, 2))
        for tail in (summary(10), summary(10, (1, 2)), summary(10, (5,)), summary(10, (5, 7, 8))):
            self.log.write_text(body + tail)
            with self.assertRaises(ValueError):
                check_results(job, part, step, self.log)

    def test_exact_node_cases_and_summary(self) -> None:
        """Every pass and all summary fields matter, including the non-run categories."""
        job, part, step = next(x for x in self.steps if x[2]['run'].startswith('node '))
        good = node_output()
        self.log.write_text(good, encoding='utf-8')
        result = check_results(job, part, step, self.log)
        self.assertEqual(result['kind'], 'node')
        self.assertEqual([result[k] for k in ('ran', 'passed', 'skipped', 'expected_failures')], [36, 36, 0, 0])
        record, = result['commands']
        self.assertEqual(record['command'], 'node --test tests/gemini_review.test.mjs')
        self.assertEqual(record['reviewed_cases'], [x[2:].rsplit(' (', 1)[0] for x in good.splitlines()[:36]])
        self.assertEqual(len(set(record['reviewed_cases'])), 36)
        self.assertEqual(result['log_sha256'], hashlib.sha256(good.encode()).hexdigest())
        lines = good.splitlines(keepends=True)
        footer = ''.join(lines[36:])
        for bad in ('', good + good, summary(36), footer, footer.replace('36', '0'), ''.join(lines[1:]),
                    lines[0] * 2 + ''.join(lines[2:]), lines[1] + lines[0] + ''.join(lines[2:]),
                    good.replace('✔', '✖', 1), good.replace('✔', '✔ changed', 1),
                    good.replace('0.123456ms', '-1ms'), good.replace('1000.25', 'NaN'),
                    good.replace('1000.25', '-10'), good.replace('1000.25', '1e999'),
                    ''.join(lines[:-1]), good + 'extra\n',
                    *(good.replace(row, row.rsplit(' ', 1)[0] + ' 1\n') for row in lines[36:43])):
            self.log.write_text(bad, encoding='utf-8')
            with self.subTest(change=bad[:80], end=bad[-110:]), self.assertRaises(ValueError):
                check_results(job, part, step, self.log)
        self.log.write_text(good, encoding='utf-8')
        for change in ({'run': 'true'}, {'run': step['run'] + ' --test-only'},
                       {'name': 'other'}, {'env': {'NODE_OPTIONS': '--test-only'}}):
            with self.subTest(change=change), self.assertRaises(ValueError):
                check_results(job, part, step | change, self.log)
        with self.assertRaises(ValueError):
            check_results('release_workbook', part, step, self.log)
        # Matching edits to both the source and transcript still require review.
        source = Path(__file__).with_name('gemini_review.test.mjs').read_text(encoding='utf-8')
        old = record['reviewed_cases'][0]
        self.log.write_text(good.replace(old, 'replacement'), encoding='utf-8')
        with patch.object(Path, 'read_text', return_value=source.replace(old, 'replacement')):
            with self.assertRaisesRegex(ValueError, 'inventory'):
                check_results(job, part, step, self.log)

    def test_direct_steps_cover_the_reviewed_discovery_inventory(self) -> None:
        totals = {job: [0, 0, 0] for job, _ in STEPS}
        seen = set()
        records = []
        for job, part, step in self.steps:
            if part or 'unittest' not in step['run']:
                body = arm(part) if part else node_output() if step['run'].startswith('node ') else ''
                self.log.write_text(body, encoding='utf-8')
                records.append(check_results(job, part, step, self.log))
                continue
            key = (job, step['name'])
            seen.add(key)
            calls = [line for line in step['run'].splitlines()
                     if 'unittest' in line or 'python tests/test_' in line]
            outputs = []
            for line, n in zip(calls, STEPS[key][1], strict=True):
                skips = ()
                if job == 'structure_and_reports':
                    for module, (positions, _) in SKIPS.items():
                        if f"'{module}'" in line:
                            skips = positions
                outputs.append(summary(n, skips))
            self.log.write_text(''.join(outputs))
            result = check_results(job, part, step, self.log)
            records.append(result)
            if 'test_engine_funding_parity.py' in step['run']:
                index, = [i for i, line in enumerate(calls) if 'test_engine_funding_parity.py' in line]
                skipped = tuple(range(1, 15))
                self.assertEqual((job, index, outputs[index]), (results.STRUCTURE, 16, summary(43, skipped)))
                self.assertEqual(result['commands'][index]['passed'], 29)
                for bad in (summary(42, skipped), summary(43), summary(43, tuple(range(2, 16))),
                            summary(43, (*skipped, 26))):
                    self.log.write_text(''.join([*outputs[:index], bad, *outputs[index + 1:]]))
                    with self.assertRaises(ValueError):
                        check_results(job, part, step, self.log)
                self.log.write_text(''.join(outputs))
            for selector, count in (('test_devloop_partition.py', 20), ('-k CoupledCalculation', 1),
                                    ('test_devloop_product_union.py', 14), ('test_conversion_isolation.py', 4)):
                if selector not in step['run']:
                    continue
                self.assertEqual(job, 'structure_and_reports')
                index, = [i for i, line in enumerate(calls) if selector in line]
                self.assertEqual(outputs[index], summary(count))
                for bad in ('', summary(count, (1,)), summary(count) * 2):
                    self.log.write_text(''.join([*outputs[:index], bad, *outputs[index + 1:]]))
                    with self.assertRaises(ValueError):
                        check_results(job, part, step, self.log)
                self.log.write_text(''.join(outputs))
                changed = step['run'].replace(selector, 'other')
                with self.assertRaises(ValueError):
                    check_results(job, part, dict(step, run=changed), self.log)
            totals[job][0] += len(result['commands'])
            totals[job][1] += result['ran']
            totals[job][2] += result['skipped']
            self.log.write_text(''.join(outputs[:-1]))
            with self.assertRaises(ValueError):
                check_results(job, part, step, self.log)
        self.assertEqual(sum(len(r['commands']) for r in records), 205)
        self.assertEqual([sum(r[k] for r in records) for k in ('ran', 'passed', 'skipped')], [3026, 2959, 67])
        self.assertEqual(seen, STEPS.keys())
        self.assertEqual(totals, {'structure_and_reports': [115, 1873, 67], 'release_workbook': [41, 790, 0],
                                  'published_workbook_calc': [9, 125, 0]})

    def test_structure_union_and_isolation_methods_are_bound_to_their_route(self) -> None:
        """A matching count cannot substitute a different local method or workflow owner."""
        for module, name in (('test_market_b3_pilot', 'test_complete_fixture_and_forbidden_tail'),
                             ('test_cutover_market_preview', 'test_ordered_tape'),
                             ('test_devloop_product_union', 'test_complete_join_and_post_replay_mutation'),
                             ('test_conversion_isolation', 'test_independent_transport_and_false_greens')):
            command, = [c for job, part, step in self.steps if job == results.STRUCTURE
                        for c, _ in results._commands(job, part, step) if module in c]
            with self.assertRaises(ValueError):
                results.reviewed_cases('conversion', command)
            source = Path(__file__).with_name(module + '.py').read_text('utf-8')
            self.assertIn(name, source)
            with patch.object(Path, 'read_text', return_value=source.replace(name, 'test_substituted')), \
                    self.assertRaises(ValueError):
                results.reviewed_cases(results.STRUCTURE, command)

    def test_all_direct_commands_require_evidence_and_shell_gets_no_credit(self) -> None:
        for job, part, step in self.steps:
            self.log.write_text('')
            with self.subTest(job=job, step=step['name']):
                if 'unittest' in step['run'] or step['run'].startswith('node '):
                    for run in (step['run'], 'true', 'python tools/anything.py'):
                        with self.assertRaises(ValueError):
                            check_results(job, part, dict(step, run=run), self.log)
                else:
                    report = check_results(job, part, step, self.log)
                    self.assertEqual((report['kind'], report['ran'], report['commands']), ('shell', 0, []))
        self.log.write_text(summary(1))
        with self.assertRaises(ValueError):
            check_results('structure_and_reports', '', {'run': 'python -m unittest test_engine_cutover'}, self.log)

    def test_every_command_discovers_the_reviewed_ids_in_order(self) -> None:
        """Hash the ordered IDs with their owner and exact command. Never run the suites."""
        # The tab cleanup of v1.8.0 added test_tab_cleanup and test_tab_cleanup_ledger, and gave three tests a new name. The new
        # product name added test_product_name and changed the file name in two commands. Fund width added test_fund_width, in two commands.
        # The fund list added test_fund_data, the fund plan test_funds, test_fund_parity and test_fund_plan, and the Treasury answers test_treasury_state_tax.
        # Three more listed funds added two tests to test_fund_data and one to test_engine_context.ContextGeneratorTest. The scenario message added one to test_summary_assumptions.
        expected = {
            'release_workbook': '7465c1dbdb6d05b7cd8de59ca4bf870850c19473f3c821990ab1eea5bcdf3a3c',
            'published_workbook_calc': '99d8d1501b5c6d5892e5393ec3498878648f0b8e9a6a30a025a21401bb7e48f0',
            'structure_and_reports': '5f200238eebe72eaa733299792e7ea6bd75e9807004b0bf53574293a489ada19',
            'engine_base_calc': '9ba2510d6e99edce20fa521aca052a295c633958a095f028efb6c948efcb4f08',
        }
        by_job: dict[str, list[tuple[str, str, list[str]]]] = {key: [] for key in expected}
        reviewed = []
        with (patch.object(sys, 'path', sys.path.copy()), patch.dict(os.environ),
              patch('subprocess.Popen', side_effect=AssertionError('Unexpected process during discovery')),
              patch('os.system', side_effect=AssertionError('Unexpected command during discovery'))):
            # Like the isolated Linux job, discover the native controls separately.
            os.environ.pop('ENGINE_NATIVE_EVIDENCE', None)
            for job, part, step in self.steps:
                for command, count in results._commands(job, part, step):
                    ids = self.discovery(command)
                    self.assertEqual(len(ids), count, command)
                    self.assertEqual(len(set(ids)), count, command)
                    if 'test_native_*.py' in command:
                        positions, _ = SKIPS['test_native_*.py']
                        self.assertEqual([ids[i - 1] for i in positions],
                                         ['test_native_isolation.EmptyReportCell.test_blank_and_false_lookalikes'])
                    if 'test_engine_funding_parity.py' in command:
                        self.assertEqual([i for i, case in enumerate(ids, 1) if '.FundingInLibreOffice.' in case],
                                         list(range(1, 15)))
                        self.assertEqual(ids[25], 'test_engine_funding_parity.ProbeSet.'
                                         'test_machine_constants_and_high_exponent_rounding')
                    by_job[job].append((part, command, ids))
                    cases = results.reviewed_cases(part or job, command)
                    if cases:
                        self.assertEqual(cases, ids)
                        reviewed.extend(cases)
        # One structure job owns the release identity and receipt checks. The native wildcard
        # already selects the receipts, so a second explicit invocation would duplicate them.
        structure = [name for _, _, ids in by_job[results.STRUCTURE] for name in ids]
        for module, count in (('test_rc_identity', 8), ('test_native_release_receipts', 16)):
            selected = [name for name in structure if name.startswith(module + '.')]
            self.assertEqual((len(selected), len(set(selected))), (count, count), module)
        self.assertEqual(len(reviewed), 65)
        self.assertEqual(len(set(reviewed)), 65)
        for job, digest in expected.items():
            raw = json.dumps(by_job[job], separators=(',', ':')).encode()
            self.assertEqual(hashlib.sha256(raw).hexdigest(), digest, job)

    def discovery(self, command: str) -> list[str]:
        """Resolve discovery patterns, class selectors and both standalone script entry points."""
        loader = unittest.TestLoader()
        args = shlex.split(command)
        if 'discover' in args:
            if '-k' in args:
                loader.testNamePatterns = ['*' + args[args.index('-k') + 1] + '*']
            suite = loader.discover(str(jobs.ROOT / args[args.index('-s') + 1]), pattern=args[args.index('-p') + 1])
        elif 'unittest' in args:
            suite = loader.loadTestsFromNames(args[args.index('unittest') + 1:])
        else:
            suite = loader.loadTestsFromName(Path(args[-1]).stem)
        self.assertEqual(loader.errors, [], command)

        def ids(node: unittest.TestSuite | unittest.TestCase) -> list[str]:
            """Collect the exact unittest identities, keeping discovery order."""
            if isinstance(node, unittest.TestCase):
                return [node.id()]
            return [name for child in node for name in ids(child)]

        return ids(suite)

    def test_reader_and_grid_membership_matches_each_part(self) -> None:
        """An edit moved between equally sized groups must also fail."""
        import test_conversion_matrix as grid
        import test_product_reader_groups as reader

        groups = []
        for i, size in enumerate((16, 16, 15, 15)):
            group = [probe.name for probe in reader.probes(str(i))]
            self.assertEqual(len(group), size)
            groups.append(group)
            self.assertEqual(grid.matrix.owners(*grid.worker(str(i))), list(range(i + 1, 14, 4)))
            self.assertEqual(self.engine(f'reader-{i}', arm(f'reader-{i}'))['witnesses'],
                             [f'Reader group {i}: {size} edits and restores verified.'])
        self.assertEqual(len({name for group in groups for name in group}), 62)
        self.assertEqual([group[-1] for group in groups], ['claim-age-reached', 'medicare-age', 'birth-years-order',
                                                      'birth-year-part'])
        digest = hashlib.sha256(json.dumps(groups, separators=(',', ':')).encode()).hexdigest()
        self.assertEqual(digest, '38729d3b6c8595466986d1eba25d20345cf81cb68dce31f1455bc4bda727fbe6')

    def test_removed_or_replaced_new_checks_cannot_reuse_a_green_receipt(self) -> None:
        """Exercise every new invocation, including two equal counts in the recovery arm."""
        for part, module, method in (
            ('package', 'test_engine_shown_verdict', 'test_following_receipt_must_replay_from_intact_inputs'),
            ('conversion', 'test_conversion_isolation', 'test_conversion_signed_tie_and_fresh_requests'),
            ('package', 'test_engine_chart_cache', 'test_only_the_series_caches_are_removed'),
            ('market', 'test_engine_market_status', 'test_displays_follow_edits_without_a_second_batch'),
            ('market', 'test_live_market', 'test_two_pair_rank_survives_save'),
            ('recovery', 'test_engine_denominators', 'test_edited_plan_withholds_both_undefined_results_and_recovers'),
            ('recovery', 'test_engine_calendar', 'test_refuse_unrepresentable_cpi_and_restore'),
        ):
            result = self.engine(part, arm(part))
            row, = [r for r in result['commands'] if any(case.endswith('.' + method) for case in r['reviewed_cases'])]
            self.assertIn(module, row['command'])
            with self.assertRaises(ValueError):
                results.reviewed_cases('ledgers', row['command'])
            step = self.parts[part]
            self.log.write_text(arm(part))
            removed = step['run'].replace(row['command'], ':')
            self.assertNotEqual(removed, step['run'])
            with self.subTest(module=module), self.assertRaises(ValueError):
                check_results(jobs.ENGINE, part, dict(step, run=removed), self.log)
            read = Path.read_text

            def substitute(path: Path, *, encoding: str = 'utf-8') -> str:
                """Leave the count unchanged but swap the required method."""
                text = read(path, encoding=encoding)
                return text.replace(method, 'test_a_different_case') if path.stem == module else text

            with patch.object(Path, 'read_text', substitute), self.assertRaises(ValueError):
                self.engine(part, arm(part))

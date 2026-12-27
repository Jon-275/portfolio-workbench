"""Offline pilot controls. Host calibration and live collection are deliberately separate."""
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

import market_b3_pilot as pilot
import python_baseline_model

LEFT_OUT: list[str] = []


def tearDownModule() -> None:
    """Name what this machine did not compare."""
    print(f'\nB3 pilot: {len(LEFT_OUT)} Mac-recorded digests left out on this machine{"".join(": " + one for one in LEFT_OUT)}')


def kansas_invariants(raw: bytes) -> str:
    """Pin every coordinate and year, plus all stress values. Random CPI and returns use host math."""
    digest = pilot.sha256()
    for line in raw.splitlines(keepends=True):
        step, code, year, field, payload = line.split(b' ', 4)
        if int(code) <= 2000 and field != b'1':
            line = b' '.join((step, code, year, field)) + b'\n'
        digest.update(line)
    return digest.hexdigest()


class PilotControls(unittest.TestCase):
    def test_producer_roots(self) -> None:
        """Use this tree's Python pricing, helpers, harness, entries and workbook on both legs."""
        import sys

        root = Path(__file__).resolve().parents[1]
        with patch.object(pilot.runs, 'identity', return_value={'tree': 'local'}):
            for leg in pilot.LEGS:
                identity = pilot.identity('ks-single', leg)
                self.assertEqual(identity['source'], {'tree': 'local'})
                self.assertEqual('ParityMatrix' in identity['installed'], leg == 'observed')
            for name in ('risk_engine', 'risk_engine.plan_inputs', 'risk_engine.market_batch', 'market_full',
                         'market_matrix_receipts', 'test_market_rows', 'engine_fixture'):
                module = sys.modules[name]
                foreign = root.parent / 'other' / Path(module.__file__).relative_to(root)
                with (self.subTest(name=name), patch.object(module, '__file__', str(foreign)),
                      self.assertRaisesRegex(ValueError, 'checkout')):
                    pilot.identity('ks-single', 'original')
            for field in ('RELEASE_PATH', 'GOLDEN'):
                with (self.subTest(field=field), patch.object(pilot.baseline, field, root / 'other'),
                      self.assertRaisesRegex(ValueError, 'checkout')):
                    pilot.identity('ks-single', 'observed')

    def test_only_literal_canonical_plan(self) -> None:
        """Reject numerically equal substitutions even before looking for a receipt."""
        from dataclasses import replace
        from types import MappingProxyType

        plan = pilot.plan_for('ks-single')
        returns = tuple(-0. if x == 0 else x for x in plan.risk.stress_returns)
        changes = [replace(plan, risk=replace(plan.risk, **d)) for d in (
            dict(stress_returns=returns), dict(vary_inflation=1), dict(pairs=1000.))]
        changed_keys = MappingProxyType({float(k) if k == 8 else k: v for k, v in plan.values.items()})
        changes.append(replace(plan, values=changed_keys))
        with TemporaryDirectory() as tmp, patch.object(pilot, 'plan_for', return_value=plan):
            for changed in changes:
                self.assertEqual(changed, plan)
                with self.subTest(risk=changed.risk), self.assertRaisesRegex(ValueError, 'Inputs'):
                    pilot.session(Path(tmp), 'ks-single', 'original', changed)
            with self.assertRaisesRegex(ValueError, 'Missing pilot session'):
                pilot.session(Path(tmp), 'ks-single', 'original', plan)

    def test_half_cent_rank_uses_raw_numbers(self) -> None:
        """The lower raw balance rounds up only after worksheet serialization."""
        from math import floor, nextafter
        from v170_precision import saved_precision

        plan = python_baseline_model.entered({
            'Plan Inputs': {'D15': 36},
            'Risk_Settings': {'B29': 2, 'B30': 19, 'B31': 1.77866056326401e-06, 'B32': 0}})
        numbers, _ = pilot.full._expected(plan)
        balances = [numbers[1, i, 0, 6] for i in (1, 2)]
        self.assertEqual([floor(100*x + .5) for x in balances], [6737232, 6737231])
        self.assertEqual([floor(100*saved_precision(x) + .5) for x in balances], [6737232, 6737232])
        self.assertEqual(pilot.rank_ids(numbers), [2, 1, 1])
        for key in ((4, 5, 0, 1), (6, 2, 0, 1), (2, 1, 0, 1)):
            for invalid in (True, nextafter(1., 2.)):
                with self.subTest(key=key, invalid=invalid), self.assertRaises(ValueError):
                    pilot.rank_ids(numbers | {key: invalid})

    def test_contract(self) -> None:
        """The two legs share fixtures but only the observer measures the VBA tape."""
        pilot.schema()
        self.assertEqual(len(pilot.CASES), 13)
        self.assertEqual((pilot.full.ORIGINAL_SIZE, pilot.full.SIZE), (595820, 595823))
        self.assertEqual(pilot.full.FULL_FIELDS[3], 'Risk_Data!Z9:Z14')
        self.assertEqual(pilot.SHAPES[3], (6, 1))
        bad = pilot.full.sources()
        bad['ParityMarket'] = bad['ParityMarket'].replace(pilot.DESTINATIONS, '0' * 64)
        with patch.object(pilot.full, 'sources', return_value=bad), self.assertRaises(ValueError):
            pilot.schema()
        self.assertEqual(pilot.modules('original'), pilot.full.sources())
        observed = pilot.modules('observed')
        self.assertIn('ParityMatrix', observed)
        self.assertEqual(observed['EngineMarketRows'], pilot.full.sources()['EngineMarketRows'])
        self.assertEqual(pilot.STORED, tuple(range(1, 2014)) + tuple(range(2101, 2114)) + tuple(range(2201, 2208)))
        self.assertEqual(pilot.ISSUED[:4], (1, 1001, 2, 1002))
        self.assertEqual(pilot.ISSUED[-33:], pilot.STORED[-33:])
        with patch.object(pilot.full, 'FULL_FIELDS', tuple(reversed(pilot.full.FULL_FIELDS))):
            with self.assertRaises(ValueError):
                pilot.schema()
        with patch.object(pilot.trial, 'FIELDS', tuple(reversed(pilot.trial.FIELDS))):
            with self.assertRaises(ValueError):
                pilot.schema()

    def test_tape_years_and_prices(self) -> None:
        """Keep all projected years, including longevity extensions, with representable CPI."""
        from dataclasses import replace
        from sys import float_info

        for name in pilot.CASES:
            plan = pilot.plan_for(name)
            years = pilot.batch.plan_facts(plan).years
            self.assertEqual(len(years), pilot.PINS[name][-1])
            pilot.check_calendar(plan, 1, [(y.year, y.cpi) for y in years])
        plan = pilot.plan_for('ks-single')
        year = int(plan.values[130])
        rows = [(year + k, 1.) for k in range(1, 42)]
        pilot.check_calendar(plan, 2203, rows[:36])
        pilot.check_calendar(plan, 2204, rows)
        pilot.check_calendar(plan, 2205, rows)
        for broken in (rows[:-1], rows[1:] + rows[:1], rows + [rows[-1]],
                       *(rows[:-1] + [(year + 41, rate)] for rate in
                         (0., -1., float_info.min / 2, float('inf'), float('nan')))):
            with self.assertRaises(ValueError):
                pilot.check_calendar(plan, 2204, broken)
        full = [(year + k, 1.) for k in range(1, 126)]
        for last in (125, 126):
            changed = replace(plan, values={**plan.values, 8: 0, 53: last})
            if last == 125:
                pilot.check_calendar(changed, 1, full)
            else:
                with self.assertRaises(ValueError):
                    pilot.check_calendar(changed, 1, full + [(year + 126, 1.)])

    def test_raw_tape(self) -> None:
        """Reject missing, reordered, duplicate, sign-changed or substituted ranked tape values."""
        with TemporaryDirectory() as tmp:
            path = Path(tmp) / 'tape.txt'
            rows = {1: [(2027., 1.04, 0., -0., .1, -.1)], 1001: [(2027., 1.04, 0., -0., .1, -.1)]}
            paths = (1, 1001, 1)
            lines = [pilot.fixture.ledger_line((step, code, 1, j), v)
                     for step, code in enumerate(paths, 1) for j, v in enumerate(rows[code][0], 1)]
            path.write_text(''.join(lines))
            self.assertEqual(pilot.check_tape(path, paths, rows), 18)
            self.assertEqual(pilot.tape_digest(paths, rows),
                             '4d94e5cee6f5771068a770cdd9eb8df4f773bcb2d2814c144cdfdec4e2dd4d3b')
            bad = lines.copy()
            bad[3] = pilot.fixture.ledger_line((1, 1, 1, 4), 0.)
            for attempt in (lines[:-1], lines + [lines[-1]], lines[:2][::-1] + lines[2:], bad,
                            lines[:-6] + lines[:6]):
                path.write_text(''.join(attempt))
                with self.assertRaises(ValueError):
                    pilot.check_tape(path, paths, rows)

    def test_full_aggregate(self) -> None:
        """One plan or one observed leg never supplies another's evidence."""
        cases = {}
        for name in pilot.CASES:
            for leg in pilot.LEGS:
                cells, _, reuse, years = pilot.PINS[name]
                extra = {60: 25, 36: 16, 4: 106}[years]
                cases[name, leg] = dict(status='passed', host=pilot.receipts.HOST, binding=dict(case=name, source={'tree': 't'}, leg=leg),
                                        counts=dict(cells=595823, rank_ids=3, paths=2033, ranked=3, contexts=4073, stresses=33,
                                                    numbers=cells, texts=4075, blanks=595823 - cells - 4075,
                                                    tape_values=6*(2036*years + extra), negative_zeros=0, reusable=reuse,
                                                    outputs='same', tapes='same'), attempt=1, macro_s=123.)
        total = pilot.aggregate(cases)
        self.assertEqual((total['outcomes'], total['histories'], total['positions']), (26429, 39, 7745660))
        self.assertEqual((total['numbers'], total['rank_ids'], total['blanks']), (3000111, 39, 4692613))
        self.assertEqual(total['positions'] + total['rank_ids'], 7745699)
        key = (pilot.CASES[0], 'observed')
        for bad in ({'rank_ids': 0}, {'cells': 595820, 'rank_ids': 0, 'numbers': 281601}):
            broken = dict(cases)
            for leg in pilot.LEGS:
                index = (pilot.CASES[0], leg)
                record = cases[index]
                broken[index] = record | {'counts': record['counts'] | bad}
            with self.assertRaises(ValueError):
                pilot.aggregate(broken)
        first = cases[key]
        for change in (dict(host='LibreOffice other'), dict(binding=cases[pilot.CASES[1], 'observed']['binding']),
                       dict(counts={**first['counts'], 'blanks': 1}), dict(counts={**first['counts'], 'tapes': 'x'})):
            with self.assertRaises(ValueError):
                pilot.aggregate({**cases, key: {**first, **change}})
        cases.pop(key)
        with self.assertRaises(ValueError):
            pilot.aggregate(cases)

    def test_complete_fixture_and_forbidden_tail(self) -> None:
        """Use all 2,033 native Python trials plus ranked replays on the short Kansas plan."""
        from test_market_rows import expected

        name = 'ks-single'
        plan = pilot.plan_for(name)
        tape = pilot.Tape()
        numbers, texts = expected(pilot.batch.captures(plan, pilot.KEY, pilot.STAMP, tape=tape))
        self.assertEqual((len(numbers), len(texts)), (47610, 4075))
        ranks = [int(numbers[6, i, 0, 1]) for i in (1, 2, 3)]
        self.assertEqual(ranks, [587, 872, 448])
        self.assertEqual(pilot.rank_ids(numbers), ranks)
        for i, invalid in enumerate((None, 587.5, 0., -1., 1001., 872., True)):
            raw = numbers.copy()
            del raw[4, 4, 0, 1]
            if invalid is not None:
                raw[4, 4, 0, 1] = invalid
            with self.subTest(index=i), self.assertRaises(ValueError):
                pilot.rank_ids(raw)
        for key in [(6, 3, 0, 1), (2, 872, 0, 1)]:
            with self.subTest(key=key), self.assertRaises(ValueError):
                pilot.rank_ids(numbers | {key: 9.})
        with TemporaryDirectory() as tmp:
            folder = Path(tmp)
            pilot.full.write_request(folder, pilot.full.opening.run_household(name, plan))
            for file, token in zip(pilot.runs.MARKERS, ('started', 'done', '1000'), strict=True):
                (folder / file).write_text(token)
            (folder / 'texts.txt').write_text(''.join(f'{b} {r} {c} {v}\n' for (b, r, _, c), v in texts.items()))
            ledger = folder / 'numbers.txt'
            pilot.fixture.write_ledger(ledger, numbers)
            original = pilot.compare(folder, name, 'original', plan)
            with (folder / 'matrix_tape.txt').open('w') as stream:
                for s, code in enumerate((*pilot.ISSUED, *ranks), 1):
                    for k, values in enumerate(tape.rows[code], 1):
                        for j, value in enumerate(values, 1):
                            stream.write(pilot.fixture.ledger_line((s, code, k, j), value))
            (folder / 'matrix_counts.txt').write_text('1\n1003\n1036\n1040\n1657\n379\n')
            observed = pilot.compare(folder, name, 'observed', plan)
            self.assertEqual(original, observed)
            raw_tape = (folder / 'matrix_tape.txt').read_bytes()
            self.assertEqual(observed['ordered_tape'], pilot.sha256(raw_tape).hexdigest())
            self.assertEqual(observed['blanks'], 544138)
            self.assertEqual((observed['cells'], observed['rank_ids']), (595823, 3))
            self.assertEqual(kansas_invariants(raw_tape),
                             '82bb65366a326da7e0b14aa860481f21d574188da266e7c9e6f905f0f49541e5')
            # The full raw signature was recorded on Mac. Linux checks every scalar against its own run.
            if sys.platform != 'linux':
                self.assertEqual(observed['ordered_tape'],
                                 'ec660dd64803f9c387ed6320b3250dae3baadfe510e8a18d2e0d61e3ab2f783d')
            else:
                LEFT_OUT.append(f'the ordered tape of {name}, not compared on Linux: recorded on the Mac')
            self.assertEqual(observed['tape_values'], (2036*4 + 32 + 37 + 37) * 6)
            key = (1, 1, 0, 158)
            self.assertNotIn(key, numbers)
            with ledger.open('a') as stream:
                stream.write(pilot.fixture.ledger_line(key, 0.))
            with self.assertRaisesRegex(ValueError, 'extra'):
                pilot.compare(folder, name, 'observed', plan)

    def test_reject_wrong_household(self) -> None:
        """A Texas result cannot serve as a neighboring state's fixture."""
        with TemporaryDirectory() as tmp, self.assertRaisesRegex(ValueError, 'another plan'):
            pilot.session(Path(tmp), 'ca-single', 'original', pilot.plan_for('texas-example'), verify=True)

    def test_stopped_attempts(self) -> None:
        """Retry from a clean path only. Prior passes are verified again without calling a host."""
        with TemporaryDirectory() as tmp:
            root = Path(tmp)
            args = (root, 'texas-example', 'original')
            plan = pilot.plan_for('texas-example')
            binding = {'source': {'tree': 'test'}}
            with (patch.object(pilot, 'identity', return_value=binding),
                  patch.object(pilot.parity, 'soffice_version', return_value=pilot.receipts.HOST) as version,
                  patch.object(pilot, 'launch', side_effect=[RuntimeError('stopped'), .000001]) as launch,
                  patch.object(pilot, 'compare', return_value={'pop': 1}) as compare):
                with self.assertRaisesRegex(RuntimeError, 'stopped'):
                    pilot.session(*args, plan, verify=False)
                with self.assertRaises(ValueError):
                    pilot.session(*args, plan, verify=True)
                with self.assertRaises(ValueError):
                    pilot.session(*args, plan, verify=False)
                result = pilot.session(*args, plan, verify=False, resume=True)
                self.assertEqual(result['attempt'], 2)
                self.assertNotEqual(launch.call_args_list[0].args[0], launch.call_args_list[1].args[0])
                version.reset_mock()
                self.assertEqual(pilot.session(*args, plan, verify=True), result)
                version.assert_not_called()
                self.assertEqual(launch.call_count, 2)
                compare.assert_called()
                request = launch.call_args.args[0] / 'record' / 'inputs.txt'
                request.write_text('changed')
                with self.assertRaises(ValueError):
                    pilot.session(*args, plan, verify=True)


class EvidenceControls(unittest.TestCase):
    """Keep invalid receipts, changed values and incomplete proof from passing the pilot."""

    @staticmethod
    def pair() -> dict:
        """Stand in for two separately replayed Kansas sessions with matching complete answers."""
        counts = dict(inputs={'plan': 'same'}, financial_values='a' * 64, ordered_tape='b' * 64,
                      outputs={'numbers.txt': 'c' * 64}, paths=2033, cells=595823, rank_ids=3, stresses=33, ranked=3, contexts=4073,
                      numbers=47610, texts=4075, blanks=544138, tape_values=49500, negative_zeros=0, reusable=379)
        source = dict(commit='1' * 40, tree='2' * 40, platform='Mac', python='3.12')
        return {leg: dict(attempt=1, status='passed', host=pilot.receipts.HOST, macro_s=1., limit_s=2., total_s=3.,
                          counts=counts, files={}, binding=dict(case='ks-single', leg=leg, source=source))
                for leg in pilot.LEGS}

    def test_receipt_types_and_recovery(self) -> None:
        """Receipt evidence requires a measured host and consistent finite, positive clocks."""
        good = self.pair()['original']

        def check(record: dict) -> None:
            """Check one receipt against the unmodified binding."""
            pilot.check_attempt(record, good['binding'], 1)

        check(good)
        for field, value in [('host', 'LibreOffice '), ('host', 'LibreOffice other'), ('attempt', True),
                             ('limit_s', True), ('macro_s', True), ('macro_s', 2.001), ('total_s', False),
                             ('total_s', .9), ('total_s', float('inf')), ('extra', 3), ('status', 'running'),
                             ('status', 'failed'), ('error', 'timed out')]:
            with self.subTest(field=field, value=value), self.assertRaises(ValueError):
                check(good | {field: value})
        running = {k: good[k] for k in ('host', 'attempt', 'binding', 'limit_s')} | {'status': 'running'}
        check(running)
        check(running | dict(status='failed', error='stopped', total_s=3))
        with self.assertRaises(ValueError):
            check(running | dict(status='failed', total_s=3))

    def test_pair_even_when_filtered(self) -> None:
        """A filtered pair must agree on the fixture, comparison host, full outputs and tape."""
        pair = self.pair()
        pilot.check_pair('ks-single', *pair.values())
        other = pair['observed']
        for change in [dict(host='LibreOffice other'), dict(binding=pair['original']['binding']),
                       *(dict(counts=other['counts'] | {field: new}) for field, new in
                         [('inputs', {}), ('outputs', {}), ('ordered_tape', 'c' * 64),
                          ('financial_values', 'd' * 64), ('negative_zeros', False)])]:
            with self.subTest(change=change), self.assertRaises(ValueError):
                pilot.check_pair('ks-single', pair['original'], other | change)

    def test_pin_every_context_and_value_kind(self) -> None:
        """Only the 4,073 actual context slots can move between destination versions."""
        import math
        contexts = {(b, row, 0, col): pilot.KEY
                    for b, rows, end in [(1, 2033, 285), (5, 3, 4791)]
                    for row in range(1, rows + 1) for col in (1, end)}
        contexts[7, 1, 0, 1] = pilot.KEY
        labels = {(3, 1, 0, 1): 'complete', (4, 1, 0, 1): 'detail'}
        nums = {(1, 1, 0, 2): 1., (5, 3, 0, 4790): 0.}
        data = contexts | labels
        pinned = pilot.value_digest(nums, data, pilot.KEY)
        other = {k: 'other' for k in contexts}
        self.assertEqual(pinned, pilot.value_digest(nums, other | labels, 'other'))
        for change in [{(1, 1, 0, 2): math.nextafter(1., 2.)}, {(5, 3, 0, 4790): -0.}, {(2, 1, 0, 1): 0.}]:
            self.assertNotEqual(pinned, pilot.value_digest(nums | change, data, pilot.KEY))
        for row in (4, 5, 6):
            self.assertNotEqual(pinned, pilot.value_digest(nums | {(4, row, 0, 1): 1.}, data, pilot.KEY))
        self.assertNotEqual(pinned, pilot.value_digest(nums, data | {(4, 1, 0, 1): 'Detail'}, pilot.KEY))
        for key in [(1, 1, 0, 1), (1, 2033, 0, 285), (5, 2, 0, 1), (5, 3, 0, 4791), (7, 1, 0, 1)]:
            bad = data.copy()
            del bad[key]
            for mutation in (bad, bad | {key: pilot.KEY.lower()}, bad | {(2, 1, 0, 1): pilot.KEY}):
                with self.subTest(key=key), self.assertRaises(ValueError):
                    pilot.value_digest(nums, mutation, pilot.KEY)

    def test_phase_binding(self) -> None:
        """Only a whole-cohort P1 file with an independent checksum can support comparison."""
        import copy
        pair = self.pair()
        results = {}
        for name in pilot.CASES:
            n, _, reused, years = pilot.PINS[name]
            for leg, record in pair.items():
                counts = record['counts'] | dict(numbers=n, blanks=595823 - n - 4075, reusable=reused,
                                                  tape_values=6 * (2036 * years + {4: 106, 36: 16, 60: 25}[years]))
                results[name, leg] = record | dict(counts=counts, binding=record['binding'] | dict(case=name))
        baseline = pilot.phase_pin(results)
        self.assertEqual((baseline['positions'], baseline['rank_ids']), (595820 + 3 - 4073, 3))
        with self.assertRaises(ValueError):
            pilot.phase_pin(dict(list(results.items())[:-1]))
        with TemporaryDirectory() as tmp:
            path = Path(tmp) / 'P1.json'
            digest = pilot.write_pin(path, baseline)
            with self.assertRaises(FileExistsError):
                pilot.write_pin(path, baseline)
            with self.assertRaises(ValueError):
                pilot.check_pin(path, digest, baseline)
            revised = copy.deepcopy(baseline)
            revised['source'].update(commit='4' * 40, tree='5' * 40)
            revised['contract'].update(context='new', destinations='f' * 64)
            pilot.check_pin(path, digest, revised)
            with self.assertRaises(ValueError):
                pilot.check_pin(path, '0' * 64, revised)
            for i, (section, field, value) in enumerate([
                    ('source', 'commit', None), ('source', 'tree', 13), ('source', 'tree', 'z' * 40),
                    ('contract', 'destinations', 'short')]):
                invalid = copy.deepcopy(baseline)
                invalid[section][field] = value
                bad = Path(tmp) / f'broken-{i}.json'
                checksum = pilot.write_pin(bad, invalid)
                with self.subTest(field=field, value=value), self.assertRaises(ValueError):
                    pilot.check_pin(bad, checksum, revised)
            for field in ('python', 'platform'):
                changed = copy.deepcopy(revised)
                changed['source'][field] = 'different'
                with self.subTest(field=field), self.assertRaises(ValueError):
                    pilot.check_pin(path, digest, changed)
            for field in ('financial_values', 'ordered_tape', 'inputs'):
                changed = copy.deepcopy(revised)
                changed['plans']['ks-single'][field] = '0' * 64
                with self.subTest(field=field), self.assertRaises(ValueError):
                    pilot.check_pin(path, digest, changed)
            path.write_bytes(path.read_bytes() + b' ')
            with self.assertRaises(ValueError):
                pilot.check_pin(path, digest, revised)

    def test_filtered_command_and_replay_inventory(self) -> None:
        """No phase files from a filter, mismatched answers or changed earlier receipts."""
        import json
        import sys
        from contextlib import redirect_stderr, redirect_stdout
        from io import StringIO

        with TemporaryDirectory() as tmp, redirect_stdout(StringIO()), redirect_stderr(StringIO()):
            root = Path(tmp)
            args = ['pilot', tmp, '--verify-only', '--case', 'ks-single']
            pair = self.pair()
            prior = root / 'ks-single/original/attempt-0001/receipt.json'
            prior.parent.mkdir(parents=True)
            prior.write_text(json.dumps(pair['original']))
            with (patch.object(pilot, 'plan_for', return_value=None), patch.object(pilot, 'session') as session,
                  patch.object(sys, 'argv', args)):
                session.side_effect = [pair['original'], pair['observed'] | {'counts': {}}]
                with self.assertRaisesRegex(ValueError, 'pair inputs'):
                    pilot.main()

                def change(root: Path, name: str, leg: str, *args: object, **kwargs: object) -> dict:
                    """Change the first receipt while a different session is being replayed."""
                    if leg == 'observed':
                        prior.write_text('{}')
                    return pair[leg]

                session.side_effect = change
                with self.assertRaisesRegex(ValueError, 'Changed pilot evidence'):
                    pilot.main()
                session.reset_mock()
                for flags in (['--write-p1', 'old'], ['--against-p1', 'old', '--p1-sha256', '0' * 64,
                                                       '--p6-commit', '2' * 40]):
                    with (patch.object(sys, 'argv', args + flags + ['--p1-commit', '1' * 40]),
                          redirect_stderr(StringIO()) as error, self.assertRaises(SystemExit)):
                        pilot.main()
                    self.assertIn('unfiltered', error.getvalue())
                session.assert_not_called()

    def test_approved_phases(self) -> None:
        """Git must establish both object types, distinct trees, ancestry and the active checkout."""
        from subprocess import CalledProcessError

        first, last, old, new = (c * 40 for c in '1234')
        expected = {('cat-file', '-t', first): 'commit', ('cat-file', '-t', last): 'commit',
                    ('rev-parse', first + '^{tree}'): old, ('rev-parse', last + '^{tree}'): new,
                    ('cat-file', '-t', old): 'tree', ('cat-file', '-t', new): 'tree',
                    ('merge-base', '--is-ancestor', first, last): '',
                    ('status', '--porcelain', '--untracked-files=all'): '', ('rev-parse', 'HEAD'): last}
        answers = expected.copy()

        def lookup(*args: str) -> str:
            """Missing Git responses simulate a failed lookup or an unrelated revision."""
            if args not in answers:
                raise CalledProcessError(1, args)
            return answers[args]

        with TemporaryDirectory() as tmp, patch.object(pilot, 'phase_git', side_effect=lookup):
            path = Path(tmp) / 'prior.json'
            digest = pilot.write_pin(path, {'source': dict(commit=first, tree=old)})
            current = dict(commit=last, tree=new)
            pilot.authorize(first, last, path, digest, current)
            for key, answer in expected.items():
                answers = expected.copy()
                if key[0] == 'merge-base':
                    del answers[key]
                else:
                    answers[key] = 'tag' if answer == 'commit' else 'wrong'
                with self.subTest(key=key), self.assertRaises(ValueError):
                    pilot.authorize(first, last, path, digest, current)
            answers = expected.copy()
            for a, b in ((first, first), (last, first), ('5' * 40, last)):
                with self.assertRaises(ValueError):
                    pilot.authorize(a, b, path, digest, current)
            with self.assertRaises(ValueError):
                pilot.authorize(first, last, path, '0' * 64, current)
            broken = Path(tmp) / 'broken.json'
            checksum = pilot.write_pin(broken, {'source': dict(commit=first, tree=new)})
            with self.assertRaises(ValueError):
                pilot.authorize(first, last, broken, checksum, current)
            answers['rev-parse', last + '^{tree}'] = old
            with self.assertRaises(ValueError):
                pilot.authorize(first, last, path, digest, dict(commit=last, tree=old))
            answers['rev-parse', 'HEAD'] = first
            pilot.authorize(first, None, None, None, dict(commit=first, tree=old))
            with self.assertRaises(ValueError):
                pilot.authorize(first, None, None, None, current)

    def test_recheck_before_writing(self) -> None:
        """A change during unfiltered replay stops output even if every pair still agrees."""
        from contextlib import redirect_stdout
        from io import StringIO
        import sys

        with TemporaryDirectory() as tmp, redirect_stdout(StringIO()):
            root = Path(tmp) / 'captures'
            for case in pilot.CASES:
                for leg in pilot.LEGS:
                    (root / case / leg).mkdir(parents=True)
            path = Path(tmp) / 'new.json'
            argv = ['pilot', str(root), '--verify-only', '--write-p1', str(path), '--p1-commit', '1' * 40]
            source = {'commit': '1' * 40, 'tree': '2' * 40}
            with (patch.object(sys, 'argv', argv), patch.object(pilot, 'plan_for'),
                  patch.object(pilot, 'session', return_value={}), patch.object(pilot, 'check_pair'),
                  patch.object(pilot, 'aggregate', return_value={'source': source}),
                  patch.object(pilot, 'phase_pin', return_value={'source': source}),
                  patch.object(pilot, 'authorize', side_effect=[None, ValueError('moved')]) as check,
                  self.assertRaisesRegex(ValueError, 'moved')):
                pilot.main()
            self.assertEqual(check.call_args.args[-1], source)
            self.assertFalse(path.exists())

    def test_changed_p1_at_final_read(self) -> None:
        """The completed comparison must still refer to the approved P1 record and P6 source."""
        from contextlib import redirect_stdout
        from io import StringIO
        import sys

        with TemporaryDirectory() as tmp, redirect_stdout(StringIO()) as log:
            root = Path(tmp) / 'captures'
            for case in pilot.CASES:
                for leg in pilot.LEGS:
                    (root / case / leg).mkdir(parents=True)
            path = Path(tmp) / 'P1.json'
            first, last = '1' * 40, '2' * 40
            source = {'commit': last, 'tree': '4' * 40}
            digest = pilot.write_pin(path, {'source': dict(commit=first, tree='3' * 40)})
            argv = ['pilot', str(root), '--verify-only', '--against-p1', str(path), '--p1-sha256', digest,
                    '--p1-commit', first, '--p6-commit', last]
            with (patch.object(sys, 'argv', argv), patch.object(pilot, 'plan_for'),
                  patch.object(pilot, 'session', return_value={}), patch.object(pilot, 'check_pair'),
                  patch.object(pilot, 'aggregate', return_value={'source': source}),
                  patch.object(pilot, 'phase_pin', return_value={'source': source}),
                  patch.object(pilot, 'check_pin', side_effect=lambda *args: path.write_text('{}')) as compare,
                  patch.object(pilot, 'phase_git', side_effect=[
                      'commit', '3' * 40, 'tree', 'commit', '4' * 40, 'tree', '', last, ''] * 2),
                  self.assertRaisesRegex(ValueError, 'P1 receipt')):
                pilot.main()
            compare.assert_called_once_with(path, digest, {'source': source})
            self.assertNotIn('compared_p1_sha256', log.getvalue())

    def test_phase_arguments(self) -> None:
        """Require exactly one external approval per phase, before touching any session."""
        from contextlib import redirect_stderr
        from io import StringIO
        import sys

        first = ['--p1-commit', '1' * 40]
        later = ['--p6-commit', '2' * 40]
        write = ['--write-p1', 'file']
        read = ['--against-p1', 'file', '--p1-sha256', '3' * 64]
        with TemporaryDirectory() as tmp, redirect_stderr(StringIO()), patch.object(pilot, 'session') as session:
            for flags in (first, later, write, read, read + first, read + later, write + first + later,
                          write + first + first, read + first + later + read[2:], write + first + write,
                          write + ['--p1-commit', 'abc1234'], write + ['--p1-commit', 'A' * 40]):
                with (self.subTest(flags=flags), self.assertRaises(SystemExit),
                      patch.object(sys, 'argv', ['pilot', tmp, '--verify-only', *flags])):
                    pilot.main()
            session.assert_not_called()

    def test_phase_options_before_replay(self) -> None:
        """Keep pins separate from mutable captures and reject orphan checksums."""
        import sys
        from contextlib import redirect_stderr
        from io import StringIO

        with TemporaryDirectory() as tmp, redirect_stderr(StringIO()), patch.object(pilot, 'session') as replay:
            inside = str(Path(tmp) / 'P1.json')
            outside = Path(tmp) / 'external'
            outside.touch()
            for flags, message in (
                    (['--write-p1', inside], 'outside the capture'),
                    (['--against-p1', inside, '--p1-sha256', '0' * 64, '--p6-commit', '2' * 40], 'outside the capture'),
                    (['--write-p1', str(Path(__file__).with_name('P1.json'))], 'external'),
                    (['--write-p1', str(outside)], 'unused'),
                    (['--p1-sha256', '', '--against-p1', 'old', '--p6-commit', '2' * 40], 'sha256')):
                argv = ['pilot', str(Path(tmp) / 'captures'), '--verify-only', '--p1-commit', '1' * 40, *flags]
                if message == 'outside the capture':
                    argv[1] = tmp
                with (self.subTest(flags=flags), patch.object(sys, 'argv', argv),
                      redirect_stderr(StringIO()) as error, self.assertRaises(SystemExit)):
                    pilot.main()
                self.assertIn(message, error.getvalue())
            replay.assert_not_called()

    def test_replay_never_requests_a_host(self) -> None:
        """Neither implicit replay nor malformed options may fall back to a live capture."""
        import sys
        from contextlib import redirect_stdout, redirect_stderr
        from io import StringIO

        with TemporaryDirectory() as tmp, redirect_stdout(StringIO()), redirect_stderr(StringIO()):
            args = ['pilot', tmp, '--case', 'ks-single', '--leg', 'original']
            with (patch.object(pilot, 'plan_for', return_value=None),
                  patch.object(pilot, 'launch') as host, patch.object(pilot.parity, 'soffice_version') as version):
                for flags in ([], ['--verify-only']):
                    with patch.object(sys, 'argv', args + flags), self.assertRaisesRegex(ValueError, 'Missing pilot'):
                        pilot.main()
                for flags in (['--resume'], ['--co'], ['--collect', '--verify-only']):
                    with patch.object(sys, 'argv', args + flags), self.assertRaises(SystemExit):
                        pilot.main()
                with (patch.object(pilot, 'session', return_value=self.pair()['original']) as selection,
                      patch.object(sys, 'argv', args + ['--collect', '--resume'])):
                    pilot.main()
                    self.assertFalse(selection.call_args.kwargs['verify'])
                    self.assertTrue(selection.call_args.kwargs['resume'])
                host.assert_not_called()
                version.assert_not_called()

    def test_failed_or_ambiguous_receipts(self) -> None:
        """Reusing an ambiguous or uncompleted receipt must never request a host."""
        import json

        with TemporaryDirectory() as tmp, patch.object(pilot.parity, 'soffice_version') as host:
            root = Path(tmp)
            bad = self.pair()['original']
            folder = root / 'ks-single/original/attempt-0001'
            folder.mkdir(parents=True)
            (folder.parent / '.lock').touch()
            raw = json.dumps(bad)
            with (patch.object(pilot, 'identity', return_value=bad['binding']),
                  patch.object(pilot, 'plan_for', return_value=None)):
                for source in [raw.replace('{', '{"attempt":1,', 1), raw.replace('1.0', 'NaN', 1),
                               json.dumps(bad | dict(macro_s=True)), json.dumps(bad | dict(status='running'))]:
                    (folder / 'receipt.json').write_text(source)
                    with self.assertRaises(ValueError):
                        pilot.session(root, 'ks-single', 'original', None, verify=True)
            host.assert_not_called()

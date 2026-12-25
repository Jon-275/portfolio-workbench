"""Offline controls. Every Calc assertion has one owner, and every run uses one product."""

from __future__ import annotations

from dataclasses import asdict
import json
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any
import unittest
from unittest.mock import patch
from zipfile import ZipFile, ZipInfo

import conversion_transaction as compare
import engine_fixture
import engine_parity
import engine_state_calc as calc
from input_order import ROWS
import market_transaction as market
import nightly_parity as nightly
import nightly_product_states as states
import product_state_receipts as proof
import test_engine_product_state as contract
import view_transaction as view


class ProductShards(unittest.TestCase):
    def test_shown_nightly_uses_the_live_host_without_relaxing_mac_replay(self) -> None:
        """The controls worker checks its own Calc stamp. Offline CP3 still requires the Mac stamp."""
        import shown_verdict as shown

        linux = 'LibreOffice 24.2.7.2 420(Build:2)'
        with TemporaryDirectory() as folder:
            root = Path(folder)
            source = root / 'candidate.xlsm'
            source.write_bytes(b'fixture')
            target = root / 'product/shown'

            def profile(path: Path) -> engine_parity.Outcome:
                """Create the exact driver and a Linux stamp, with no Calc process."""
                (path / 'user').mkdir(parents=True)
                stamp = path / 'user/extensions/buildid'
                stamp.parent.mkdir(exist_ok=True)
                stamp.write_bytes(linux.split()[-1].encode('ascii'))
                return engine_parity.Outcome('done', 1.)

            with (patch.dict(states.METHODS, {'controls': ['shown_verdict_and_age_from_engine']}),
                  patch.object(engine_parity, 'create_profile', profile),
                  patch.object(shown, 'run', return_value='ok'),
                  patch('workbook_formulas.FormulaView'), patch.object(shown, 'write_values'),
                  patch.object(shown, 'verify_engine_candidate'), patch('platform.system', return_value='Linux'),
                  patch.object(engine_parity, 'soffice_version', return_value=linux),
                  patch.object(proof, 'same_parts', side_effect=ValueError('passed the host check'))):
                with self.assertRaisesRegex(ValueError, 'passed the host check'):
                    states.product_cases(source, root, 'controls')
                with self.assertRaisesRegex(ValueError, 'Calc build'):
                    shown.verify_capture(source, target, 'following')
                self.assertFalse((target / 'verdict.json').exists())

    def test_shown_replay_requires_the_nightly_input_dump_only_in_the_worker(self) -> None:
        """Replay the instrumented commands exactly and preserve the ordinary capture layout."""
        import shown_verdict as shown

        ordinary = ['call CalculatePlan', ' '.join(('capture', 'shown', *shown.AREAS))]
        with patch('workbook_formulas.FormulaView'), patch.object(shown, 'write_values'), \
                patch.object(shown, 'verify_engine_candidate'), \
                patch.object(proof, 'artifacts', side_effect=ValueError('stop at transcript')) as inspect:
            for worker in (True, False):
                with self.subTest(nightly=worker), self.assertRaisesRegex(ValueError, 'stop at transcript'):
                    shown.recheck(Path('source'), Path('capture'), 'following', nightly=worker)
                expected = [ordinary[0], 'inputs loaded.txt', ordinary[1]] if worker else ordinary
                self.assertEqual(inspect.call_args.args[3], expected)
                self.assertIs(inspect.call_args.kwargs['nightly'], worker)

    def test_exact_partition_excludes_excel_only_cases(self) -> None:
        states.inventory()
        self.assertEqual(states.SHARDS, 6)
        self.assertEqual(states.PINS, {'cases': 98, 'checkpoints': 94, 'reader_probes': 54, 'sessions': 12,
                                       'read': 38008, 'changed_on_read': 1, 'compared': 234})
        with patch.dict(states.TAGS, {'market': states.TAGS['market'].replace('retry', 'missing')}):
            with self.assertRaises(ValueError):
                states.inventory()
        with patch.object(states, 'PROBES', states.PROBES[::-1]), self.assertRaises(ValueError):
            states.inventory()
        with patch.object(states, 'NATIVE', ()), self.assertRaises(ValueError):
            states.inventory()
        with patch.object(states, 'METHODS', {**states.METHODS, 'reader': states.METHODS['base'][:1]}):
            with self.assertRaises(ValueError):
                states.inventory()

    def test_container_only_metadata_can_vary(self) -> None:
        members = {'xl/vbaProject.bin': b'VBA', 'xl/worksheets/sheet1.xml': b'<f>A1</f><v>123</v>',
                   'docProps/core.xml': b'original metadata'}
        with TemporaryDirectory() as scratch:
            def fingerprint(items: dict[str, bytes], year: int = 2010) -> str:
                path = Path(scratch) / 'book.xlsm'
                with ZipFile(path, 'w') as archive:
                    for name, data in items.items():
                        archive.writestr(ZipInfo(name, (year, 1, 1, 0, 0, 0)), data)
                return states.parts_digest(path)

            original = fingerprint(members)
            self.assertEqual(original, fingerprint(members, 2026))
            self.assertNotEqual(original, fingerprint(dict(reversed(list(members.items())))))
            for name in members:
                self.assertNotEqual(original, fingerprint({**members, name: b'changed'}))
            path = Path(scratch) / 'book.xlsm'
            with self.assertWarns(UserWarning), ZipFile(path, 'a') as book:
                book.writestr('xl/vbaProject.bin', b'VBA')
            with self.assertRaises(ValueError):
                states.parts_digest(path)

    def receipts(self) -> list[dict[str, Any]]:
        rows = []
        for i, role in enumerate(states.ROLES, 1):
            measured = nightly.Measured()
            measured.changed_on_read = list(states.READ_CHANGES) if role == 'controls' else []
            joins = {name: str(n + 1) * 64 for n, name in
                     enumerate(('full', 'short', 'one', 'first', 'retry')) if name in states.JOINS[role]}
            measured.compared_by_field = states.fields(role)
            measured.compared = sum(measured.compared_by_field.values())
            if role == 'reader':
                measured.refused_vba = measured.refused_python = states.refusals('python')
            measured.counts = states.expected(role)
            identity = {'archive': str(i) * 64, 'parts': 'a' * 64, 'build': 'b' * 64, 'tools': 'c' * 40}
            measured.named = [states.manifest(role, identity, joins)]
            rows.append(dict(suite='product-states', shard=i, of=states.SHARDS, **asdict(measured)))
        return rows

    def test_recheck_cannot_trade_coverage_across_shards(self) -> None:
        good = self.receipts()
        states.verify_receipts(good[::-1])
        for rows in [good[:-1], [*good, good[0]], [good[1], *good[1:]]]:
            with self.assertRaises(ValueError):
                states.verify_receipts(rows)
        for key, value in (('named', []), ('state', 'timeout'), ('compared', 0), ('compared_by_field', {}),
                           ('differing', 1), ('missing', 1), ('failures', ['reader']),
                           ('counts', {}), ('refused_vba', {}), ('changed_on_read', ['extra'])):
            rows = self.receipts()
            rows[2][key] = value
            with self.subTest(key=key), self.assertRaises(ValueError):
                states.verify_receipts(rows)
        rows = self.receipts()
        del rows[0]['named']
        with self.assertRaises(ValueError):
            states.verify_receipts(rows)
        for key in ('parts', 'build', 'tools', 'cases', 'sessions', 'joins'):
            rows = self.receipts()
            record = json.loads(rows[3]['named'][0])
            record[key] = self._mutate(record[key])
            rows[3]['named'] = [json.dumps(record, sort_keys=True)]
            with self.subTest(key=key), self.assertRaises(ValueError):
                states.verify_receipts(rows)

    def _mutate(self, item: Any) -> Any:
        if isinstance(item, list):
            return item[:-1]
        if isinstance(item, dict):
            return {**item, 'first': 'f' * 64}
        return 'd' * len(item)

    def test_real_input_order_types_and_signed_zero(self) -> None:
        with TemporaryDirectory() as temp:
            folder = Path(temp)
            path = folder / 'loaded.txt'
            actual = {'Plan': [[0.0] for _ in range(38)]}
            engine_fixture.write_blocks(path, actual)
            found = nightly.Measured()
            self.assertEqual(states.observe(found, 'context', path, actual), 38)
            self.assertEqual(tuple(found.changed_on_read), states.READ_CHANGES)
            actual['Plan'][0] = [False]
            engine_fixture.write_blocks(path, actual)
            actual['Plan'][0] = [0.]
            found = nightly.Measured()
            states.observe(found, 'context', path, actual)
            self.assertEqual(len(found.changed_on_read), 2)
            path.write_text(path.read_text() + 'blank\n')
            with self.assertRaises(ValueError):
                states.observe(found, 'context', path, actual)

    def test_no_host_or_candidate_on_bad_partition_or_timeout(self) -> None:
        with patch('engine_candidate_workbook.candidate', side_effect=AssertionError('unexpected build')):
            for shard, total in [(0, 6), (7, 6), (1, 2)]:
                with self.assertRaises(ValueError):
                    states.run(shard, total, 1)
            self.assertEqual(states.run(1, 6, 0).state, 'timeout')

    def test_no_proof_without_execution_or_live_reader(self) -> None:
        with TemporaryDirectory() as temp:
            root = Path(temp)
            with patch('reader_refusal_census_live.exercise'), self.assertRaisesRegex(
                    ValueError, r'^reader: missing or different Calc build\.$'):
                states.reader_groups(root / 'missing.xlsm', root)
            with patch.object(engine_parity, 'create_profile', return_value=engine_parity.Outcome(
                    'timeout', 0., 'host timed out')):
                result = nightly.Measured()
                with self.assertRaises(RuntimeError), states.witnesses(result, 'base', root, float('inf')):
                    engine_parity.create_profile(root / 'profile')
                self.assertEqual(result.state, 'timeout')
            with self.assertRaises(ValueError), states.witnesses(nightly.Measured(), 'base', root, float('inf')):
                pass

        # The product nightly runs on Linux too. The separate CP3 capture stays Mac-only.
        with TemporaryDirectory() as temp:
            profile = Path(temp) / 'profile'
            proof.regenerate(profile, 'reader')
            stamp = profile / 'user/extensions/buildid'
            stamp.parent.mkdir()
            linux = 'LibreOffice 24.2.7.2 420(Build:2)'
            mac = proof.HOST
            for system, approved, other in (('Linux', linux, mac), ('Darwin', mac, linux)):
                with self.subTest(system=system), patch('platform.system', return_value=system), \
                        patch.object(engine_parity, 'soffice_version', return_value=approved) as version:
                    stamp.write_bytes(approved.split()[-1].encode('ascii'))
                    proof.check_driver(profile, 'reader', nightly=True)
                    if system == 'Linux':
                        with self.assertRaisesRegex(ValueError, 'Calc build'):
                            proof.check_driver(profile, 'reader')
                    for invalid in (other.split()[-1].encode('ascii'), b'', stamp.read_bytes() + b'0'):
                        stamp.write_bytes(invalid)
                        with self.assertRaisesRegex(ValueError, 'Calc build'):
                            proof.check_driver(profile, 'reader', nightly=True)
                    stamp.write_bytes(approved.split()[-1].encode('ascii'))
                    version.return_value = approved.replace('LibreOffice ', 'LibreOffice 99.')
                    with self.assertRaisesRegex(ValueError, 'Calc build'):
                        proof.check_driver(profile, 'reader', nightly=True)

    def test_real_driver_shape_and_raw_session_guards(self) -> None:
        done = engine_parity.Outcome('done', 1.)

        def simulate(*, omit: str = '') -> nightly.Measured:
            with TemporaryDirectory() as temp:
                folder = Path(temp)
                book = folder / 'product.xlsm'
                book.write_bytes(b'product')
                profile = folder / 'profile'
                proof.regenerate(profile, 'base')
                found = nightly.Measured()
                log = 'run 0 0 -> done|'

                def execute(driver: Path, source: Path, capture: Path, commands: list[str], *,
                            limit: float) -> calc.StateRun:
                    self.assertEqual(driver, profile)
                    self.assertEqual(source, book)
                    self.assertLessEqual(limit, calc.RUN_LIMIT)
                    self.assertEqual(commands, ['run 0 0', 'inputs loaded.txt'])
                    capture.mkdir()
                    (capture / book.name).write_bytes(b'wrong' if omit == 'source' else book.read_bytes())
                    (capture / 'commands.txt').write_text('\n'.join([book.name, *commands]) + '\n')
                    (capture / 'started.txt').write_text('started\n')
                    (capture / 'results.txt').write_text('missing\n' if omit == 'result' else log + '\n')
                    if omit != 'inputs':
                        engine_fixture.write_blocks(capture / 'loaded.txt', {'Plan': [[1.]]})
                    (capture / 'done.txt').write_text('failed\n' if omit == 'done' else 'done\n')
                    return calc.StateRun(done, (log,))

                with (patch.object(engine_parity, 'create_profile', return_value=done),
                      patch.object(calc, 'run_commands', execute),
                      patch.object(market, 'load_plan_inputs', return_value=object()),
                      patch.object(engine_fixture, 'base_blocks', return_value={'Plan': [[1.]]}),
                      states.witnesses(found, 'base', book, float('inf'))):
                    engine_parity.create_profile(profile)
                    calc.run_commands(profile, book, folder / 'receipt', ['run 0 0'])
                return found

        self.assertEqual(simulate().counts, {'sessions': 1, 'read': 1})
        for omit in ('done', 'result', 'source', 'inputs'):
            with self.subTest(omit=omit), self.assertRaises((ValueError, FileNotFoundError)):
                simulate(omit=omit)

    def test_actual_scripts_are_ordered_and_keep_existing_reads(self) -> None:
        original = compare.commands(market.AREAS)
        with_reads = states.script('comparison', original)
        self.assertEqual(original, [line for line in with_reads if not line.startswith('inputs ')])
        self.assertEqual(with_reads[with_reads.index('phases initial') + 1], 'inputs base-loaded.txt')
        self.assertEqual(with_reads[with_reads.index('call CalculateMarket') + 1], 'inputs first-loaded.txt')
        for name, module in (('market', market), ('view', view)):
            commands = module.commands()
            self.assertEqual(commands, states.script(name, commands))
        with self.assertRaises(ValueError):
            states.script('comparison', ['call CalculateMarket'])
        context = contract.product_context.commands()
        self.assertEqual(states.script('context', context), context)
        context.remove(f'plan 4 {ROWS[38]} n 1 0 0 0')
        with self.assertRaises(ValueError):
            states.script('context', context)

    def test_shard_summary_reports_read_drift_and_skipped_cases(self) -> None:
        suite = nightly.Suite('product-states', 'cp3-k6', 'product', 'sheet', run=states.run,
                              shards=states.SHARDS, pins=states.PINS, read_changes=states.READ_CHANGES)
        rows = self.receipts()
        self.assertEqual(nightly.suite_state(suite, rows), ('pass', []))
        rows[1]['changed_on_read'].append('extra')
        self.assertEqual(nightly.suite_state(suite, rows)[0], 'read-changed')
        rows[1]['changed_on_read'].clear()
        self.assertEqual(nightly.suite_state(suite, rows)[0], 'differ')
        with TemporaryDirectory() as temp:
            book = Path(temp) / 'book'
            book.touch()
            with (patch.dict(states.METHODS, {'base': ['base_success']}),
                  patch.object(contract.ProductState, 'test_base_success', unittest.skip('no evidence')(lambda _: None)),
                  patch.object(contract.ProductState, 'states', side_effect=AssertionError('blocked')) as block,
                  self.assertRaises(ValueError)):
                states.product_cases(book, Path(temp), 'base')
            block.assert_not_called()

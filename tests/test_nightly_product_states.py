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

import engine_fixture
import engine_parity
import nightly_parity as nightly
import nightly_product_states as states


class ProductShards(unittest.TestCase):
    def test_exact_partition_excludes_excel_only_cases(self) -> None:
        states.inventory()
        self.assertEqual(states.SHARDS, 6)
        self.assertEqual(states.PINS, {'cases': 98, 'checkpoints': 94, 'reader_probes': 49, 'sessions': 12,
                                       'read': 37816, 'changed_on_read': 1, 'compared': 224})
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
                           ('counts', {}), ('refused_vba', {}), ('changed_on_read', ['extra'])):
            rows = self.receipts()
            rows[2][key] = value
            with self.subTest(key=key), self.assertRaises(ValueError):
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
            with patch('reader_refusal_census_live.exercise'), self.assertRaises(Exception):
                states.reader_groups(root / 'missing.xlsm', root)
            with patch.object(engine_parity, 'create_profile', return_value=engine_parity.Outcome(
                    'timeout', 0., 'host timed out')):
                result = nightly.Measured()
                with self.assertRaises(RuntimeError), states.witnesses(result, 'base', root, float('inf')):
                    engine_parity.create_profile(root / 'profile')
                self.assertEqual(result.state, 'timeout')
            with self.assertRaises(ValueError), states.witnesses(nightly.Measured(), 'base', root, float('inf')):
                pass

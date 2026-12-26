"""Exercise the movement adapter on small local fixtures without executing historical cases."""
from __future__ import annotations

import gzip
from hashlib import sha256
import json
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parent))
import movements as m  # noqa: E402


class MovementChecks(unittest.TestCase):
    """Challenge the boundaries of the three movement families."""

    def test_ordered_paths_and_values(self) -> None:
        """Check scalar types, signed zeros, key order and same-size substitutions."""
        original = m.commitment('book', {'x': [1, 0.0], 'y': None})
        self.assertEqual(original['leaves'], 3)
        for data in ({'x': [True, 0.0], 'y': None}, {'x': [1, -0.0], 'y': None},
                     {'x': [0.0, 1], 'y': None}, {'y': None, 'x': [1, 0.0]}):
            self.assertNotEqual(original, m.commitment('book', data))
        self.assertNotEqual(original, m.commitment('other', {'x': [1, 0.0], 'y': None}))
        with self.assertRaises(ValueError):
            m.commitment('book', [float('nan')])

    def test_conversion_order(self) -> None:
        """The reviewed sequence starts with statuses even though the source literal starts with rows."""
        values = {'rows': 2502, 'statuses': 33, 'values': 50040, 'values shown in one rule only': 130,
                  'values moved': 17178, 'displayed cent flips': 12447, 'displayed dollar flips': 3151,
                  'largest move in cents': 73402}
        raw = f'MOVED = {values!r}'.encode()
        result = m.conversion(raw)
        self.assertEqual(result, values)
        self.assertEqual(m.commitment('P6 MOVED', result)['digest'],
                         '1584d4185fbbd69b95606719269722bac98b227ef3597e66b202593ecc109583')
        for altered in (raw.replace(b'33', b'32'), raw.replace(b'33', b'33.0'),
                        raw.replace(b'{', b"{'rows': 1, "), raw + b'\n' + raw):
            with self.assertRaises(ValueError):
                m.conversion(altered)

    def test_duplicate_or_nonfinite_json(self) -> None:
        """Do not collapse duplicate entries, including inside compressed market sidecars."""
        for raw in (b'{"a":{"year":1,"year":2}}', b'{"a":NaN}', b'[1e999]'):
            with self.assertRaises(ValueError):
                m.decode('x.json.gz', gzip.compress(raw))

    def test_local_inventory(self) -> None:
        """Preserve README and nested keys, refusing aliases and unaccounted directories."""
        with TemporaryDirectory() as temp:
            root = Path(temp).resolve()
            folder = root / 'moves'
            folder.mkdir()
            item = folder / 'README.md'
            item.write_bytes(b'abc')
            self.assertEqual(m.inventory(root, 'moves'), {'moves/README.md': sha256(b'abc').hexdigest()})
            extra = folder / 'nested'
            extra.mkdir()
            with self.assertRaises(ValueError):
                m.inventory(root, 'moves')
            linked = extra / 'move'
            linked.symlink_to(item)
            with self.assertRaises(ValueError):
                m.inventory(root, 'moves')
            linked.unlink()
            linked.hardlink_to(item)
            with self.assertRaises(ValueError):
                m.inventory(root, 'moves')
            linked.unlink()
            linked.write_bytes(b'abc')
            self.assertIn('moves/nested/move', m.inventory(root, 'moves'))
            with self.assertRaises(ValueError):
                m.movement_manifest(root)

    def test_market_sidecars(self) -> None:
        """Keep both early market populations and their exact stage-specific files."""
        stages = {}
        files = {}
        for i, stage in enumerate(m.STAGES):
            detail = {'against': m.STAGES[i - 1] if i else 'S0'}
            for tag, suffix in [('file', '.json.gz'), ('market_file', '.market.json.gz')][:2 if i < 2 else 1]:
                name = stage + suffix
                detail[tag] = name
                detail[tag + '_sha256'] = files[name] = sha256(name.encode()).hexdigest()
            stages[stage] = detail
        m.check_stages(stages, files)
        for field in ('market_file', 'market_file_sha256', 'against'):
            original = stages['S1b'][field]
            stages['S1b'][field] = stages['S1a'][field]
            with self.assertRaises(ValueError):
                m.check_stages(stages, files)
            stages['S1b'][field] = original
        with self.assertRaises(ValueError):
            m.check_stages(stages, {**files, 'K7.json.gz': 'extra'})

    def test_snapshot_changes(self) -> None:
        """A copied manifest cannot stand in for the frozen source files."""
        with TemporaryDirectory() as temp:
            root = Path(temp).resolve()
            folder = root / 'tests/golden/python_ls'
            folder.mkdir(parents=True)
            record = folder / 'x.json.gz'
            record.write_bytes(b'first')
            data = {'stage': 'LS', 'files': {record.name: sha256(b'first').hexdigest()}}
            (folder / 'MANIFEST.json').write_text(json.dumps(data))
            self.assertEqual(m.snapshot(root, folder.name)['files'], 1)
            record.write_bytes(b'other')
            with self.assertRaises(ValueError):
                m.snapshot(root, folder.name)

    def test_miniature_manifest(self) -> None:
        """Use all 25 paths at tiny scale and require the typed evidence even on accepted raw bytes."""
        with TemporaryDirectory() as temp:
            root = Path(temp).resolve()
            files = {}
            commitments = {'P6 MOVED': m.commitment('P6 MOVED', m.MOVED)}

            def write(name: str, value: object) -> str:
                """Write a generated file and independently retain its digest and original data."""
                path = root / name
                path.parent.mkdir(parents=True, exist_ok=True)
                body = value.encode() if isinstance(value, str) else json.dumps(value).encode()
                if name.endswith('.gz'):
                    body = gzip.compress(body)
                path.write_bytes(body)
                files[name] = sha256(body).hexdigest()
                commitments[name] = m.commitment(name, value)
                return files[name]

            write(m.BOOK + '/README.md', 'description')
            for i in range(11):
                write(f'{m.BOOK}/{i}.json', {'counts': {'example': 1}})
            stages = {}
            for i, stage in enumerate(m.STAGES):
                row = {'against': m.STAGES[i - 1] if i else 'S0'}
                for tag in ('file', 'market_file') if i < 2 else ('file',):
                    row[tag] = stage + ('.json.gz' if tag == 'file' else '.market.json.gz')
                    row[tag + '_sha256'] = write(m.PRECISION + '/' + row[tag], {'values': [2, -0.0]})
                stages[stage] = row
            write(m.PRECISION + '/MOVES.json', {'stages': stages})
            manifest = root / 'tests/golden/python_ls/MANIFEST.json'
            manifest.parent.mkdir()
            manifest.write_bytes(b'{"stage":"LS","files":{}}')
            stamp = sha256(manifest.read_bytes()).hexdigest()
            frozen = {'python_ls': {'manifest_sha256': stamp, 'files': 0}}
            rows = [['case', 2027, 'BP6', 'first_year', '0x0.0p+0']]
            write(m.CANDIDATE + '/k6-m2.json', {'manifest_sha256': {'python_ls': stamp}, 'moves': rows})
            source = f'MOVED = {m.MOVED!r}'.encode()
            (root / m.CONVERSION).write_bytes(source)
            with patch.multiple(m, RAW=m.fingerprint(files), FROZEN=m.fingerprint(frozen),
                                TYPED=m.fingerprint(commitments), M2_ROWS=m.fingerprint(rows),
                                LEAVES=sum(v['leaves'] for v in commitments.values()), SNAPSHOTS=('python_ls',),
                                SOURCES={m.CONVERSION: sha256(source).hexdigest()}):
                result = m.movement_manifest(root)
                self.assertEqual(result['commitments'], commitments)
                self.assertEqual(result['files']['tests/golden/python_ls/MANIFEST.json'], stamp)
                self.assertFalse(result['entry_accepted'])
                with patch.object(m, 'TYPED', '0' * 64), self.assertRaisesRegex(ValueError, 'Typed'):
                    m.movement_manifest(root)
                extra = root / 'tests/golden/python_k7'
                extra.mkdir()
                with self.assertRaisesRegex(ValueError, 'snapshot'):
                    m.movement_manifest(root)
                extra.rmdir()
                write(m.CANDIDATE + '/unknown.json', {})
                with self.assertRaisesRegex(ValueError, 'Movement file'):
                    m.movement_manifest(root)

    def test_missing_external_pins(self) -> None:
        """For independent review require the original external proof files."""
        with TemporaryDirectory() as temp, self.assertRaises(ValueError):
            m.verify_review(Path(temp).resolve())


if __name__ == '__main__':
    unittest.main()

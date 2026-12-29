"""I16 small offline controls for the post-action VBA reader dumps."""
from __future__ import annotations

import json
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase

from cutover import inputs
from cutover.input_blocks import block_inventory, compare_blocks, compare_readers
import engine_fixture as fixture
from risk_engine import fact_fields as fields

HOST = {'machine': 'arm64', 'version': 'test'}


class BlockReader(TestCase):
    """Write tiny fictional data using the same transport as the real harness."""

    def setUp(self) -> None:
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.path = Path(folder.name) / 'loaded.txt'
        self.blocks: dict[str, fixture.Block] = {
            'Plan': [[None] for _ in range(fields.PLAN_ROW_TOTAL)],
            'Law': [[None] * fields.LAW_COLUMN_TOTAL] * fields.LAW_ROW_TOTAL,
            'Mix': [[' Fund A '], *([[0.0]] * fields.MIX_FIXED_ROWS)],
            'OneOffs': [[None, None]],
            'Rules': [[False]] * fields.RULE_TOTAL,
            'Sources': [[None] * fields.SOURCE_COLUMN_TOTAL] * fields.SOURCE_ROW_TOTAL,
            'Market': [[1.0] for _ in range(fields.MARKET_FIXED_ROWS)],
        }
        self.blocks['Plan'][7:10] = [[55.0], [56.0], [-0.0]]
        self.blocks['Market'][8] = [False]

    def observe(self, route: str = 'market', name: str = 'shipped') -> dict:
        """Collect a dump from the fixture file."""
        fixture.write_blocks(self.path, self.blocks)
        return block_inventory([(name, self.path)], route=route, host_key=HOST)

    def test_exact_and_adjacent(self) -> None:
        """Exact transport survives JSON and platform text files, even for a signed zero."""
        pin = self.observe()
        self.assertFalse(pin['entry_accepted'])
        self.path.write_bytes(self.path.read_bytes().replace(b'\n', b'\r\n'))
        compare_blocks(json.loads(json.dumps(pin)), block_inventory(
            [('shipped', self.path)], route='market', host_key=HOST))
        for label, index, new in [('Plan', 7, 56.0), ('Plan', 9, 0.0), ('Rules', 0, 0.0),
                                  ('Mix', 0, 'Fund A'), ('Law', 0, ''), ('Market', 8, True)]:
            prior = self.blocks[label][index]
            self.blocks[label][index] = [new, *prior[1:]]
            with self.subTest(label=label), self.assertRaisesRegex(ValueError, f'shipped.*{label}!R{index + 1}C1'):
                compare_blocks(pin, self.observe())
            self.blocks[label][index] = prior

    def test_corrupt_dumps(self) -> None:
        """Reject noncanonical tokens, missing cells, route confusion and wrong dimensions at intake."""
        pin = self.observe()
        with self.assertRaises(ValueError):
            block_inventory(iter([('shipped', self.path)]), route='market', host_key=HOST)
        data = self.path.read_bytes()
        for bad in [data[:-5], data + data, data.replace(b'b\n', b'b \n', 1),
                    data.replace(b'block Plan 153 1', b'block Plan 1 153')]:
            self.path.write_bytes(bad)
            with self.assertRaises(ValueError):
                block_inventory([('shipped', self.path)], route='market', host_key=HOST)
        with self.assertRaises(ValueError):
            self.observe('base')
        pin['cases'][0]['cells'] -= 1
        with self.assertRaises(ValueError):
            compare_blocks(pin, self.observe())

    def test_join(self) -> None:
        """A passing VBA observation belongs to exactly the Python host and case list."""
        pin = self.observe()
        python = dict(inputs.HEADER, host_key=HOST, workbooks=1,
                      cases=[inputs._case('shipped', 'a' * 64, [[[], 'PlanInputs', 0]])])
        compare_readers(python, pin, python, pin)
        for different in (dict(pin, host_key={'machine': 'other'}), self.observe(name='other')):
            with self.assertRaises(ValueError):
                compare_readers(python, different, python, different)
        self.blocks.update(View=[[1.0]], Samples=[[0.03]])
        facts = self.observe('facts')
        with self.assertRaisesRegex(ValueError, 'loader echo'):
            compare_readers(python, facts, python, facts)
        self.blocks['Payroll'] = [[None] * len(fields.LAYOUT_PAYROLL)]
        with self.assertRaises(ValueError):
            compare_blocks(facts, self.observe('payroll'))
        self.blocks = dict(list(self.blocks.items())[:6])
        base = self.observe('base')
        compare_blocks(base, base)

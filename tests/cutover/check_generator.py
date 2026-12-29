"""K9-1 generator identity, direct imports and the retained VBA header references."""
from __future__ import annotations

from hashlib import sha256
import json
from pathlib import Path
import re
from unittest import TestCase

from risk_engine import generator, native_paths
from cutover.generator_headers import resolve_header

ROOT = Path(__file__).resolve().parents[2]
# Constants and five Python functions from 01c782af, excluding the Excel writer.
ORIGINAL = '563785e1ede820de0d77966926e979b1ed8bca614fe28570660fae105e01d6d2'


class GeneratorMove(TestCase):
    """Small controls for the new module boundary."""

    def test_moves_without_arithmetic_changes(self) -> None:
        """The constants and function bodies retain every byte of the pre-switch generator."""
        source = Path(generator.__file__).read_bytes()
        self.assertEqual(sha256(source[source.index(b'MASK = '):].rstrip()).hexdigest(), ORIGINAL)
        self.assertIs(native_paths.normal_draws, generator.normal_draws)
        record = json.loads((ROOT / 'tests/golden/market_draws_v170.json').read_bytes())
        state = generator.seed_state(2026, 1)
        for offset in range(0, 48, 8):
            word, state = generator.next_word(state)
            self.assertEqual(f'{word:08x}', record['seeds']['2026']['words']['1'][offset:offset + 8])

    def test_headers(self) -> None:
        """Every retained EngineRandom header points to the function now in the engine."""
        source = (ROOT / 'tools/vba/engine/EngineRandom.bas').read_text('ascii')
        names = re.findall(r"^' Python: (\S+)$", source, re.M)
        self.assertEqual(len(names), 5)
        for key in names:
            self.assertIs(resolve_header(key), getattr(generator, key.split(':')[1]))
        for key in ('native_random:configure', 'native_random:no_such_function', 'wrong:normal_draws'):
            with self.assertRaises(ValueError):
                resolve_header(key)

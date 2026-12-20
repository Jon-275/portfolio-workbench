"""Check both VBA seed batches against v4 recipes and the independent legal and cent checks."""

from collections import Counter
import csv
from concurrent.futures import ProcessPoolExecutor
from hashlib import sha256
import json
from pathlib import Path
import unittest

import engine_funding_export as export
import engine_funding_years as years
import engine_quote_fixture as quotes
import seeded_cases as seeds
from test_engine_quote_parity import UNREACHABLE_BASE_YEARS, UNREACHABLE_STRATA
import vba_seed_cases as stream

PINS = json.loads((Path(__file__).parent / 'reference/vba_seeds.json').read_text('ascii'))

# The strict payment oracle checks every probe. Posting allowances count only the selected request.
PROBES = {
    (0, 1): (2750831, 42),
    (0, 2): (3678451, 49),
    (0, 3): (3082647, 31),
    (0, 4): (3561787, 30),
    (10000, 1): (3216257, 41),
    (10000, 2): (3625018, 49),
    (10000, 3): (3179086, 35),
    (10000, 4): (3973533, 41),
}


def verify_shard(part: tuple[int, int]) -> tuple[str, int, int, int]:
    """Enumerate every built recipe and compare exact source and outcome order with the independent scan."""
    start, shard = part
    digest = sha256()
    swept = 0
    built = 0
    allowance = 0
    for slot in range(start + shard, start + 10000, 4):
        source = stream.source(slot)
        attempt = seeds.attempt(source)
        if attempt.reviews:
            raise AssertionError((slot, source, attempt.reviews))
        if attempt.case is None:
            if attempt.reason != 'no aim point':
                raise AssertionError((slot, source, attempt.reason))
            status = attempt.reason
        else:
            case = attempt.case
            if quotes.state_kind(case.year.facts) == quotes.STATE_NOT_PORTED:
                raise AssertionError((slot, source, 'not ported'))
            result = seeds.check(case, probe=True)
            status = result.outcome.capitalize()
            if result.problems or result.known or status not in ('Funded', 'Unfunded'):
                raise AssertionError((slot, source, result.problems, result.known, status))
            if result.stratum[:3] != seeds.STRATA[source % 90]:
                raise AssertionError((slot, source, result.stratum))
            swept += result.swept_cents
            built += 1
            allowance += int(bool(result.allowance))
        digest.update(f'{slot} {source} {status}\n'.encode('ascii'))
    return digest.hexdigest(), built, swept, allowance


class Reachability(unittest.TestCase):
    """Eligibility is decided before construction and independent of solver success."""

    def test_two_batches_cover_exactly_the_supported_strata(self) -> None:
        """Scan v4 by source ID, independently of the slot-to-source formula."""
        self.assertEqual((seeds.GENERATOR_VERSION, len(seeds.STRATA)), (4, 90))
        kept = [key for key in seeds.STRATA if key not in UNREACHABLE_STRATA]
        self.assertEqual(len(set(kept)), 72)
        self.assertEqual(sorted(set(seeds.STRATA) - set(kept)), sorted(UNREACHABLE_STRATA))
        sources = [n for n in range(26000) if seeds.STRATA[n % 90] in kept][:20000]
        self.assertEqual([stream.source(n) for n in range(20000)], sources)
        with self.assertRaises(ValueError):
            stream.source(-1)
        for first in (0, 10000):
            counts = Counter(seeds.STRATA[n % 90] for n in sources[first:first + 10000])
            self.assertEqual(set(counts), set(kept))
            self.assertEqual(set(counts.values()), {138, 139})
        for key in seeds.STRATA:
            candidates = seeds.candidates(*key)
            self.assertTrue(candidates, key)
            excluded = key in UNREACHABLE_STRATA
            self.assertEqual({c.household in UNREACHABLE_BASE_YEARS for c in candidates}, {excluded}, key)
            self.assertEqual({quotes.state_kind(c.facts) == quotes.STATE_NOT_PORTED for c in candidates},
                             {excluded}, key)

    def test_shard_receipts_and_counts_by_stratum(self) -> None:
        """Check actual built counts per stratum and plant two errors that preserve totals."""
        path = Path(__file__).parent / 'reference/vba_seed_strata.csv'
        with path.open(encoding='ascii') as src:
            pins = list(csv.DictReader(src))
        self.assertEqual(len(pins), 144)
        for first in (0, 10000):
            counts: Counter[tuple[str, str, bool, str]] = Counter()
            for part in range(4):
                slots = range(first + part, first + 10000, 4)
                items: list[years.Year] = []
                reasons: Counter[str] = Counter()
                for slot in slots:
                    source = stream.source(slot)
                    built, missed = years.seeded(source, 1)
                    items.extend(built)
                    reasons.update(missed)
                    outcome = built[0].status if built else 'no aim point'
                    counts[(*seeds.STRATA[source % 90], outcome)] += 1
                self.assertEqual(stream.receipt_error(first, slots, items, dict(reasons), part + 1), '')
                self.assertTrue(stream.receipt_error(first, slots, items[::-1], dict(reasons), part + 1))
                self.assertTrue(stream.receipt_error(first, slots, items, {'unexpected': sum(reasons.values())},
                                                     part + 1))
            rows = [row for row in pins if int(row['first']) == first]
            self.assertEqual(len(rows), 72)
            seen = set()
            for row in rows:
                self.assertIn(row['yielding'], ('True', 'False'))
                key = row['state'], row['target'], row['yielding'] == 'True'
                seen.add(key)
                for field, status in (('funded', 'Funded'), ('unfunded', 'Unfunded'), ('unbuilt', 'no aim point')):
                    self.assertEqual(counts[(*key, status)], int(row[field]), (key, field))
            self.assertEqual(seen, set(seeds.STRATA) - set(UNREACHABLE_STRATA))

    def test_original_receipts_and_refusal_reasons(self) -> None:
        """Both old calendars remain independently reproducible, including all rejected years."""
        for first in (0, 10000):
            old, missed = years.seeded(first, 10000)
            self.assertEqual(missed, {'no aim point': PINS[str(first)]['original']['unbuilt']})
            self.assertEqual(stream.summary(10000, old), PINS[str(first)]['original'])
            rejected = [y for y in old if y.end == 'refused']
            self.assertEqual({years.stratum_of(y) for y in rejected}, set(UNREACHABLE_STRATA))
            self.assertEqual({y.code for y in rejected}, {export.WALK_REFUSALS['NotPorted']})
            self.assertFalse(any(years.stratum_of(y) in UNREACHABLE_STRATA for y in old if y.end == 'posted'))

    def test_legal_and_cent_checks_on_every_built_year(self) -> None:
        """Four disjoint logical shards cover each batch. Any missing or reordered outcome changes its digest."""
        parts = [(start, i) for start in (0, 10000) for i in range(4)]
        with ProcessPoolExecutor(max_workers=4) as pool:
            for (start, i), (digest, built, swept, allowance) in zip(parts, pool.map(verify_shard, parts), strict=True):
                expected = PINS[str(start)]['shards'][i]
                self.assertEqual((digest, built), (expected['digest'], expected['built']))
                self.assertEqual((swept, allowance), PROBES[start, i + 1])
                print(f'Batch {start} shard {i + 1} built {built}, checked {swept} cents, '
                      f'{allowance} cases used the payment allowance', flush=True)

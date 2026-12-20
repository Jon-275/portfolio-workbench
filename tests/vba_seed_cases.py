"""The two positive VBA batches, indexed by logical slot and named by original v4 seed."""

from collections.abc import Sequence

import engine_funding_years as years
import seeded_cases as seeds

# These two hand-built quotes have no workbook route. The full historical Python
# pool and v4 recipes stay intact. Never replace an unbuilt or refused result.
POSITIONS = tuple(i for i, (state, _, _) in enumerate(seeds.STRATA) if state not in ('California dated', 'Kansas'))


def source(slot: int) -> int:
    """Map an ordinal into the corresponding 90-way cycle before building the case."""
    if slot < 0:
        raise ValueError('A seed slot must be nonnegative.')
    cycle, index = divmod(slot, len(POSITIONS))
    return cycle * len(seeds.STRATA) + POSITIONS[index]


def summary(count: int, found: Sequence[years.Year]) -> dict[str, int]:
    """Independent pins use one constant block per actual export, including each shard."""
    receipt = years.year_receipt(found)
    return dict(seeds=count, built=len(found), unbuilt=count - len(found),
                compared=len(years.year_ledger(())) + sum(len(y.rows) for y in found),
                **{key: receipt[key] for key in ('funded', 'unfunded', 'review', 'fault', 'refused',
                                                  'second_passes', 'allowance')})


def receipt_error(first: int, slots: Sequence[int], found: Sequence[years.Year],
                  missed: dict[str, int], shard: int | None) -> str:
    """Check totals, recipe identities, missing reasons and ordering before trusting the host receipt."""
    from hashlib import sha256
    import json
    from pathlib import Path

    pins = json.loads((Path(__file__).parent / 'reference/vba_seeds.json').read_text('ascii'))[str(first)]
    expected = pins['whole'] if shard is None else pins['shards'][shard - 1]
    counts = summary(len(slots), found)
    if counts != {k: v for k, v in expected.items() if k != 'digest'}:
        return f'Batch {first} shard {shard}: {counts} does not match {expected}'
    if missed != {'no aim point': counts['unbuilt']}:
        return f'Unexpected unbuilt reasons: {missed}'
    answers = {int(y.name.removeprefix('v4-')): y.status for y in found}
    if list(answers) != [source(slot) for slot in slots if source(slot) in answers] or len(answers) != len(found):
        return 'Missing, duplicate or out-of-order v4 source seeds.'
    for part in range(1, 5) if shard is None else (shard,):
        digest = sha256()
        for slot in slots:
            if slot % 4 == part - 1:
                seed = source(slot)
                status = answers.get(seed, 'no aim point')
                digest.update(f'{slot} {seed} {status}\n'.encode('ascii'))
        if digest.hexdigest() != pins['shards'][part - 1]['digest']:
            return f'Changed seed or status in batch {first} shard {part}.'
    return ''

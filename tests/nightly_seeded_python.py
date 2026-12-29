"""Nightly C1–C9 proof of the original v4 walk population, including unsupported VBA strata.

The 10,000 source IDs here are deliberately independent of the two projected VBA streams.
A shard owns entire input strata, so the minimum built count can be checked locally.
Receipt listing and verification need only the standard library.
"""
from __future__ import annotations

from collections import Counter
from contextlib import nullcontext
from hashlib import sha256
import json
from math import isfinite
from pathlib import Path
from time import monotonic
from typing import TYPE_CHECKING, Any

if TYPE_CHECKING:
    import nightly_parity
    import seeded_cases as seeds

SHARDS = 4
TOTAL = 10_000
MINIMUM = 25
OUTCOMES = ('funded', 'unfunded', 'between dollars', 'review')
KEPT = Path(__file__).parent / 'reference' / 'walk_seeds.json'
KEPT_DIGEST = '2f118dad70c215d365f1dcf00610de734f28ee88ec4e1223c01f5622bf8c203a'
INPUT_DIGEST = '658f99f1674b73d1bc52812c3cb51aa2ceed54c818cc781d03bd858db43ccc29'
EMPTY_DIGEST = '36a509017652d77483f5bc474d8a609fe31ac799c40a6ac01d1af7f4c3a731c6'
# SHA256 of the ordered unbuilt source IDs from a separate v4 input scan, one per shard.
NO_AIM = ('93e6106f160e3e77e7b400c2f3e3747e86845ea0919f280ef4bdee8e0001c2f2',
          '62932b04d994459cb8a027765f0831586c46f7b68ec1eef0fb4cc62184828368',
          '95190cf8174b5637500e1f22dee57d2522d35de88fcb68cd985a4dc9477136a3',
          '0d8a0da2b846724a607ae06b6233fad903c24edc78441970eb3158c795399fe5')
# The 10,000-seed original Python proof counts allowance cases, not VBA postings.
PINS = dict(compared=9662, seeds=TOTAL, built=9662, unbuilt=338, no_aim_point=338,
            funded=7296, unfunded=2366, between_dollars=0, review=0, allowance=361,
            swept_cents=12_421_551, small=1017, strata=90, empty_strata=38, kept=8,
            vba_excluded_strata=18, vba_excluded_built=1895, no_aim_tries=4168, yield_retries=665)
Cell = tuple[str, str, bool]


def digest(values: Any) -> str:
    return sha256(json.dumps(values, sort_keys=True).encode('ascii')).hexdigest()


def key(spec: seeds.Spec) -> Cell:
    return spec.state, spec.target, spec.yielding


def population() -> list[seeds.Spec]:
    """Pin every intended stratum and small flag before any attempt is built."""
    import seeded_cases as seeds

    specs = [seeds.derive(i) for i in range(TOTAL)]
    if ((seeds.MASTER_SEED, seeds.GENERATOR_VERSION) != (2026, 4)
            or digest([vars(spec) for spec in specs]) != INPUT_DIGEST
            or tuple(map(key, specs[:90])) != seeds.STRATA
            or digest(sorted(seeds.EMPTY)) != EMPTY_DIGEST):
        raise ValueError('Seeded Python input table, generator or empty strata changed.')
    return specs


def partition(specs: list[seeds.Spec], shard: int, of: int) -> list[seeds.Spec]:
    """Distribute the 90 input cells, keeping every source ID in its original order."""
    import seeded_cases as seeds

    if type(of) is not int or type(shard) is not int or of != SHARDS or not 1 <= shard <= of:
        raise ValueError('Expected a one-based seeded Python shard of four.')
    if (len(specs) != TOTAL or any(s.seed != i or key(s) != seeds.STRATA[i % 90] for i, s in enumerate(specs))):
        raise ValueError('Missing, duplicate or transposed v4 inputs.')
    owned = frozenset(seeds.STRATA[shard - 1::of])
    return [spec for spec in specs if key(spec) in owned]


def record(measured: nightly_parity.Measured, **data: Any) -> None:
    measured.named.append(json.dumps(data, sort_keys=True))


def failure(measured: nightly_parity.Measured, label: str, reasons: list[str], recipe: Any = None) -> None:
    """Populate the actual shard verdict as well as the uncapped reproducibility log."""
    measured.differ(label, 0, 'funding walk', 'C1–C9 clean', ' | '.join(reasons), 'status or request')
    record(measured, failure=label, problems=reasons, recipe=recipe.as_json() if recipe else None)


def kept(measured: nightly_parity.Measured, deadline: float) -> None:
    """Replay the separate regression recipes once, preserving v2-54's original Oregon basis."""
    import or1_undone
    import seeded_cases as seeds

    raw = KEPT.read_bytes()
    if sha256(raw).hexdigest() != KEPT_DIGEST:
        raise ValueError('Review the changed append-only set of kept walk seeds.')
    for entry in json.loads(raw)['seeds']:
        if monotonic() >= deadline:
            return
        name, recipe = entry['name'], seeds.Recipe.from_json(entry['recipe'])
        record(measured, kept=name, source=KEPT_DIGEST, recipe=entry['recipe'])
        try:
            with or1_undone.undone() if 'or-' in recipe.base else nullcontext():
                result = seeds.check(seeds.build(recipe), probe=True)
            problems = [*result.problems, *(f'{kind} {why}' for kind, why in result.known)]
            if entry['class'].startswith('allowance') and not result.allowance:
                problems.append('The strict-cent allowance witness disappeared.')
            if result.outcome not in seeds.OUTCOMES:
                problems.append(f'Unexpected kept outcome {result.outcome!r}.')
            if problems:
                failure(measured, name, problems, recipe)
            measured.counts['kept'] += 1
        except Exception as exc:
            failure(measured, name, [f'{type(exc).__name__}: {exc}'], recipe)


def checked(case: seeds.Case) -> tuple[seeds.Checked, bool | None]:
    """Keep the selected pass from C1–C9's single walk. Never rerun a case to classify it."""
    import seeded_cases as seeds

    selected = None

    def solve(*args: Any, **kwargs: Any) -> Any:
        nonlocal selected
        answer, passes = seeds.solve_funding_counted(*args, **kwargs)
        selected = passes[-1].convert
        return answer, passes

    result = seeds.check(case, probe=True, solve=solve)
    if selected is None and result.outcome != 'review':
        raise ValueError('Missing final funding pass.')
    return result, selected


def reached(result: seeds.Checked, selected: bool | None) -> str:
    """Classify the exact total draw. Boundaries take precedence over interior tags.

    Report a joint event once with its labels in order. A neighboring cent does not count
    as hitting an exact knot. An unavailable or truncated diagnostic never changes selection.
    """
    import seeded_cases as seeds

    draw, case = result.draw, result.case
    if selected is None or result.outcome == 'review':
        return 'unclassified'
    facts = case.year.facts
    if draw == facts.allocation.mandatory:
        return 'mandatory'
    if draw == facts.allocation.capacity:
        return 'capacity'
    labels = set()
    for point in seeds.points_of(facts, case.access):
        if point.draw == draw:
            if point.name.startswith('roth_layer'):
                labels.add('roth layer')
            elif point.name.startswith(('brokerage', 'traditional')):
                labels.add('exhaustion')
    try:
        for piece in seeds.pieces(facts, selected):
            if draw == piece.end:
                labels.add('staircase' if seeds.STAIRCASE in piece.jumps else 'jump' if piece.jumps else 'knot')
                break
            if piece.start < draw < piece.end:
                if not labels:
                    labels.add('quadratic' if piece.curve else 'interior')
                break
    except seeds.NeedsReview:
        return 'unclassified'
    return ' + '.join(sorted(labels)) or 'unclassified'


def run(shard: int, of: int, limit: float) -> nightly_parity.Measured:
    """Check every built recipe against the independent legal and cent oracles, serially."""
    if not isfinite(limit) or limit <= 0:
        raise ValueError('A finite positive shard budget is required.')
    deadline = monotonic() + limit
    import nightly_parity
    import seeded_cases as seeds

    chosen = partition(population(), shard, of)
    owned = seeds.STRATA[shard - 1::of]
    measured = nightly_parity.Measured(counts=dict.fromkeys(PINS, 0), between_dollars=dict.fromkeys(seeds.STATES, 0))
    counts = measured.counts
    counts['strata'] = len(owned)
    counts['empty_strata'] = len(seeds.EMPTY) if shard == 1 else 0
    record(measured, master=seeds.MASTER_SEED, generator=seeds.GENERATOR_VERSION, inputs=INPUT_DIGEST,
           empty=sorted(seeds.EMPTY), kept_file=KEPT_DIGEST)
    if shard == 1:
        kept(measured, deadline)
        if monotonic() < deadline:
            if tuple(sorted(seeds.by_state())) != seeds.STATES or seeds.empty_strata() != seeds.EMPTY:
                failure(measured, 'strata', ['The current base pool no longer matches the empty strata.'])
            for year in seeds.pool():
                if seeds.kinds(year) & {'review', 'falling'}:
                    failure(measured, f'{year.household} {year.year}', ['A base year needs review or has a falling piece.'])
    rows = {cell: Counter() for cell in owned}
    actual: dict[Cell, Counter[str]] = {cell: Counter(unclassified=0) for cell in owned}
    tries: Counter[str] = Counter()
    reasons: Counter[str] = Counter(dict.fromkeys(seeds.UNBUILT, 0))
    no_aim: list[int] = []
    for spec in chosen:
        if monotonic() >= deadline:
            measured.state, measured.detail = 'timeout', f'Budget expired before seed {spec.seed}.'
            return measured
        label = f'seed {spec.seed}'
        row = rows[key(spec)]
        row['attempted'] += 1
        counts['seeds'] += 1
        counts['small'] += int(spec.small)
        recipe = None
        try:
            trial = seeds.attempt(spec.seed)
            if trial.spec != spec:
                raise ValueError(f'Wrong generated input {trial.spec}.')
            tries.update(trial.tries)
            if trial.case is None:
                counts['unbuilt'] += 1
                reasons[trial.reason] += 1
                row['unbuilt'] += 1
                record(measured, unbuilt=spec.seed, reason=trial.reason)
                if trial.reason == 'no aim point':
                    counts['no_aim_point'] += 1
                    no_aim.append(spec.seed)
                if trial.reviews or trial.reason != 'no aim point' or not trial.tries['no aim point']:
                    failure(measured, label, [f'Unexpected unbuilt reason {trial.reason}', *trial.reviews])
                continue
            case = trial.case
            recipe = case.recipe
            if (trial.reason or trial.tries['built'] != 1 or recipe.seed != spec.seed or recipe.small != spec.small
                    or (case.state, recipe.target, recipe.yielding) != key(spec)):
                raise ValueError('A built recipe does not match its assigned input stratum.')
            counts['built'] += 1
            row['built'] += 1
            result, selected = checked(case)
            if result.case is not case or result.outcome not in OUTCOMES:
                raise ValueError('Missing or mismatched seeded check outcome.')
            measured.compared += 1
            counts['compared'] += 1
            counts[result.outcome.replace(' ', '_')] += 1
            row[result.outcome] += 1
            actual[key(spec)][reached(result, selected)] += 1
            counts['swept_cents'] += result.swept_cents
            counts['allowance'] += int(bool(result.allowance))
            if result.outcome == 'between dollars':
                measured.between_dollars[case.state] += 1
            problems = [*trial.reviews, *result.problems, *(f'{kind} {why}' for kind, why in result.known)]
            if result.outcome == 'review':
                problems.append('The walk requested review.')
            if problems:
                failure(measured, label, problems, recipe)
        except Exception as exc:
            failure(measured, label, [f'{type(exc).__name__}: {exc}'], recipe)

    counts.update(no_aim_tries=tries['no aim point'], yield_retries=tries[seeds.REFUSED_ONCE])
    measured.compared_by_field['funding walk'] = measured.compared
    for cell, row in rows.items():
        excluded = cell[0] in ('California dated', 'Kansas')
        if excluded:
            counts['vba_excluded_strata'] += 1
            counts['vba_excluded_built'] += row['built']
        record(measured, stratum=cell, attempted=row['attempted'], unbuilt=row['unbuilt'], built=row['built'],
               reached=dict(actual[cell]), outcomes={outcome: row[outcome] for outcome in OUTCOMES},
               excluded_from_reachable_vba=excluded)
        if (row['built'] < MINIMUM or row['built'] + row['unbuilt'] != row['attempted']
                or sum(actual[cell].values()) != row['built']):
            failure(measured, str(cell), [f'Incomplete stratum: {dict(row)}'])
    record(measured, tries=dict(tries), unbuilt_reasons=dict(reasons), no_aim_digest=digest(no_aim))
    if digest(no_aim) != NO_AIM[shard - 1]:
        failure(measured, 'no aim point', ['The ordered unbuilt source IDs differ from the pinned input scan.'])
    if monotonic() >= deadline:
        measured.state, measured.detail = 'timeout', 'Seeded Python shard exceeded its budget.'
    return measured

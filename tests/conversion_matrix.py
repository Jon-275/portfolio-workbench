"""Generate the full 13-plan K8 matrix, using unmodified conversion harness modules.

To retain raw captures run PYTHONPATH=tools:tests python -m conversion_matrix /external/evidence
optionally with --slots 2 --slot 0 and a second worker with --slots 2 --slot 1.
Recheck all results offline with --verify-only. The 52-plan I9f control remains separate.
"""
import argparse
from collections import Counter
from dataclasses import replace
from pathlib import Path
from tempfile import TemporaryDirectory
import time
from unittest import TestCase

import base_population
import conversion_capture
import engine_parity as parity
import engine_conversion_fixture as fixture
import engine_fixture as io
import engine_year_opening as opening
from risk_engine import conversion as cv, facts
from risk_engine.annual import AnnualModel
from risk_engine.money_cap import MONEY_CAP

LIMITS = (cv.DISPLAY_LIMIT, .49, 0.)


def population() -> dict[str, dict[str, int]]:
    """Select coverage by label, even with zero subsidy. Keep explicit ages separate from B5=0."""
    result = {}
    for name in base_population.cases():
        model = fixture.controls.household(name)
        first = max(model.opening_age + 1, model.retirement_age)
        _, rows = facts.saved_rows(model.plan_inputs)
        years = {'default': 0}
        audit = fixture.controls.audited_run(name)
        for age, row in enumerate(rows, model.opening_age + 1):
            if age < first:
                continue
            if any(row['Healthcare', col] == 'Marketplace' for col in 'DE'):
                years.setdefault('marketplace', age)
            projection = audit[age][1]['Projection']
            if projection['R'] or projection['S']:
                years.setdefault('mandatory', age)
        years['last'] = model.ages[-1]
        result[name] = years
    return result


def requests(base: cv.Opening) -> tuple[float, ...]:
    """Cross all display limits with the same six requests, including k=25 of the default grid."""
    bound = cv.upper_bound(base)
    return (0., cv.grid_requests(bound)[25], 12345.67, bound + 1., MONEY_CAP, base.cash.requested_conversion)


def export(folder: Path, limit: float, plans: dict[str, dict[str, int]]) -> fixture.Ledger:
    """Write one limit across all plans and collect every expected value and replay from Python."""
    tables = opening.opening_households()
    expected: fixture.Ledger = {}
    example = 0
    for pos, (name, years) in enumerate(plans.items(), 1):
        path = folder / str(pos)
        model = fixture.controls.household(name)
        plan = opening.run_household(name, tables[name])
        example = write_plan(path, limit, years, model, plan, example, expected)
    if example != 234:
        raise ValueError(f'Expected 234 cases, got {example}')
    return expected


def write_plan(path: Path, limit: float, years: dict[str, int], model: AnnualModel, plan: opening.Household,
               example: int, expected: fixture.Ledger) -> int:
    """Number every request consecutively across the selected plans."""
    opening.write_supplied(path, replace(plan, name='record'), (None,))
    data = [float(len(years) * 6)]
    for age in years.values():
        base = cv.opening_of(model, age=age)
        for index, request in enumerate(requests(base)):
            example += 1
            values, held = fixture.expected(example, model, (age, request, limit), reverse=True, selected=base)
            io.write_values(path / f'opening{example}.txt', held)
            expected.update(values)
            # A refused sentinel makes any missed copy of the actual VBA request observable.
            active = index == 5
            for value in (age, -1. if active else request, limit):
                data.extend(fixture.typed(value))
            data.extend((float(active), 1.))
    io.write_values(path / 'requests.txt', data)
    return example


def positive(test: TestCase, folder: Path, profile: Path | None) -> fixture.Ledger:
    """Use a nonzero active request through the real Texas slot, outside the 702 recorded cases."""
    name = 'texas-example'
    original = fixture.controls.household(name).plan_inputs
    inputs = io.changed_plan(original, 'positive-active', {14: 0., 47: 10000.})
    model = AnnualModel.from_facts(inputs, facts.plan_facts(inputs))
    plan = opening.run_household(name, inputs)
    years = {'default': 0, 'mandatory': 75, 'last': 95}
    expected: fixture.Ledger = {}
    test.assertEqual(write_plan(folder / '1', 0., years, model, plan, 0, expected), 18)
    active = expected if profile is None else fixture.execute(test, profile, folder, expected, 'matrix-slice', 1)
    for n in (6, 12, 18):
        test.assertEqual(active[n, 1, fixture.REQUEST, 1], 10000.)
        test.assertEqual(fixture.classify(active, n), 'matched' if n == 6 else 'allowance differs')
    test.assertEqual(active[6, 0, 53, 2], 10000.)
    test.assertEqual(active[6, 0, 53, 3], 1.)
    return active


# Per limit: complete values, openings, solve counters, reverse chained and reverse isolated.
GROUP_COUNTS = {
    250000.: (260150, 73554, 60840, 230972, 230972),
    .49: (19484, 73554, 3510, 13178, 13178),
    0.: (14570, 73554, 2340, 8732, 8732),
}
STATUS_COUNTS = {250000.: {1: 12058, 3: 110}, .49: {1: 622, 3: 80}, 0.: {1: 388, 3: 80}}


def verify_population(test: TestCase, expected: fixture.Ledger, limit: float) -> None:
    """Freeze coverage independently from the equality between the two implementations."""
    test.assertEqual(Counter(g for _, g, _, _ in expected), dict(enumerate(GROUP_COUNTS[limit])))
    test.assertEqual(Counter(v for (_, g, r, j), v in expected.items() if g == 0 and r <= 53 and j == 3),
                     STATUS_COUNTS[limit])
    test.assertEqual(Counter(expected[n, 0, 53, 3] for n in range(1, 235)), {1: 154, 3: 80})


def owners(slot: int, slots: int) -> list[int]:
    """Each worker takes whole households, including both reverse passes for each request."""
    if not 0 <= slot < slots <= 13:
        raise ValueError('Use 1 to 13 slots and a zero-based worker index.')
    return list(range(slot + 1, 14, slots))


def spans(plans: dict[str, dict[str, int]]) -> list[tuple[str, range]]:
    """Pin the age selectors and the global request numbers shared with the original matrix."""
    names = ['texas-example', *(f'{s}-{p}' for s in ('ca', 'fl', 'tx', 'ks', 'or', 'mo') for p in ('single', 'joint'))]
    if list(plans) != names:
        raise AssertionError('Matrix household order changed.')
    ranges = []
    start = 1
    for name, years in plans.items():
        choose = {'default': 0, 'mandatory': 75, 'last': 95}
        if name.startswith('ks-'):
            choose = {'default': 0, 'last': 68}
        if name.startswith('or-'):
            choose = {'default': 0, 'marketplace': 63, 'mandatory': 75, 'last': 98}
        if list(years.items()) != list(choose.items()):
            raise AssertionError(f'{name}: changed matrix ages or order.')
        stop = start + 6 * len(choose)
        ranges.append((name, range(start, stop)))
        start = stop
    return ranges


def run_limit(test: TestCase, profile: Path | None, folder: Path, limit: float, plans: dict[str, dict[str, int]], *,
              timeout: float | None = None, deadline: float | None = None,
              slot: int = 0, slots: int = 1) -> tuple[fixture.Ledger, dict[str, str]]:
    """Keep a single budget for nightly callers. A partial worker never reports aggregate success."""
    if timeout is not None:
        if not fixture.valid_time(timeout):
            raise ValueError('Invalid matrix budget.')
        now = time.monotonic()
        if deadline is not None:
            fixture.remaining_time(deadline, now)
        deadline = now + timeout if deadline is None else min(deadline, now + timeout)
    if deadline is not None:
        fixture.remaining_time(deadline, time.monotonic())
    ranges = spans(plans)
    positions = owners(slot, slots)
    tree = fixture.quote.tools_tree()
    test.assertRegex(tree, r'^[a-f0-9]{40}$')
    actual: fixture.Ledger = {}
    results = {}
    with TemporaryDirectory(prefix='matrix-inputs-') as tmp:
        if deadline is not None:
            fixture.remaining_time(deadline, time.monotonic())
        expected = export(Path(tmp), limit, plans)
        verify_population(test, expected, limit)
        for ordinal in positions:
            name, span = ranges[ordinal - 1]
            want = {key: v for key, v in expected.items() if key[0] in span}
            test.assertEqual({key[0] for key in want}, set(span))
            values = conversion_capture.capture(test, profile, folder / name, Path(tmp) / str(ordinal),
                                                want, limit, tree, deadline)
            test.assertEqual(want.keys(), values.keys())
            test.assertTrue(actual.keys().isdisjoint(values))
            for selector, n in zip(plans[name], span[5::6], strict=True):
                label = f'{name}/{selector}'
                results[label] = fixture.classify(values, n)
                comparable = selector == 'default' and name not in fixture.APART
                test.assertEqual(results[label], 'matched' if comparable else 'allowance differs', label)
            actual.update(values)
    fixture.quote.check_tree({'tools_tree': tree})
    reasons = Counter(results.values())
    if slots == 1:
        test.assertEqual(set(p.name for p in folder.iterdir()), set(plans))
        test.assertEqual(expected.keys(), actual.keys())
        verify_population(test, actual, limit)
        test.assertEqual(reasons, {'matched': 9, 'allowance differs': 30})
        print(f'Limit {limit}, 234 comparisons, {len(actual)} values: {dict(reasons)}', flush=True)
    else:
        print(f'Partial worker {slot}/{slots}, limit {limit}, households {positions}.', flush=True)
    return actual, results


def run(test: TestCase, profile: Path | None, folder: Path, *, slot: int = 0, slots: int = 1,
        limits: tuple[float, ...] = LIMITS) -> None:
    """Compare all three display limits, or an explicitly selected part of the matrix."""
    plans = population()
    cells = 0
    for limit in limits:
        values, _ = run_limit(test, profile, folder / f'matrix-{LIMITS.index(limit)}', limit, plans,
                              slot=slot, slots=slots)
        cells += len(values)
        del values
    if slots == 1 and limits == LIMITS:
        test.assertEqual(cells, 1_084_512)
        print(f'Entire matrix: 702 comparisons, {cells} values.', flush=True)


def main() -> None:
    """Independent workers share durable receipts but never a host profile."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('folder', type=Path)
    parser.add_argument('--verify-only', action='store_true')
    parser.add_argument('--slot', type=int, default=0)
    parser.add_argument('--slots', type=int, default=1)
    parser.add_argument('--limit', type=float, choices=LIMITS)
    args = parser.parse_args()
    owners(args.slot, args.slots)
    folder = args.folder.resolve()
    if args.verify_only and args.slots != 1:
        parser.error('Verify the entire partition without worker flags.')
    if io.in_repository(folder):
        parser.error('Choose an external receipt directory.')
    limits = LIMITS if args.limit is None else (args.limit,)
    manifest = {'tools_tree': fixture.quote.tools_tree()}
    test = TestCase()
    test.assertRegex(manifest['tools_tree'], r'^[a-f0-9]{40}$')
    with TemporaryDirectory(prefix='conversion-worker-') as temp:
        profile = None
        if not args.verify_only:
            profile = Path(temp).resolve() / 'profile'
            status, message = parity.settle(fixture.create_profile(profile), required=True)
            test.assertEqual(status, 'run', message)
            parity.install_profile(profile, parity.loader_sources())
        fixture.quote.check_tree(manifest)
        run(test, profile, folder, slot=args.slot, slots=args.slots, limits=limits)
        fixture.quote.check_tree(manifest)


if __name__ == '__main__':
    main()

"""Generate the full 13-plan K8 matrix, using unmodified conversion harness modules.

Run PYTHONPATH=tools:tests ENGINE_PARITY_REQUIRE_CALC=1 python -m unittest
test_conversion_matrix.LiveMatrix test_engine_conversion_parity.ConversionInCalc.test_comparisons
for the three matrix shards plus the original 52-household I9f control.
"""
from collections import Counter
from dataclasses import replace
from pathlib import Path
from unittest import TestCase

import base_population
import engine_conversion_fixture as fixture
import engine_fixture as io
import engine_year_opening as opening
from risk_engine import conversion as cv, facts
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
    if example != 234:
        raise ValueError(f'Expected 234 cases, got {example}')
    return expected


# Per limit: complete values, openings, solve counters, reverse chained and reverse isolated.
GROUP_COUNTS = {
    250000.: (260150, 72618, 60840, 230972, 230972),
    .49: (19484, 72618, 3510, 13178, 13178),
    0.: (14570, 72618, 2340, 8732, 8732),
}
STATUS_COUNTS = {250000.: {1: 12058, 3: 110}, .49: {1: 622, 3: 80}, 0.: {1: 388, 3: 80}}


def verify_population(test: TestCase, expected: fixture.Ledger, limit: float) -> None:
    """Freeze coverage independently from the equality between the two implementations."""
    test.assertEqual(Counter(g for _, g, _, _ in expected), dict(enumerate(GROUP_COUNTS[limit])))
    test.assertEqual(Counter(v for (_, g, r, j), v in expected.items() if g == 0 and r <= 53 and j == 3),
                     STATUS_COUNTS[limit])
    test.assertEqual(Counter(expected[n, 0, 53, 3] for n in range(1, 235)), {1: 154, 3: 80})


def run_limit(test: TestCase, profile: Path, folder: Path, limit: float, plans: dict[str, dict[str, int]], *,
              timeout: float = 950.) -> tuple[fixture.Ledger, dict[str, str]]:
    """One complete display limit, with each active request identified by household and selector."""
    test.assertEqual(len(plans), 13)
    expected = export(folder, limit, plans)
    verify_population(test, expected, limit)
    actual = fixture.execute(test, profile, folder, expected, 'matrix', len(plans), limit=timeout)
    selected = [f'{name}/{selector}' for name, years in plans.items() for selector in years]
    results = {label: fixture.classify(actual, 6 * i) for i, label in enumerate(selected, 1)}
    reasons = Counter(results.values())
    test.assertEqual(reasons, {'matched': 9, 'allowance differs': 30})
    test.assertEqual({label for label, result in results.items() if result == 'matched'},
                     {f'{name}/default' for name in plans if name not in fixture.APART})
    print(f'Limit {limit}, 234 comparisons: {dict(reasons)}')
    return actual, results


def run(test: TestCase, profile: Path, folder: Path) -> None:
    """Compare every shard, then report I9f categories on the VBA-selected active requests."""
    plans = population()
    for index, limit in enumerate(LIMITS):
        run_limit(test, profile, folder / f'matrix-{index}', limit, plans)

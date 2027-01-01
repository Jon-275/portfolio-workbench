"""Run the parity suites one shard at a time, write a receipt for each, and say whether the run is green.

A suite compares the VBA engine in headless LibreOffice with Python on the same host in the
same process run (parity rule 1). The same command runs on the Mac, in a Linux container
and in the nightly workflow: ``--all --out FOLDER`` (every built shard, one at a time),
``--shard SUITE/I/N --out FOLDER``, ``--verify FOLDER`` and ``--list-shards`` (the job matrix).

States of one shard (``receipt['state']``):

- ``pass``          it finished within its limit and nothing below holds;
- ``differ``        a value, refusal, near-zero year, pinned count or pinned known failure differs;
- ``read-changed``  an input changed when read through the sheet, other than the pinned, named ones;
- ``error``         the macro failed or never started (a compile error), or Python raised;
- ``timeout``       no done-file by the limit; the process group was killed;
- ``missing-host``  there is no ``soffice``. ``NIGHTLY_REQUIRE=1`` makes the command fail; without
                    it the command names the skip, and the run still cannot be green;
- ``absent``        no receipt arrived. Only ``verify`` sees this state.

States of a run: ``green`` (N1), ``red`` (a shard is in any state between ``differ`` and
``missing-host`` above), ``incomplete`` (nothing is red, but a shard is absent, a suite is not
the registry's, or a receipt names another commit, tree, registry or schema version, or a tree
with uncommitted changes, or the branch asked for by name does not exist) and ``no-target``
(no integration branch exists and none was asked for).

Identities, per suite: ``compared + missing`` is the pinned count; ``extra = repeated = 0``;
``differing`` is the sum over fields and also the sum over impact classes; ``compared`` is the
sum over fields; the refusals are the same in both engines; the near-zero years are the same
set of keys in both engines; the inputs changed on read are exactly the pinned ones.

Invariants, each with a test in ``tests/test_nightly_parity_workflow.py``:

N1  Green is earned: every built shard passes, the suites are the registry's, every count and
    pinned list equals its pin, and every receipt names the target's commit, tree, registry
    digest and schema version. Nothing else is green.
N2  No silent skip: a timeout, a missing ``soffice``, a crash or an absent shard is never green.
    There is no retry.
N3  Expected and actual values are made in the same shard. No expected file is committed or
    passed between jobs: a suite's function takes no path.
N6  ``--all`` runs the same shards as ``--shard`` and writes the same receipts.
N7  Every count is printed, and differences are sorted by what a household would see: the
    differences a receipt lists are the highest impact classes first. A measure a suite does
    not fill is printed as not measured, never as zero.
N10 The target is the highest ``integration/<version>`` branch, and its runner must have this
    schema version.
N11 An engine suite feeds VBA through the exact transport; a suite that reads through the sheet
    reports what changed on read.

A suite that is not built has no function: it is listed with its unit, counted, and never a pass.
A suite splits into shards by every n-th item; a pin belongs to the shard count it was made with.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import math
import os
import platform
import re
import subprocess
import sys
import time
from collections import Counter
from collections.abc import Callable, Iterator, Mapping, Sequence
from contextlib import contextmanager
from dataclasses import asdict, dataclass, field
from decimal import ROUND_HALF_UP, Decimal, localcontext
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any, TypeVar

import nightly_base_plan
import nightly_product_states
import nightly_reports
import nightly_seeded_python

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT / 'tools') not in sys.path:
    sys.path.insert(0, str(ROOT / 'tools'))

SCHEMA_VERSION = 1
REQUIRE = 'NIGHTLY_REQUIRE'
HOST_RED = ('error', 'timeout', 'missing-host')
RED = ('differ', 'read-changed', *HOST_RED)
IMPACTS = ('status or request', 'shortfall age or failing trial', 'not a dollar amount: feeds later figures',
           'a displayed dollar', 'a displayed cent', 'less than a cent')
# The money units and the size of one dollar in each; any other unit, or none, is not a dollar amount.
MONEY: dict[str, int] = {'usd_nominal': 1, 'usd_cents': 100}
# Fields outside the facts contract, with their unit. The stub kernel echoes doubles: read as dollars, by face value.
UNITS: dict[str, str] = {'Stub!echo': 'usd_nominal'}
IMPACT_RULE = ('money fields by the displayed dollar and cent; a rate, index, divisor, share, age, year, count, flag, '
               'code or a field of unknown unit as not a dollar amount, because it feeds every later figure')
# What a suite may measure beside its values. A suite names the ones it fills; the others print as not measured.
MEASURES = ('near-zero years', 'refusals', 'years between two dollars')
NOT_MEASURED = 'not measured by this suite'
LIBREOFFICE_ONLY = 'LibreOffice only. Excel for Mac receipts are separate (see What LibreOffice cannot show).'
NO_TARGET = 'no integration branch, 0 suites run'
FIRST = 20
SETUP_MINUTES = 15     # checkout, Python packages and LibreOffice, added to a shard's limit for its job
NEAR_LIMIT = 0.8
CODEC_DOUBLES = 100_000
RUNNER = 'tests/nightly_parity.py'
Receipt = dict[str, Any]
Item = TypeVar('Item')


@dataclass
class Measured:
    """What one shard counted. ``state`` is how the host run ended: ``pass`` or one of ``HOST_RED``."""

    state: str = 'pass'
    detail: str = ''
    counts: dict[str, int] = field(default_factory=dict)
    compared: int = 0
    differing: int = 0
    missing: int = 0
    extra: int = 0
    repeated: int = 0
    by_field: dict[str, int] = field(default_factory=dict)
    compared_by_field: dict[str, int] = field(default_factory=dict)
    by_impact: dict[str, int] = field(default_factory=dict)
    first: list[dict[str, str]] = field(default_factory=list)
    named: list[str] = field(default_factory=list)
    near_zero_vba: list[str] = field(default_factory=list)
    near_zero_python: list[str] = field(default_factory=list)
    refused_vba: dict[str, int] = field(default_factory=dict)
    refused_python: dict[str, int] = field(default_factory=dict)
    changed_on_read: list[str] = field(default_factory=list)
    failures: list[str] = field(default_factory=list)
    between_dollars: dict[str, int] = field(default_factory=dict)
    not_gated_fields: list[str] = field(default_factory=list)

    def differ(self, path: str, year: int, name: str, expected: str, actual: str, impact: str | None = None) -> None:
        """Count one difference by field and by impact class, and keep the first ``FIRST`` by class, then order."""
        impact = impact or impact_class(name, expected, actual)
        self.differing += 1
        self.by_field[name] = self.by_field.get(name, 0) + 1
        self.by_impact[impact] = self.by_impact.get(impact, 0) + 1
        self.first.append({'path': path, 'year': str(year), 'field': name, 'impact': impact,
                           'expected': expected, 'actual': actual})
        if len(self.first) > FIRST:
            self.first = by_rank(self.first)[:FIRST]


@dataclass(frozen=True)
class Suite:
    """One parity suite. ``run(shard, of, limit)`` is absent until the suite's unit builds it."""

    id: str
    unit: str
    what: str
    input_route: str     # transport, sheet or python
    run: Callable[[int, int, float], Measured] | None = None
    shards: int = 1
    pins: Mapping[str, int] = field(default_factory=dict)
    known_failures: tuple[str, ...] = ()
    read_changes: tuple[str, ...] = ()
    limit_s: float = 5400.0
    needs_calc: bool = True
    measures: frozenset[str] = frozenset()    # which of MEASURES the suite fills

    @property
    def built(self) -> bool:
        """True when the suite has a function to run."""
        return self.run is not None


@dataclass
class Run:
    """The verdict on a set of receipts: the run's state, why, and each built suite's state and reasons."""

    state: str
    reasons: list[str]
    suites: dict[str, tuple[str, list[str]]]


def required() -> bool:
    """True when the environment says a shard that could not run is a failure."""
    return os.environ.get(REQUIRE) == '1'


def block(items: Sequence[Item], shard: int, of: int) -> list[Item]:
    """The items of one shard: every ``of``-th item, starting at the ``shard``-th."""
    return list(items[shard - 1::of])


def shown(value: float, digits: int) -> str:
    """A number as displayed with ``digits`` decimals, halves away from zero; a zero has no sign."""
    if not math.isfinite(value):
        return repr(value)
    with localcontext() as context:
        context.prec, context.rounding = 400, ROUND_HALF_UP
        return str(Decimal(repr(value)).quantize(Decimal(1).scaleb(-digits)) + 0)


def field_unit(name: str) -> str:
    """The unit of a field: the facts contract's unit for a facts field, ``UNITS`` for others, else ``unknown``."""
    from risk_engine import fact_fields

    if name in UNITS:
        return UNITS[name]
    lists = {group: f'{fact_fields.LISTS[group]}!' for group in fact_fields.SPECS}
    for group, specs in fact_fields.SPECS.items():
        for spec_name, _, unit, parts, optional, _ in specs:
            stem = lists[group] + spec_name
            if name == stem and not parts:
                return unit
            if parts and name in {f'{stem}_{part}' for part in parts}:
                return unit
            if parts and optional and name == f'{stem}_present':
                return 'flag'
    return 'unknown'


def impact_class(name: str, expected: str, actual: str) -> str:
    """What a household would see of one difference, given both values as ``float.hex()``.

    A field named for a status or a request is the first class and one named for the shortfall
    age or the failing trials the second. A field that is not money (a rate, an index, a
    divisor, a share, an age, a year, a count, a flag, a code, or a field of unknown unit) is
    the third: it feeds every later figure, whatever its size. Only a money field is classed by
    the number: it shows another dollar, another cent, or neither.
    """
    lowered = name.lower()
    if 'status' in lowered or 'request' in lowered:
        return IMPACTS[0]
    if 'shortfall_age' in lowered or 'failing' in lowered:
        return IMPACTS[1]
    dollar = MONEY.get(field_unit(name))
    if dollar is None:
        return IMPACTS[2]
    want, got = float.fromhex(expected) / dollar, float.fromhex(actual) / dollar
    if shown(want, 0) != shown(got, 0):
        return IMPACTS[3]
    return IMPACTS[4] if shown(want, 2) != shown(got, 2) else IMPACTS[5]


def by_rank(differences: Sequence[Mapping[str, str]]) -> list[Mapping[str, str]]:
    """Differences sorted by impact class, the highest first, and in the order found within a class."""
    return sorted(differences, key=lambda one: IMPACTS.index(one['impact']))


def from_outcome(outcome: Any) -> Measured:
    """A host run that did not finish, as a shard state: failed is ``error``, missing is ``missing-host``."""
    state = {'failed': 'error', 'missing': 'missing-host'}.get(outcome.status, outcome.status)
    return Measured(state=state, detail=f'{outcome.status}: {outcome.detail}')


@contextmanager
def every_difference(parity: Any) -> Iterator[None]:
    """Let a comparison keep every difference, not the first twenty, so each can be classed by impact."""
    kept = parity.FIRST_DIFFERENCES
    parity.FIRST_DIFFERENCES = sys.maxsize
    try:
        yield
    finally:
        parity.FIRST_DIFFERENCES = kept


def from_reports(reports: Mapping[str, Any]) -> Measured:
    """Add up ``ParityReport`` objects made under ``every_difference``, one a named part of the suite."""
    found = Measured()
    for part, report in reports.items():
        found.compared += report.compared
        found.missing += report.missing
        found.extra += report.extra
        found.repeated += report.repeated
        for name, count in report.compared_by_field.items():
            found.compared_by_field[name] = found.compared_by_field.get(name, 0) + count
        for one in report.first:
            found.differ(f'{part} path {one.trial}', one.year, one.field, one.expected, one.actual)
        found.named += [f'{part} {label}: {key}' for label, keys in (('missing', report.first_missing),
                                                                     ('extra', report.first_extra)) for key in keys]
        found.not_gated_fields = sorted({*found.not_gated_fields, *report.not_gated_fields})
    found.named = found.named[:FIRST]
    found.counts['compared'] = found.compared
    return found


def codec(shard: int, of: int, limit: float, *, count: int = CODEC_DOUBLES, extra: Mapping[str, str] | None = None,
          entry: str | None = None) -> Measured:
    """Send doubles through the VBA reader and writer and the stub kernel, and compare every value with Python.

    ``extra`` and ``entry`` install and start another stub: the planted-change test uses them.
    """
    import engine_parity as parity

    with TemporaryDirectory(prefix='nightly-codec-') as scratch:
        profile, folder = Path(scratch).resolve() / 'profile', Path(scratch).resolve() / 'fixture'
        created = parity.create_profile(profile)
        if created.status != 'done':
            return from_outcome(created)
        parity.install_profile(profile, {**parity.harness_sources(), **(extra or {})})
        values = block(parity.sample_values(count), shard, of)
        echoed, changed = parity.run_codec(profile, folder, values, limit=limit)
        if echoed.status != 'done':
            return from_outcome(echoed)
        with every_difference(parity):
            outcome, report = parity.run_transform(profile, folder, values, entry=entry or parity.ENTRY, limit=limit)
        if report is None:
            return from_outcome(outcome)
        found = from_reports({'stub': report})
        found.counts.update(doubles=len(values), doubles_changed=changed)
        return found


def facts(shard: int, of: int, limit: float) -> Measured:
    """Export the facts fixture, run the VBA facts on every household, and compare every value with Python."""
    import warnings

    import engine_fixture as fixture
    import engine_parity as parity

    with TemporaryDirectory(prefix='nightly-facts-') as scratch:
        profile, folder = Path(scratch).resolve() / 'profile', Path(scratch).resolve() / 'fixture'
        with warnings.catch_warnings():
            warnings.simplefilter('ignore', UserWarning)   # openpyxl names a print area it does not read
            households = dict(block(list(fixture.fixture_households().items()), shard, of))
            fixture.export_facts(folder, households)
        created = parity.create_profile(profile)
        if created.status != 'done':
            return from_outcome(created)
        parity.install_profile(profile, parity.loader_sources())
        with every_difference(parity):
            outcome, report = parity.run_facts(profile, folder, total=0, limit=limit)
        if report is None:
            return from_outcome(outcome)
        found = from_reports(report.households)
        found.extra += len(report.unlisted)
        found.named = [*(f'{name}: not a listed household' for name in report.unlisted), *found.named][:FIRST]
        found.counts['households'] = len(report.households) - len(report.absent)
        # Each refusal case VBA answers otherwise than Python is a failure no pin allows.
        found.counts['refusal_cases'] = report.refusal_cases
        found.failures += [f'refusal {text}' for text in report.refusals]
        return found


def words(shard: int, of: int, limit: float) -> Measured:
    """Draw every word of the committed reference in VBA (unit K-7a): all 1,000 trials of seed 2026 (750,000 words,
    against the record's SHA-256) and the four recorded trials of each other seed, word for word."""
    import engine_market_export as export
    import engine_parity as parity

    recorded, digests, years = export.golden_words()
    trials = sorted({(seed, trial) for seed, trial in recorded}
                    | {(seed, trial) for seed in digests for trial in range(1, 1001)})
    trials = block(trials, shard, of)
    with TemporaryDirectory(prefix='nightly-words-') as scratch:
        profile, folder = Path(scratch).resolve() / 'profile', Path(scratch).resolve() / 'fixture'
        created = parity.create_profile(profile)
        if created.status != 'done':
            return from_outcome(created)
        parity.install_profile(profile, parity.loader_sources())
        export.write_word_trials(folder, [(seed, trial, years) for seed, trial in trials])
        outcome = parity.run_macro(profile, 'Standard.ParityMarket.ParityMarket_Run',
                                   {parity.FOLDER_VARIABLE: str(folder)}, done=folder / 'done.txt', limit=limit,
                                   started=folder / 'started.txt')
        if outcome.status != 'done':
            return from_outcome(outcome)
        found = export.read_words(folder / 'words.txt')
    measured = Measured()
    for seed, trial in trials:
        text = found.get((seed, trial))
        if text is None:
            measured.missing += 1
            measured.named.append(f'seed {seed} trial {trial}: no words')
        elif (seed, trial) in recorded:
            measured.compared += 1
            if text != recorded[(seed, trial)]:
                measured.differ(f'seed {seed} trial {trial}', 0, 'Words!word', recorded[(seed, trial)][:16],
                                text[:16], IMPACTS[2])
    for seed, wanted in digests.items():
        if all((seed, trial) in found for trial in range(1, 1001)):
            measured.compared += 1
            got = export.words_digest(found, seed)
            if got != wanted:
                measured.differ(f'seed {seed} trials 1 to 1,000', 0, 'Words!word', wanted[:16], got[:16], IMPACTS[2])
    measured.extra = len(set(found) - set(trials))
    measured.counts.update(trials=len(trials), words=sum(len(text) // 8 for text in found.values()))
    measured.counts['compared'] = measured.compared
    measured.compared_by_field = {'Words!word': measured.compared}
    return measured


def run_states(shard: int, of: int, limit: float) -> Measured:
    """Run the engine's run-state cases on the fixture workbook, and read the sample numbers through the sheet.

    A case that fails counts one difference for each failure its check names, in the first
    impact class: the cases are about the status a run leaves. The first shard also sends the
    sample numbers through the sheet reader and names each one that came back changed.
    """
    import engine_parity as parity
    import engine_state_calc as calc
    from engine_fixture import bits, read_blocks, read_values
    from engine_fixture_workbook import ENTRY_SHEET, SAMPLE_ROW, SAMPLE_ROWS, VARIANTS, build_fixture
    from engine_state_cases import CASES, judge

    found = Measured()
    with TemporaryDirectory(prefix='nightly-states-') as scratch:
        base = Path(scratch).resolve()
        variants = {variant: build_fixture(base / f'build-{variant or "standard"}', variant=variant)
                    for variant in VARIANTS}
        created = parity.create_profile(base / 'profile')
        if created.status != 'done':
            return from_outcome(created)
        calc.install(base / 'profile')
        cases = block(CASES, shard, of)
        for case in cases:
            done, evidence = calc.run_case(base / 'profile', variants[case.variant], base / case.id, case)
            if evidence is None:
                return from_outcome(done.outcome)
            result = judge(case, evidence)
            found.compared += result.cells_compared
            found.compared_by_field[case.id] = result.cells_compared
            for failure in result.failures or (('cells differ',) if result.result != 'passed' else ()):
                found.differ(case.id, 0, case.id, 'passed', failure, IMPACTS[0])
        found.counts.update(cases=len(cases), compared=found.compared)
        if shard == 1:
            from test_engine_state_calc import write_reader_samples

            samples = base / 'samples.xlsm'
            reader = base / 'reader'
            values = write_reader_samples(variants[''], samples)
            done = calc.run_commands(base / 'profile', samples, reader,
                                     [f'cells {ENTRY_SHEET} 5 {SAMPLE_ROW} {SAMPLE_ROW + SAMPLE_ROWS - 1} cells.txt',
                                      'inputs inputs.txt'])
            if done.outcome.status != 'done':
                return from_outcome(done.outcome)
            if list(map(bits, read_values(reader / 'cells.txt'))) != list(map(bits, values)):
                raise ValueError('Calc changed a stored sample before the Value2 measurement.')
            rows = read_blocks(reader / 'inputs.txt')['Samples']
            back = []
            for row in rows:
                if len(row) != 1 or not isinstance(row[0], float):
                    raise ValueError('Expected a single numeric sample in each row.')
                back.append(row[0])
            found.changed_on_read = [f'{sent.hex()} -> {got.hex()}' for sent, got in zip(values, back, strict=True)
                                     if bits(sent) != bits(got)]
            found.counts['read'] = len(back)
    return found


MARKET_CASES = ('ca-single', 'ca-joint', 'fl-single', 'fl-joint', 'tx-single', 'tx-joint', 'ks-single', 'ks-joint',
                'or-single', 'or-joint', 'mo-single', 'mo-joint', 'texas-example')


def market_full_batch(shard: int, of: int, limit: float) -> Measured:
    """Run one recorded plan with five pairs and its original seed and inflation settings."""
    from dataclasses import replace

    import engine_parity as parity
    import engine_year_opening as opening
    import market_full
    import python_baseline as baseline
    import python_baseline_model
    import saved_ledger

    if of != len(MARKET_CASES) or not 1 <= shard <= of:
        raise ValueError('Each market shard requires exactly one recorded household.')
    name = MARKET_CASES[shard - 1]
    inputs = python_baseline_model.entered(saved_ledger.entries(baseline.read(name)))
    plan = replace(inputs, risk=replace(inputs.risk, pairs=5))
    with TemporaryDirectory(prefix='nightly-market-') as scratch:
        profile, folder = Path(scratch).resolve() / 'profile', Path(scratch).resolve() / 'fixture'
        created = parity.create_profile(profile)
        if created.status != 'done':
            return from_outcome(created)
        parity.install_profile(profile, market_full.sources())
        market_full.write_request(folder, opening.run_household(name, plan), mode='normal')
        request = (folder / 'manifest.txt').read_bytes()
        if b'count_strategy 0' not in request.splitlines():
            raise ValueError(f'{name}: expected the normal market strategy.')
        outcome = parity.run_macro(profile, 'Standard.ParityMarket.ParityMarket_Run',
                                   {parity.FOLDER_VARIABLE: str(folder)}, done=folder / 'done.txt', limit=limit,
                                   started=folder / 'started.txt')
        if outcome.status != 'done':
            return from_outcome(outcome)
        if request != (folder / 'manifest.txt').read_bytes():
            raise ValueError(f'{name}: changed batch request.')
        count = market_full.read_answer(folder, plan)
        if count != 595_823:
            raise ValueError(f'{name}: verified {count} market cells, expected 595820 plus 3 rank IDs.')
        return Measured(compared=count, counts={'compared': count, 'rank_ids': 3, 'pairs': 5, 'paths': 43, name: 1},
                        compared_by_field={'market cells': count - 3, 'rank IDs': 3})


def market_pairs(shard: int, of: int, limit: float) -> Measured:
    """One fresh Texas execution block, including any ranked fixed paths that fall in this block."""
    import market_thousand as runs

    if of != runs.BLOCKS or not 1 <= shard <= of:
        raise ValueError('Expected a Texas Example market block from 1 to 20.')
    with TemporaryDirectory(prefix='nightly-pairs-') as tmp:
        try:
            counts, elapsed = runs.capture(Path(tmp).resolve() / 'capture', runs.texas(), shard, limit, replay=False)
        except runs.HostStopped as stopped:
            return from_outcome(stopped.outcome)
    if counts != runs.block_counts(shard) or not 0 < elapsed <= limit:
        raise ValueError(f'Market block {shard} has incomplete counts or invalid timing.')
    compared = counts['trial'] + counts['audit']
    return Measured(compared=compared, counts=dict(counts, compared=compared),
                    compared_by_field={'trial': counts['trial'], 'audit': counts['audit']})


CONVERSION_VALUES = {'recorded': 197_941, 'matrix-250000': 856_722, 'matrix-0.49': 123_138,
                     'matrix-0': 108_162, 'decimal': 855, 'challenge': 963}

# The first shard owns one uninterrupted 52-household run. Each middle shard
# owns all 13 plans for one display. The last owns both probes, in order.
CONVERSION_GROUPS = (('recorded',), ('matrix-250000',), ('matrix-0.49',), ('matrix-0',), ('decimal', 'challenge'))
# Ordered (household[/selector], I9f verdict) pairs from the recorded openings.
# A permutation can leave the aggregate 75 matches / 94 allowance differences intact.
RECORDED_ACTIVE = 'eeaba09539250a65f64b6ece664b281f10449cf9e9c9ad0669b542b28952633d'
MATRIX_ACTIVE = '34048f11ce7a09fc49dfca59530c0ec3c9ed623995471d28e96283d0729b3e90'


QUOTE_PINS = dict(compared=4_131_323, cases=4405, households=55, requests=163419, values=3348079,
                  refused=14163, places=489919, replayed=13926, again_values=287174, purity=4405,
                  self_check_flags=0, cap_cases=9, cap_refused=5, percents=748, digits=989)


def quote_population(shard: int, of: int, limit: float) -> Measured:
    """Load workbook dependencies only on the quote workers, never during shard discovery."""
    import nightly_quote
    if QUOTE_PINS != nightly_quote.PINS:
        raise ValueError('Nightly quote adapter and registry disagree on coverage.')
    return nightly_quote.run(shard, of, limit)


LEDGER_PINS = {'plans': 71, 'years': 3070, 'compared': 1_424_779, 'Year_Policy': 538_818,
               'Projection': 357_602, 'Cash_Flow': 119_429, 'Funding_Detail': 132_010,
               'Roth_Access': 131_922, 'Healthcare': 104_165, 'Checks': 40_833,
               'negative_zeros': 61, 'subnormals': 129, 'mandatory': 740, 'retry': 1,
               'funded': 2387, 'unfunded': 683, 'controls': 7,
               'facts': 71, 'taxed': 21, 'matrix': 13, 'older': 3, 'audit': 22}
LEDGER_CONTROLS = ('test_audit_path_inputs', 'test_review_prefix_and_restart', 'test_one_cent_spending_steps',
                   'test_closed_window_table', 'test_injected_report_reasons', 'test_raw_expenses',
                   'test_review_and_state_refusal_precedence')


def check_ledger_controls(result: Any) -> None:
    """Reject skips, expected failures and partial runs, even when unittest reports success."""
    if (result.testsRun != len(LEDGER_CONTROLS) or not result.wasSuccessful()
            or result.skipped or result.expectedFailures):
        raise ValueError(f'Ledger controls ran {result.testsRun} of {len(LEDGER_CONTROLS)}. '
                         f'{result.failures} {result.errors} {result.skipped} '
                         f'{result.expectedFailures} {result.unexpectedSuccesses}')


def ledger_controls(deadline: float) -> dict[str, int]:
    """Reuse the real opening, path, forcing and precedence witnesses, without changing their inputs."""
    from unittest import TestResult, TestSuite
    from unittest.mock import patch
    import engine_parity as parity
    from test_engine_ledger_parity import LedgerParity

    original = parity.run_macro

    def bounded(*args: Any, **kwargs: Any) -> Any:
        """Pass the lesser of the control's own host limit and the remaining suite budget."""
        remaining = deadline - time.monotonic()
        if remaining <= 0:
            raise TimeoutError('The ledger control budget was exhausted.')
        kwargs['limit'] = min(remaining, kwargs['limit'])
        return original(*args, **kwargs)

    suite = TestSuite(LedgerParity(name) for name in LEDGER_CONTROLS)
    with patch.object(parity, 'run_macro', bounded):
        result = suite.run(TestResult())
    check_ledger_controls(result)
    return {'controls': result.testsRun}


def ledger(shard: int, of: int, limit: float) -> Measured:
    """Run the 71 overlapping-cohort households once each, with the entire seven-sheet key space."""
    import math
    import engine_fixture as fixture
    import engine_parity as parity
    import engine_year_opening as opening
    import test_written_rows as rows
    from cell_numbers import is_subnormal
    from parity_fields import LEDGER_FIELDS, fields_digest

    if (shard, of) != (1, 1):
        raise ValueError('Expected the single ledger shard.')
    deadline = time.monotonic() + limit
    counts: Counter[str] = Counter()
    reports = {}
    with TemporaryDirectory(prefix='nightly-ledger-') as scratch, every_difference(parity):
        root = Path(scratch).resolve()
        profile = root / 'profile'
        created = parity.create_profile(profile)
        if created.status != 'done':
            return from_outcome(created)
        parity.install_profile(profile, parity.loader_sources())
        plans = opening.opening_households()
        counts.update({key: len(values) for key, values in opening.cohorts(tuple(plans)).items()})
        for index, (name, plan) in enumerate(plans.items()):
            folder = root / f'case-{index}'
            tapes = (None,)
            base = opening.run_household(name, plan)
            years = len(base.opened)
            opening.write_supplied(folder, base, tapes)
            fixture.write_manifest(folder, fixture.Manifest('ledger', fields_digest(LEDGER_FIELDS),
                                                           {'households': 1, 'years': years}))
            wanted = rows.expected(name, plan, tapes)
            remaining = deadline - time.monotonic()
            if remaining <= 0:
                return Measured(state='timeout', detail=f'Ledger budget exhausted before {name}.')
            outcome = parity.run_macro(profile, 'Standard.ParityFunding.ParityFunding_Run',
                                       {parity.FOLDER_VARIABLE: str(folder)}, done=folder / 'done.txt',
                                       started=folder / 'started.txt', limit=remaining)
            if outcome.status != 'done':
                return from_outcome(outcome)
            if (folder / 'answered.txt').read_text('ascii').strip() != str(years):
                raise ValueError(f'{name}: incorrect posted ledger year count.')
            actual, repeats = fixture.read_ledger(folder / 'actual_ledger.txt', rows.NAMES)
            report = parity.compare_values(wanted, actual, rows.NAMES, repeated=len(repeats),
                                           subnormal_allowed=name == opening.SIGNED_ZERO)
            if report.subnormal and not report.subnormal_allowed:
                raise ValueError(f'{name}: unexpected subnormals {report.first_subnormal}')
            reports[name] = report
            counts.update(plans=1, years=years)
            for (_, _, _, j), value in actual.items():
                column = rows.FIELDS[j - 1]
                counts[column.sheet] += 1
                if column.name == 'funding_detail.only_draw_is_m' and value == 1:
                    counts['mandatory'] += 1
                if column.name == 'funding_detail.passes' and value == 2:
                    counts['retry'] += 1
                if column.name == 'funding_detail.status':
                    label = rows.ledger.CODES[column.name][int(value) - rows.ledger.CODE_BASES[column.name]]
                    counts[label.lower()] += 1
                if value == 0 and math.copysign(1., value) < 0:
                    counts['negative_zeros'] += 1
                if is_subnormal(value):
                    counts['subnormals'] += 1
    counts.update(ledger_controls(deadline))
    if time.monotonic() > deadline:
        return Measured(state='timeout', detail='Ledger check exceeded its overall budget.')
    result = from_reports(reports)
    result.counts.update(counts)
    return result


def conversion_issue(suite: Suite, row: Receipt) -> str:
    """Bind a successful receipt to its own work before summing the five jobs."""
    shard = row.get('shard')
    if (type(shard) is not int or type(row.get('of')) is not int or
            not 1 <= shard <= row['of'] == suite.shards == len(CONVERSION_GROUPS)):
        return 'Invalid conversion shard number or total.'
    if row.get('state') in HOST_RED or any(row.get(key) for key in ('differing', 'missing', 'extra', 'repeated')):
        return ''  # The ordinary failure path retains the original host verdict or field diagnostics.
    seconds = row.get('seconds')
    if (type(seconds) not in (float, int) or not 0 < seconds <= suite.limit_s
            or row.get('limit_s') != suite.limit_s):
        return f'Conversion shard {shard} has invalid timing or a different limit.'
    groups = CONVERSION_GROUPS[shard - 1]
    fields = {name: CONVERSION_VALUES[name] for name in groups}
    total = sum(fields.values())
    counts = {'compared': total, **fields}
    names = []
    if shard < 5:
        matches, apart, stamp = (48, 4, RECORDED_ACTIVE) if shard == 1 else (9, 30, MATRIX_ACTIVE)
        counts.update({'I9f matched': matches, 'I9f allowance differs': apart})
        names = [f'{groups[0]} I9f {stamp}']
    if (row.get('state') != 'pass' or type(row.get('compared')) is not int or row['compared'] != total
            or row.get('counts') != counts or row.get('compared_by_field') != fields or row.get('named') != names
            or any(type(n) is not int for key in ('counts', 'compared_by_field') for n in row[key].values())):
        return f'Conversion shard {shard} does not prove {", ".join(groups)} and its exact I9f ownership.'
    return ''


def conversion(shard: int, of: int, limit: float) -> Measured:
    """Compare the recorded requests, one complete display limit, or decimal and recovery probes."""
    started = time.monotonic()
    from unittest import TestCase

    import conversion_challenge as challenge
    import conversion_matrix as matrix
    import engine_conversion_fixture as fixture
    import engine_parity as parity
    import review_seam

    if type(shard) is not int or type(of) is not int or of != 5 or not 1 <= shard <= of:
        raise ValueError('The conversion suite requires five groups.')
    test = TestCase()
    if not fixture.valid_time(limit):
        raise ValueError('Invalid conversion job budget.')
    test.assertEqual(matrix.LIMITS, (250000., .49, 0.))
    manifest = {'tools_tree': fixture.quote.tools_tree()}
    test.assertRegex(manifest['tools_tree'], r'^[a-f0-9]{40}$')
    deadline = started + limit

    def remaining() -> float:
        """Charge the profile, fixture setup and earlier calls to this same shard."""
        left = deadline - time.monotonic()
        if not 0 < left <= limit:
            raise fixture.HostStopped(parity.Outcome('timeout', 0., 'Conversion shard time budget exhausted.'))
        return left

    with TemporaryDirectory(prefix='nightly-conversion-') as scratch, every_difference(parity):
        folder = Path(scratch).resolve()
        profile = folder / 'profile'
        try:
            created = fixture.create_profile(profile, deadline=deadline)
            if created.status != 'done':
                return from_outcome(created)
            modules = parity.loader_sources()
            review_seam.assert_unarmed(modules)
            remaining()
            parity.install_profile(profile, modules)
            if shard == 1:
                actual, active = fixture.run(test, profile, folder / 'recorded', limit=remaining(), deadline=deadline)
                verified = {'recorded': len(actual)}
                test.assertEqual(Counter(active.values()), {'matched': 48, 'allowance differs': 4})
            elif shard <= 4:
                bound = matrix.LIMITS[shard - 2]
                plans = matrix.population()
                actual, active = matrix.run_limit(test, profile, folder / 'matrix', bound, plans,
                                                  timeout=remaining(), deadline=deadline)
                verified = {f'matrix-{bound:g}': len(actual)}
                test.assertEqual(Counter(active.values()), {'matched': 9, 'allowance differs': 30})
            else:
                decimal = fixture.probes(test, profile, folder / 'decimal', limit=remaining(), deadline=deadline)
                recovery = challenge.run(test, profile, folder / 'challenge', limit=remaining(), deadline=deadline)
                verified = {'decimal': len(decimal), 'challenge': len(recovery)}
                active = {}
        except fixture.HostStopped as stopped:
            return from_outcome(stopped.outcome)
        except fixture.LedgerDifference as error:
            report, mode = error.report, error.mode
            if report.subnormal or report.differing != len(report.first):
                raise
            measured = Measured(compared=report.compared, compared_by_field={mode: report.compared},
                                counts={'compared': report.compared}, missing=report.missing, extra=report.extra,
                                repeated=report.repeated)
            for one in report.first:
                # Group 1 is an opening vector and group 2 holds solve counters. Their column numbers
                # reuse the grid's wire positions but do not mean the same thing as a grid field.
                column = fixture.FIELDS.index(one.field) + 1
                grid = mode != 'decimal' and one.policy in (0, 3, 4) and one.year <= 53
                field = one.field if grid else f'group {one.policy} row {one.year} column {column}'
                measured.differ(f'{mode} request {one.trial} group {one.policy}', one.year, field,
                                one.expected, one.actual)
            measured.named = [f'{mode} {label}: {key}' for label, keys in (
                ('missing', report.first_missing), ('extra', report.first_extra)) for key in keys[:FIRST]][:FIRST]
            return measured
        finally:
            fixture.quote.check_tree(manifest)
    test.assertEqual(tuple(verified), CONVERSION_GROUPS[shard - 1])
    for group, count in verified.items():
        test.assertEqual(count, CONVERSION_VALUES[group], group)
    total = sum(verified.values())
    counts = {'compared': total, **verified, **Counter(f'I9f {reason}' for reason in active.values())}
    found = Measured(compared=total, counts=counts, compared_by_field=verified)
    if active:
        raw = json.dumps(list(active.items()), separators=(',', ':')).encode('ascii')
        stamp = hashlib.sha256(raw).hexdigest()
        test.assertEqual(stamp, RECORDED_ACTIVE if shard == 1 else MATRIX_ACTIVE, 'I9f membership or order changed')
        found.named.append(f'{next(iter(verified))} I9f {stamp}')
    return found


LEDGER_TESTS = ('test_the_kernel_base_plan_equals_python',
                'test_the_kernel_every_year_posts_one_transaction_and_balances_close',
                'test_the_kernel_a_path_that_cannot_post_returns_needs_review')


def kernel_checks(shard: int, of: int, limit: float) -> Measured:
    """Require all three kernel checks without skips or expected failures."""
    import unittest

    import test_engine_kernel_parity as kernel

    names = block(list(LEDGER_TESTS), shard, of)
    result = unittest.TestResult()
    unittest.TestSuite(kernel.KernelInLibreOffice(name) for name in names).run(result)
    found = Measured(compared=result.testsRun, counts={'compared': result.testsRun},
                     compared_by_field={'kernel tests': result.testsRun})
    stopped = [*result.failures, *result.errors, *result.expectedFailures]
    stopped.extend((test, 'unexpected success') for test in result.unexpectedSuccesses)
    if stopped or result.skipped:
        found.state = 'error' if stopped else 'timeout'
        found.detail = '; '.join(f'{test.id()}: {str(text).strip().splitlines()[-1]}'
                                 for test, text in (*stopped, *result.skipped))
    return found


# The second 10,000 logical VBA slots map to eligible generator v4 seeds, after the first 10,000
# that every local run and the engine_funding job take.
SEEDED_FIRST = 10_000
SEEDED_COUNT = 10_000


def seeded_vba(shard: int, of: int, limit: float, *, first: int = SEEDED_FIRST, count: int = SEEDED_COUNT) -> Measured:
    """Solve every year of one shard of the nightly seed batch in VBA (EngineFunding, unit K-5d) and compare every
    value with Python's funding.solve_funding, made in the same shard.

    A seed builds no case when the generator finds no aim point: counted, never compared. The receipt counts the
    years by how they ended, the second passes and the posted requests that pay inside the allowance.
    """
    import engine_funding_years as years
    import engine_parity as parity
    from parity_fields import YEAR_FIELDS

    from collections import Counter
    import vba_seed_cases as stream

    found_years: list[Any] = []
    reasons: Counter[str] = Counter()
    slots = block(range(first, first + count), shard, of)
    for slot in slots:
        built, missed = years.seeded(stream.source(slot), 1)
        found_years += built
        reasons.update(missed)
    unbuilt = sum(reasons.values())
    with TemporaryDirectory(prefix='nightly-seeded-vba-') as scratch:
        profile, folder = Path(scratch).resolve() / 'profile', Path(scratch).resolve() / 'fixture'
        created = parity.create_profile(profile)
        if created.status != 'done':
            return from_outcome(created)
        parity.install_profile(profile, parity.loader_sources())
        years.write_years(folder, found_years)
        outcome = parity.run_macro(profile, 'Standard.ParityFunding.ParityFunding_Run',
                                   {parity.FOLDER_VARIABLE: str(folder)}, done=folder / 'done.txt', limit=limit,
                                   started=folder / 'started.txt')
        if outcome.status != 'done':
            return from_outcome(outcome)
        with every_difference(parity):
            report = parity.compare(folder / 'expected.txt', folder / 'actual.txt', YEAR_FIELDS)
        found = from_reports({'seeded': report})
        receipt = dict(row.split(' ') for row in (folder / 'receipt.txt').read_text(encoding='ascii').splitlines())
        expected = dict(row.split(' ') for row in
                        (folder / 'receipt_expected.txt').read_text(encoding='ascii').splitlines())
        if receipt != expected:
            found.failures.append(f'receipt {receipt} is not Python\'s {expected}')
        if (first, count, of) == (SEEDED_FIRST, SEEDED_COUNT, 4):
            error = stream.receipt_error(first, slots, found_years, dict(reasons), shard)
            if error:
                found.failures.append(error)
        found.counts.update(seeds=len(slots), built=len(found_years),
                            unbuilt=unbuilt, **{name: int(receipt[name]) for name in (
                                'funded', 'unfunded', 'review', 'refused', 'fault', 'second_passes', 'allowance')})
        return found


# The words suite: seed 2026's 1,000 trials and the other six seeds' four recorded trials; checked are the 28
# recorded trials and seed 2026's SHA-256 over all its words. Its limit, from the emulated container (an upper bound):
# 200 trials took 15.5 s on the Mac and 170.6 s in the emulated Ubuntu container (11.0 times), so 1,024 trials take
# about 875 s there; plus 50%, rounded up.
WORD_TRIALS = 1_024
WORD_CHECKS = 29
WORDS_LIMIT = 1800.0
REGISTRY: tuple[Suite, ...] = (
    Suite('codec', 'ops-nightly-parity', '100,000 doubles through the transport and the stub kernel', 'transport',
          run=codec, pins={'compared': 362_745, 'doubles': CODEC_DOUBLES, 'doubles_changed': 0}, limit_s=3600.0),
    Suite('facts', 'cp3-k3', 'the facts of every fixture household, every value, and the refusal cases', 'transport',
          run=facts, pins={'compared': 748_374, 'households': 71, 'refusal_cases': 86}, limit_s=3600.0),
    Suite('run-states', 'ops-nightly-parity', 'the run-state cases in Calc and the sample numbers read through the '
          'sheet', 'sheet', run=run_states, pins={'cases': 18, 'read': 2001},
          read_changes=('-0x0.0p+0 -> 0x0.0p+0', '0x1.0000000000001p+0 -> 0x1.0000000000000p+0'), limit_s=1800.0),
    Suite('kernel', 'cp3-k5', 'Texas base and audit plus five California paths with a real review', 'transport',
          run=kernel_checks, pins={'compared': 3}, limit_s=1800.0),
    Suite('quote', 'cp3-k4', 'every request on the quote populations, refusals and cap edges', 'transport',
          run=quote_population, shards=2, pins=QUOTE_PINS, measures=frozenset({'refusals'}), limit_s=5400.),
    Suite('seeded-python', 'cp2-h3-2', '10,000 seeded cases: the walk against the enumerator and the cent oracle',
          'python', run=nightly_seeded_python.run, pins=nightly_seeded_python.PINS, shards=4, needs_calc=False,
          measures=frozenset({'years between two dollars'}), limit_s=1800.),
    Suite('seeded-vba', 'cp3-k5', 'the second 10,000 seeded cases: the VBA funding year against Python\'s',
          'transport', run=seeded_vba, shards=4, limit_s=4600.0, pins={
              'compared': 2_021_888, 'seeds': 10_000, 'built': 9_689, 'unbuilt': 311, 'funded': 7_336,
              'unfunded': 2_353, 'review': 0, 'refused': 0, 'fault': 0, 'second_passes': 318, 'allowance': 133}),
    Suite('words', 'cp3-k7a', 'the generator 32-bit words against the committed reference', 'transport', run=words,
          pins={'compared': WORD_CHECKS, 'trials': WORD_TRIALS, 'words': WORD_TRIALS * 750}, limit_s=WORDS_LIMIT),
    # K-6's suites (unit K-6c adds them with run absent; K-6b fills ledger's run, K-6d the rest). Shards and
    # limits from K-6c's measure: one load and Calculate of the candidate took 23.3 s on a Mac, so each
    # limit is the provisional estimate times 2.55 (1.7 hosted, plus half), rounded up; K-6b and K-6d
    # re-derive them from their measured times.
    Suite('ledger', 'cp3-k6', "mode ledger: VBA's written view against Python's on K-5's population", 'transport',
          run=ledger, pins=LEDGER_PINS, limit_s=2400.0),
    Suite('base-plan', 'cp3-k6', 'the 13 product plans calculated on the engine candidate', 'sheet',
          run=nightly_base_plan.run, pins=nightly_base_plan.PINS, limit_s=1800.0),
    Suite('product-states', 'cp3-k6', 'the run states, refusals and review on the engine candidate', 'sheet',
          run=nightly_product_states.run, shards=nightly_product_states.SHARDS, pins=nightly_product_states.PINS,
          read_changes=nightly_product_states.READ_CHANGES, measures=frozenset({'refusals'}), limit_s=3600.0),
    # The report-equivalence suite (every report cell of the candidate equal to the formula draft's in Calc)
    # retired with cutover unit K9-5: the draft holds no model to recalculate.
    Suite('shown-verdict', 'cp3-k6', "the shown verdict and shortfall age from the engine's Short flag", 'sheet',
          run=nightly_reports.verdict, pins=nightly_reports.VERDICT_PINS, limit_s=1800.0),
    # The per-shard limit remains provisional until timed with the full matrix.
    Suite('full', 'cp3-k7', '5 pairs and 33 stresses on each of 13 recorded plans', 'transport',
          run=market_full_batch, shards=13, limit_s=900.0,
          pins={'compared': 7_745_699, 'rank_ids': 39, 'pairs': 65, 'paths': 559, **dict.fromkeys(MARKET_CASES, 1)}),
    # Provisional 600 seconds locally times 1.7 hosted and 1.5 margin, before timing the twenty blocks.
    Suite('pairs', 'cp3-k7', 'Texas Example at 1,000 pairs and 33 stresses in path blocks', 'transport',
          run=market_pairs, shards=20, limit_s=1530.0,
          pins=dict(compared=5_160_407, paths=2033, pairs=1000, stresses=33, rows=2036, ranked=3, years=122185,
                    trial=273007, audit=4_887_400, blanks=303181, metadata=4072, negative_zeros=0)),
    # Keep the time limit provisional until all five groups have been measured.
    Suite('conversion', 'cp3-k8b', 'the custom conversion request and the grid of up to 51', 'transport',
          run=conversion, shards=5, limit_s=1800.0,
          pins={'compared': 1_287_781, **CONVERSION_VALUES, 'I9f matched': 75, 'I9f allowance differs': 94}),
)


def registry_digest(registry: Sequence[Suite] = REGISTRY) -> str:
    """SHA-256 of what the registry pins: a receipt made under another registry is not this run's."""
    rows = [[suite.id, suite.unit, suite.built, suite.shards, sorted(suite.pins.items()), list(suite.known_failures),
             list(suite.read_changes), suite.input_route, suite.limit_s, suite.needs_calc, sorted(suite.measures)]
            for suite in registry]
    return hashlib.sha256(json.dumps(rows).encode('ascii')).hexdigest()


def identity(root: Path = ROOT) -> dict[str, Any]:
    """The commit and tree of the checkout, and whether it holds no uncommitted change."""
    def git(*arguments: str) -> str:
        done = subprocess.run(['git', '-C', str(root), *arguments], capture_output=True, text=True, check=False)
        return done.stdout.strip() if done.returncode == 0 else 'unknown'
    return {'commit': git('rev-parse', 'HEAD'), 'tree': git('rev-parse', 'HEAD^{tree}'),
            'clean': git('status', '--porcelain') == ''}


def host(needs_calc: bool) -> dict[str, str]:
    """The LibreOffice version, the system, the architecture, the image and Python of this run."""
    import engine_parity as parity

    return {'libreoffice': parity.soffice_version() if needs_calc else 'not used', 'os': platform.platform(),
            'arch': platform.machine(), 'python': platform.python_version(),
            'image': os.environ.get('ImageVersion') or os.environ.get('NIGHTLY_IMAGE') or 'not named'}


def host_issue(stamp: object, needs_calc: bool) -> str:
    """Check the host used by this shard, allowing different machines and releases across jobs."""
    if not isinstance(stamp, dict):
        return 'missing host record'
    for key in ('os', 'arch', 'image', 'python', 'libreoffice'):
        value = stamp.get(key)
        if (not isinstance(value, str) or not value.strip() or not value.isprintable()
                or value.strip().lower() in ('missing', 'unknown', 'none')
                or (key != 'image' and value.strip().lower() == 'not named')
                or (key != 'libreoffice' and value.strip().lower() == 'not used')):
            return f'invalid host {key}'
    if not re.fullmatch(r'[0-9]+\.[0-9]+\.[0-9]+(?:[a-z]+[0-9]+)?', stamp['python']):
        return 'invalid host python version'
    if needs_calc:
        if not re.fullmatch(r'LibreOffice [0-9]+(?:\.[0-9]+){1,3}(?: .+)?', stamp['libreoffice']):
            return 'invalid host libreoffice version'
    elif stamp['libreoffice'] != 'not used':
        return 'unexpected host libreoffice version for a Python-only shard'
    return ''


def valid_examples(receipt: Receipt) -> bool:
    """A clean comparison has no differences to show. Every example must be printable."""
    examples = receipt.get('first')
    fields = ('path', 'year', 'field', 'impact', 'expected', 'actual')
    return (isinstance(examples, list) and type(receipt.get('differing')) is int
            and len(examples) <= min(FIRST, receipt['differing'])
            and all(isinstance(one, dict) and one.get('impact') in IMPACTS
                    and all(isinstance(one.get(key), str) for key in fields) for one in examples))


def shard_state(receipt: Receipt) -> tuple[str, list[str]]:
    """One receipt's state and reasons from its own counts; the state it recorded is trusted only when red."""
    state = receipt['state']
    if state not in ('pass', 'differ', 'read-changed'):
        return (state if state in HOST_RED else 'error'), [receipt['detail'] or f'state {state}']
    reasons = []
    if not valid_examples(receipt):
        reasons.append('the first differences are malformed or exceed the differing count')
    if receipt['compared'] <= 0:
        reasons.append('no value was compared')
    for what in ('differing', 'missing', 'extra', 'repeated'):
        if receipt[what]:
            reasons.append(f'{receipt[what]} values {what}')
    if not (receipt['differing'] == sum(receipt['by_field'].values()) == sum(receipt['by_impact'].values())
            and receipt['compared'] == sum(receipt['compared_by_field'].values())):
        reasons.append('the counts by field or by impact class do not add up')
    codes = sorted(code for code in {*receipt['refused_vba'], *receipt['refused_python']}
                   if receipt['refused_vba'].get(code, 0) != receipt['refused_python'].get(code, 0))
    if codes:
        reasons.append(f'refusals differ between VBA and Python: {", ".join(codes)}')
    alone = sorted(set(receipt['near_zero_vba']) ^ set(receipt['near_zero_python']))
    if alone or len(receipt['near_zero_vba']) != len(receipt['near_zero_python']):
        reasons.append(f'near-zero years in one engine only: {", ".join(alone) or "a repeated key"}')
    if receipt['not_gated_fields']:
        reasons.append(f'fields left out of the gate without a decision: {", ".join(receipt["not_gated_fields"])}')
    return ('differ' if reasons else 'pass'), reasons


def suite_state(suite: Suite, receipts: Sequence[Receipt]) -> tuple[str, list[str]]:
    """A suite's state from all its shards: each shard's own state, then the pins over their sum."""
    if suite.id == 'conversion':
        errors = [issue for row in receipts if (issue := conversion_issue(suite, row))]
        if errors:
            return 'differ', errors
    states, reasons = [], []
    for receipt in receipts:
        state, found = shard_state(receipt)
        states.append(state)
        reasons += [f'shard {receipt["shard"]}: {reason}' for reason in found]
    stopped = [state for state in HOST_RED if state in states]
    if stopped:
        return stopped[0], reasons
    for name, pin in suite.pins.items():
        total = sum(receipt['counts'].get(name, 0) for receipt in receipts)
        if total != pin:
            reasons.append(f'count {name} is {total}, pinned {pin}')
    failed, known = (Counter(name for receipt in receipts for name in receipt['failures']),
                     Counter(suite.known_failures))
    reasons += [f'a failure that is not pinned: {name}' for name in sorted((failed - known).elements())]
    reasons += [f'a pinned known failure did not fail: {name}' for name in sorted((known - failed).elements())]
    changed = Counter(name for receipt in receipts for name in receipt['changed_on_read'])
    unnamed = sorted((changed - Counter(suite.read_changes)).elements())
    reasons += [f'an input changed on read that is not pinned: {name}' for name in unnamed]
    reasons += [f'a pinned change on read did not happen: {name}'
                for name in sorted((Counter(suite.read_changes) - changed).elements())]
    return ('read-changed' if unnamed else 'differ' if reasons else 'pass'), reasons


def verify(receipts: Sequence[Receipt], registry: Sequence[Suite] = REGISTRY, *, commit: str, tree: str,
           schema: int = SCHEMA_VERSION) -> Run:
    """Judge a set of receipts against the registry and the target's commit, tree and schema version (N1)."""
    suites: dict[str, tuple[str, list[str]]] = {}
    built = {suite.id: suite for suite in registry if suite.built}
    gaps = [f'{name}: a receipt for a suite that is not a built suite of the registry'
            for name in sorted({receipt.get('suite', 'unnamed') for receipt in receipts} - set(built))]
    expected = {'schema': schema, 'commit': commit, 'tree': tree, 'registry': registry_digest(registry), 'clean': True}
    for receipt in receipts:
        gaps += [f'{receipt.get("suite")} shard {receipt.get("shard")}: {name} is {receipt.get(name)}, not {value}'
                 for name, value in expected.items()
                 if type(receipt.get(name)) is not type(value) or receipt.get(name) != value]
        suite = built.get(receipt.get('suite'))
        if suite and (issue := host_issue(receipt.get('host'), suite.needs_calc)):
            gaps.append(f'{suite.id} shard {receipt.get("shard")}: {issue}')
    usable = [receipt for receipt in receipts if receipt.get('schema') == schema and receipt.get('suite') in built]
    for name, suite in built.items():
        mine = [receipt for receipt in usable if receipt['suite'] == name]
        if name == 'conversion' and any(type(r.get(k)) is not int for r in mine for k in ('shard', 'of')):
            suites[name] = ('differ', ['Invalid conversion shard number or total.'])
            continue
        shards = sorted(receipt['shard'] for receipt in mine if receipt['of'] == suite.shards)
        if shards == list(range(1, suite.shards + 1)) and len(mine) == suite.shards:
            suites[name] = suite_state(suite, mine)
            if name == 'product-states' and suites[name][0] == 'pass':
                try:
                    nightly_product_states.verify_receipts(mine)
                except ValueError as exc:
                    suites[name] = ('differ', [f'Product evidence: {exc}'])
            continue
        gaps.append(f'{name}: shards {shards or "none"} of {suite.shards} arrived, {len(mine)} receipts')
        stopped = [shard_state(receipt) for receipt in mine]
        suites[name] = next((found for found in stopped if found[0] in RED), ('absent', ['no complete set of receipts']))
    red = [f'{name}: {state}' for name, (state, _) in suites.items() if state in RED]
    return Run('red' if red else 'incomplete' if gaps else 'green', red + gaps, suites)


def run_shard(suite: Suite, shard: int, out: Path, *, registry: Sequence[Suite] = REGISTRY,
              named: Mapping[str, Any] | None = None, on: Mapping[str, str] | None = None) -> Receipt:
    """Run one shard, judge it, and write its receipt and its list of differences into ``out``.

    ``named`` and ``on`` stand in for the checkout's identity and the host in tests.
    """
    if suite.run is None:
        raise ValueError(f'Suite {suite.id} is not built: unit {suite.unit} builds it.')
    import engine_parity as parity

    started = time.monotonic()
    if suite.needs_calc and parity.SOFFICE is None:
        measured = Measured(state='missing-host', detail='soffice was not found (set SOFFICE_BIN).')
    else:
        try:
            measured = suite.run(shard, suite.shards, suite.limit_s)
        except Exception as error:   # Python raised: the shard is an error with its text, never a pass.
            measured = Measured(state='error', detail=f'{type(error).__name__}: {error}')
    seconds = time.monotonic() - started
    if measured.state == 'pass' and seconds > suite.limit_s:
        measured.state, measured.detail = 'timeout', f'{seconds:.0f} s is over the limit of {suite.limit_s:.0f} s.'
    receipt: Receipt = {'schema': SCHEMA_VERSION, 'suite': suite.id, 'shard': shard, 'of': suite.shards,
                        **(identity() if named is None else named), 'registry': registry_digest(registry),
                        'host': dict(host(suite.needs_calc) if on is None else on), 'limit_s': suite.limit_s,
                        'seconds': round(seconds, 1), **asdict(measured)}
    receipt['state'], receipt['reasons'] = suite_state(suite, [receipt]) if suite.shards == 1 else shard_state(receipt)
    if suite.id == 'conversion' and receipt['state'] == 'pass' and (issue := conversion_issue(suite, receipt)):
        receipt['state'], receipt['reasons'] = 'differ', [issue]
    out.mkdir(parents=True, exist_ok=True)
    stem = f'{suite.id}-{shard}-{suite.shards}'
    (out / f'receipt-{stem}.json').write_text(json.dumps(receipt, indent=2) + '\n', encoding='ascii')
    (out / f'differences-{stem}.txt').write_text(''.join(f'{row}\n' for row in (
        f'{suite.id} shard {shard} of {suite.shards}: {receipt["state"]}', receipt['detail'], *receipt['reasons'],
        *map(difference_line, receipt['first']), *receipt['named']) if row), encoding='ascii', errors='replace')
    return receipt


def load(folder: Path) -> list[Receipt]:
    """Every receipt in a folder and the folders below it, in name order."""
    return [json.loads(path.read_text(encoding='ascii')) for path in sorted(folder.rglob('receipt-*.json'))]


def list_shards(registry: Sequence[Suite] = REGISTRY) -> dict[str, list[dict[str, Any]]]:
    """The job matrix: one entry a built shard, with the minutes its job may take."""
    return {'include': [{'suite': suite.id, 'shard': f'{suite.id}/{shard}/{suite.shards}',
                         'name': f'{suite.id}-{shard}-{suite.shards}', 'needs_calc': suite.needs_calc,
                         'timeout': math.ceil(suite.limit_s / 60) + SETUP_MINUTES}
                        for suite in registry if suite.built for shard in range(1, suite.shards + 1)]}


def resolve_target(listing: str, branch: str = '') -> tuple[str, str, list[str]]:
    """The branch to test from ``git ls-remote --heads`` output: its name, its commit, and the names ignored.

    Without ``branch`` it is the highest ``integration/<version>`` by version order; an
    integration branch whose name is not a version is ignored and named. No branch gives ``''``.
    """
    heads = {name.removeprefix('refs/heads/'): sha for sha, _, name in
             (row.partition('\t') for row in listing.splitlines()) if name.startswith('refs/heads/')}
    if branch:
        return (branch, heads[branch], []) if branch in heads else ('', '', [branch])
    versions = {name: tuple(map(int, name.split('/', 1)[1].split('.'))) for name in heads
                if re.fullmatch(r'integration/\d+(\.\d+)*', name)}
    ignored = sorted(name for name in heads if name.startswith('integration/') and name not in versions)
    if not versions:
        return '', '', ignored
    best = max(versions, key=lambda name: versions[name])
    return best, heads[best], ignored


def check_runner(root: Path, schema: int = SCHEMA_VERSION) -> str:
    """Why the checkout at ``root`` cannot be run by this workflow (N10), or ``''`` when it can."""
    runner = root / RUNNER
    if not runner.is_file():
        return f'the target has no {RUNNER}'
    found = re.search(r'^SCHEMA_VERSION = (\d+)$', runner.read_text(encoding='utf-8'), re.MULTILINE)
    if found is None or int(found.group(1)) != schema:
        return (f'the target writes receipt schema version {found.group(1) if found else "unknown"}, '
                f'and the workflow expects {schema}')
    return ''


def difference_line(one: Mapping[str, str]) -> str:
    """One difference: where it is, what a household would see, and both values."""
    return (f'{one["path"]} year {one["year"]} {one["field"]} ({one["impact"]}): expected {one["expected"]}, '
            f'got {one["actual"]}')


def _pairs(counts: Mapping[str, int]) -> str:
    """Named counts on one line, or ``none``."""
    return ', '.join(f'{name} {count}' for name, count in counts.items()) or 'none'


def _sum(receipts: Sequence[Receipt], name: str) -> dict[str, int]:
    """One named count table added up over a suite's shards."""
    total: Counter[str] = Counter()
    for receipt in receipts:
        total.update(receipt[name])
    return dict(total)


def summary_markdown(run: Run, receipts: Sequence[Receipt], registry: Sequence[Suite] = REGISTRY) -> str:
    """The run's summary: every count of every built suite (N7), then the suites not built and those near a limit."""
    known = sum(len(receipt['failures']) for receipt in receipts if receipt.get('suite') in run.suites)
    headline = f'green with {known} known differences' if run.state == 'green' and known else run.state
    hosts = sorted({', '.join(f'{name} {value}' for name, value in receipt['host'].items())
                    for receipt in receipts if isinstance(receipt.get('host'), dict)})
    named = sorted({f'commit {receipt.get("commit")}, tree {receipt.get("tree")}' for receipt in receipts})
    rows = [f'# Nightly parity: {headline}', '', LIBREOFFICE_ONLY, '', *(f'- {row}' for row in (*named, *hosts)),
            f'- impact classes: {IMPACT_RULE}', *(f'- {reason}' for reason in run.reasons)]
    near = []
    for suite in (suite for suite in registry if suite.id in run.suites):
        state, reasons = run.suites[suite.id]
        mine = [receipt for receipt in receipts if receipt.get('suite') == suite.id]
        count = {what: sum(receipt[what] for receipt in mine) for what in
                 ('compared', 'differing', 'missing', 'extra', 'repeated')}
        vba, python = ([key for receipt in mine for key in receipt[name]] for name in ('near_zero_vba', 'near_zero_python'))
        impact = _sum(mine, 'by_impact')
        changed, failed = ([name for receipt in mine for name in receipt[what]] for what in ('changed_on_read', 'failures'))
        clocks = [receipt.get('seconds') for receipt in mine]
        if suite.id == 'conversion' and any(type(s) not in (float, int) or not 0 <= s < math.inf for s in clocks):
            duration = 'invalid'
        else:
            duration = f'{sum(clocks):.1f}'
            if any(seconds > NEAR_LIMIT * suite.limit_s for seconds in clocks):
                near.append(suite.id)
        refused, between = (_sum(mine, 'refused_vba'), _sum(mine, 'refused_python')), _sum(mine, 'between_dollars')
        # A measure the suite does not fill is named as not measured, unless a receipt holds a figure for it anyway.
        fills = {name: name in suite.measures or bool(held) for name, held in
                 zip(MEASURES, (vba or python, refused[0] or refused[1], between))}
        examples = [one for receipt in mine if valid_examples(receipt) for one in receipt['first']]
        rows += ['', f'## {suite.id}: {state}', '', f'- {suite.what}; inputs by {suite.input_route}; unit {suite.unit}',
                 f'- values: {_pairs(count)}',
                 f'- pinned counts: {_pairs({name: sum(r["counts"].get(name, 0) for r in mine) for name in suite.pins})}',
                 f'- differing by field: {_pairs(_sum(mine, "by_field"))}',
                 f'- differing by impact: {_pairs({label: impact.get(label, 0) for label in IMPACTS})}',
                 (f'- near-zero years: {len(vba)} in VBA, {len(python)} in Python; in one engine only: '
                  f'{", ".join(sorted(set(vba) ^ set(python))) or "none"}' if fills[MEASURES[0]]
                  else f'- near-zero years: {NOT_MEASURED}'),
                 (f'- refusals in VBA: {_pairs(refused[0])}; in Python: {_pairs(refused[1])}' if fills[MEASURES[1]]
                  else f'- refusals: {NOT_MEASURED}'),
                 f'- changed on read: {len(changed)}{"".join(f"; {name}" for name in changed)}',
                 f'- known failures: {len(failed)}{"".join(f"; {name}" for name in failed)}',
                 f'- years between two dollars, by state: {_pairs(between) if fills[MEASURES[2]] else NOT_MEASURED}',
                 f'- seconds: {duration} against a limit of {suite.limit_s:.0f} a shard, {len(mine)} shards',
                 *(f'- reason: {reason}' for reason in reasons),
                 *(f'- stopped: {receipt["detail"]}' for receipt in mine if receipt['detail']),
                 *(f'    - {difference_line(one)}' for one in by_rank(examples))]
    later = [suite for suite in registry if not suite.built]
    rows += ['', f'## Not built: {len(later)} suites, {sum(suite.shards for suite in later)} planned shards', '',
             *(f'- {suite.id} (unit {suite.unit}, {suite.shards} shards): {suite.what}' for suite in later),
             '', f'## Near limit: {", ".join(near) or "none"}']
    return '\n'.join(rows) + '\n'


def main(arguments: Sequence[str] | None = None) -> int:
    """Run shards, verify receipts or answer the workflow; 0 only for a green run or a passing shard."""
    args = list(sys.argv[1:] if arguments is None else arguments)
    if any(arg.startswith('--b3-') for arg in args):
        from nightly_b3 import run_phase
        return run_phase(args, main)
    parser = argparse.ArgumentParser(description=(__doc__ or '').split('\n', maxsplit=1)[0])
    parser.epilog = ('For a historical B3 pilot use --b3-phase MANIFEST --b3-sha256 DIGEST with --all or --verify. '
                     'Verification also requires --b3-result-sha256 DIGEST.')
    parser.add_argument('--shard', help='run one shard, named SUITE/I/N')
    parser.add_argument('--all', action='store_true', help='run every built shard in turn, then verify')
    parser.add_argument('--suite', action='append', help='with --all: run only this suite (the run is then incomplete)')
    parser.add_argument('--out', type=Path, help='the folder for receipts')
    parser.add_argument('--verify', type=Path, help='judge the receipts in a folder')
    parser.add_argument('--summary', type=Path, help='with --verify: append the summary to this file')
    parser.add_argument('--expect-commit', help='the target commit; the checkout by default')
    parser.add_argument('--expect-tree', help='the target tree; the checkout by default')
    parser.add_argument('--expect-schema', type=int, default=SCHEMA_VERSION)
    parser.add_argument('--list-shards', action='store_true', help='print the job matrix as JSON')
    parser.add_argument('--resolve-target', action='store_true', help='read git ls-remote --heads; print the target')
    parser.add_argument('--branch', default='', help='with --resolve-target: test this branch')
    parser.add_argument('--check-runner', type=Path, help='say whether the checkout in this folder can be run')
    options = parser.parse_args(arguments)
    if options.list_shards:
        print(json.dumps(list_shards(REGISTRY)))
        return 0
    if options.resolve_target:
        branch, sha, ignored = resolve_target(sys.stdin.read(), options.branch)
        if options.branch and not branch:
            state, reason = 'incomplete', f'the requested branch {options.branch!r} does not exist, 0 suites run'
        else:
            state = 'run' if branch else 'no-target'
            reason = '; '.join(filter(None, ('' if branch else NO_TARGET,
                                             f'ignored: {", ".join(ignored)}' if ignored else '')))
        print(f'state={state}\nbranch={branch}\nsha={sha}\nreason={reason}')
        return 0
    if options.check_runner is not None:
        reason = check_runner(options.check_runner, options.expect_schema)
        print(f'state={"incomplete" if reason else "run"}\nreason={reason}')
        return 0
    here = identity()
    if options.shard:
        name, shard, of = options.shard.split('/')
        suite = next(suite for suite in REGISTRY if suite.id == name)
        if not (suite.shards == int(of) and 1 <= int(shard) <= suite.shards):
            parser.error(f'{name} has {suite.shards} shards')
        receipt = run_shard(suite, int(shard), options.out, registry=REGISTRY, named=here)
        if receipt['state'] == 'pass':
            issue = host_issue(receipt.get('host'), suite.needs_calc)
            if receipt.get('clean') is not True or issue:
                reason = issue or 'checkout is not attested clean'
                print(f'{options.shard}: incomplete in {receipt["seconds"]} s', reason, sep='\n  ')
                return 1
        print(f'{options.shard}: {receipt["state"]} in {receipt["seconds"]} s', *receipt['reasons'], sep='\n  ')
        if receipt['state'] == 'missing-host' and not required():
            print(f'skipped ({receipt["detail"]}); {REQUIRE}=1 makes this a failure, and the run cannot be green')
            return 0
        return 0 if receipt['state'] == 'pass' else 1
    folder = options.verify
    if options.all:
        folder = options.out
        if load(folder):
            parser.error(f'{folder} already holds receipts')
        for suite in (suite for suite in REGISTRY if suite.built and suite.id in (options.suite or [suite.id])):
            for shard in range(1, suite.shards + 1):
                receipt = run_shard(suite, shard, folder, registry=REGISTRY, named=here)
                print(f'{suite.id}/{shard}/{suite.shards}: {receipt["state"]} in {receipt["seconds"]} s', flush=True)
    if folder is None:
        parser.error('one of --shard, --all, --verify, --list-shards, --resolve-target or --check-runner is needed')
    receipts = load(folder)
    run = verify(receipts, REGISTRY, commit=options.expect_commit or here['commit'], tree=options.expect_tree or here['tree'],
                 schema=options.expect_schema)
    text = summary_markdown(run, receipts, REGISTRY)
    print(text)
    for target in filter(None, (options.summary, folder / 'summary.md' if options.all else None)):
        with target.open('a', encoding='utf-8') as file:
            file.write(text)
    return 0 if run.state == 'green' else 1


if __name__ == '__main__':
    sys.exit(main())

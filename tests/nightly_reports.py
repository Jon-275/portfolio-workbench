"""Nightly K6 release report equivalence and live first-shortfall verdict.

Each job builds its own candidate and companion release. Only CalculatePlan uses
the product sheet reader. B13 runs a separate observer on the release and candidate
with workbook macros disabled, supplying release values to the candidate ledgers.
"""

from __future__ import annotations

from collections import Counter
from collections.abc import Callable
import json
import math
from pathlib import Path
from tempfile import TemporaryDirectory
import time
from typing import TYPE_CHECKING, Any
from unittest.mock import patch

if TYPE_CHECKING:
    import nightly_parity

PLANS = ('texas-example', 'ca-single', 'ca-joint', 'fl-single', 'fl-joint', 'tx-single', 'tx-joint',
         'ks-single', 'ks-joint', 'or-single', 'or-joint', 'mo-single', 'mo-joint')
REPORT_PINS = dict(plans=13, market_checks=390, formulas=295425, literal_slots=15730, converted=14586, unused=845,
                   exceptions=104, subcent_unfunded=0, compared=311155)
VERDICT_PINS = dict(plans=5, years=66, subcent_unfunded=3, mutants=1, read=11785, compared=246)
# Last age, first-year spending. A one-cent difference changes the first gap's size.
CASES = {'texas': (95, 58000), 'short': (36, 91985.03), 'subcent': (36, 91985.02),
         'following': (37, 91985.02), 'mutant': (37, 91985.02)}


class _HostStopped(Exception):
    """Let the adapter preserve the host classification through the report driver."""


def _require_done(outcome: Any) -> None:
    """Raise before a missing or expired host can be mistaken for a comparison error."""
    if outcome.status != 'done':
        raise _HostStopped(outcome)


def _add(counts: dict[str, int], key: str, amount: int) -> None:
    """Accumulate a count without overwriting earlier cases."""
    counts[key] = counts.get(key, 0) + amount


def _bounded(call: Callable[..., Any], deadline: float) -> Callable[..., Any]:
    """Retain each original host limit and prevent the next launch once time runs out."""
    def bounded(*args: Any, **kwargs: Any) -> Any:
        """Restrict this invocation to the time left for the whole suite."""
        import engine_parity as parity

        left = deadline - time.monotonic()
        if left <= 0:
            raise TimeoutError('No time left for Calc.')
        kwargs['limit'] = min(left, kwargs.get('limit', parity.PROFILE_LIMIT))
        result = call(*args, **kwargs)
        _require_done(result)
        return result

    return bounded


def _run(shard: int, of: int, limit: float, operation: Callable[..., None]) -> nightly_parity.Measured:
    """Build from this tree in a private cache and keep partial diagnostics on failure."""
    import engine_candidate_workbook as candidate
    import engine_parity as parity
    import engine_quote_fixture as quote
    import nightly_parity as nightly
    import shown_verdict as shown

    if (shard, of) != (1, 1) or not math.isfinite(limit) or limit <= 0:
        raise ValueError('Expected one complete shard with a finite positive limit.')
    if not parity.SOFFICE:
        return nightly.Measured(state='missing-host', detail='soffice was not found (set SOFFICE_BIN).')
    deadline = time.monotonic() + limit
    found = nightly.Measured()
    try:
        with TemporaryDirectory(prefix='nightly-reports-') as folder:
            root = Path(folder).resolve()
            tree, tools = candidate.tree_hash(), quote.tools_tree()
            if tools.endswith('+uncommitted'):
                raise ValueError('Uncommitted tools tree.')
            with patch.object(candidate, 'CACHE', root):
                book = candidate.build_candidate(tree)
            release = book.with_name('release-example.xlsx')
            source = shown.digest(book), shown.digest(release)
            shown.verify_engine_candidate(book)
            found.named.append(f'candidate {source[0]}, release {source[1]}, build tree {tree}, tools {tools}')
            with (patch.object(parity, 'create_profile', _bounded(parity.create_profile, deadline)),
                  patch.object(parity, 'run_macro', _bounded(parity.run_macro, deadline))):
                operation(found, book, release, root)
            if ((shown.digest(book), shown.digest(release)) != source or
                    candidate.tree_hash() != tree or quote.tools_tree() != tools):
                raise ValueError('The candidate, release or build inputs changed.')
            if time.monotonic() > deadline:
                raise TimeoutError('Shard exceeded its time limit.')
    except _HostStopped as error:
        stopped = nightly.from_outcome(error.args[0])
        found.state, found.detail = stopped.state, stopped.detail
    except Exception as error:
        found.state = 'timeout' if isinstance(error, TimeoutError) else 'error'
        found.detail = f'{type(error).__name__}: {error}'
    found.counts['changed_on_read'] = len(found.changed_on_read)
    found.first.sort(key=lambda item: nightly.IMPACTS.index(item['impact']))
    return found


def equivalence(shard: int, of: int, limit: float) -> nightly_parity.Measured:
    """Run the complete companion-release matrix, including the conversion ledger."""
    return _run(shard, of, limit, _reports)


def _reports(found: nightly_parity.Measured, book: Path, release: Path, root: Path) -> None:
    """Use the fresh companion for both the census and the release ledger transfers."""
    import report_equivalence as b13

    b13.require_full(PLANS)
    formulas = b13.census(release, book, root)
    fields = Counter(sheet for sheet, _ in formulas[0] & formulas[1])
    for name in PLANS:
        receipt = root / f'{name}.json'
        try:
            summary = b13.run_one(name, book, release, formulas, root)
        except AssertionError:
            # compare_saved writes all unexpected pairs just before raising.
            if not receipt.is_file():
                raise
            summary = None
        _report(found, name, fields, json.loads(receipt.read_text()), summary)


def _report(found: nightly_parity.Measured, name: str, fields: Counter[str], detail: dict[str, Any],
            summary: dict[str, Any] | None) -> None:
    """Count only compared values. Keep banner exceptions and zero evidence distinct."""
    import nightly_parity as nightly
    import report_equivalence as b13

    b13.require_market_checks(detail.get('market_checks', {}))
    ledger = detail['ledger']
    if (set(detail['named']) != {'!'.join(x) for x in b13.BANNERS | b13.CAPTIONS | b13.GUIDE}
            or fields.total() != 22725 or ledger['positions'] != 1210 or ledger['unused'] != 65):
        raise ValueError(f'{name}: incomplete report scope.')
    failed = bool(detail['unexpected'] or ledger['unexpected'])
    expected = dict(plan=name, market_checks=len(detail['market_checks']), formulas=fields.total(),
                    release_formulas=23847, converted=len(b13.GRID),
                    literal_slots=ledger['positions'], exceptions=len(detail['named']), differences=0,
                    subcent_unfunded=0, blank_ledger=len(ledger['empty_as_blank']),
                    raw_ledger_changes=len(ledger['raw_changes']), source_review=len(ledger['source_review']),
                    writer_zeros=len(ledger['writer_normalizations']))
    if (summary is None and not failed) or (summary is not None and
            (failed or any(summary[k] != v for k, v in expected.items()))):
        raise ValueError(f'{name}: inconsistent B13 evidence.')
    if summary is not None:
        for place in summary['normalized']:
            if not place.startswith(b13.DETAIL + '!'):
                _add(found.counts, 'other_writer_zeros', 1)
                found.named.append(f'{name} {place} writer normalization')
    for key, pair in detail['unexpected'].items():
        before, after = pair
        impact = 2
        if key in ('Planning Metrics!B3', 'Planning Metrics!B25'):
            impact = 0
        elif key in ('Planning Metrics!B4', 'Planning Metrics!B26', 'Summary!B8', 'Report_Data!Q6'):
            impact = 1
        found.differ(name, 0, key, repr(before), repr(after), nightly.IMPACTS[impact])
    for key, change in ledger['unexpected'].items():
        found.differ(name, 0, key, 'release transfer', repr(change), nightly.IMPACTS[2])
    for key, pair in detail['named'].items():
        found.named.append(f'{name} {key} named report exception {pair!r}')
    for category in ('empty_as_blank', 'writer_normalizations'):
        for key in ledger[category]:
            found.named.append(f'{name} {key} {category}')
    for key, change in ledger['source_review'].items():
        found.changed_on_read.append(f'{name} {key}: {json.dumps(change, sort_keys=True)}')
    for key, count in fields.items():
        _add(found.compared_by_field, key, count)
    _add(found.compared_by_field, 'Conversion Detail literals', ledger['positions'])
    found.compared += fields.total() + ledger['positions']
    for key, value in expected.items():
        if key not in ('plan', 'differences'):
            _add(found.counts, key, value)
    found.counts['differences'] = found.differing
    _add(found.counts, 'unused', ledger['unused'])
    _add(found.counts, 'plans', 1)
    found.counts['compared'] = found.compared


def verdict(shard: int, of: int, limit: float) -> nightly_parity.Measured:
    """Run four ordinary controls and the deliberately reverted B26 formula."""
    return _run(shard, of, limit, _verdicts)


def _recorded(name: str) -> Any:
    """Read entered values from the tracked Texas source, independently of the candidate copy."""
    import shown_verdict as shown

    plan = shown.load_plan_inputs(shown.base_population.baseline.WORKBOOK, overrides=shown.overrides(name))
    if (plan.values[53], plan.values[36]) != CASES[name]:
        raise ValueError(f'{name}: wrong Texas control.')
    return plan


def _read(found: nightly_parity.Measured, name: str, plan: Any, file: Path) -> None:
    """Read every typed token against the independently entered household."""
    import engine_fixture
    import nightly_base_plan

    count = nightly_base_plan._loaded(found, name, file, engine_fixture.base_blocks(plan))
    _add(found.counts, 'read', count)


def _verdicts(found: nightly_parity.Measured, book: Path, release: Path, root: Path) -> None:
    """Use a clean profile, copy and observation folder for each real CalculatePlan."""
    import shown_verdict as shown

    # Capture before the observer reloads the sheet reader. No save or recalculation in between.
    commands = ['call CalculatePlan', ' '.join(('capture', 'shown', *shown.AREAS)), 'inputs loaded.txt']
    for name in CASES:
        work = root / name
        work.mkdir()
        plan, profile, folder = work / 'plan.xlsm', work / 'profile', work / 'receipt'
        shown.write_values(book, plan, shown.overrides(name))
        if name == 'mutant':
            shown.legacy_copy(plan, work / 'legacy.xlsm')
            plan = work / 'legacy.xlsm'
        shown.verify_engine_candidate(plan)
        inputs = _recorded(name)
        view, path = shown.base_population.price(inputs)
        _require_done(shown.parity.create_profile(profile))
        shown.install(profile)
        result = shown.calc.run_commands(profile, plan, folder, commands, limit=420)
        _require_done(result.outcome)
        _read(found, name, inputs, folder / 'loaded.txt')
        if len(result.results) != 1 or not result.results[0].startswith('call CalculatePlan -> done|'):
            raise ValueError(f'{name}: publication failed: {result.results}')
        shown.base_population.check_zero_notice(result.results[0], view.negative_zeros)
        _, cells = shown.parse((folder / 'shown.txt').read_text('ascii').splitlines(), shown.AREAS)
        _shown(found, name, path, cells)


def _shown(found: nightly_parity.Measured, name: str, path: Any, cells: dict[tuple[str, str], Any]) -> None:
    """Check every live year, then every reader, including the intentionally wrong age."""
    import engine_fixture as fixture
    import nightly_parity as nightly
    import shown_verdict as shown

    start = found.differing

    def observe(sheet: str, address: str, expected: Any, impact: int, year: int = 0) -> None:
        """Record a typed comparison including the sign of a numeric zero."""
        key = f'{sheet}!{address}'
        actual = cells.get((sheet, address))
        found.compared += 1
        _add(found.compared_by_field, key, 1)
        if fixture.encode_cell(actual) != fixture.encode_cell(expected):
            found.differ(name, year, key, repr(expected), repr(actual), nightly.IMPACTS[impact])

    observe('Engine_State', 'B2', 'current', 0)
    observe('Report_Data', 'Q2', len(path.years) + 1, 2)
    for row, y in enumerate(path.years, 5):
        observe('Funding_Detail', f'A{row}', y.year, 2, y.year)
        observe('Funding_Detail', f'M{row}', float(y.short), 0, y.year)
        observe('Projection', f'BR{row + 1}', y.nominal_shortfall, 2, y.year)
    subs = sum(1 for y in path.years if y.unfunded and 0 < y.nominal_shortfall < .01)
    if subs:
        observe('Funding_Detail', 'N5', 'shortfall under one cent', 0)
    position, year = next(((i, y.year) for i, y in enumerate(path.years, 2) if y.short), (0, None))
    expected = shown.readers(path.years[-1].age, position, year, path.first_failure_age)
    if name == 'mutant':
        expected = shown.readers(37, 3, 2028, 37)
    for (sheet, address), value in expected.items():
        observe(sheet, address, value, 0 if address in ('B25', 'B3') else 1)
    message = cells.get(('Summary', 'B9'))
    prefix = name in ('subcent', 'following')
    found.compared += 1
    _add(found.compared_by_field, 'Summary!B9', 1)
    if not isinstance(message, str) or not message or message.startswith('Less than $0.01') != prefix:
        found.differ(name, 0, 'Summary!B9', f'nonempty text, sub-cent prefix {prefix}', repr(message),
                     nightly.IMPACTS[0])
    if found.differing == start:
        found.named.append(shown.check(cells, path, name))
    _add(found.counts, 'plans', 1)
    _add(found.counts, 'years', len(path.years))
    _add(found.counts, 'subcent_unfunded', subs)
    _add(found.counts, 'mutants', int(name == 'mutant'))
    found.counts['compared'] = found.compared

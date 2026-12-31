"""Nightly Calc product states. Six independent workers own disjoint cases on one candidate.

Count cases, live state checkpoints, reader edits/restores and typed reads separately.
Comparisons count complete assertions (including whole-ledger rollback), never inferred
cell counts. Native Excel owns five further tests. Calc earns no credit for those.
"""
from __future__ import annotations

from collections import Counter
from collections.abc import Iterator, Mapping, Sequence
from contextlib import contextmanager
from hashlib import sha256
import json
import os
from pathlib import Path
import re
from tempfile import TemporaryDirectory
import time
from typing import Any, TYPE_CHECKING
import unittest
from unittest.mock import patch
from zipfile import ZipFile

import nightly_base_plan

if TYPE_CHECKING:
    from nightly_parity import Measured

ROLES = ('base', 'controls', 'reader', 'market', 'comparison', 'view')
SHARDS = len(ROLES)
PINS = dict(cases=98, checkpoints=94, reader_probes=62, sessions=12, read=54600, changed_on_read=1, compared=250)
READ_CHANGES = ('context Plan!R38C1: n 1 0 0 0 -> n 0 0 0 0',)
NATIVE = ('logical-value-replaced-by-its-text-turns-stale', 'seventeen-digit-entry-makes-context-error',
          'pasted-17-digit-input-is-invalid', 'save-and-reopen-stays-current', 'second-workbook-open-and-active')
METHODS = {
    'base': ('base_success plan_input_edit_turns_stale law_edit_turns_stale market_setting_edit_keeps_base_current '
             'base_stops_before_write write_fails_and_restores restore_brings_back_blank_cells restore_fails_too '
             'stopped_write_is_not_current second_request_is_busy inputs_not_ready_is_invalid status_precedence').split(),
    'controls': ('subnormal_ledger_value_is_refused input_changes_during_run written_result_must_show_current '
                 'ledger_negative_zero_written_as_zero input_cell_error_is_named input_negative_zero_context '
                 'formula_in_a_result_range_is_refused entry_literal_replaced_by_equal_formula '
                 'over_long_text_makes_context_invalid derived_share_cell_calculates input_above_cap_is_refused '
                 'calculate_count_per_run review_year review_state_withholds_later_years '
                 'stale_state_shows_no_ungreyed_ledger_figure review_seam_absent_from_product '
                 'packager_refuses_both_runners candidate_never_reaches_release shown_verdict_and_age_from_engine').split(),
    'reader': ['reader_refusal_parity'],
}
# The verification job has only the standard library. The workers check these receipt keys
# against the live producers before executing any scenario.
TAGS = {
    'base': 'fresh base risk law undo edited read compute cancel write0 write1 write3 write6 write7 '
            'write8 write9 short restore recover1 break1 recover7 break7 recover9 break9 retry invalid '
            'cap normal',
    'market': 'base first edit undo between last compute change slots rollback lost retry return abandon '
              'final',
    'comparison': 'refused initial market edit changed read pricing grid commit limit write rollback lost retry '
                  'mixed abandon recover again undo explicit text error-age error-limit above bad-limit zero',
    'view': 'base missing first fixed badcode badtype selected read cancel compute review invalidstage '
            'invalidboundary clear grid rollback lost stress abandon recover edit stale rebatch final '
            'tamper',
}
PROBES = ('logical guard-text stress-years guard-fraction stress-text stress-order basis pairs-text pair-count seed '
          'selector jurisdiction filing age retirement-age age-formula title blank-pay care survivor year fee medical fee-range '
          'history history-income history-year end pay fraction inflation outside roth taxable single cap '
          'extra-expense missing-year expense-year expense-text expense fund-text fund-income fund-twice '
          'fund-unknown fund-missing mix-total mix-choice fund-formula fund-order withdrawal-zero reference-zero '
          'start-age claim-age staged staged-formula source birth-years-overlap birth-years-order birth-year-part '
          'claim-age-reached medicare-age').split()
TRANSACTIONS = ('market', 'comparison', 'view')
SESSIONS = {'base': ['base'], 'controls': ['faults', 'context', 'review', 'shown'],
            'reader': [f'group-{i}' for i in range(4)], **{role: [role] for role in TRANSACTIONS}}
JOINS = {'base': ('full', 'short'), 'controls': (), 'reader': (), 'market': ('one', 'first', 'retry'),
         'comparison': ('one', 'first'), 'view': ('one', 'first', 'retry')}


def refusals(side: str) -> dict[str, int]:
    """Count refusal witnesses by identity, after the producer verified the exact site and text."""
    import reader_refusal_census_live as live
    return {case.name: 1 for case in live.PROBES if getattr(case, side) != live.VALID}


def cases(role: str) -> list[str]:
    """The base checkpoint sequence is already owned by the base tests."""
    return METHODS[role] if role in METHODS else TAGS[role].split()


def fields(role: str) -> dict[str, int]:
    """One comparison per completed contract, state, reader edit and restoration."""
    result = {f'ProductState.{name}': 1 for name in METHODS.get(role, [])}
    result.update({f'{role}.{tag}': 1 for tag in TAGS.get(role, '').split()})
    if role == 'reader':
        result.update({f'reader.{step}.{name}': 1 for name in PROBES for step in ('edit', 'restore')})
    return result


def expected(role: str) -> dict[str, int]:
    """Each fresh session dumps the six base blocks. Three also dump Market, with a fourth dump on ViewPath."""
    sessions = len(SESSIONS[role])
    market_reads = {'market': 1, 'comparison': 1, 'view': 2}.get(role, 0)
    return dict(cases=len(cases(role)), checkpoints=len(TAGS.get(role, '').split()),
                reader_probes=62 if role == 'reader' else 0, sessions=sessions,
                read=3406 * sessions + 3432 * market_reads, changed_on_read=int(role == 'controls'),
                compared=len(fields(role)))


def inventory() -> None:
    """Refuse missing, duplicated, newly added or silently reassigned cases."""
    import product_state_receipts as proof
    import reader_refusal_census_live as live
    import test_engine_product_state as contract

    proof.inventory()
    if (any(proof.TAGS[role] != tags for role, tags in TAGS.items())
            or [p.name for p in live.PROBES] != PROBES):
        raise ValueError('Product checkpoint or reader partition changed.')
    methods = [f'test_{name}' for names in METHODS.values() for name in names]
    methods.extend('test_' + name.replace('-', '_') for name in NATIVE)
    if contract.NATIVE != NATIVE or sorted(methods) != unittest.TestLoader().getTestCaseNames(contract.ProductState):
        raise ValueError('ProductState membership changed.')
    if (len(live.PROBES) != 62 or set(refusals('python')) != set(PROBES) - {'fund-order'} or refusals('python') != refusals('vba')
            or sum((Counter(expected(role)) for role in ROLES), Counter()) != PINS):
        raise ValueError('Product state coverage changed.')


def parts_digest(book: Path) -> str:
    """Mirror same_parts. Ignore ZIP envelopes only, preserving order and all metadata parts."""
    with ZipFile(book) as archive:
        names = archive.namelist()
        if not names or len(names) != len(set(names)):
            raise ValueError('Missing or duplicated product components.')
        digest = sha256()
        for name in names:
            digest.update(name.encode() + b'\0' + sha256(archive.read(name)).digest())
        return digest.hexdigest()


def manifest(role: str, identity: Mapping[str, str], joins: Mapping[str, str]) -> str:
    """Keep the original package hash even across equivalent repacks."""
    return json.dumps(dict(role=role, **identity, joins=joins, cases=cases(role), sessions=SESSIONS[role],
                           excel_only=NATIVE), sort_keys=True)


def verify_receipts(receipts: Sequence[Mapping[str, Any]]) -> None:
    """Validate the exact shard partition and match product, household and market identities across workers."""
    try:
        _verify(receipts)
    except (KeyError, TypeError, IndexError, AttributeError) as exc:
        raise ValueError(f'Incomplete product state receipt: {exc}') from exc


def _verify(receipts: Sequence[Mapping[str, Any]]) -> None:
    """A green shard must carry both its independently balanced counters and its own case list."""
    from nightly_parity import shard_state

    if sorted(r['shard'] for r in receipts) != list(range(1, SHARDS + 1)):
        raise ValueError('Missing or duplicated product shards.')
    shared: dict[str, str] = {}
    for row in receipts:
        role = ROLES[row['shard'] - 1]
        refused = {name: 1 for name in PROBES if name != 'fund-order'} if role == 'reader' else {}
        if (row['suite'] != 'product-states' or row['of'] != SHARDS or row['state'] != 'pass'
                or shard_state(dict(row))[0] != 'pass' or row['failures'] or row['counts'] != expected(role)
                or row['compared_by_field'] != fields(role)
                or row['compared'] != len(fields(role)) or row['refused_python'] != refused
                or row['refused_vba'] != refused or tuple(row['changed_on_read']) != (
                    READ_CHANGES if role == 'controls' else ()) or len(row['named']) != 1):
            raise ValueError(f'{role}: incomplete or reassigned product evidence.')
        data = json.loads(row['named'][0])
        if not isinstance(data, dict) or not isinstance(data.get('joins'), dict):
            raise ValueError(f'{role}: missing product manifest.')
        ids = {key: data.get(key) for key in ('archive', 'parts', 'build', 'tools')}
        joins = {key: data['joins'].get(key) for key in JOINS[role]}
        for key, digest in {**ids, **joins}.items():
            size = 40 if key == 'tools' else 64
            if (not isinstance(digest, str) or not re.fullmatch('[0-9a-f]{%d}' % size, digest)
                    or (key != 'archive' and shared.setdefault(key, digest) != digest)):
                raise ValueError(f'{role}: inconsistent {key} digest.')
        if row['named'] != [manifest(role, ids, joins)]:
            raise ValueError(f'{role}: changed product manifest.')
    if len({shared[k] for k in ('full', 'short', 'one')}) != 3 or shared['first'] == shared['retry']:
        raise ValueError('Base horizon or market seed change reused an old identity.')


def observe(found: Measured, session: str, path: Path, blocks: dict[str, Any]) -> int:
    """Compare raw input tokens. The context experiment deliberately sets D52 to minus zero after opening."""
    if session == 'context':
        rows = list(blocks['Plan'])
        rows[37] = [-0.]
        blocks = {**blocks, 'Plan': rows}
    return nightly_base_plan._loaded(found, session, path, blocks)


def script(name: str, commands: Sequence[str]) -> list[str]:
    """Add read-only dumps of the already loaded store, leaving the transaction sequence intact."""
    lines = list(commands)
    if name == 'context':
        from input_order import ROWS
        if lines.count(f'plan 4 {ROWS[38]} n 1 0 0 0') != 1 or lines[lines.index('witness') + 1] != 'inputs loaded.txt':
            raise ValueError('The signed-zero input experiment changed.')
        return lines
    if name in ('market', 'view') or name.startswith('group-'):
        return lines
    if name == 'comparison':
        lines.insert(lines.index('phases initial') + 1, 'inputs base-loaded.txt')
        lines.insert(lines.index('call CalculateMarket') + 1, 'inputs first-loaded.txt')
    else:
        lines.insert(lines.index('run 0 0' if name == 'base' else 'call CalculatePlan') + 1, 'inputs loaded.txt')
    return lines


def measure_inputs(found: Measured, name: str, plan: Path, folder: Path) -> int:
    """Recreate the input expectations from the opening sheet, independent of VBA results."""
    import engine_fixture as fixture
    import market_transaction as market

    inputs = market.load_plan_inputs(plan)
    blocks = fixture.base_blocks(inputs)
    if name not in TRANSACTIONS:
        return observe(found, name, folder / 'loaded.txt', blocks)
    read = observe(found, name + '-base', folder / 'base-loaded.txt', blocks)
    blocks['Market'] = fixture.plan_blocks(inputs, [float(inputs.values[14])])['Market']
    for tag in (('first', 'fixed') if name == 'view' else ('first',)):
        read += observe(found, f'{name}-{tag}', folder / f'{tag}-loaded.txt', blocks)
    return read


@contextmanager
def witnesses(found: Measured, role: str, book: Path, deadline: float) -> Iterator[None]:
    """Bound all subprocesses and require a matched fresh run, original input and transcript per profile."""
    import engine_parity as parity
    import engine_state_calc as calc
    import product_state_receipts as proof
    from nightly_parity import from_outcome

    setup, execute = parity.create_profile, calc.run_commands
    profiles: list[Path] = []
    sessions: list[str] = []
    found.counts.update(sessions=0, read=0)

    def budget(limit: float) -> float:
        """Reserve only remaining shard time for each process."""
        left = deadline - time.monotonic()
        if left <= 0:
            found.state, found.detail = 'timeout', 'No time left for the next product session.'
            raise RuntimeError(found.detail)
        return min(limit, left)

    def check(outcome: parity.Outcome) -> None:
        """Keep host failure classification even when unittest captures the exception."""
        if outcome.status != 'done':
            stop = from_outcome(outcome)
            found.state, found.detail = stop.state, stop.detail
            raise RuntimeError(found.detail)

    def create(profile: Path, *, limit: float = parity.PROFILE_LIMIT) -> parity.Outcome:
        """Reject shared or unused profiles."""
        if profile in profiles or len(profiles) != len(sessions):
            raise ValueError('Missing session or reused Calc profile.')
        outcome = setup(profile, limit=budget(limit))
        check(outcome)
        profiles.append(profile)
        return outcome

    def run_commands(profile: Path, workbook: Path, folder: Path, commands: Sequence[str], *,
                     limit: float = calc.RUN_LIMIT) -> calc.StateRun:
        """Observe actual committed typed inputs with the product driver, before the producer removes scratch."""
        if profiles[len(sessions):] != [profile] or folder.exists():
            raise ValueError('Missing fresh product execution directory or profile.')
        name = SESSIONS[role][len(sessions)]
        driver = (profile / 'user/basic/Standard/EngineStateDriver.xba').read_text()
        if 'EngineSheetRead_Load' in driver or 'EngineInputs_BlockTotal' not in driver:
            raise ValueError('Input evidence must come from the original action, without a reader reload.')
        lines = script(name, commands)
        original = sha256(workbook.read_bytes()).digest()
        result = execute(profile, workbook, folder, lines, limit=budget(limit))
        check(result.outcome)
        logged, _, _ = proof.execution(folder, workbook.name, lines)
        if (tuple(logged) != result.results or not logged
                or sha256((folder / workbook.name).read_bytes()).digest() != original):
            raise ValueError(f'{name}: wrong source or transcript.')
        # The first reader group edits only a market literal, intentionally invalid for a full Python read.
        plan = book if role == 'reader' else workbook
        found.counts['read'] += measure_inputs(found, name, plan, folder)
        sessions.append(name)
        found.counts['sessions'] += 1
        return result

    with patch.object(parity, 'create_profile', create), patch.object(calc, 'run_commands', run_commands):
        yield
    if sessions != SESSIONS[role] or len(profiles) != len(sessions):
        raise ValueError('Missing live session.')


def reader_groups(book: Path, root: Path) -> None:
    """Run all 61 real edits and restorations. A mapping-only census cannot satisfy this lane."""
    import product_state_receipts as proof
    import reader_refusal_census_live as live
    import test_product_reader_groups as groups

    for i in range(4):
        group = root / f'group-{i}'
        live.exercise(book, group, cases=groups.probes(str(i)))
        proof.check_driver(group / 'profile', 'reader', nightly=True)


def product_cases(book: Path, root: Path, role: str) -> None:
    """Run the original tests by name on this candidate, failing on skips or abbreviated runs."""
    import engine_candidate_workbook as candidate
    import product_state_receipts as proof
    import reader_refusal_census_live as live
    import test_engine_product_state as contract

    reader = root / 'readers'
    commands = live.commands

    def opening(source: Path, probes: Sequence[live.Probe]) -> list[str]:
        """Add a base input witness before any edit. The collector reconstructs the same script."""
        lines = commands(source, probes)
        if lines[0] != 'run 0 0':
            raise ValueError('No opening base plan in reader group.')
        return [lines[0], 'inputs loaded.txt', *lines[1:]]

    paths = {'ENGINE_PRODUCT_EVIDENCE': str(root / 'product'), 'ENGINE_READER_EVIDENCE': str(reader)}
    with (patch.dict(os.environ, paths), patch.object(candidate, 'candidate', return_value=book),
          patch.object(live, 'commands', opening),
          patch.object(proof.readers, 'collect', wraps=proof.readers.collect) as collect):
        if role == 'reader':
            reader_groups(book, reader)
        cases = [contract.ProductState('test_' + name) for name in METHODS[role]]
        for case in cases:
            case.nightly = True
        suite = unittest.TestSuite(cases)
        result = unittest.TestResult()
        result.failfast = True
        suite.run(result)
        if role == 'reader':
            collect.assert_called_once_with(book, [reader / f'group-{i}' for i in range(4)])
    if (result.testsRun != len(METHODS[role]) or not result.wasSuccessful() or result.skipped
            or result.expectedFailures):
        raise ValueError(f'{role}: incomplete product tests {result!r} '
                         f'{result.errors or result.failures or result.skipped or result.expectedFailures}')


def digest(values: Sequence[str]) -> str:
    """Hash a length-preserving list of committed identity components."""
    return sha256(json.dumps(list(values)).encode()).hexdigest()


def checkpoints(book: Path, root: Path, role: str) -> dict[str, str]:
    """Check original scripts, driver, source, protection and saved markers, then bind the inter-worker joins."""
    import conversion_transaction as compare
    import market_transaction as market
    import product_cases as base
    import product_state_receipts as proof
    import view_transaction as view
    from workbook_formulas import FormulaView

    if role not in TAGS:
        return {}
    lane = market if role == 'market' else view
    path = root / 'product/states' if role == 'base' else root
    folder = path / 'captured'
    with FormulaView(book) as sheets:
        flags = 'protected ' + '1' * len(sheets.sheetnames)
    if role == 'base':
        proof.artifacts(path, role, book, script(role, base.commands()), flags, nightly=True)
        return {key: digest(proof.chunks(proof.snapshot(folder, tag, base.AREAS)[1]))
                for key, tag in (('full', 'base'), ('short', 'short'))}
    with TemporaryDirectory() as scratch:
        plan = Path(scratch) / 'plan.xlsm'
        market.plan_copy(book, plan)
        commands = compare.commands(market.AREAS) if role == 'comparison' else lane.commands()
        proof.artifacts(path, role, plan, script(role, commands), flags, nightly=True)
    if role == 'comparison':
        step = next(s for s in compare.STEPS if s.tag == 'market')
        first = proof.snapshot(folder, 'market', compare.areas(step, market.AREAS))[1]
    else:
        first = proof.snapshot(folder, 'first', lane.AREAS)[1]
        for tag in lane.SAVES:
            proof.saved(folder, tag, proof.snapshot(folder, tag, lane.AREAS)[1], path=role == 'view')
    proof.agree(first, first)
    joined = {'one': digest(proof.chunks(first)), 'first': digest([str(first[market.LIVE])])}
    if role != 'comparison':
        tag = 'retry' if role == 'market' else 'rebatch'
        retry = proof.snapshot(folder, tag, lane.AREAS)[1]
        proof.agree(retry, retry)
        if proof.chunks(first) != proof.chunks(retry):
            raise ValueError('A seed edit changed the committed base identity.')
        joined['retry'] = digest([str(retry[market.LIVE])])
    return joined


def run(shard: int, of: int, limit: float) -> Measured:
    """Exercise one bounded partition. Keep read diagnostics even when a subsequent assertion fails."""
    import conversion_transaction as compare
    import engine_candidate_workbook as candidate
    import engine_quote_fixture as quote
    import market_transaction as market
    import view_transaction as view
    from nightly_parity import Measured

    if of != SHARDS or not 1 <= shard <= SHARDS:
        raise ValueError('Unexpected product state partition.')
    if limit <= 0:
        return Measured(state='timeout', detail='No time for product state checks.')
    role = ROLES[shard - 1]
    found = Measured()
    deadline = time.monotonic() + limit
    try:
        inventory()
        tree, tools = candidate.tree_hash(), quote.tools_tree()
        if tools.endswith('+uncommitted'):
            raise ValueError('Uncommitted tools tree.')
        book = candidate.candidate()
        identity = dict(build=tree, tools=tools, archive=sha256(book.read_bytes()).hexdigest(), parts=parts_digest(book))
        market.verify_engine_candidate(book)
        with TemporaryDirectory(prefix='nightly-states-') as temp:
            root = Path(temp).resolve()
            with witnesses(found, role, book, deadline):
                if role in METHODS:
                    product_cases(book, root, role)
                else:
                    producers = {'market': market, 'comparison': compare, 'view': view}
                    producers[role].run(book, root)
            joins = checkpoints(book, root, role)
        if ((tree, tools) != (candidate.tree_hash(), quote.tools_tree())
                or sha256(book.read_bytes()).hexdigest() != identity['archive']):
            raise ValueError('Source candidate or inputs changed.')
        found.named.append(manifest(role, identity, joins))
        if role == 'reader':
            found.refused_python, found.refused_vba = refusals('python'), refusals('vba')
        found.compared_by_field = fields(role)
        found.compared = sum(found.compared_by_field.values())
        found.counts.update(cases=len(cases(role)), compared=found.compared,
                            checkpoints=len(TAGS.get(role, '').split()),
                            reader_probes=len(PROBES) if role == 'reader' else 0)
        if found.counts['read'] != expected(role)['read']:
            raise ValueError(f'{role}: wrong number of typed inputs.')
        if time.monotonic() > deadline:
            found.state, found.detail = 'timeout', f'{role} exceeded the shard budget.'
    except Exception as error:
        if found.state == 'pass':
            # A producer may fail downstream on the same unexpected loaded token. Preserve N11 attribution.
            expected_changes = READ_CHANGES if role == 'controls' else ()
            found.state = 'read-changed' if Counter(found.changed_on_read) - Counter(expected_changes) else 'error'
            found.detail = f'{role}: {type(error).__name__}: {error}'
    found.counts['changed_on_read'] = len(found.changed_on_read)
    return found

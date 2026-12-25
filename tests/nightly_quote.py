"""Two same-run K-4 comparisons for nightly parity.

1. Every recorded quote plus the constructed years, then exact input-cap edges.
2. Recorded years with VBA assembling the chained vector, then decimal probes.

The PR standing sample, policy suite and mutation campaign have their own gates. Neither
nightly shard reads earlier results. The isolated and chained case positions seed the
requests, so each shard builds the recorded years in their original order before grouping.
"""

from __future__ import annotations

from collections.abc import Iterator
from dataclasses import replace
from hashlib import file_digest
from itertools import groupby
import math
from pathlib import Path
import re
from tempfile import TemporaryDirectory
import time
from typing import TYPE_CHECKING

import engine_chained_fixture as chain
import engine_fixture as fixture
import engine_parity as parity
import engine_quote_fixture as quote
import review_seam
import test_engine_quote_parity as contract
from risk_engine.facts import plan_facts
from risk_engine.money_cap import InputAboveCap
from risk_engine.plan_inputs import PlanInputs

if TYPE_CHECKING:
    from nightly_parity import Measured

# Additional comparisons beside the two primary answer ledgers are the chained vector,
# complete second answers, one purity flag per case, cap decisions and decimal records.
PINS = dict(compared=4_148_688, cases=4421, households=55, requests=164069, values=3363749,
            refused=14213, places=490274, replayed=13986, again_values=288498, purity=4421,
            self_check_flags=0, cap_cases=9, cap_refused=5, percents=748, digits=989)
CHAIN_STATUSES = {'answered': 74201, 'DrawAboveCapacity': 4797, 'BadSide': 2195}
CAP_CASES = (1e12, -1e12, 1e12 + 1, -1e12 - 1, math.nan, 8e12, -8e12, 8e12 + 1, -8e12 - 1)
Key = tuple[int, int, int, int]
Rows = dict[Key, float]


def _note(found: Measured, text: str) -> None:
    """Name structural mismatches while bounding receipt size."""
    from nightly_parity import FIRST
    if len(found.named) < FIRST:
        found.named.append(text)


def _add(counts: dict[str, int], name: str, amount: int = 1) -> None:
    """Accumulate a receipt counter."""
    counts[name] = counts.get(name, 0) + amount


def _value(found: Measured, path: str, year: int, field: str, expected: str, actual: str) -> None:
    """Compare an exact decimal line, a named status or canonical float.hex text."""
    found.compared += 1
    _add(found.compared_by_field, field)
    if expected != actual:
        from nightly_parity import IMPACTS, shown
        impact = None
        # Plain dollars and the two corresponding local amounts use the displayed-value rule.
        if field in (*quote.QUOTE_FIELDS[1:43], 'Quote!distance', 'Quote!change_distance'):
            a, b = float.fromhex(expected), float.fromhex(actual)
            impact = IMPACTS[3] if shown(a, 0) != shown(b, 0) else (
                IMPACTS[4] if shown(a, 2) != shown(b, 2) else IMPACTS[5])
        found.differ(path, year, field, expected, actual, impact)


def _lines(found: Measured, file: Path, separator: str = ' ') -> dict[str, str]:
    """Read a labelled answer once. Duplicate keys cannot overwrite their first answer."""
    rows = {}
    for line in file.read_text('ascii').splitlines():
        key, text = line.split(separator, 1)
        if key in rows:
            found.repeated += 1
            _note(found, f'repeated {file.name} {key}')
        else:
            rows[key] = text
    return rows


def _compare_text(found: Measured, field: str, expected: dict[str, str], actual: dict[str, str]) -> None:
    """Keep absence and unrequested records distinct from value differences."""
    for name, wanted in expected.items():
        if name not in actual:
            found.missing += 1
            _note(found, f'missing {field} {name}')
        else:
            _value(found, name, 0, field, wanted, actual[name])
    for name in actual.keys() - expected.keys():
        found.extra += 1
        _note(found, f'extra {field} {name}')


def decimals(found: Measured, folder: Path) -> None:
    """Check every owner percentage and every shortest-decimal digit/exponent pair."""
    for name in ('percents', 'digits'):
        expected = _lines(found, folder / f'{name}_expected.txt')
        actual = _lines(found, folder / f'{name}_actual.txt')
        _compare_text(found, f'Quote!{name}', expected, actual)
        found.counts[name] = len(expected)


def _cases(file: Path, found: Measured, count: int) -> Iterator[Rows]:
    """Stream just one case at a time, regardless of field order within each case."""
    with file.open(encoding='ascii') as stream:
        grouped = groupby((line.split() for line in stream), key=lambda parts: int(parts[0]))
        item = next(grouped, None)
        for index in range(1, count + 1):
            rows: Rows = {}
            if item is not None and item[0] == index:
                for tokens in item[1]:
                    key = index, int(tokens[1]), int(tokens[2]), int(tokens[3])
                    value = fixture.decode(tokens[4:])
                    if key in rows:
                        found.repeated += 1
                        _note(found, f'repeated {file.name} {key}')
                    else:
                        rows[key] = value
                item = next(grouped, None)
            yield rows
        if item is not None:
            raise ValueError(f'Unexpected or out-of-order case {item[0]} in {file.name}.')


def _status(value: float) -> str:
    """An unrecognized refusal must never be grouped with an answer."""
    if value == 0:
        return 'answered'
    if value.is_integer() and int(value) in quote.STATUS_NAMES:
        return quote.STATUS_NAMES[int(value)]
    return f'unknown {value.hex()}'


def _compare_case(found: Measured, label: str, expected: Rows, actual: Rows, part: str) -> None:
    """Gate every wire key, including refusals allowed only by the non-nightly checker."""
    match = re.search(r' (\d{4}) #', label)
    year = int(match[1]) if match else 0
    if part == 'values':
        for rows, refused in ((expected, found.refused_python), (actual, found.refused_vba)):
            for (_, _, _, field), value in rows.items():
                if field == quote.FIELD['status'] and value:
                    _add(refused, _status(value))
    for key, number in expected.items():
        _, change, request, pos = key
        field = ('Chain!' + chain.place_name(request) if part == 'places' else quote.QUOTE_FIELDS[pos - 1])
        if key not in actual:
            found.missing += 1
            _note(found, f'missing {part} {label} {key} {field}')
            continue
        path = f'{label} {part} request {request} change {change}'
        _value(found, path, year, field, number.hex(), actual[key].hex())
    for key in actual.keys() - expected.keys():
        found.extra += 1
        _note(found, f'extra {part} {label} {key}')
    _add(found.counts, part, len(expected))


def measure_folder(found: Measured, folder: Path, *, chained: bool) -> None:
    """Compare one isolated ledger or one chained household, with complete I3 and I6 coverage."""
    names = (folder / 'names.txt').read_text('ascii').splitlines()
    _add(found.counts, 'cases', len(names))
    groups = [_cases(folder / filename, found, len(names)) for filename in ('expected.txt', 'actual.txt', 'again.txt')]
    for name, expected, actual, again in zip(names, *groups, strict=True):
        _compare_case(found, name, expected, actual, 'values')
        repeat = {key: value for key, value in expected.items() if key[2] % 10 == 0}
        _compare_case(found, name, repeat, again, 'again_values')
        _add(found.counts, 'replayed', sum(key[3] == quote.FIELD['status'] for key in repeat))
        _add(found.counts, 'self_check_flags', sum(field == quote.FIELD['self_check'] and v != 0.
                                                  for (_, _, _, field), v in expected.items()))
        _add(found.counts, 'requests', sum(key[3] == quote.FIELD['status'] for key in expected))
    purity = {str(i): '1' for i in range(1, len(names) + 1)}
    _compare_text(found, f'Quote!purity {folder.name}', purity, _lines(found, folder / 'purity.txt'))
    _add(found.counts, 'purity', len(names))
    if chained:
        _add(found.counts, 'households')
        vectors = [_cases(folder / filename, found, len(names)) for filename in ('vector_expected.txt', 'vector.txt')]
        for name, expected, actual in zip(names, *vectors, strict=True):
            _compare_case(found, name, expected, actual, 'places')


def cap_fixture(root: Path, inputs: PlanInputs) -> dict[str, str]:
    """Test the actual boundaries through ParityFacts. Only NaN needs its high-word injector."""
    folder = fixture.fixture_folder(root / 'refusals')
    expected = {}
    cases = []
    for i, value in enumerate(CAP_CASES):
        expense = abs(value) >= 8e12
        field = 'PlanInputs.one_offs[2030]' if expense else 'PlanInputs.values[12]'
        label = f'{field}/{value}'
        filename = f'edge-{i}.txt'
        blocks = fixture.plan_blocks(inputs, fixture.price_path(fixture.REFUSAL_HOUSEHOLD, inputs))
        case = fixture.RefusalCase(label, False, filename)
        if expense:
            blocks['OneOffs'] = [[2030., value]]
        elif math.isnan(value):
            case = replace(case, block=fixture.PLAN_BLOCK, row=12, value=value)
        else:
            blocks['Plan'][11] = [value]
        fixture.write_blocks(folder / filename, blocks)
        cases.append(case.line())
        try:
            changed = (replace(inputs, one_offs={2030: value}) if expense
                       else replace(inputs, values={**inputs.values, 12: value}))
            plan_facts(changed)
        except InputAboveCap as error:
            if field != error.field:
                raise ValueError(f'Wrong refused field {error.field}.') from error
            expected[label] = fixture.vba_wording(f'Error {fixture.ENGINE_ERROR}: {error}')
        else:
            expected[label] = 'none'
        if (expected[label] == 'none') != (abs(value) <= (8e12 if expense else 1e12)):
            raise ValueError(f'Wrong Python admission for {label}.')
    (folder / 'cases.txt').write_text(''.join(line + '\n' for line in cases), encoding='ascii')
    (root / 'households.txt').write_bytes(b'')
    fixture.write_manifest(root, fixture.Manifest('facts', fixture.fields_digest(fixture.FACT_FIELDS),
                                                 {'refusals': len(cases)}))
    return expected


def measure_caps(found: Measured, root: Path, expected: dict[str, str]) -> None:
    """Keep the one changed input named beside the kernel's generic refusal message."""
    actual = _lines(found, root / 'refusals' / 'actual.txt', ': ')
    _compare_text(found, 'Quote!cap_status', expected, actual)
    for rows, refused in ((expected, found.refused_python), (actual, found.refused_vba)):
        for name, text in rows.items():
            if text != 'none':
                _add(refused, 'InputAboveCap' if text.startswith('Error 20810: InputAboveCap:') else text)
                if rows is actual:
                    _note(found, f'{name}: {text}')
    found.counts.update(cap_cases=len(expected), cap_refused=sum(v != 'none' for v in expected.values()))


def _digest(file: Path) -> bytes:
    """Fingerprint an input or Python expectation without loading it into memory."""
    with file.open('rb') as handle:
        return file_digest(handle, 'sha256').digest()


def launch(profile: Path, folder: Path, limit: float, *, requests: int | None) -> parity.Outcome:
    """Use the existing unmodified macro entry and require fresh completion and answer count."""
    if limit <= 0:
        return parity.Outcome('timeout', 0., 'No time remains to run the next quote probe.')
    entry = parity.FACTS_ENTRY if requests is None else quote.QUOTE_ENTRY
    if requests is not None:
        quote.check_tree(quote.read_manifest(folder))
    held = {file: _digest(file) for file in folder.rglob('*') if file.is_file()}
    outcome = parity.run_macro(profile, entry, {parity.FOLDER_VARIABLE: str(folder)}, limit=limit,
                               started=folder / 'started.txt', done=folder / 'done.txt')
    if outcome.status == 'done' and not outcome.detail:
        for file, expected in held.items():
            if not file.is_file() or _digest(file) != expected:
                raise ValueError(f'Changed quote fixture {file.relative_to(folder)}.')
        markers = {'started': 'started', 'done': 'done'}
        if requests is not None:
            markers['answered'] = str(requests)
        if (folder / 'error.txt').exists() or any((folder / f'{k}.txt').read_text('ascii').strip() != v
                                                  for k, v in markers.items()):
            raise ValueError(f'Incomplete {folder.name} quote run.')
    return outcome


def _check(value: object, expected: object, part: str) -> None:
    """Fail explicitly if the same-run Python population no longer matches its frozen contract."""
    if value != expected:
        raise ValueError(f'Changed {part}: expected {expected}, got {value}.')


def run(shard: int, of: int, limit: float) -> Measured:
    """Compare all isolated or chained requests under one deadline, without a retry or skip."""
    from nightly_parity import Measured, from_outcome

    if of != 2 or shard not in (1, 2) or not math.isfinite(limit) or limit <= 0:
        raise ValueError('Quote requires two shards and a finite positive time limit.')
    deadline = time.monotonic() + limit
    manifest = {'tools_tree': quote.tools_tree()}
    if not re.fullmatch('[0-9a-f]{40}', manifest['tools_tree']):
        raise ValueError('A clean tools tree is required.')
    with TemporaryDirectory(prefix='nightly-quote-') as tmp:
        root = Path(tmp).resolve()
        profile = root / 'profile'
        created = parity.create_profile(profile, limit=min(limit, parity.PROFILE_LIMIT))
        if created.status != 'done':
            return from_outcome(created)
        if created.detail:
            return Measured(state='error', detail=created.detail)
        modules = parity.loader_sources()
        review_seam.assert_unarmed(modules)
        parity.install_profile(profile, modules)
        found = Measured()
        pairs: list[tuple[float, float]] = []
        recorded = quote.capture(pairs=pairs if shard == 2 else None)
        households = fixture.fixture_households()
        folder = root / 'main'
        if shard == 1:
            cases = quote.build([*recorded, *quote.constructed(recorded)])
            counts = quote.write_fixture(folder, cases)
            _check(counts, contract.END_STATE_COUNTS, 'isolated population')
            plans = [folder]
            statuses = contract.END_STATE_STATUSES
        else:
            cases = quote.build(recorded)
            _check(quote.write_fixture(root / 'digest', cases), contract.POPULATION, 'recorded population')
            _check(quote.outputs_digest(root / 'digest'), contract.POPULATION_DIGEST, 'I8 digest')
            selected = chain.chained_cases(cases, households)
            counts = chain.write_fixture(folder, selected, households)
            _check(counts, contract.END_STATE_CHAINED, 'chained population')
            plans = [folder / name for name in selected]
            statuses = CHAIN_STATUSES
        outcome = launch(profile, folder, deadline - time.monotonic(), requests=counts['requests'])
        if outcome.status != 'done':
            return from_outcome(outcome)
        if outcome.detail:
            return Measured(state='error', detail=outcome.detail)
        for plan in plans:
            measure_folder(found, plan, chained=shard == 2)
        _check(found.refused_python, {k: n for k, n in statuses.items() if k != 'answered'}, 'refusal counts')
        found.counts['refused'] = sum(found.refused_python.values())
        for name in ('requests', 'cases', 'values', 'refused', 'households', 'places'):
            _check(found.counts.get(name, 0), counts.get(name, 0), name)
        extra = root / ('caps' if shard == 1 else 'decimal')
        if shard == 1:
            expected = cap_fixture(extra, households[fixture.REFUSAL_HOUSEHOLD])
        else:
            written = quote.write_fixture(extra, [], pairs, quote.digit_values())
            _check(written, dict(cases=0, requests=0, values=0, refused=0, percents=contract.PERCENTS,
                                 digits=contract.DIGITS), 'decimal population')
        outcome = launch(profile, extra, deadline - time.monotonic(), requests=None if shard == 1 else 0)
        if outcome.status != 'done' or outcome.detail:
            found.state = from_outcome(outcome).state if outcome.status != 'done' else 'error'
            found.detail = f'{extra.name}: {outcome.status} {outcome.detail}'
            found.counts['compared'] = found.compared
            return found
        if shard == 1:
            measure_caps(found, extra, expected)
        else:
            decimals(found, extra)
        quote.check_tree(manifest)
        found.counts['compared'] = found.compared
        if time.monotonic() > deadline:
            found.state, found.detail = 'timeout', 'Quote shard exceeded its end-to-end time limit.'
        return found

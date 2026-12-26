"""The opening mode of the VBA funding harness (unit K-5e): a plan year opened from VBA's own facts, with Python's answers.

Design ``r3/design-k5.md`` section 8, row K-5e, and section 5, test 7 (the chained leg) up to the selection. Each
household of the facts fixture (``engine_fixture.fixture_households``, the four with confirmed payroll included) runs
its base path (path 0, the entered inflation rate) in Python's ``AnnualModel``, watched. VBA loads the household's
inputs, builds its own facts and policy (K-3, K-4a), starts the run from its own opening facts
(``EngineYear_Start``) and checks that state against Python. Later years take their state from Python. Each year applies
the loop's SEPP rule, opens the year (``EngineYear_Open``: the surcharge, the Roth access, the payroll branch and every
tax and funding input), assembles the facts vector and selects the year's request (``EngineYear_Select``: K-5d's
check, passes, settlement and posting). Posting the year into the next year's state is K-5f's; until then the state
at the top of each year comes from Python. No expected value is committed (parity rule 3).

The folder: ``state_law.txt`` and ``constants.txt`` (the Roth layers' closeness, then the seven constants of the facts
vector's exact transport), ``households.txt``, and for each household its ``inputs.txt`` and ``state.txt`` (as the
chained quote leg writes them) and ``years.txt``: ``count m``, then per plan year a ``year`` line (its calendar year,
its number in the run, its plan year) and a ``state`` line (the state at the top of the year, ``STATE_PLACES`` then
the conversion history's pairs). ``expected.txt`` and ``actual.txt`` hold ledger lines ``pass item year field value``
of ``OPENING_FIELDS``: each household's opening state under year 0 and item h (the household's number); each year's
SEPP balance after the rule, surcharge, seasoned conversions, layer count and access layers (item k), every place of
its facts vector (item = place) and its answer as the funding mode writes it (its own answer under pass 0, its last
pass's walk under that pass's number), under the year's number in the run; the constants under year 0.
"""

from __future__ import annotations

import re
import sys
from collections import Counter
from collections.abc import Iterable, Mapping, Sequence
from copy import deepcopy
from dataclasses import dataclass
from functools import cache
from pathlib import Path
from typing import Any
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'tools'))

import engine_funding_export as export  # noqa: E402
import engine_funding_years as years  # noqa: E402
import engine_quote_fixture as quote  # noqa: E402
from engine_fixture import Key, Manifest, encode, fixture_folder, plan_blocks, price_path, write_blocks  # noqa: E402
from engine_fixture import ledger_by_name, write_ledger, write_manifest  # noqa: E402
from parity_fields import ANNUAL_FIELDS, FIELDS, OPENING_FIELDS, STATE_PLACES, fields_digest  # noqa: E402
from risk_engine import annual, ledger as registry  # noqa: E402

MODE = 'opening'
# The places of the opening amounts in OPENING_FIELDS: the SEPP balance after the loop's rule, the surcharge, the
# seasoned conversions of each owner, the count of Roth access layers and each layer (item k), each place of the
# facts vector (item = place).
OPEN_NAMES = ('sepp_balance', 'surcharge', 'seasoned_1', 'seasoned_2', 'layers', 'access')
# The constants of the facts vector that travel in the exact transport, in order (port rules 10 to 12); VBA writes
# them into its vector as K-4's isolated leg does. Every other place VBA builds itself.
TRANSPORTED = ('BIG', 'T0', 'JUMP', 'NEAR', 'REPRICE', 'REPRICE_ULPS', 'PAYING')
# The places no workbook plan sets: owned brokerage and the Missouri at-par quote enter only through a scenario
# (design section 1, item 9); VBA writes 0 and Python's vector holds 0 for every household here.
SCENARIO_ONLY = ('OWNED', 'MISSOURI_AT_PAR')
# The opening amounts that no place of the vector and no field holds alone; each is compared through the places that
# consume it (named in the PR text).
THROUGH_CONSUMERS = {
    'healthcare': 'REQUIRED_SPENDING and, through the qualified care, HSA_PAID',
    'qualified': 'HSA_PAID',
    'sepp': 'MANDATORY, TRADITIONAL_AVAILABLE and CONVERSION_ALLOWED',
    'rmd': 'MANDATORY',
    'current_required': 'REQUIRED_SPENDING',
}
# The one household whose compared values may be subnormal (lead ruling 2026-12-18).
SIGNED_ZERO = 'constructed-signed-zero'


@dataclass(frozen=True)
class OpenedYear:
    """One plan year of one household's base path, as Python's run opened and solved it.

    ``top`` is the state at the top of the year's loop (``STATE_PLACES`` then the conversion history's pairs);
    ``sepp_balance``, ``surcharge`` and ``seasoned`` are what the loop's rule and ``_advance`` hold for the year;
    ``year`` is the funding question and Python's answer, as the funding mode writes it."""

    household: str
    calendar_year: int
    position: int
    top: tuple[float, ...]
    sepp_balance: float
    surcharge: float
    seasoned: tuple[float, float]
    year: years.Year
    close: tuple[float, ...]
    audit: tuple[tuple[int, float], ...]
    detail: tuple[tuple[int, float], ...] = ()
    policy: tuple[tuple[int, float], ...] = ()


@dataclass(frozen=True)
class Household:
    """One household's run: its name, its inputs, its opening state and its plan years."""

    name: str
    inputs: Any
    start: tuple[float, ...]
    opened: tuple[OpenedYear, ...]


def _number(value: Any, place: str) -> float:
    """A state amount as a double; an exact decimal (owned brokerage) is refused, as VBA refuses it."""
    if isinstance(value, bool) or not isinstance(value, int | float):
        raise TypeError(f'{place} is not a number of a pooled plan: {value!r}.')
    return float(value)


def state_values(state: Any) -> tuple[float, ...]:
    """The state as the transport sends it: ``STATE_PLACES`` in order, then each conversion history entry's two
    amounts. A state of owned brokerage is refused (design 9.1)."""
    if state.brokerage_ownership is not None or state.brokerage_cash_by_owner:
        raise ValueError('Owned brokerage is refused (design section 1, item 9).')
    pairs = {'roth': 4, 'regular': 2, 'conversions': 2, 'seasoned': 2, 'first_ira_year': 2, 'irmaa_magi': 2}
    found: dict[str, float] = {}
    for name in ('taxable', 'basis', 'traditional', 'hsa', 'federal_loss', 'ca_loss', 'payable', 'spending_payable',
                 'cumulative_unpaid_spending', 'sepp_balance'):
        found[name] = _number(getattr(state, name), name)
    for name, length in pairs.items():
        held = tuple(getattr(state, name))
        if len(held) != length:
            raise ValueError(f'State {name} holds {len(held)} values, not {length}.')
        for k, value in enumerate(held, 1):
            found[f'{name}_{k}'] = _number(value, f'{name}[{k - 1}]')
    workplace = state.first_workplace_roth_year
    found['workplace_years'] = 0.0 if workplace is None else 1.0
    for k in (1, 2):
        value = None if workplace is None else workplace[k - 1]
        found[f'workplace_year_{k}_set'] = 0.0 if value is None else 1.0
        found[f'workplace_year_{k}'] = 0.0 if value is None else _number(value, f'first_workplace_roth_year[{k - 1}]')
    history = list(state.conversion_history)
    found['history'] = float(len(history))
    values = [found[name] for name in STATE_PLACES]
    for entry in history:
        if len(entry) != 2:
            raise ValueError('A conversion history entry holds one amount an owner.')
        values += [_number(part, 'conversion_history') for part in entry]
    return tuple(values)


def opening_households() -> dict[str, Any]:
    """The households of the opening leg: every household of the facts fixture, in its order."""
    import engine_fixture
    return engine_fixture.fixture_households()


def cohorts(names: Sequence[str]) -> dict[str, frozenset[str]]:
    """Resolve the overlapping K-5 cohorts against their recorded owners before checking the union."""
    import audit_cases
    import engine_fixture
    import older_layout_baseline as older
    import python_baseline as baseline
    import saved_ledger

    records = baseline.households()
    recorded = {h.name for h in records}
    required = recorded.union(older.PLANS, engine_fixture.CONSTRUCTED, engine_fixture.PAYROLL)
    if len(names) != len(required) or set(names) != required:
        raise ValueError('The opening run omits, repeats or adds a household.')
    taxed = {n for n in recorded if saved_ledger.plan_inputs(baseline.read(n)).state_policy.jurisdiction
             in ('CA', 'KS', 'OR', 'MO')}
    matrix = {h.name for h in records if h.kind in ('state', 'example')}
    audits = {'audit-' + case['id'].replace('/', '-') for case in audit_cases.load()['cases'] if case['recalculate']}
    if not audits <= recorded:
        raise ValueError('A recalculated case lacks a recorded plan.')
    return dict(facts=frozenset(names), taxed=frozenset(taxed), matrix=frozenset(matrix),
                older=frozenset(older.PLANS), audit=frozenset(audits))


def run_household(name: str, inputs: Any, *,
                  returns: Sequence[Sequence[float]] | None = None, detail: bool = False) -> Household:
    """Run one household's base path in Python with its loop and funding watched; return its opening state and each
    plan year as opened and solved.

    The state at the top of year p is the opening state for p = 1 and the state after year p - 1's ``_advance``
    otherwise; ``_advance`` sees it after the loop's SEPP rule, whose balance is kept as the year's own."""
    import engine_fixture
    from risk_engine.annual import AnnualModel
    from risk_engine.facts import plan_facts

    model = AnnualModel.from_facts(inputs, plan_facts(inputs),
                                   confirmed_payroll=engine_fixture.confirmed_payroll(name, inputs))
    start = state_values(model._opening_state())
    tops: list[tuple[float, ...]] = [start]
    held: list[tuple[int, float, float, tuple[float, float]]] = []
    asked: list[tuple[Any, Any, Any, bool]] = []
    advance = model._advance
    solve = annual.solve_funding_recorded

    def watched_advance(state: Any, period: Any, rates: Any, cut: Any, audit: bool) -> Any:
        """Keep the year's SEPP balance, surcharge and seasoned conversions, advance, then keep the next top."""
        if cut != 0 or type(cut) is not int:
            raise ValueError('The base path has no guardrail cut.')
        seasoned, _ = model._roth_access(state, period, period.sheet.year)
        held.append((period.sheet.year, float(state.sepp_balance), float(model._surcharge(state, period)),
                     (float(seasoned[0]), float(seasoned[1]))))
        result = advance(state, period, rates, cut, audit)
        tops.append(state_values(deepcopy(state)))
        return result

    def watched_solve(year_tax: Any, income: Any, cash: Any, **options: Any) -> Any:
        """Keep the funding question, then answer as the engine does."""
        asked.append((year_tax, income, cash, bool(options.get('exact', False))))
        return solve(year_tax, income, cash, **options)

    with patch.object(model, '_advance', watched_advance), patch.object(annual, 'solve_funding_recorded', watched_solve):
        result = model.run(model.baseline_returns if returns is None else returns, audit=True)
    if not (len(held) == len(asked) == len(result.years) == len(model.baseline_returns)):
        raise ValueError(f'{name}: {len(held)} years opened and {len(asked)} funding questions.')
    opened = []
    for position, ((calendar_year, sepp, surcharge, seasoned), question) in enumerate(zip(held, asked), 1):
        found = years.solved(f'{name} {calendar_year}', MODE, *question)
        row = result.years[position - 1]
        if row.year != calendar_year:
            raise ValueError(f'{name}: audit year disagrees with opening.')
        audit = ledger_by_name(row, fields=ANNUAL_FIELDS)
        entries = tuple((i, audit[f]) for i, f in enumerate(ANNUAL_FIELDS, 1) if f in audit)
        opened.append(OpenedYear(name, calendar_year, position, tops[position - 1], sepp, surcharge, seasoned,
                                 found, tops[position], entries, detail_row(row) if detail else (),
                                 policy_row(model, position - 1, row.year) if detail else ()))
    return Household(name, inputs, start, tuple(opened))


@cache
def population() -> tuple[Household, ...]:
    """Every household of the opening leg, run."""
    return tuple(run_household(name, inputs) for name, inputs in opening_households().items())


def _field(name: str) -> int:
    """The 1-based place of a field of ``OPENING_FIELDS``."""
    return OPENING_FIELDS.index(name) + 1


def last_pass_rows(found: years.Year) -> list[tuple[tuple[int, int, int], float]]:
    """The year's own answer (pass 0) and its last pass's walk: what ``EngineYear_Select`` leaves to be read."""
    return [(key, value) for key, value in found.rows if key[0] in (0, found.passes)]


def expected_ledger(households: Sequence[Household]) -> dict[Key, float]:
    """Python's answers as ledger values ``pass item year field``, in the order VBA writes them."""
    constant = _field('Walk!constant')
    rows: dict[Key, float] = {(0, item, 0, constant): value for item, value in enumerate(export.walk_constants(), 1)}
    number = 0
    for h, household in enumerate(households, 1):
        for place, value in zip(STATE_PLACES, household.start, strict=False):
            rows[(0, h, 0, _field(f'Start!{place}'))] = value
        for opened in household.opened:
            number += 1
            found = opened.year
            for name, value in (('sepp_balance', opened.sepp_balance), ('surcharge', opened.surcharge),
                                ('seasoned_1', opened.seasoned[0]), ('seasoned_2', opened.seasoned[1]),
                                ('layers', float(len(found.access)))):
                rows[(0, 0, number, _field(f'Open!{name}'))] = value
            for item, value in enumerate(found.access, 1):
                rows[(0, item, number, _field('Open!access'))] = float(value)
            for place, value in enumerate(found.vector, 1):
                rows[(0, place, number, _field('Vector!value'))] = value
            for (step, item, place), value in last_pass_rows(found):
                rows[(step, item, number, place)] = value
    return rows


def receipt(households: Sequence[Household]) -> dict[str, int]:
    """The counts an opening run's receipt gives: households, the year receipt of every year, the years with
    confirmed payroll and the vector places."""
    found = [opened.year for household in households for opened in household.opened]
    counts = {'households': len(households), **years.year_receipt(found)}
    counts['payroll_years'] = sum(1 for household in households for opened in household.opened
                                  if opened.calendar_year in payroll_years(household))
    counts['places'] = sum(len(year.vector) for year in found)
    return counts


def payroll_years(household: Household) -> frozenset[int]:
    """The calendar years of a household's confirmed payroll."""
    import engine_fixture
    confirmed = engine_fixture.confirmed_payroll(household.name, household.inputs)
    return frozenset(confirmed or ())


def _line(tag: str, values: Iterable[float]) -> str:
    """One line of a years file: its tag, its count of numbers, then each in the exact transport."""
    held = list(values)
    return f'{tag} {len(held)}' + ''.join(f' {encode(value)}' for value in held) + '\n'


def annual_ledger(households: Sequence[Household]) -> dict[Key, float]:
    """Read complete audited rows including the applicable payroll and shared-state fields."""
    rows: dict[Key, float] = {}
    for number, plan in enumerate(households, 1):
        for opened in plan.opened:
            indices = [index for index, _ in opened.audit]
            required = list(range(1, len(FIELDS) + 1))
            if opened.calendar_year in payroll_years(plan):
                required.extend((99, 100, 101))
            if opened.year.vector[0] in (2, 3, 4):
                required.extend((102, 103, 104, 105))
            if indices != required:
                raise ValueError(f'{plan.name} {opened.calendar_year}: incomplete annual ledger')
            for index, value in opened.audit:
                key = number, 0, opened.calendar_year, index
                if key in rows:
                    raise ValueError(f'{plan.name}: repeated calendar year')
                rows[key] = value
    return rows


def write_opening(out: Path, households: Sequence[Household], *, continuous: bool = False) -> Manifest:
    """Write the opening run's folder: the manifest, the state law and constants, each household's files, the
    expected ledger, the expected receipt and the names of the years by number."""
    from engine_policy_fixture import state_law

    if len({h.name.casefold() for h in households}) != len(households):
        raise ValueError('duplicate household fixture folder')
    folder = fixture_folder(out)
    total = sum(len(household.opened) for household in households)
    fields = (*OPENING_FIELDS, *(f'Close!{p}' for p in STATE_PLACES), 'Close!conversion') if continuous else OPENING_FIELDS
    manifest = Manifest('continuous' if continuous else MODE, fields_digest(fields), {'households': len(households), 'years': total})
    write_manifest(folder, manifest)
    if continuous:
        (folder / 'annual_schema.txt').write_text(fields_digest(ANNUAL_FIELDS) + '\n', encoding='ascii')
    law = [value for _, value in state_law()]
    (folder / 'state_law.txt').write_text(f'count {len(law)}\n' + ''.join(f'{encode(value)}\n' for value in law),
                                          encoding='ascii')
    constants = [export.CLOSENESS, *transported()]
    (folder / 'constants.txt').write_text(_line('constants', constants), encoding='ascii')
    (folder / 'households.txt').write_text(''.join(f'{household.name}\n' for household in households),
                                           encoding='ascii')
    number = 0
    names: list[str] = []
    for household in households:
        place = folder / household.name
        place.mkdir(parents=True, exist_ok=True)
        write_blocks(place / 'inputs.txt', _blocks(household))
        policy = household.inputs.state_policy
        (place / 'state.txt').write_text(f'{policy.jurisdiction}\n{policy.version}\n', encoding='ascii')
        lines = [f'count {len(household.opened)}\n']
        for opened in household.opened:
            number += 1
            lines.append(_line('year', (float(opened.calendar_year), float(number), float(opened.position))))
            if not continuous:
                lines.append(_line('state', opened.top))
            names.append(opened.year.name)
        (place / 'years.txt').write_text(''.join(lines), encoding='ascii')
    rows = expected_ledger(households)
    if continuous:
        for ordinal, closed in enumerate((y.close for h in households for y in h.opened), 1):
            for place, value in enumerate(closed[:len(STATE_PLACES)], 1):
                rows[0, 0, ordinal, len(OPENING_FIELDS) + place] = value
            for item, value in enumerate(closed[len(STATE_PLACES):], 1):
                rows[0, item, ordinal, len(fields)] = value
    write_ledger(folder / 'expected.txt', rows)
    (folder / 'receipt_expected.txt').write_text(''.join(f'{name} {value}\n' for name, value in
                                                         receipt(households).items()), encoding='ascii')
    (folder / 'names.txt').write_text(''.join(f'{name}\n' for name in names), encoding='utf-8')
    return manifest


def transported() -> tuple[float, ...]:
    """The seven constants of the facts vector's transport, in ``TRANSPORTED``'s order, as ``flatten`` writes them."""
    from risk_engine.funding_direct import PAYING, REPRICE, REPRICE_ULPS
    from risk_engine.schedule import BIG, JUMP, NEAR, T0
    return (float(BIG), float(T0), float(JUMP), float(NEAR), float(REPRICE), float(REPRICE_ULPS), float(PAYING))


def _blocks(household: Household) -> dict[str, Any]:
    """A household's input blocks, with its Payroll block when it has confirmed payroll (as the facts fixture)."""
    import engine_fixture
    # Path zero always uses entered inflation. For zero or one year the unused
    # Samples block still needs one numeric cell to satisfy the typed loader.
    path = ((float(household.inputs.values[14]),) if len(household.opened) <= 1
            else price_path(household.name, household.inputs))
    blocks = plan_blocks(household.inputs, path)
    payroll = engine_fixture.confirmed_payroll(household.name, household.inputs)
    if payroll is not None:
        blocks['Payroll'] = engine_fixture.payroll_block(household.inputs.state_policy.jurisdiction, payroll)
    return blocks


def subnormal_values(rows: Mapping[Key, float], names: Sequence[str]) -> Counter[tuple[str, str]]:
    """The subnormal values of a ledger by household and field (year 0 rows count under 'start' or 'constants')."""
    from cell_numbers import is_subnormal
    found: Counter[tuple[str, str]] = Counter()
    for key, value in rows.items():
        if is_subnormal(value):
            owner = names[key[2] - 1].rsplit(' ', 1)[0] if key[2] else 'opening state'
            found[(owner, OPENING_FIELDS[key[3] - 1])] += 1
    return found


PATH_FIELDS = (*ANNUAL_FIELDS, *(f'Close!{place}' for place in STATE_PLACES), 'Close!conversion')


def write_supplied(folder: Path, base: Household, tapes: Sequence[Sequence[Sequence[float]] | None]) -> None:
    """One plan with multiple numbered return paths. The kernel must reinitialize on each one."""
    write_opening(folder, (base,), continuous=True)
    for result in ('expected.txt', 'receipt_expected.txt'):
        (folder / result).unlink(missing_ok=True)
    (folder / base.name / 'years.txt').unlink()
    n = len(base.opened)
    (folder / 'policy_schema.txt').write_text(fields_digest(POLICY_FIELDS) + '\n', encoding='ascii')
    (folder / 'detail_schema.txt').write_text(fields_digest(DETAIL_FIELDS) + '\n', encoding='ascii')
    write_manifest(folder, Manifest('supplied', fields_digest(PATH_FIELDS), {'households': 1, 'years': n}))
    lines = [f'count {len(tapes)}\n']
    for i, tape in enumerate(tapes, 1):
        lines.append(_line('path', (float(i), float(n), float(tape is not None))))
        if tape is not None:
            for opened, rates in zip(base.opened, tape, strict=True):
                lines.append(_line('year', (float(opened.calendar_year), float(opened.position))))
                lines.append(_line('rates', rates))
    (folder / 'returns.txt').write_text(''.join(lines), encoding='ascii')


# Compare coded values instead of formatted workbook labels. The fixture sends only the digest to VBA.
DETAIL_FIELDS = tuple(field.name for field in registry.COLUMNS['Funding_Detail'])
POLICY_FIELDS = tuple(field.name for field in registry.COLUMNS['Year_Policy'])
RMD_DIVISOR = POLICY_FIELDS.index('year_policy.rmd_divisor') + 1


def detail_row(row: Any) -> tuple[tuple[int, float], ...]:
    """Keep the Python writer's populated fields. Blank reason and review columns must stay absent."""
    from risk_engine.ledger_view import _funding_row

    cells = _funding_row(row)
    return numeric_entries(DETAIL_FIELDS, cells)


def policy_row(model: Any, position: int, year: int) -> tuple[tuple[int, float], ...]:
    """Read the independent writer's federal, state and policy-source entries."""
    from risk_engine.ledger_view import _policy_row

    return numeric_entries(POLICY_FIELDS, _policy_row(model, position, year))


def numeric_entries(fields: Sequence[str], cells: Mapping[str, Any]) -> tuple[tuple[int, float], ...]:
    """Serialize only registered keys. A missing entry stays distinct from a zero code."""
    if set(cells) - {name.split('.')[1] for name in fields}:
        raise ValueError('Unknown field in a written row.')
    entries = []
    for index, name in enumerate(fields, 1):
        value = cells.get(name.split('.')[1])
        if value is not None:
            if name in registry.CODES:
                value = registry.CODES[name].index(value) + registry.CODE_BASES[name]
            entries.append((index, float(value)))
    return tuple(entries)


def detail_ledger(plans: Sequence[Household]) -> dict[Key, float]:
    """Every successful year has two sets of fifteen counters and a possible under-cent reason."""
    rows = {}
    for path, plan in enumerate(plans, 1):
        for opened in plan.opened:
            indices = tuple(index for index, _ in opened.detail)
            if indices not in (tuple(range(1, 45)), tuple(i for i in range(1, 45) if i != 14)):
                raise ValueError('Missing or repeated funding detail.')
            for index, value in opened.detail:
                key = path, 0, opened.calendar_year, index
                if key in rows:
                    raise ValueError('Duplicate funding detail year.')
                rows[key] = value
    return rows


def policy_ledger(plans: Sequence[Household]) -> dict[Key, float]:
    """Every column of the field list is present but the staged ones. Four base years apply only to California."""
    columns = {index: name for index, name in enumerate(POLICY_FIELDS, 1) if name not in registry.STAGED}
    elsewhere = tuple(index for index, name in columns.items() if not re.fullmatch(r'year_policy\.ca_\w+_base_year', name))
    state = POLICY_FIELDS.index('year_policy.state_kind') + 1
    california = registry.CODES['year_policy.state_kind'].index('California') + registry.CODE_BASES['year_policy.state_kind']
    rows = {}
    for path, plan in enumerate(plans, 1):
        for opened in plan.opened:
            indices = tuple(index for index, _ in opened.policy)
            if indices != (tuple(columns) if dict(opened.policy).get(state) == california else elsewhere):
                raise ValueError('Wrong conditional policy columns.')
            for index, value in opened.policy:
                key = path, 0, opened.calendar_year, index
                if key in rows:
                    raise ValueError('Duplicate policy year.')
                rows[key] = value
    return rows

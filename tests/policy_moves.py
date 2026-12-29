"""The policy movement chain: what each policy unit of milestone L06 changed, held number by number.

The CP4 gate held every figure while milestone L05 staged its structures. A policy unit changes figures on purpose, so
from task ``cp5-h7-a`` on this chain takes its place. The chain is data: a base, then one file for each unit in
``UNITS``. The engine of this tree must give the base with every unit's moves applied, and nothing else.

What the chain holds, by population (``POPULATIONS``), each plan as cells ``{field: {step: value}}``. A step is a
calendar year where the field has one value a year, a trial or path where it is a market figure, and empty elsewhere.
Numbers are hex floats. A blank and a missing cell are one thing.

- ``households``, ``older_plans``: the 55 base plans of the stage LS record, every ledger and funding number, and each
  ledger field L05 staged (``field.``) that holds a value.
- ``added``: the households of ``ADDED``, in the same form.
- ``facts``: for each of those plans but the older ones, a digest of each fact over its years.
- ``price_paths``: the 312 price paths. ``tapes``: the fingerprints of the example's return and price tapes.
- ``readings``: the example of the build in the four readings of ``cp4_gate``, its three scenarios and one with detailed
  healthcare: the inputs read, the base view by field and, for the scenarios, 2,000 endings and 33 stress codes.
- ``checks``: what the engine shows for each of the 190 recorded audit checks.
- ``refusals``: what the reader says of each of those base plans that this release refuses, in the words and rows of the
  layout the plan was recorded on. From the unit that refuses it on, a plan stands in every other population as its twin,
  which enters what is missing the way v1.7.0 took it (``saved_ledger.confirmed_zero``). So the chain holds each figure of
  the twin to that of the plan before, and a unit's moves name every difference.
- ``formulas``, ``literals``, ``looks``, ``names``, ``modules``: the build this tree authors, and a hash of each part of
  each VBA engine module. A change to a workbook cell or a procedure is a move like any other.

L06 is closed, and this tree is held in three places since then. ``test_audit_closure`` holds the plan and market figures to
``golden/policy_final``. ``test_cp6_scope`` holds the build to the end of this chain, but for what L07 may change. The newest
unit here holds the facts (``HELD``), which neither has. The units' files stay as the history of L06, and each is still
compared with the chain before it.

The base (``golden/policy_moves/base.json.gz``) is not a copy. It takes the 55 plans, the price paths and the tapes from
the stage LS record and the example and the build from the CP3 record, and stores what those do not hold: the added
households, the facts, the audit checks, and what L05 changed in the inputs read and the build (``after_cp3``). The tree
it was written on, ``CP4_TOOLS`` (commit 102e066c), is the last one on which the engine reproduces the stage records of
the precision change. Their live comparisons ended with it. The stage tests of commit 7e309e75 ran on tools that differ
from it only in notes of ``law_sources.py``: check that commit out to run them again.

A unit's file (``golden/policy_moves/<task>.json.gz``) holds ``task``, ``base`` (the file before it), ``commit`` and
``tools_tree`` (the checkout that gave the new figures), and ``plans``: by population and plan its ``status`` (``money``,
``words`` or ``refused``), ``first_cause_year`` and each moved cell as ``[old, new]``.

``ChainTests`` is the class each unit's test module fills in with figures typed by hand (``test_policy_h7_a.Movement``).

    PYTHONPATH=tools:tests python tests/policy_moves.py --show cp5-h7-a
    PYTHONPATH=tools:tests python tests/policy_moves.py --write cp5-h7-a
"""

from __future__ import annotations

import gzip
import re
from argparse import ArgumentParser
from collections.abc import Mapping, Sequence
from dataclasses import dataclass, fields
from functools import cache
from hashlib import sha256
from pathlib import Path
from typing import Any
from unittest import TestCase

import audit_cases
import cp4_declared_fields
import cp4_gate as gate
import engine_identities
import input_order
import ledger_fields
import ls_record
import market_record
import older_layout_baseline as older
import precision_moves as moves
import precision_record
import python_baseline as baseline
import python_baseline_model
import saved_ledger
from risk_engine import ledger, ledger_view
from risk_engine.facts import plan_facts
from risk_engine.native_annual import NativeAnnualModel
from risk_engine.plan_inputs import PlanInputs

GOLDEN = Path(__file__).resolve().parent / 'golden' / 'policy_moves'
BASE = 'base'
SCHEMA = 1
# The tools and contracts trees of the last tree of L05 (commit 102e066c), on which the base was written.
CP4_TOOLS = '344b1f6f4e478bbf31e70d4e59d9314805c47074'
CP4_CONTRACTS = '8dcb664534a69718dd8b8d04d838c1b1deedba82'
# The policy units whose movement is recorded, in the order they landed.
UNITS: tuple[str, ...] = ('cp5-h7-a', 'cp5-h7-b', 'cp5-c1', 'cp5-h5a', 'cp5-h5b', 'cp5-h4-1', 'cp5-h4-2', 'cp5-h4-3', 'cp5-h4-4', 'cp5-h4-5', 'cp5-h1-1', 'cp5-h1-2', 'cp5-h1-3', 'cp5-h1-4', 'cp5-h1-5', 'cp5-m1')
BUILD = ('formulas', 'literals', 'looks', 'names', 'modules')
REFUSALS = 'refusals'
POPULATIONS = ('households', 'older_plans', 'added', 'facts', 'price_paths', 'tapes', 'readings', 'checks', REFUSALS, *BUILD)
# What the newest unit still compares with this tree.
HELD = ('facts',)
# What the base stores whole, and what it stores as moves from the CP3 record.
WHOLE, AFTER_CP3 = ('added', 'facts', 'checks'), ('readings', *BUILD)
# Figures that pass through the host's power function and exponential, and the digests of them.
HOST_DIGESTS = ('amounts_sha256', 'path_sha256')
NEW_FIELDS = cp4_declared_fields.STAGED_FIELDS
ORDER = '(order)'
SHOWN = 12

# A couple or one person of 72 with 1,000,000 in a traditional account, 60,000 of other income and 42,000 of spending,
# by Inputs row: the audit case cohort/default75 with another birth year, owner or state. All fictional.
_COHORT = {12: 0, 13: 0, 14: 0, 25: 0, 26: 1000000, 27: 0, 30: 0, 31: 0, 32: 0, 33: 0, 34: 0, 35: 0, 37: 42000, 42: 0, 43: 0,
           44: 0, 51: 0, 52: 60000, 53: 80, 67: 75, 136: 'TX', 137: 'Single'}
OPENING_YEAR = 2026
TYPED = 'x-tx-single-cohort1954-typed75'


def born(year: int, **changes: Any) -> dict[int, Any]:
    """Return the cohort household for a birth year, retired from the opening year."""
    age = OPENING_YEAR - year
    return {**_COHORT, 8: age, 9: age, 10: age, **{int(row[1:]): value for row, value in changes.items()}}


ADDED: dict[str, dict[int, Any]] = {
    **{f'x-tx-single-cohort{year}': born(year) for year in (1950, 1953, 1958, 1959, 1960)},
    # The start age 75 as a person's own entry, not the default an older workbook held.
    TYPED: born(1954),
    # The spouse, born in 1956, owns the traditional account.
    'x-mo-joint-cohort1956-spouse-owner': born(1954, r9=70, r97=2, r136='MO', r137='Joint'),
}

Cells = dict[str, dict[str, Any]]
Plans = dict[str, dict[str, Cells]]
Record = dict[str, Any]
_YEARLY = re.compile(r'^(ledger\.years|funding)\[(\d+)\](.*)$')
_MARKET = re.compile(r'^(?:(\w+):)?(\w+)\.(\w+)$')


def cells_of(stored: Any, first_year: int = 0) -> Cells:
    """Write a stored structure as cells: a place that has a year by the year, any other as it is. A blank is left out."""
    found: Cells = {}
    for place, value in moves.flat(stored):
        yearly = _YEARLY.match(place)
        field, step = (f'{yearly[1]}{yearly[3]}', str(first_year + int(yearly[2]))) if yearly else (place, '')
        if value is not None:
            found.setdefault(field, {})[step] = value
    return found


def plan_cells(parts: Mapping[str, Any]) -> Cells:
    """Write a base plan's stored ledger and funding results as cells."""
    return cells_of(parts, parts['ledger']['years'][0]['year'])


def market_cells(figures: Mapping[str, Any]) -> Cells:
    """Write market endings or stress codes as cells: the figure is the field, with its policy, and the trial or code the step."""
    found: Cells = {}
    for place, value in figures.items():
        parts = _MARKET.match(place)
        if parts is None:
            raise ValueError(f'{place} is not a market figure.')
        if value is not None:
            found.setdefault('.'.join(filter(None, ('market', parts[1], parts[3]))), {})[parts[2]] = value
    return found


def path_cells(entries: Mapping[str, Mapping[str, Any]]) -> Cells:
    """Write a household's price paths as cells: the figure is the field and the path the step."""
    found: Cells = {}
    for label, entry in entries.items():
        for name, value in entry.items():
            if value is not None:
                found.setdefault(name, {})[label] = value
    return found


def reading_cells(reading: Mapping[str, Any]) -> Cells:
    """Write a stored reading of the example as cells: inputs by place, the view by field and year, and the market run."""
    inputs, view = reading['inputs'], reading['view']
    opening = int(float.fromhex(str(inputs['values']['130']))) if baseline.is_hex(inputs['values']['130']) else inputs['values']['130']
    return {**cells_of({'inputs': inputs}), 'view.years': {'': view['years']},
            **{f'view.{name}': {str(opening + row): value for row, value in enumerate(column) if value is not None}
               for name, column in view['values'].items()},
            **market_cells(reading.get('market', {}))}


def build_cells(build: Mapping[str, Any]) -> Plans:
    """Write a build as cells: whole formulas, literals and looks by sheet, the names, and the parts of each module."""
    return {'formulas': {sheet: cells_of_texts(gate.whole_formulas(build['sheets'], sheet)) for sheet in build['order']},
            'literals': {sheet: cells_of_texts(build['literals'][sheet]) for sheet in build['order']},
            'looks': {sheet: cells_of_texts(own) for sheet, own in build['looks'].items()},
            'names': {'names': cells_of_texts(build['names'])},
            'modules': module_cells(build['modules'])}


def module_cells(modules: Mapping[str, Any]) -> dict[str, Cells]:
    """Write the hash of each part of each VBA engine module, and of the order of the parts, as cells."""
    return {name: cells_of_texts({**dict(map(tuple, module['parts'])),
                                  ORDER: gate.text_digest('\n'.join(label for label, _ in module['parts']))})
            for name, module in modules.items()}


def cells_of_texts(texts: Mapping[str, str]) -> Cells:
    """Write texts by address or name as cells."""
    return {place: {'': text} for place, text in texts.items()}


def added_record(name: str) -> Record:
    """Give an added household as a stored one."""
    return record_of(name, ADDED[name])


def record_of(name: str, entries: Mapping[int, Any]) -> Record:
    """Give entries by Inputs row as a stored household: laid over the tracked workbook, on its own layout."""
    entered = {'Inputs': {f'D{row}': value for row, value in entries.items()}}
    return {'household': name, 'entered': {'overrides': input_order.route_entries(
        entered, ordered=True, held=input_order.EXAMPLE_ENTRIES, version=input_order.V1_VERSION)}}


@dataclass(frozen=True)
class Priced:
    """One plan on the engine of this tree: its model, its stored figures and its written view."""

    model: NativeAnnualModel
    figures: moves.Parts
    view: ledger_view.View

    @property
    def opening(self) -> int:
        """The calendar year of the opening row."""
        return int(self.figures['ledger']['years'][0]['year']) - 1

    def ledger(self, field: str, year: int) -> Any:
        """Return a ledger field's value in a calendar year; the opening year is the opening row, which two sheets lack."""
        held = ledger.BY_NAME[field]
        row = year - self.opening - (held.sheet in ('Year_Policy', 'Funding_Detail'))
        return self.view.values[held.sheet, ledger.FIRST_ROW + row, held.column] if row >= 0 else None


@cache
def priced(population: str, name: str) -> Priced:
    """Price one base plan on the engine of this tree. Callers never change it."""
    if population == 'older_plans':
        model = NativeAnnualModel(saved_ledger.scenario(baseline.read(name, older.GOLDEN)))
    else:
        model = python_baseline_model.model(added_record(name) if population == 'added' else baseline.read(name),
                                            typed=name == TYPED)
    return price(model)


def price(model: NativeAnnualModel) -> Priced:
    """Run a base plan and keep its figures and its written view."""
    stored, funding = baseline.computed(model)
    return Priced(model, {'ledger': stored, 'funding': funding},
                  ledger_view.written_view(model, model.run(model.baseline_returns, audit=True).years))


def names(population: str) -> tuple[str, ...]:
    """Return the base plans of a population."""
    return tuple(ADDED) if population == 'added' else moves.names(population)


@dataclass(frozen=True)
class Recorded:
    """One plan as the chain holds it up to a unit: its inputs and its stored cells. No engine computes a figure of it."""

    inputs: PlanInputs
    cells: Cells

    @property
    def years(self) -> tuple[int, ...]:
        """The plan years after the opening year."""
        return tuple(map(int, self.cells['ledger.years.year']))

    @property
    def opening(self) -> int:
        """The calendar year of the opening row."""
        return self.years[0] - 1

    def ledger(self, field: str, year: int) -> Any:
        """Return a ledger field's recorded value in a plan year. The opening row holds inputs and is not recorded."""
        held = ledger.BY_NAME[field]
        place = f'field.{field}' if field in NEW_FIELDS else f'ledger.years.audit.{held.sheet}.{held.v170_column}'
        value = self.cells[place][str(year)]
        return float.fromhex(value) if baseline.is_hex(value) else value


def recorded(task: str, population: str, name: str) -> Recorded:
    """Read a base plan as the unit left it: the base with the moves of each unit up to and with this one."""
    inputs = household_inputs(name) if population == 'households' else python_baseline_model.inputs(
        added_record(name), typed=name == TYPED)
    return Recorded(inputs, chain((*before(task), task))[population][name])


def new_field_cells(plan: Priced) -> Cells:
    """Return each ledger field L05 staged that holds a value, by year."""
    found: Cells = {}
    for name in NEW_FIELDS:
        for row in range(plan.view.rows + 1):
            value = plan.ledger(name, plan.opening + row)
            if value is not None:
                found.setdefault(f'field.{name}', {})[str(plan.opening + row)] = gate.stored(value)
    return found


def fact_cells(model: NativeAnnualModel) -> Cells:
    """Digest each fact of a plan over its years."""
    years = plan_facts(model.plan_inputs).years
    return {field.name: {'': sha256(gate.packed([gate.stored(getattr(year, field.name)) for year in years])).hexdigest()[:16]}
            for field in fields(years[0])}


def check_cells(case: Mapping[str, Any]) -> Cells:
    """Return what the engine shows for an audit case's checks: each cell at its v1.7.0 address, and the first shortfall age."""
    plan = priced('households', 'audit-' + case['id'].replace('/', '-'))
    found: Cells = {}
    for check in case['checks']:
        cell = check['cell']
        value = plan.figures['ledger']['first_failure_age'] if cell == audit_cases.SUMMARY else gate.stored(shown(plan, cell))
        if value is not None:
            found[cell] = {'': value}
    return found


@cache
def v170_field(sheet: str, column: str) -> ledger.Field:
    """Return the ledger field that holds what a column of the v1.7.0 workbook held."""
    return next(item.field for item in ledger_fields.v170() if (item.sheet, item.column) == (sheet, column))


def shown(plan: Priced, cell: str) -> Any:
    """Read the ledger field that a cell of the v1.7.0 workbook held."""
    sheet, address = cell.split('!')
    column, row = address.rstrip('0123456789'), int(address.lstrip('ABCDEFGHIJKLMNOPQRSTUVWXYZ'))
    field = v170_field(sheet, column)
    return plan.view.values[field.sheet, row, field.column]


def refusals() -> dict[str, Cells]:
    """Return what the reader says of each base plan it refuses, for want of a past return or for a claim age outside 62 to 70."""
    said = {name: saved_ledger.refusal(added_record(name) if population == 'added' else baseline.read(name))
            for population in ('households', 'added') for name in names(population)}
    return {name: {'says': {'': text}} for name, text in said.items() if text}


def household_inputs(name: str) -> PlanInputs:
    """Return the inputs a recorded household has in this release."""
    return python_baseline_model.inputs(baseline.read(name))


def _reading(name: str) -> Cells:
    """Take one reading of the example of this tree's build, with its market run in the three scenarios."""
    found = gate.example(name)
    inputs = {field.name: gate.stored(getattr(found.inputs, field.name)) for field in fields(found.inputs)}
    return reading_cells({'inputs': inputs, 'view': gate.stored_view(found.view),
                          'market': {} if gate.READINGS[name][1] else gate.market_figures(found.inputs)})


@cache
def now(population: str) -> dict[str, Cells]:
    """Measure one population on this tree. Callers never change it."""
    if population in ('households', 'older_plans', 'added'):
        return {name: {**plan_cells(plan.figures), **new_field_cells(plan)}
                for name in names(population) for plan in (priced(population, name),)}
    if population == 'facts':
        return {name: fact_cells(priced(own, name).model) for own in ('households', 'added') for name in names(own)}
    if population == 'price_paths':
        return {name: path_cells(market_record.path_entries(moves.market_figures(population, name, household_inputs(name))[0]))
                for name in moves.market_names(population)}
    if population == 'tapes':
        return {'tapes': cells_of(market_record.tapes())}
    if population == 'readings':
        return {name: _reading(name) for name in gate.READINGS}
    if population == 'checks':
        return {case['id']: check_cells(case) for case in audit_cases.load()['cases']}
    if population == REFUSALS:
        return refusals()
    return _build_now()[population]


@cache
def _build_now() -> Plans:
    """Author the workbook of this tree once and write it and the engine modules as cells."""
    return build_cells({**gate.found_build(), 'modules': gate.modules_of(gate.sources())})


def path_of(task: str) -> Path:
    """Return the file of the base or of a unit."""
    return GOLDEN / f'{task}.json.gz'


@cache
def read(task: str) -> Record:
    """Read the base or a unit's file. Callers never change it."""
    found: Record = gate.read_gz(path_of(task))
    return found


@cache
def base() -> Plans:
    """Put the base together from the stage LS record, the CP3 record and what the base file stores."""
    market, held, stored = ls_record.read_market(), gate.recorded_example(), read(BASE)
    found: Plans = {population: {name: plan_cells(ls_record.read(population, name)) for name in moves.names(population)}
                    for population in moves.RECORDED}
    found.update({population: stored[population] for population in WHOLE})
    found[REFUSALS] = {}
    found['price_paths'] = {name: path_cells(entries) for name, entries in market['price_paths'].items()}
    found['tapes'] = {'tapes': cells_of(market['tapes'])}
    return {**found, **applied(cp3(), stored['after_cp3'])}


def cp3() -> Plans:
    """Write the example and the build of the CP3 record as cells."""
    return {'readings': {name: reading_cells(reading) for name, reading in gate.recorded_example()['readings'].items()},
            **build_cells(gate.recorded_build())}


def applied(plans: Plans, moved: Mapping[str, Mapping[str, Mapping[str, Any]]]) -> Plans:
    """Apply a file's moves. A move whose old value is not the value held is refused."""
    found = {population: dict(own) for population, own in plans.items()}
    for population, own in moved.items():
        for plan, entry in own.items():
            cells = {field: dict(steps) for field, steps in found[population].get(plan, {}).items()}
            for field, steps in entry['fields'].items():
                for step, (old, new) in steps.items():
                    if differs(cells.get(field, {}).get(step), old):
                        raise ValueError(f'{population} {plan} {field} {step} is {cells.get(field, {}).get(step)}, not {old}.')
                    if new is None:
                        del cells[field][step]
                    else:
                        cells.setdefault(field, {})[step] = new
            found[population][plan] = {field: steps for field, steps in cells.items() if steps}
    return found


@cache
def chain(units: Sequence[str] = UNITS) -> Plans:
    """Return the base with the moves of the named units applied in order."""
    found = base()
    for task in units:
        found = applied(found, read(task)['plans'])
    return found


def before(task: str) -> tuple[str, ...]:
    """Name the units that landed before a task."""
    return UNITS[:UNITS.index(task)] if task in UNITS else UNITS


def differs(was: Any, value: Any) -> bool:
    """Say whether two stored values differ. A logical and a number are two values."""
    return was != value or isinstance(was, bool) != isinstance(value, bool)


def _market_figure(population: str, field: str) -> bool:
    """Say whether a figure passes through the host's arithmetic."""
    return population in ('price_paths', 'tapes') or field.startswith('market.')


def same_elsewhere(was: Any, value: Any, field: str) -> bool:
    """Compare a market figure away from the machine it was recorded on: an amount to the cent, a digest not at all."""
    if field in HOST_DIGESTS or isinstance(was, str) and not baseline.is_hex(was):
        return True
    return (baseline.is_hex(was) and baseline.is_hex(value) and abs(float.fromhex(was) - float.fromhex(value)) <= gate.CENT)


def moves_between(was: Mapping[str, Mapping[str, Cells]], found: Mapping[str, Mapping[str, Cells]], *, by_hex: bool = True) -> Record:
    """List every cell that differs, by population and plan, in the form a unit's file holds."""
    listed: Record = {}
    for population in found:
        for plan in sorted(was[population].keys() | found[population].keys()):
            old, new = was[population].get(plan, {}), found[population].get(plan, {})
            moved: dict[str, dict[str, list[Any]]] = {}
            for field in sorted(old.keys() | new.keys()):
                before_, after = old.get(field, {}), new.get(field, {})
                for step in sorted(before_.keys() | after.keys()):
                    pair = before_.get(step), after.get(step)
                    if differs(*pair) and (by_hex or not _market_figure(population, field) or not same_elsewhere(*pair, field)):
                        moved.setdefault(field, {})[step] = list(pair)
            if moved:
                money = {field: steps for field, steps in moved.items() if is_money(population, field)}
                years = [int(step) for field, steps in money.items() if not _market_figure(population, field)
                         for step in steps if step]
                listed.setdefault(population, {})[plan] = {
                    'status': 'refused' if population == REFUSALS else 'money' if money else 'words', 'first_cause_year': min(years, default=None), 'fields': moved}
    return listed


def is_money(population: str, field: str) -> bool:
    """Say whether a cell is a result of a plan, not an input, a fact, a field L05 staged or a part of the build."""
    return population not in ('facts', REFUSALS, *BUILD) and not field.startswith(('inputs.', 'field.')) and (
        field.removeprefix('view.') not in NEW_FIELDS)


def by_hex_here() -> bool:
    """Say whether this machine is the one the market figures were recorded on."""
    return bool(baseline.machine() == ls_record.manifest()['machine'])


@cache
def engine_moves(units: Sequence[str] = UNITS) -> Record:
    """List every cell this tree gives that the chain up to the named units does not. Nothing is expected after the newest."""
    return moves_between(chain(units), {population: now(population) for population in POPULATIONS}, by_hex=by_hex_here())


def findings(moved: Mapping[str, Mapping[str, Mapping[str, Any]]], limit: int = SHOWN) -> list[str]:
    """Write moved cells as text, the first ones only."""
    lines = [f'{population} {plan} {field} {step}: {shown_value(old)} -> {shown_value(new)}'
             for population, own in moved.items() for plan, entry in own.items()
             for field, steps in entry['fields'].items() for step, (old, new) in steps.items()]
    return [*lines[:limit], *([f'and {len(lines) - limit} more'] if len(lines) > limit else [])]


def shown_value(value: Any) -> str:
    """Show a stored value: a number as a decimal, a long text by its start."""
    if value is None:
        return 'blank'
    if baseline.is_hex(value):
        return f'{float.fromhex(value)!r}'
    text = str(value['text']) if isinstance(value, Mapping) else str(value)
    return text if len(text) <= 60 else f'{text[:60]}...'


def refusal(task: str, trees: tuple[str, str], status: str, present: bool, machine: str) -> str | None:
    """Say why a file may not be written from a checkout in this state, or return nothing.

    ``trees`` are the ``tools`` and ``contracts`` trees of ``HEAD`` and ``status`` the uncommitted changes under them.
    """
    if task != BASE and task != (UNITS or ('',))[-1]:
        return f'{task} is not the newest unit in UNITS.'
    if task == BASE and trees != (CP4_TOOLS, CP4_CONTRACTS):
        return f'The base is of the tools and contracts trees {CP4_TOOLS} and {CP4_CONTRACTS}, not {trees}.'
    if status:
        return f'tools or contracts has uncommitted changes:\n{status}'
    if present:
        return f'{task}.json.gz exists. A record is never written over.'
    recorded_on = ls_record.manifest()['machine']
    return None if machine == recorded_on else f'The market is recorded on {recorded_on}, not on {machine}.'


def checkout_state(task: str) -> tuple[str, tuple[str, str], str, bool, str]:
    """Read what ``refusal`` judges."""
    git = precision_record.git
    return (task, (git('rev-parse', 'HEAD:tools'), git('rev-parse', 'HEAD:contracts')),
            git('status', '--porcelain', '--untracked-files=all', '--', 'tools', 'contracts'), path_of(task).exists(), baseline.machine())


def write(task: str) -> None:
    """Write the base or the newest unit's file from this checkout, once, if the checkout may."""
    state = checkout_state(task)
    reason = refusal(*state)
    if reason:
        raise SystemExit(reason)
    head = {'schema': SCHEMA, 'task': task, 'commit': precision_record.git('rev-parse', 'HEAD'), 'tools_tree': state[1][0],
            'machine': state[4]}
    if task == BASE:
        found = {population: now(population) for population in AFTER_CP3}
        contents = {**head, **{population: now(population) for population in WHOLE}, 'after_cp3': moves_between(cp3(), found)}
    else:
        earlier = before(task)
        contents = {**head, 'base': earlier[-1] if earlier else BASE, 'plans': engine_moves(earlier)}
    GOLDEN.mkdir(parents=True, exist_ok=True)
    with path_of(task).open('xb') as raw, gzip.GzipFile(fileobj=raw, mode='wb', mtime=0, compresslevel=9) as stream:
        stream.write(gate.packed(contents))


@dataclass(frozen=True)
class Cause:
    """One reason a plan moves: the first year it acts in and the ledger figures of that year, typed by hand."""

    population: str
    plan: str
    reason: str
    year: int
    figures: Mapping[str, float]


class ChainTests(TestCase):
    """What every policy unit shows about its movement. Its test module types the expectations and names a test for each ``hold``.

    The typed figures and the reference are compared with what the unit's own file records, for every unit and in every run,
    so a later unit cannot silence them. The facts of this tree are compared with the whole chain, once, by the newest unit.
    Before any unit has landed the class holds the engine to the base alone.
    """

    TASK: str
    # Every plan with a moved result, with the first year a result moves (None for a market run or an audit check).
    MOVED: Mapping[str, Mapping[str, int | None]] = {}
    # What the reader says of each plan the unit refuses. The plan's figures are those of its twin from then on.
    REFUSED: Mapping[str, str] = {}
    # A row for each reason a plan moves.
    CAUSES: tuple[Cause, ...] = ()
    # The facts the rule may move, and the ledger fields it fills.
    FACTS: frozenset[str] = frozenset()
    FILLED: frozenset[str] = frozenset()
    # The inputs of the example that a unit changes, by reading.
    INPUTS: Mapping[str, tuple[str, ...]] = {}
    # The workbook cells and VBA procedures the unit changes, by sheet or module.
    EDITS: Mapping[str, Mapping[str, tuple[str, ...]]] = {}
    # Each input and law block no rule uses yet. A unit that puts one to use leaves it out.
    UNUSED: tuple[str, ...] = ()
    # The most an engine figure and its reference may differ by, as a share of the figure: rounding of doubles.
    ROUNDING = 1e-12

    def reference(self, plan: Recorded, year: int) -> Mapping[str, float]:
        """Return the ledger figures the unit's rule sets in a year, from the reference and that year's own inputs and balances."""
        raise NotImplementedError

    def _moved(self) -> Record:
        """Return the unit's recorded moves, or none for a unit that has not landed."""
        return read(self.TASK)['plans'] if self.TASK in UNITS else {}

    def _live(self) -> bool:
        """Say whether this unit is the newest, so that its chain ends at the engine of this tree."""
        return not UNITS or self.TASK == UNITS[-1]

    def hold_the_engine(self) -> None:
        """The base and every unit's moves give the facts of this tree; for an older unit, its moves fit the chain before it."""
        if not self._live():
            self.assertEqual(moves_between(chain(before(self.TASK)), chain((*before(self.TASK), self.TASK))), self._moved())
            return
        self.assertEqual(findings(moves_between({population: chain()[population] for population in HELD},
                                                {population: now(population) for population in HELD})), [])
        sizes = {population: sum(len(steps) for cells in now(population).values() for steps in cells.values()) for population in HELD}
        print(f'\npolicy chain at {self.TASK}: ' + ', '.join(f'{population} {len(now(population))} plans {size} cells'
                                                             for population, size in sizes.items()))

    def hold_the_named_plans(self) -> None:
        """The plans with a moved result, the first year of each, the facts and the new fields are those typed here."""
        moved = self._moved()
        results = {population: {plan: entry['first_cause_year'] for plan, entry in own.items() if entry['status'] == 'money'}
                   for population, own in moved.items()}
        self.assertEqual({population: own for population, own in results.items() if own}, self.MOVED)
        self.assertEqual({plan: entry['fields']['says'][''] for plan, entry in moved.get(REFUSALS, {}).items()},
                         {plan: [None, says] for plan, says in self.REFUSED.items()})
        self.assertEqual({field for entry in moved.get('facts', {}).values() for field in entry['fields']}, self.FACTS)
        filled = {field.split('.', 1)[1] for own in moved.values() for entry in own.values() for field in entry['fields']
                  if field.startswith('field.')}
        self.assertEqual(filled, self.FILLED)
        inputs = {plan: tuple(sorted(field for field in entry['fields'] if field.startswith('inputs.') and not field.startswith('inputs.digest')))
                  for plan, entry in moved.get('readings', {}).items()}
        self.assertEqual({plan: found for plan, found in inputs.items() if found}, self.INPUTS)

    def hold_each_cause(self) -> None:
        """Each reason acts first in the year typed here and gives the figures typed here, to the cent."""
        self.assertLessEqual({(population, plan) for population in ('households', 'added') for plan in self.MOVED.get(population, {})},
                             {(cause.population, cause.plan) for cause in self.CAUSES})
        for cause in self.CAUSES:
            plan = recorded(self.TASK, cause.population, cause.plan)
            for field, figure in cause.figures.items():
                with self.subTest(plan=cause.plan, reason=cause.reason, field=field):
                    self.assertAlmostEqual(plan.ledger(field, cause.year), figure, delta=gate.CENT)

    def hold_the_reference(self) -> None:
        """In every year of every plan with a moved result the recorded figures of the rule are the reference's.

        The year's cash of those plans adds up in the engine of this tree.
        """
        report, compared = engine_identities.Report(), 0
        for population in ('households', 'added'):
            for name in sorted(self.MOVED.get(population, {})):
                plan = recorded(self.TASK, population, name)
                for year in plan.years:
                    for field, figure in self.reference(plan, year).items():
                        compared += 1
                        with self.subTest(plan=name, year=year, field=field):
                            self.assertLessEqual(abs(plan.ledger(field, year) - figure), self.ROUNDING * max(1.0, abs(figure)))
                model = priced(population, name).model
                engine_identities.check_path(report, 'policy', name, lambda: model.run(model.baseline_returns, audit=True))
        self.assertEqual((dict(report.failed), report.first), ({}, []))
        print(f'\n{self.TASK}: {compared} figures of moved plans equal the reference; {sum(report.years.values())} years add up')

    def hold_the_named_edits(self) -> None:
        """The formulas, literals, looks, names and VBA procedures that changed are those typed here."""
        moved = self._moved()
        self.assertEqual({part: {plan: tuple(entry['fields']) for plan, entry in moved[part].items()} for part in BUILD if part in moved},
                         {part: {plan: tuple(sorted(own)) for plan, own in edits.items()} for part, edits in self.EDITS.items()})

    def hold_the_unused_inputs(self) -> None:
        """An input or law block that no rule uses yet, blank or with a value, gives the same view in a Single and a Joint plan."""
        if not self._live():
            return
        entries = gate.declared()
        blocks = {block.key: block for block in entries.staged_blocks}
        rows = {entry.key: entry for entry in entries.staged_inputs}
        self.assertLessEqual(set(self.UNUSED), rows.keys() | blocks.keys())
        for reading, scenario in (('1', 1), ('2 on detailed healthcare', 2)):
            plan = gate.example(reading)
            self.assertEqual(plan.inputs.values[gate.FILING_ROW], ('Single', 'Joint')[scenario - 1])
            for key in self.UNUSED:
                cell = (gate.LAW, blocks[key].cell) if key in blocks else gate.entry_cell(rows[key].row, scenario)
                value = (blocks[key] if key in blocks else rows[key]).values[-1]
                with self.subTest(reading=reading, entry=key):
                    assert cell is not None
                    found = gate.read_example(gate.authored(), reading, {cell: value})
                    # A Single plan leaves a spouse entry out of its fingerprint, as it reads none.
                    if scenario == 2 or key in blocks or not rows[key].joint_only:
                        self.assertNotEqual(found.inputs.digest, plan.inputs.digest)
                    self.assertEqual(gate.stored_view(found.view), gate.stored_view(plan.view))


def show(moved: Mapping[str, Mapping[str, Mapping[str, Any]]]) -> str:
    """Write a movement for a reader: a line for each plan and, for a build, each cell that changed."""
    lines: list[str] = []
    for population, own in moved.items():
        for plan, entry in own.items():
            count = sum(map(len, entry['fields'].values()))
            lines.append(f'{population} {plan}: {entry["status"]}, {count} cells, first year {entry["first_cause_year"]}')
            if population in BUILD:
                lines.append('  ' + ', '.join(entry['fields']))
            elif entry['status'] == 'money':
                lines += [f'  {line.split(" ", 2)[2]}' for line in findings({population: {plan: entry}}, 6)]
    return '\n'.join(lines) or 'Nothing moves.'


def main() -> None:
    """Write a file, or print what this tree moves against the units before a task."""
    parser = ArgumentParser(description=(__doc__ or '').split('\n\n')[0])
    parser.add_argument('--write', metavar='TASK', help='write the base or the newest unit from this checkout')
    parser.add_argument('--show', metavar='TASK', help='print what this tree moves against the units before a task')
    arguments = parser.parse_args()
    if arguments.write:
        write(arguments.write)
    if arguments.show:
        print(show(engine_moves(before(arguments.show))))


if __name__ == '__main__':
    main()

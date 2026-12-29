"""The policy fixture: each household's state policy as Python's ``TaxTables.for_year`` builds it (unit K-4a).

The VBA state policy (``EngineStatePolicy``) is built from the entered inputs: the state policy a
workbook names, the plan's own facts and its law cells. This module writes, for every household
of design section 6 and the constructed policy households, the blocks of the facts mode, the
state policy's jurisdiction and version, and what Python builds for every year on both price
paths; ``ParityQuote_Run`` (mode ``policy``) builds the same in VBA and ``compare`` holds them
equal by hex.

States, identities and invariants (design ``r2/design-k-4.md``, section 2):

- A year is priced (status 0) or refused with the first reason ``for_year`` raises (``STATUS``).
- I7 policy parity: for a priced year every federal policy value, every state policy value
  (``parity_fields.STATE_POLICY_FIELDS``) and every number of every state schedule
  (``state_schedules.year_schedules``, written as the quote facts carry it) equal Python's by
  hex. A refused year has the same status in both engines, with no other value: refusals equal
  both ways.
- Reachability (design section 3.3): a workbook can name only the policies
  ``state_policy.resolve_table_state_policy`` resolves (``admitted``). The Kansas candidate and its
  nominal planning policy are priced here for parity but no workbook input reaches them: they are
  counted and named (``NOT_ADMITTED``). The Missouri owner preview is no for_year policy
  (``NOT_PRICED``).
- The state law constants travel as one exact vector (``STATE_LAW``), as the quote's BIG and T0
  do: none is a literal in VBA.
- I9 fresh oracle: the manifest records the git tree of ``tools``; ``check_tree`` refuses another.

    python tests/engine_policy_fixture.py OUT_DIR [--run]
"""

from __future__ import annotations

import sys
from collections.abc import Mapping, Sequence
from dataclasses import dataclass, field, replace
from pathlib import Path
from types import MappingProxyType
from typing import Any

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'tools'))

import engine_fixture  # noqa: E402
from published_tax import CALIFORNIA_CREDIT_THRESHOLD_GROWTH_2026  # noqa: E402
from engine_fixture import encode, fixture_folder, plan_blocks, price_path, write_blocks  # noqa: E402
from engine_quote_fixture import _schedule_rows, check_tree, tools_tree  # noqa: E402
from parity_fields import POLICY_FIELDS, STATE_POLICY_FIELDS, fields_digest  # noqa: E402
from risk_engine import kansas_shared_quote, kansas_tax, missouri_tax, oregon_shared_quote as oregon, state_schedules  # noqa: E402
from risk_engine.kansas_tax import (  # noqa: E402
    KANSAS_JOINT_AMOUNTS, KANSAS_LOWER_RATE, KANSAS_SINGLE_AMOUNTS, KANSAS_UPPER_RATE,
)
from risk_engine.missouri_bracket_forecast import MISSOURI_PLAN_CHART  # noqa: E402
from risk_engine.missouri_editable_tax import MISSOURI_OWNER_PREVIEW  # noqa: E402
from risk_engine.missouri_shared_quote import _BASES, _BOUNDS, _RATES  # noqa: E402
from risk_engine.oregon_indexed_forecast import _SINGLE_TOP  # noqa: E402
from risk_engine.plan_inputs import PlanInputs  # noqa: E402
from risk_engine.schedule import NeedsReview  # noqa: E402
from risk_engine.shared_state_quote import SharedStateQuote  # noqa: E402
from risk_engine.state_quote import CaliforniaQuote, KansasQuote, NoStateIncomeTax  # noqa: E402
from state_policy import (  # noqa: E402
    CALIFORNIA_POLICY, CALIFORNIA_POLICY_V1, FLORIDA_POLICY, KANSAS_CANDIDATE_POLICY,
    KANSAS_PLANNING_POLICY, KANSAS_SHARED_POLICY, MISSOURI_POLICY, OREGON_SHARED_POLICY, TEXAS_POLICY,
    StatePolicy, resolve_table_state_policy,
)

MODE = 'policy'
SCHEMA = 1
ROOT = Path(__file__).resolve().parents[1]
POLICY_MODULE = ROOT / 'tools' / 'vba' / 'engine' / 'EngineStatePolicy.bas'

# Every state policy for_year prices, in EngineStatePolicy's code order (SP_FLORIDA = 1 to SP_KANSAS_PLANNING = 9).
POLICIES: tuple[StatePolicy, ...] = (
    FLORIDA_POLICY, TEXAS_POLICY, CALIFORNIA_POLICY, CALIFORNIA_POLICY_V1, KANSAS_SHARED_POLICY, OREGON_SHARED_POLICY,
    MISSOURI_POLICY, KANSAS_CANDIDATE_POLICY, KANSAS_PLANNING_POLICY,
)
# A policy no TaxTables accepts, and how the annual model prices it instead.
NOT_PRICED: Mapping[str, str] = {
    MISSOURI_OWNER_PREVIEW.version: 'the Missouri owner preview: TaxTables refuses it; the annual model prices its '
                                    "federal part on Florida's policy and its state tax by the at-par quote alone, "
                                    'which the VBA quote refuses as NeedsReview (design 9.1)',
}
# The policies no workbook input reaches, and why (the K-4a reachability proof; design section 3.3).
NOT_ADMITTED: Mapping[str, str] = {
    KANSAS_CANDIDATE_POLICY.version: 'the independent Kansas candidate: no workbook catalog lists it '
                                     '(state_policy.resolve_table_state_policy refuses its version)',
    KANSAS_PLANNING_POLICY.version: 'the Kansas nominal planning policy: no workbook catalog lists it',
}

# Each reason for_year gives for refusing a year, by its start, and the status both engines answer.
STATUS: dict[str, int] = {
    'The Kansas candidate supports only tax year 2027.': 1,
    'Kansas tax year must be': 2,
    'The Kansas candidate requires the published federal tables.': 3,
    'Kansas requires finite inflation': 4,
    'The Kansas candidate requires the first projection year': 5,
    'The Kansas candidate requires a primary age': 6, 'The Kansas candidate requires a whole spouse age': 6,
    'Tax_Tables!': 7,
    'Tax bracket floors must start at zero and ascend.': 8,
}
STATUS_NAMES: dict[int, str] = {1: 'KansasOnly2027', 2: 'KansasYearRange', 3: 'KansasUnpublished', 4: 'KansasNotFinite',
                                5: 'KansasFirstProjection', 6: 'KansasAges', 7: 'LawMissing', 8: 'FloorsNotAscending'}
# Statuses no household of the fixture reaches, and why.
STATUS_NOT_REACHED: Mapping[str, str] = {
    'KansasYearRange': 'a plan year before 2026 or after 9999 under the Kansas planning policy: every plan starts '
                       'in 2026 or later and ends before 2200',
    'KansasNotFinite': 'the facts refuse an inflation rate of -100% or less and a tax index that is not finite',
    'KansasFirstProjection': "the facts compound a year's tax index from 1 by the dating rates, so the first "
                             'projection year always holds 1 + its own rate exactly',
    'KansasAges': 'the facts hold ages as whole numbers of zero or more, and a single filer has spouse age 0',
}


def state_law() -> list[tuple[str, float]]:
    """The state law constants EngineStatePolicy reads, in its SL_ order, named, from the Python they copy."""
    amounts = (KANSAS_SINGLE_AMOUNTS, KANSAS_JOINT_AMOUNTS)
    law: list[tuple[str, float]] = [
        ('ca_threshold_growth', CALIFORNIA_CREDIT_THRESHOLD_GROWTH_2026),
        ('ca_income_year', CALIFORNIA_POLICY.published_income_year),
        ('ca_sdi_year', CALIFORNIA_POLICY.published_sdi_year),
    ]
    for label, chosen in zip(('single', 'joint'), amounts, strict=True):
        law += [(f'ks_{label}_deduction', chosen.standard_deduction), (f'ks_{label}_age_addition', chosen.age_addition),
                (f'ks_{label}_exemption', chosen.personal_exemption), (f'ks_{label}_band', chosen.lower_band_limit)]
    law += [('ks_lower_rate', KANSAS_LOWER_RATE), ('ks_upper_rate', KANSAS_UPPER_RATE),
            ('ks_first_year', kansas_shared_quote.FIRST_YEAR), ('ks_confirmed_last', kansas_tax._CONFIRMED_YEARS[-1]), ('ks_last_year', 9999),
            ('ks_age', 65), ('or_first_year', oregon.FIRST_YEAR),
            ('or_single_deduction', oregon.SINGLE_DEDUCTION), ('or_joint_deduction', oregon.JOINT_DEDUCTION),
            ('or_exemption_credit', oregon.EXEMPTION_CREDIT)]
    law += [(f'or_cap_step_{k}', step) for k, step in enumerate(oregon.CAP_STEPS, 1)]
    law += [(f'or_cap_tier_{k}', tier) for k, tier in enumerate(oregon.CAP_TIERS, 1)]
    law += [('or_single_age_addition', oregon.SINGLE_AGE_ADDITION), ('or_joint_age_addition', oregon.JOINT_AGE_ADDITION),
            ('or_exemption_limit', oregon.EXEMPTION_LIMIT), ('or_lower_rate', oregon.LOWER_RATE)]
    law += [(f'or_step_{k}', step) for k, step in enumerate(oregon.STEPS, 1)]
    law += [('or_age', oregon.AGE)]
    law += [(f'or_single_floor_{k}', floor_) for k, floor_ in enumerate(oregon.SINGLE_FLOORS, 1)]
    law += [('or_single_top', _SINGLE_TOP), ('or_deduction_multiple', 5), ('or_bracket_multiple', 50),
            ('or_index_guard', oregon.INDEX_GUARD)]
    law += [(f'or_chart_rate_{k}', rate) for k, rate in enumerate(oregon.CHART_RATES, 1)]
    law += [('or_chart_rounded', float(oregon.CHART_ROUNDED)),
            ('mo_first_year', MISSOURI_PLAN_CHART.year)]
    law += [(f'mo_tier_bound_{k}', bound) for k, bound in enumerate(missouri_tax._FEDERAL_DEDUCTION_BOUNDS, 1)]
    law += [(f'mo_tier_rate_{k}', rate) for k, rate in enumerate(missouri_tax._FEDERAL_DEDUCTION_RATES, 1)]
    law += [(f'mo_bound_{k}', bound) for k, bound in enumerate(_BOUNDS, 1)]
    law += [(f'mo_base_{k}', base) for k, base in enumerate(_BASES, 1)]
    law += [(f'mo_rate_{k}', rate) for k, rate in enumerate(_RATES, 1)]
    law += [('mo_pension_cap', missouri_tax._PRIVATE_PENSION_CAP),
            ('mo_pension_single_limit', missouri_tax._PRIVATE_PENSION_SINGLE_LIMIT),
            ('mo_pension_combined_limit', missouri_tax._PRIVATE_PENSION_COMBINED_LIMIT),
            ('mo_deduction_cap_single', missouri_tax._federal_deduction_parameters(0, False)[1]),
            ('mo_deduction_cap_joint', missouri_tax._federal_deduction_parameters(0, True)[1]),
            ('isclose_relative', 1e-12)]
    return [(name, float(value)) for name, value in law]


STATE_LAW: tuple[str, ...] = tuple(name for name, _ in state_law())
Key = tuple[int, int, int, int]   # path, schedule (0 for the year's own values), calendar year, field or place
FIELD = {name.split('!', 1)[1]: index for index, name in enumerate(POLICY_FIELDS, 1)}


def status_of(error: Exception) -> int:
    """Return the status of a reason for_year gave; a reason not in ``STATUS`` is a fault, raised again."""
    text = str(error)
    matched = [start for start in STATUS if text.startswith(start)]
    if not matched:
        raise error
    return STATUS[max(matched, key=len)]


def admitted(policy: StatePolicy) -> bool:
    """Whether a workbook can name this policy: the shared state table's catalog resolves it."""
    try:
        return resolve_table_state_policy(policy.jurisdiction, policy.version) == policy
    except ValueError:
        return False


def kind_of(tax: Any) -> int:
    """The state kind of a priced year, as the quote facts and EngineStatePolicy name it."""
    state = tax.state
    if isinstance(state, NoStateIncomeTax):
        return 0
    if isinstance(state, CaliforniaQuote):
        return 1
    if isinstance(state, KansasQuote):
        return 5
    if isinstance(state, SharedStateQuote):
        return {KANSAS_SHARED_POLICY: 2, OREGON_SHARED_POLICY: 3, MISSOURI_POLICY: 4}[state.policy]
    raise ValueError(f'No state kind for {type(state).__name__}.')


def state_values(tax: Any) -> tuple[list[float], list[list[float]]]:
    """The state policy values of one priced year in ``STATE_POLICY_FIELDS`` order, and its schedules' numbers."""
    value: dict[str, float] = dict.fromkeys(STATE_POLICY_FIELDS, 0.0)
    for chart, label, length in ((tax._ordinary, 'ordinary', 7), (tax._gains, 'gains', 3)):
        for k in range(length):
            value[f'{label}_rate_{k + 1}'] = chart.rates[k]
            value[f'{label}_base_{k + 1}'] = chart.bases[k]
    state = tax.state
    kind = kind_of(tax)
    value['state_kind'] = float(kind)
    schedules: tuple[Any, ...] = ()
    if kind == 1:
        value.update(ca_deduction=state.deduction, ca_surtax_threshold=state.surtax_threshold,
                     ca_surtax_rate=state.surtax_rate, ca_credit=state.credit, ca_credit_count=float(state.credit_count),
                     ca_credit_threshold=state.credit_threshold, ca_credit_reduction=state.credit_reduction,
                     ca_credit_step=state.credit_step, ca_has_sdi_rate=float(state.sdi_rate is not None),
                     ca_sdi_rate=state.sdi_rate or 0.0, ca_policy_v1=float(state.policy == CALIFORNIA_POLICY_V1))
        for k in range(9):
            value[f'ca_floor_{k + 1}'] = state.brackets.floors[k]
            value[f'ca_rate_{k + 1}'] = state.brackets.rates[k]
            value[f'ca_base_{k + 1}'] = state.brackets.bases[k]
        try:
            schedules = state_schedules.california_schedules(state)
        except NeedsReview:
            value['ca_steps_review'] = 1.0
            schedules = (state_schedules._california_chart(state),)
    elif kind == 5:
        value.update(state_joint=float(state.filing_status == 'MFJ'), state_primary_age=float(state.primary_age),
                     state_spouse_age=float(state.spouse_age or 0), ks_tax_year=float(state.year.tax_year),
                     ks_source_year=float(state.year.source_year), ks_projected=float(state.year.projected))
        schedules = state_schedules.year_schedules(tax)
    elif kind in (2, 3, 4):
        aged = int(state.primary_age >= 65) + int(state.joint and state.spouse_age >= 65)
        amounts = KANSAS_JOINT_AMOUNTS if state.joint else KANSAS_SINGLE_AMOUNTS
        value.update(state_year=float(state.year), state_first_year=float(state_schedules._FIRST_YEARS[state.policy][1]),
                     state_joint=float(state.joint), state_primary_age=float(state.primary_age),
                     state_spouse_age=float(state.spouse_age), state_tax_index=state.tax_index,
                     state_inflation=state.inflation, state_federal_deduction=state.federal_deduction,
                     state_wage_base=state.wage_base,
                     ks_deduction=float(amounts.standard_deduction + amounts.age_addition * aged),
                     ks_exemption=float(amounts.personal_exemption), mo_pension_cap=float(missouri_tax._PRIVATE_PENSION_CAP),
                     mo_pension_limit=float(missouri_tax._PRIVATE_PENSION_COMBINED_LIMIT if state.joint
                                            else missouri_tax._PRIVATE_PENSION_SINGLE_LIMIT),
                     mo_deduction_cap=float(missouri_tax._federal_deduction_parameters(0, state.joint)[1]))
        if kind == 3:
            value['or_deduction'] = float(state_schedules._oregon_deduction(state))
        schedules = state_schedules.year_schedules(tax)
    value['schedule_count'] = float(len(schedules))
    return [float(value[name]) for name in STATE_POLICY_FIELDS], [_schedule_rows(sch) for sch in schedules]


def expected_path(inputs: PlanInputs, path: int, inflation: Sequence[float]) -> dict[Key, float]:
    """Every value of one price path of one household, keyed as the VBA harness writes them."""
    from risk_engine.facts import law_cells, plan_facts
    from risk_engine.tax import TaxTables

    tables = TaxTables.from_cells(law_cells(inputs), state_policy=inputs.state_policy)
    rows: dict[Key, float] = {}
    for year in plan_facts(inputs, None if path == 0 else tuple(inflation)).years:
        try:
            tax = tables.for_year(year.year, year.dating_rate, year.tax_index, year.filing_status, year.age,
                                  year.spouse_age)
        except ValueError as error:
            rows[(path, 0, year.year, FIELD['status'])] = float(status_of(error))
            continue
        fixed, schedules = state_values(tax)
        for place, number in enumerate((0.0, *engine_fixture.federal_values(tax), *fixed), 1):
            rows[(path, 0, year.year, place)] = number
        for number, numbers in enumerate(schedules, 1):
            for place, value in enumerate(numbers, 1):
                rows[(path, number, year.year, place)] = value
    return rows


def ledger_line(key: Key, value: float) -> str:
    """One ledger line, as ParityCodec_LedgerLine writes it."""
    return f'{key[0]} {key[1]} {key[2]} {key[3]} {encode(value)}\n'


def export_household(folder: Path, inputs: PlanInputs) -> dict[str, int]:
    """Write one household's blocks, state policy and expected values; return its counts."""
    inflation = price_path(folder.name, inputs)
    folder.mkdir(parents=True, exist_ok=True)
    write_blocks(folder / 'inputs.txt', plan_blocks(inputs, inflation))
    policy = inputs.state_policy
    (folder / 'state.txt').write_text(f'{policy.jurisdiction}\n{policy.version}\n', encoding='ascii')
    rows = {**expected_path(inputs, 0, inflation), **expected_path(inputs, 1, inflation)}
    (folder / 'expected.txt').write_text(''.join(ledger_line(key, value) for key, value in rows.items()),
                                         encoding='ascii')
    statuses = [int(value) for key, value in rows.items() if key[1] == 0 and key[3] == FIELD['status']]
    return {'households': 1, 'years': len(statuses), 'refused': sum(1 for status in statuses if status),
            'values': len(rows)}


def half_dollar_credit(inputs: PlanInputs, parity: int) -> float:
    """A published California credit (B244) whose amount in the first year at the entered rate is a whole dollar
    of the given parity (0 even, 1 odd) and a half, exactly: ``Int(x + 0.5)`` and banker's rounding part there
    beside an even dollar."""
    import math

    from risk_engine.facts import plan_facts

    index = plan_facts(inputs, None).years[0].tax_index
    whole = math.floor(float(inputs.law['B244']) * index)
    target = whole + (whole + parity) % 2 + 0.5
    credit = target / index
    for _ in range(1000):
        if credit * index == target:
            return credit
        credit = math.nextafter(credit, math.inf if credit * index < target else -math.inf)
    raise ValueError(f'No credit lands on {target} at the index {index!r}.')


def constructed(found: Mapping[str, PlanInputs]) -> dict[str, PlanInputs]:
    """The constructed policy households: rules no recorded household reaches, each from a recorded one.

    California on ca-individual-v1 (single and joint), on the unpublished federal tables, with no
    published disability rate (B251 absent), with a credit interval off whole dollars (the
    staircase needs review), with a missing surcharge threshold (B45) and with floors that do not
    ascend; the Kansas candidate (single, joint, and on the unpublished tables) and its nominal
    planning policy (single and joint). Then California with an indexed credit at an even and an odd
    dollar and a half (the whole-dollar rounding, ``half_dollar_credit``), with two equal floors (a
    zero-width band, which for_year allows) and with a credit reduction of 0 (no review); and a
    deflation price path (an entered rate of -2%, so the tax index falls below 1) in Oregon (single
    and joint: the floors held at their 2026 values), Missouri and California.
    """
    def deflation(inputs: PlanInputs) -> PlanInputs:
        """The inputs with an entered inflation rate of -2% a year."""
        return replace(inputs, values=MappingProxyType({**inputs.values, 14: -0.02}))

    def law(inputs: PlanInputs, **cells: float | None) -> PlanInputs:
        """The inputs with some law cells set, or removed when None."""
        changed = dict(inputs.law)
        for place, value in cells.items():
            if value is None:
                changed.pop(place, None)
            else:
                changed[place] = value
        return replace(inputs, law=MappingProxyType(changed))

    ca_single, ca_joint, ks_single, ks_joint = (found[name] for name in ('ca-single', 'ca-joint', 'ks-single', 'ks-joint'))
    ca_floor = float(ca_joint.law['E32'])
    built = {
        'policy-ca-v1-single': replace(ca_single, state_policy=CALIFORNIA_POLICY_V1),
        'policy-ca-v1-joint': replace(ca_joint, state_policy=CALIFORNIA_POLICY_V1),
        'policy-ca-unpublished': law(ca_joint, B219=0.0),
        'policy-ca-no-published-sdi': law(ca_single, B251=None),
        'policy-ca-steps-review': law(ca_joint, B194=2500.5),
        'policy-ca-missing-surcharge': law(ca_single, B45=None),
        'policy-ca-floors-descend': law(ca_joint, E31=ca_floor + 1.0),
        'policy-kansas-candidate-single': replace(ks_single, state_policy=KANSAS_CANDIDATE_POLICY),
        'policy-kansas-candidate-joint': replace(ks_joint, state_policy=KANSAS_CANDIDATE_POLICY),
        'policy-kansas-candidate-unpublished': replace(law(ks_joint, B219=0.0), state_policy=KANSAS_CANDIDATE_POLICY),
        'policy-kansas-planning-single': replace(ks_single, state_policy=KANSAS_PLANNING_POLICY),
        'policy-kansas-planning-joint': replace(ks_joint, state_policy=KANSAS_PLANNING_POLICY),
        'policy-ca-half-dollar-even': law(ca_single, B244=half_dollar_credit(ca_single, 0)),
        'policy-ca-half-dollar-odd': law(ca_single, B244=half_dollar_credit(ca_single, 1)),
        'policy-ca-floors-equal': law(ca_joint, E31=ca_floor),
        'policy-ca-no-credit-reduction': law(ca_single, B195=0.0),
        'policy-oregon-deflation-single': deflation(found['or-single']),
        'policy-oregon-deflation-joint': deflation(found['or-joint']),
        'policy-missouri-deflation': deflation(found['mo-joint']),
        'policy-ca-deflation': deflation(ca_single),
    }
    return built


def households() -> dict[str, PlanInputs]:
    """The households of the policy fixture: those of the facts fixture (design section 6), then the constructed."""
    found = engine_fixture.fixture_households()
    return {**found, **constructed(found)}


def write_fixture(out: Path, chosen: Mapping[str, PlanInputs]) -> dict[str, int]:
    """Write the policy fixture of the chosen households into ``out``; return its counts."""
    out = fixture_folder(out)
    totals = {'households': 0, 'years': 0, 'refused': 0, 'values': 0, 'not_admitted': 0}
    lines = []
    for name, inputs in chosen.items():
        for key, count in export_household(out / name, inputs).items():
            totals[key] += count
        verdict = admitted(inputs.state_policy)
        totals['not_admitted'] += int(not verdict)
        lines.append(f'{name} {int(verdict)}\n')
    (out / 'households.txt').write_text(''.join(f'{name}\n' for name in chosen), encoding='ascii')
    (out / 'admitted_expected.txt').write_text(''.join(lines), encoding='ascii')
    law = [value for _, value in state_law()]
    (out / 'state_law.txt').write_text(f'count {len(law)}\n' + ''.join(f'{encode(value)}\n' for value in law),
                                       encoding='ascii')
    manifest = {'mode': MODE, 'schema': str(SCHEMA), 'fields_digest': fields_digest(POLICY_FIELDS),
                'tools_tree': tools_tree(), **{f'count_{key}': str(value) for key, value in totals.items()}}
    (out / 'manifest.txt').write_text(''.join(f'{key} {value}\n' for key, value in manifest.items()), encoding='ascii')
    return totals


def read_manifest(folder: Path) -> dict[str, str]:
    """Read the manifest: one ``key value`` a line."""
    return dict(line.split(' ', 1) for line in (folder / 'manifest.txt').read_text(encoding='ascii').splitlines())


def read_rows(path: Path) -> tuple[dict[Key, float], list[Key]]:
    """Read a ledger file into rows by key, and the keys that appear twice."""
    rows: dict[Key, float] = {}
    repeated: list[Key] = []
    for line in path.read_text(encoding='ascii').splitlines():
        tokens = line.split(' ')
        key = (int(tokens[0]), int(tokens[1]), int(tokens[2]), int(tokens[3]))
        if key in rows:
            repeated.append(key)
        rows[key] = engine_fixture.decode(tokens[4:])
    return rows, repeated


@dataclass
class PolicyReport:
    """The comparison of one policy run: values compared, each difference named, the refusals and the admissions."""

    compared: int = 0
    differing: list[str] = field(default_factory=list)
    missing: list[str] = field(default_factory=list)
    extra: list[str] = field(default_factory=list)
    repeated: list[str] = field(default_factory=list)
    statuses: dict[str, int] = field(default_factory=dict)
    by_state: dict[str, dict[str, int]] = field(default_factory=dict)
    admitted_differing: list[str] = field(default_factory=list)
    not_admitted: list[str] = field(default_factory=list)

    @property
    def exact(self) -> bool:
        """True when every value is equal by hex and none is missing, extra or repeated, and admissions agree."""
        return not (self.differing or self.missing or self.extra or self.repeated or self.admitted_differing)


def key_name(household: str, key: Key) -> str:
    """Name a key: the household, the path, the year, and the field or the schedule's place."""
    where = POLICY_FIELDS[key[3] - 1] if key[1] == 0 and 0 < key[3] <= len(POLICY_FIELDS) else \
        f'schedule {key[1]} place {key[3]}'
    return f'{household} path {key[0]} {key[2]} {where}'


def compare(folder: Path) -> PolicyReport:
    """Compare every household's ``actual.txt`` with its ``expected.txt`` by hex, and the admissions."""
    manifest = read_manifest(folder)
    if manifest.get('mode') != MODE:
        raise ValueError(f'The fixture is for mode {manifest.get("mode")}, not {MODE}.')
    report = PolicyReport()
    status_field = FIELD['status']
    for name in (folder / 'households.txt').read_text(encoding='ascii').splitlines():
        expected, again = read_rows(folder / name / 'expected.txt')
        path = folder / name / 'actual.txt'
        actual, repeated = read_rows(path) if path.exists() else ({}, [])
        report.repeated += [key_name(name, key) for key in (*again, *repeated)]
        state = (folder / name / 'state.txt').read_text(encoding='ascii').split()[0]
        tally = report.by_state.setdefault(state, {'years': 0, 'refused': 0, 'values': 0})
        for key, value in expected.items():
            if key[1] == 0 and key[3] == status_field:
                label = STATUS_NAMES[int(value)] if value else 'priced'
                report.statuses[label] = report.statuses.get(label, 0) + 1
                tally['years'] += 1
                tally['refused'] += int(value != 0)
            if key not in actual:
                report.missing.append(key_name(name, key))
                continue
            report.compared += 1
            tally['values'] += 1
            if actual[key].hex() != value.hex():
                report.differing.append(f'{key_name(name, key)}: Python {value.hex()}, VBA {actual[key].hex()}')
        report.extra += [key_name(name, key) for key in actual if key not in expected]
    expected_admitted = (folder / 'admitted_expected.txt').read_text(encoding='ascii').splitlines()
    path = folder / 'admitted.txt'
    actual_admitted = path.read_text(encoding='ascii').splitlines() if path.exists() else []
    if actual_admitted != expected_admitted:
        report.admitted_differing = [f'Python {line}, VBA {actual_admitted[k] if k < len(actual_admitted) else "missing"}'
                                     for k, line in enumerate(expected_admitted)
                                     if k >= len(actual_admitted) or actual_admitted[k] != line]
    report.not_admitted = [line.split(' ')[0] for line in expected_admitted if line.endswith(' 0')]
    return report


POLICY_ENTRY = 'Standard.ParityQuote.ParityQuote_Run'
POLICY_LIMIT = 1800.0


def run_policy(profile: Path, folder: Path, *, limit: float = POLICY_LIMIT) -> tuple[Any, PolicyReport | None]:
    """Run the VBA policy mode on a written fixture and compare its answers with Python's."""
    import engine_parity

    check_tree(read_manifest(folder))
    for stale in ('admitted.txt', 'answered.txt', 'done.txt', 'error.txt', 'started.txt'):
        (folder / stale).unlink(missing_ok=True)
    for name in (folder / 'households.txt').read_text(encoding='ascii').splitlines():
        (folder / name / 'actual.txt').unlink(missing_ok=True)
    outcome = engine_parity.run_macro(profile, POLICY_ENTRY, {engine_parity.FOLDER_VARIABLE: str(folder)},
                                      done=folder / 'done.txt', limit=limit, started=folder / 'started.txt')
    if outcome.status != 'done':
        return outcome, None
    return outcome, compare(folder)


def summary(report: PolicyReport) -> str:
    """The figures of one comparison, as a run prints them."""
    states = '; '.join(f'{state}: {tally["years"]} years, {tally["refused"]} refused, {tally["values"]} values'
                       for state, tally in sorted(report.by_state.items()))
    return (f'compared {report.compared}, differing {len(report.differing)}, missing {len(report.missing)}, '
            f'extra {len(report.extra)}, repeated {len(report.repeated)}, statuses {report.statuses}, '
            f'admissions differing {len(report.admitted_differing)}, not admitted {report.not_admitted}; by state: '
            f'{states}; exact {report.exact}')


def main(arguments: Sequence[str]) -> int:
    """Write the policy fixture into OUT and, with ``--run``, run it in LibreOffice and print the comparison."""
    out = Path(arguments[0]).resolve()
    counts = write_fixture(out / 'fixture', households())
    print(' '.join(f'{name} {value}' for name, value in counts.items()), flush=True)
    if '--run' not in arguments:
        return 0
    import engine_parity

    profile = out / 'profile'
    created = engine_parity.create_profile(profile)
    if created.status != 'done':
        print(f'No LibreOffice profile: {created.status} {created.detail}')
        return 2
    engine_parity.install_profile(profile, engine_parity.loader_sources())
    outcome, report = run_policy(profile, out / 'fixture')
    print(f'run {outcome.status} in {outcome.seconds:.1f} s {outcome.detail}')
    if report is None:
        return 1
    print(summary(report))
    return 0 if report.exact else 1


if __name__ == '__main__':
    raise SystemExit(main(sys.argv[1:]))

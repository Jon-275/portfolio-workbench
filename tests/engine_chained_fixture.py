"""The chained leg of the quote parity (design section 4.2): VBA's own facts and policy go into its quote.

The isolated leg (``engine_quote_fixture``) hands VBA the whole quote-facts vector Python built.
In the chained leg VBA loads each recorded household's entered inputs, builds its own K-3 year
facts (``EngineFacts``), its federal policy (``EnginePolicy``) and its state policy and schedules
(``EngineStatePolicy``), and writes every place of the vector those build in place of Python's
(``ParityQuote``'s ``ChainVector``); it then prices the same requests on that vector.

States, identities and invariants:

- A chained case is one recorded year (``engine_quote_fixture.capture``) of a household of the
  policy fixture, at the entered inflation rate (path 0), the path the recorded run priced.
- ``CHAINED`` names, for each place VBA builds, the value it copies: a federal policy value, a
  state policy value or a year fact. ``FROM_PYTHON`` names every other place and why it still
  comes from Python's vector: the walk's balances, losses and cash, which the K-5 funding pass
  builds, and the exact transport's constants. The two cover the fixed places once.
- The tables (the two federal bracket charts and the state schedules) come from VBA's policy.
- Chained parity: the vector VBA assembles equals Python's ``flatten`` by hex at every place,
  and every answer equals Python's by hex, as in the isolated leg (I1 to I6).
- ``chained_vector`` is the same assembly in Python from ``for_year`` and the year facts; it
  equals ``flatten`` on every recorded year, which proves every quote place derived from
  ``for_year`` or the facts is a policy or fact field (no Calc needed).

    python tests/engine_chained_fixture.py OUT_DIR [--all] [--run]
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
import engine_quote_fixture as quote  # noqa: E402
import saved_ledger  # noqa: E402
from engine_fixture import encode, plan_blocks, price_path, write_blocks  # noqa: E402
from engine_policy_fixture import state_law, state_values  # noqa: E402
from parity_fields import POLICY_FIELDS, STATE_POLICY_FIELDS  # noqa: E402
from risk_engine.facts import plan_facts, senior_law  # noqa: E402
from risk_engine.plan_inputs import PlanInputs  # noqa: E402
from risk_engine.social_security import primary_share  # noqa: E402

# The places VBA builds itself, each with its source: ('policy', a federal policy field), ('state', a state policy
# field), ('fact', a year fact), ('senior', a field of the year's deduction for people of 65 or over), ('household', a year fact written only for a state with a shared household, 0
# otherwise) or ('share', the primary's part of a pair of such facts). HAS_HOUSEHOLD is 1 for exactly those states.
FEDERAL_PLACES = ('FEDERAL_DEDUCTION', 'LOSS_LIMIT', 'SS_LOW', 'SS_HIGH', 'SS_LOW_RATE', 'SS_HIGH_RATE', 'NIIT_RATE',
                  'NIIT_THRESHOLD', 'AMT_EXEMPTION', 'AMT_PHASEOUT', 'AMT_PHASEOUT_RATE', 'AMT_THRESHOLD', 'AMT_RATE',
                  'AMT_UPPER_RATE')
STATE_PLACES = ('STATE_KIND', 'CA_DEDUCTION', 'CA_SURTAX_THRESHOLD', 'CA_SURTAX_RATE', 'CA_CREDIT', 'CA_CREDIT_COUNT',
                'CA_CREDIT_THRESHOLD', 'CA_CREDIT_REDUCTION', 'CA_CREDIT_STEP', 'CA_HAS_SDI_RATE', 'CA_POLICY_V1',
                'CA_STEPS_REVIEW', 'STATE_YEAR', 'STATE_FIRST_YEAR', 'STATE_JOINT', 'STATE_PRIMARY_AGE',
                'STATE_SPOUSE_AGE', 'STATE_TAX_INDEX', 'STATE_INFLATION', 'STATE_FEDERAL_DEDUCTION', 'KS_DEDUCTION',
                'KS_EXEMPTION', 'OR_DEDUCTION', 'MO_PENSION_CAP', 'MO_PENSION_LIMIT', 'MO_DEDUCTION_CAP')
CHAINED: dict[str, tuple[str, str]] = {
    **{name: ('policy', name.lower()) for name in FEDERAL_PLACES},
    **{f'ACA_{band}_{part}': ('policy', f'aca_band_{band}_{part.lower()}')
       for band in range(1, 7) for part in ('START', 'END', 'LOW', 'HIGH')},
    **{name: ('state', name.lower()) for name in STATE_PLACES},
    'SOCIAL_SECURITY': ('fact', 'social_security'), 'TAX_EXEMPT_INTEREST': ('fact', 'exempt'),
    'HSA_CONTRIBUTION': ('fact', 'hsa_contribution'), 'CASH_INCOME': ('fact', 'cash_income'),
    'ACA_ACTUAL': ('fact', 'aca_actual'), 'ACA_BENCHMARK': ('fact', 'aca_benchmark'),
    'ACA_FPL': ('fact', 'aca_guideline'),
    'SENIOR_PEOPLE': ('senior', 'people'), 'SENIOR_AMOUNT': ('senior', 'amount'), 'SENIOR_PHASEOUT_RATE': ('senior', 'rate'),
    'SENIOR_PHASEOUT_START': ('senior', 'start'),
    'HAS_HOUSEHOLD': ('household', ''),
    'HH_PRIMARY_BENEFIT_SHARE': ('share', 'benefit_by_owner'), 'HH_PRIMARY_WAGES': ('household', 'primary_wages'),
    'HH_PRIMARY_DEFERRAL': ('household', 'deferral_by_owner_primary'),
    'HH_PRIMARY_HSA': ('household', 'primary_hsa_contribution'),
    'HH_OTHER_INCOME': ('household', 'other_income'), 'HH_ACTUAL': ('household', 'aca_actual'),
    'HH_BENCHMARK': ('household', 'aca_benchmark'), 'HH_FPL': ('household', 'aca_guideline'),
}
_WALK = ('annual._advance computes it for the year from the balances the walk carries and the plan inputs; the K-5 '
         'funding pass builds it')
_PAY = 'annual._advance reads it from the confirmed payroll when there is one; K-5 ports that branch'
FROM_PYTHON: dict[str, str] = {
    'OWNED': 'owned brokerage enters through the scenario, which no workbook reader sets (refused alike, design 9.1)',
    'MISSOURI_AT_PAR': 'the Missouri at-par quote enters through the scenario, which no workbook reader sets',
    'ORDINARY_INCOME': _PAY, 'PAYROLL_TAX': _PAY, 'SDI': _PAY,
    'QUALIFIED_DIVIDENDS': f'the unsold yield on the opening brokerage balance: {_WALK}',
    'INVESTMENT_INTEREST': f'the unsold yield on the opening brokerage balance: {_WALK}',
    'STATE_EXEMPT_INTEREST': f'the unsold yield on the opening brokerage balance: {_WALK}',
    'OPENING_FEDERAL_LOSS': _WALK, 'OPENING_CA_LOSS': _WALK,
    'HH_ACCOUNT_OWNER': "the plan's account owner, which the annual model holds, not the year facts",
    'REQUIRED_SPENDING': _WALK, 'HSA_PAID': _WALK, 'OPENING_TAX_PAYABLE': _WALK, 'TAXABLE_AVAILABLE': _WALK,
    'TRADITIONAL_AVAILABLE': _WALK, 'ROTH_AVAILABLE': _WALK, 'MANDATORY': _WALK, 'HEADROOM': _WALK,
    'OPENING_TRADITIONAL': _WALK, 'BASIS_RATIO': _WALK, 'REQUESTED_CONVERSION': _WALK, 'ORDER': _WALK,
    'CONVERSION_ALLOWED': _WALK, 'HAS_OPENING_BASIS': _WALK, 'OPENING_BROKERAGE_BASIS': _WALK,
    **{name: 'a constant of the exact transport, as in the isolated leg (port rules 10 to 12)'
       for name in ('BIG', 'T0', 'JUMP', 'NEAR', 'REPRICE', 'REPRICE_ULPS', 'PAYING')},
}
SHARED_KINDS = (quote.STATE_KANSAS, quote.STATE_OREGON, quote.STATE_MISSOURI)
Key = quote.Key


def chained_vector(vector: Sequence[float], year: Any, tax: Any) -> list[float]:
    """The vector the chained leg assembles: Python's places but every ``CHAINED`` one, taken from ``for_year``'s
    federal and state policy values and the year facts, then the bracket charts and the schedules from the policy.
    ``ParityQuote``'s ``ChainVector`` builds the same in VBA."""
    federal = dict(zip((name.split('!', 1)[1] for name in POLICY_FIELDS[1:55]), engine_fixture.federal_values(tax),
                       strict=True))
    fixed, schedules = state_values(tax)
    state = dict(zip(STATE_POLICY_FIELDS, fixed, strict=True))
    facts = dict(zip(engine_fixture.fact_fields.VALUES['year'], engine_fixture.group_values('year', year), strict=True))
    shared = state['state_kind'] in SHARED_KINDS
    out = list(vector)
    for name, (source, held) in CHAINED.items():
        place = quote.PLACE[name] - 1
        if source == 'policy':
            out[place] = float(federal[held])
        elif source == 'state':
            out[place] = float(state[held])
        elif source == 'fact':
            out[place] = float(facts[held])
        elif source == 'senior':
            out[place] = float(getattr(tax.senior, held))
        elif source == 'share':
            out[place] = primary_share(*year.benefit_by_owner) if shared else 0.0
        elif not held:
            out[place] = 1.0 if shared else 0.0
        else:
            out[place] = float(facts[held]) if shared else 0.0
    tail = out[:len(quote.QUOTE_FACT_FIELDS)]
    for label, length in (('ordinary', 7), ('gains', 3)):
        tail += [float(length), *(federal[f'{label}_floor_{k}'] for k in range(1, length + 1)),
                 *(state[f'{label}_rate_{k}'] for k in range(1, length + 1)),
                 *(state[f'{label}_base_{k}'] for k in range(1, length + 1))]
    tail.append(state['schedule_count'])
    for rows in schedules:
        tail += rows
    return [float(value) for value in tail]


# Recorded years no engine can build again. v1.7.0 paid this plan's benefit from 45, in 2036. Since task cp5-h1-1 a claim age is 62
# to 70, so its twin claims at 62, in 2053, from when the two have the same year facts. The quote leg still compares these 17
# years, from the recorded facts themselves.
NOT_BUILT = {'audit-claim-claim45': range(2036, 2053)}


def quoted_households() -> dict[str, PlanInputs]:
    """The fixture's households as the recorded quotes hold them: with no limit on 401(k) saving and no earnings test, as in v1.7.0.

    The deduction for people aged 65 or over stays, so that VBA builds it here too (``chained_cases``)."""
    return {name: replace(held, sources=MappingProxyType({**held.sources, 'B512': inputs.sources['B512']}))
            for name, inputs in engine_fixture.fixture_households().items() for held in (saved_ledger.no_limits(inputs),)}


def chained_cases(cases: Sequence[quote.Case], households: Mapping[str, Any]) -> dict[str, list[quote.Case]]:
    """The recorded cases by household, in order, for every household of the policy fixture they come from, but for ``NOT_BUILT``.

    The recorded quotes split a couple's benefits in equal halves and have no deduction for people aged 65 or over, as in v1.7.0.
    Here each year has the share of its own facts and the deduction of its own law, which is what VBA builds."""
    found: dict[str, list[quote.Case]] = {}
    shares: dict[tuple[str, int], float] = {}
    for case in cases:
        plan = case.name.split(' ', 1)[0].split('/', 1)[1]
        if plan in households and year_of(case) not in NOT_BUILT.get(plan, ()):
            tax = case.facts.tax
            law = senior_law(households[plan])
            case = replace(case, facts=replace(case.facts, tax=replace(
                tax, senior=law.of_return(year_of(case), tax.filing_status == 'Single', tax.senior_deduction_count))))
            household = case.facts.income.household
            if household is not None:
                if plan not in found:
                    shares |= {(plan, year.year): primary_share(*year.benefit_by_owner) for year in plan_facts(households[plan], None).years}
                own = replace(household, primary_benefit_share=shares[plan, year_of(case)])
                case = replace(case, facts=replace(case.facts, income=replace(case.facts.income, household=own)))
            found.setdefault(plan, []).append(case)
    return found


def year_of(case: quote.Case) -> int:
    """The calendar year a recorded case quotes."""
    year = case.facts.tax.tax_year
    if year is None:
        raise ValueError(f'{case.name} has no tax year.')
    return int(year)


def write_fixture(out: Path, chosen: Mapping[str, Sequence[quote.Case]],
                  households: Mapping[str, PlanInputs]) -> dict[str, int]:
    """Write the chained fixture into ``out``: the state law, and for each household its blocks, its state policy,
    its cases (each with its calendar year), Python's answers and Python's vectors; return the counts."""
    out.mkdir(parents=True, exist_ok=True)
    totals = {'households': 0, 'cases': 0, 'requests': 0, 'values': 0, 'refused': 0, 'places': 0}
    for name, cases in chosen.items():
        inputs = households[name]
        folder = out / name
        folder.mkdir(parents=True, exist_ok=True)
        write_blocks(folder / 'inputs.txt', plan_blocks(inputs, price_path(name, inputs)))
        policy = inputs.state_policy
        (folder / 'state.txt').write_text(f'{policy.jurisdiction}\n{policy.version}\n', encoding='ascii')
        counts = quote.write_fixture(folder, cases, years=[year_of(case) for case in cases])
        with (folder / 'vector_expected.txt').open('w', encoding='ascii', newline='\n') as handle:
            for number, case in enumerate(cases, 1):
                vector = quote.flatten(case.facts)
                totals['places'] += len(vector)
                handle.writelines(f'{number} 0 {place} 0 {encode(value)}\n' for place, value in enumerate(vector, 1))
        totals['households'] += 1
        for key in ('cases', 'requests', 'values', 'refused'):
            totals[key] += counts[key]
    (out / 'households.txt').write_text(''.join(f'{name}\n' for name in chosen), encoding='ascii')
    law = [value for _, value in state_law()]
    (out / 'state_law.txt').write_text(f'count {len(law)}\n' + ''.join(f'{encode(value)}\n' for value in law),
                                       encoding='ascii')
    manifest = {'schema': str(quote.SCHEMA), 'mode': quote.MODE, 'fields_digest': quote.fields_digest(quote.QUOTE_FIELDS),
                'tools_tree': quote.tools_tree(), **{f'chained_{key}': str(value) for key, value in totals.items()}}
    (out / 'manifest.txt').write_text(''.join(f'{key} {value}\n' for key, value in manifest.items()), encoding='ascii')
    return totals


@dataclass
class ChainedReport:
    """The chained comparison: the quote reports of every household summed, and the assembled vectors."""

    quote: quote.QuoteReport = field(default_factory=quote.QuoteReport)
    places: int = 0
    places_differing: list[str] = field(default_factory=list)

    @property
    def exact(self) -> bool:
        """True when every answer and every place of every assembled vector equals Python's by hex."""
        return self.quote.exact and self.places > 0 and not self.places_differing


def _vector_rows(path: Path) -> dict[tuple[int, int], float]:
    """Read a vector file: ``case 0 place 0 value`` a line."""
    rows: dict[tuple[int, int], float] = {}
    for line in path.read_text(encoding='ascii').splitlines():
        tokens = line.split()
        if tokens:
            rows[(int(tokens[0]), int(tokens[2]))] = engine_fixture.decode(tokens[4:])
    return rows


def place_name(place: int) -> str:
    """Name a place of the vector: a fixed place by its field, a table place by its number."""
    if place <= len(quote.QUOTE_FACT_FIELDS):
        return quote.QUOTE_FACT_FIELDS[place - 1]
    return f'table place {place - len(quote.QUOTE_FACT_FIELDS)}'


def compare(folder: Path) -> ChainedReport:
    """Compare every household's answers and assembled vectors with Python's by hex."""
    report = ChainedReport()
    total = report.quote
    for name in (folder / 'households.txt').read_text(encoding='ascii').splitlines():
        part = quote.compare(folder / name)
        total.compared += part.compared
        for attribute in ('differing', 'missing', 'extra', 'repeated', 'self_check_failed', 'again_differing',
                          'impure'):
            getattr(total, attribute).extend(f'{name}: {line}' for line in getattr(part, attribute))
        for code, found in part.vba_only.items():
            total.vba_only.setdefault(code, []).extend(found)
        for label, count in part.statuses.items():
            total.statuses[label] = total.statuses.get(label, 0) + count
        total.asked_again += part.asked_again
        total.pure += part.pure
        expected = _vector_rows(folder / name / 'vector_expected.txt')
        path = folder / name / 'vector.txt'
        actual = _vector_rows(path) if path.exists() else {}
        names = (folder / name / 'names.txt').read_text(encoding='ascii').splitlines()
        for key, value in expected.items():
            report.places += 1
            if key not in actual or actual[key].hex() != value.hex():
                held = actual[key].hex() if key in actual else 'missing'
                report.places_differing.append(f'{names[key[0] - 1]} {place_name(key[1])}: Python {value.hex()}, '
                                               f'VBA {held}')
        report.places_differing += [f'{names[key[0] - 1]} {place_name(key[1])}: extra'
                                    for key in actual if key not in expected]
    return report


def run_chained(profile: Path, folder: Path, *, limit: float = quote.QUOTE_LIMIT) -> tuple[Any, ChainedReport | None]:
    """Run the VBA quote's chained leg on a written fixture and compare its answers and vectors with Python's."""
    import engine_parity

    quote.check_tree(quote.read_manifest(folder))
    for stale in ('answered.txt', 'done.txt', 'error.txt', 'started.txt'):
        (folder / stale).unlink(missing_ok=True)
    for name in (folder / 'households.txt').read_text(encoding='ascii').splitlines():
        for stale in ('actual.txt', 'again.txt', 'purity.txt', 'vector.txt'):
            (folder / name / stale).unlink(missing_ok=True)
    outcome = engine_parity.run_macro(profile, quote.QUOTE_ENTRY, {engine_parity.FOLDER_VARIABLE: str(folder)},
                                      done=folder / 'done.txt', limit=limit, started=folder / 'started.txt')
    if outcome.status != 'done':
        return outcome, None
    return outcome, compare(folder)


def summary(report: ChainedReport) -> str:
    """The figures of one chained comparison, as a run prints them."""
    part = report.quote
    return (f'{part.compared} answer values and {report.places} vector places compared; differing '
            f'{len(part.differing)} answers and {len(report.places_differing)} places, missing {len(part.missing)}, '
            f'extra {len(part.extra)}, VBA-only {sum(len(found) for found in part.vba_only.values())}, statuses '
            f'{part.statuses}; exact {report.exact}')


def main(arguments: Sequence[str]) -> int:
    """Write the chained fixture of the standing years (or, with ``--all``, every recorded year) into OUT and, with
    ``--run``, run it in LibreOffice and print the comparison."""
    out = Path(arguments[0]).resolve()
    households = quoted_households()
    recorded = quote.capture()
    cases = recorded if '--all' in arguments else quote.standing(recorded)
    chosen = chained_cases(quote.build(cases), households)
    counts = write_fixture(out / 'fixture', chosen, households)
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
    outcome, report = run_chained(profile, out / 'fixture', limit=quote.ALL_LIMIT)
    print(f'run {outcome.status} in {outcome.seconds:.1f} s {outcome.detail}')
    if report is None:
        return 1
    print(summary(report))
    return 0 if report.exact else 1


if __name__ == '__main__':
    raise SystemExit(main(sys.argv[1:]))

"""The ordered ledger fields the parity harness compares.

Provisional until the field registry of CP2 exists (``tools/risk_engine/registry.py``): this
module then becomes an import of that list. The order is the contract: the VBA harness
writes a 1-based index into this list, and the fixture manifest carries a digest of the
ordered names, so a stale list on either side fails instead of comparing the wrong field.
The VBA harness holds the digests as constants and refuses a manifest that carries another:
``harness_constants`` writes those lines, ``python tests/parity_fields.py`` prints them, and
``tests/test_engine_parity.py`` fails when ``ParityHarness.bas`` holds anything else.

Today the list is the 96 audited ``Sheet!Column`` keys that ``risk_engine.annual`` emits for
the published Texas example with ``audit=True``, then the two result fields. Keys that the
engine emits only for some plans (payroll, a state income tax, California) are not listed
yet, and ``engine_fixture.ledger_by_name`` refuses a key that is not listed.

``FACT_FIELDS`` is the list of the ``facts`` mode: every value of every year's facts, the
federal policy values, the opening facts, the assumptions and the computed law cells. It is
not provisional: it comes from the registry ``contracts/engine_facts.json`` through
``tools/risk_engine/fact_fields.py``, and has a digest of its own.

    python tests/parity_fields.py            prints the digest lines
    python tests/parity_fields.py --write    writes them into ParityHarness.bas
"""

from __future__ import annotations

import re
import sys
from collections.abc import Sequence
from hashlib import sha256
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'tools'))

from risk_engine.fact_fields import FIELDS as FACT_FIELDS, VALUES as _FACT_VALUES  # noqa: E402
from risk_engine.market_layout import funding_paths as _funding  # noqa: E402
from risk_engine import ledger as _ledger  # noqa: E402

HARNESS = Path(__file__).resolve().parents[1] / 'tools' / 'vba' / 'harness' / 'ParityHarness.bas'
_DIGEST_LINE = re.compile(r'Private Const [A-Z_]*FIELDS_DIGEST As String = "[0-9a-f]{64}"\n')

_AUDITED: dict[str, str] = {
    'Projection': 'M P R S T U V W X Y Z AA AC AE AF AI AK AL AR AU AV AZ BA BB BC BD BE BF BG BH BJ BL BN BW BY '
                  'CE CF',
    'Cash_Flow': 'C D E F G H I J M N O P Q R S T V X Y AB AC AR AS AT AU AV AW',
    'Healthcare': 'L P Q R AC AE',
    'Roth_Access': 'N O P Q R S U V W X Y Z AA AB AC AD AE AF AG AH AI AJ AK AL AN AO',
}

SHEETS: tuple[str, ...] = tuple(_AUDITED)
RESULT_FIELDS: tuple[str, ...] = ('Result!real_balance', 'Result!nominal_shortfall')
FIELDS: tuple[str, ...] = (
    *(f'{sheet}!{column}' for sheet, columns in _AUDITED.items() for column in columns.split()),
    *RESULT_FIELDS,
)


# Only the annual loader profile carries the seven conditional projection cells.
# Existing Texas positions, including the two results, do not move.
ANNUAL_FIELDS = (*FIELDS, *(f'Projection!{name}' for name in 'J K L AS AT CC CD'.split()))


# The fields of the stub kernel, which the codec and transform modes of the harness use.
STUB_FIELDS: tuple[str, ...] = ('Stub!echo', 'Stub!sqr', 'Stub!log', 'Stub!exp', 'Stub!sum')
STUB_MODES: tuple[str, ...] = ('codec', 'transform')
FACT_MODES: tuple[str, ...] = ('facts',)

# The fields of the quote mode (tests/engine_quote_fixture.py): the status, the plain quote's
# outputs (op 1), the local quote's outputs (op 2), then the four parts of each nearest change.
QUOTE_PLAIN_FIELDS: tuple[str, ...] = (
    'margin', 'pre_tax_margin', 'cash_tax', 'cash_credit', 'cash_magi', 'cash_agi',
    'taxable_draw', 'traditional_draw', 'roth_draw', 'conversion', 'realized_gain', 'interest', 'dividends',
    'basis_sold', 'quote_margin', 'premium_credit',
    'total_tax', 'agi', 'taxable_ss', 'federal_loss', 'ca_loss', 'aca_magi', 'ordinary_before_ss',
    'provisional_income', 'ordinary_income', 'ordinary_taxable', 'federal_ordinary', 'federal_gains', 'niit', 'amt',
    'california_taxable', 'california_tax', 'federal_capital_income', 'ca_capital_income', 'amt_taxable',
    'amt_preferential', 'amt_tentative', 'california_agi', 'california_exemption_credit', 'state_income_tax',
)
QUOTE_LOCAL_FIELDS: tuple[str, ...] = ('value', 'piece_v', 'piece_s', 'piece_q', 'distance', 'quadratic',
                                       'change_count', 'self_check')
QUOTE_CHANGE_FIELDS: tuple[str, ...] = ('change_distance', 'change_rule', 'change_jump', 'change_owner')
QUOTE_FIELDS: tuple[str, ...] = tuple(f'Quote!{name}' for name in ('status', *QUOTE_PLAIN_FIELDS, *QUOTE_LOCAL_FIELDS,
                                                                   *QUOTE_CHANGE_FIELDS))
QUOTE_MODES: tuple[str, ...] = ('quote',)

# The fields of the policy mode (tests/engine_policy_fixture.py, unit K-4a): a year's status, its federal policy
# values (the facts registry's), then the state policy values EngineStatePolicy builds, in its SPV_ order: the
# rates and bases of the federal charts, the state kind, California's quote, the shared quote and the facts the
# quote reads beside it, the Kansas candidate's year, and the count of the year's state schedules. The schedules'
# own numbers go under schedule numbers 1 and up, by place.
STATE_POLICY_FIELDS: tuple[str, ...] = (
    *(f'ordinary_rate_{k}' for k in range(1, 8)), *(f'ordinary_base_{k}' for k in range(1, 8)),
    *(f'gains_rate_{k}' for k in range(1, 4)), *(f'gains_base_{k}' for k in range(1, 4)),
    'state_kind', 'ca_deduction', *(f'ca_floor_{k}' for k in range(1, 10)), *(f'ca_rate_{k}' for k in range(1, 10)),
    *(f'ca_base_{k}' for k in range(1, 10)), 'ca_surtax_threshold', 'ca_surtax_rate', 'ca_credit', 'ca_credit_count',
    'ca_credit_threshold', 'ca_credit_reduction', 'ca_credit_step', 'ca_has_sdi_rate', 'ca_sdi_rate', 'ca_policy_v1',
    'ca_steps_review', 'state_year', 'state_first_year', 'state_joint', 'state_primary_age', 'state_spouse_age',
    'state_tax_index', 'state_inflation', 'state_federal_deduction', 'state_wage_base', 'ks_deduction', 'ks_exemption',
    'or_deduction', 'mo_pension_cap', 'mo_pension_limit', 'mo_deduction_cap', 'ks_tax_year', 'ks_source_year',
    'ks_projected', 'schedule_count',
)
POLICY_FIELDS: tuple[str, ...] = ('Policy!status', *(f'Policy!{name}' for name in _FACT_VALUES['policy']),
                                  *(f'Policy!{name}' for name in STATE_POLICY_FIELDS))
POLICY_MODES: tuple[str, ...] = ('policy',)
# The probes of the ``legal`` mode (unit K-5): each probe writes its status (0, or the error number its fault raised)
# and, when the status is 0, its values, one per output index. ParityFunding holds this list's digest itself.
PROBE_FIELDS: tuple[str, ...] = ('Probe!status', 'Probe!value')
PROBE_MODES: tuple[str, ...] = ('legal',)
# The walks of the ``table`` and ``funding`` modes (unit K-5b): how each pass ended, what it selected or the review it
# met, its listed points, its trace and its 15 counters (in the order of ``funding_direct.Counters``), the constants
# the run checks by hex, and the run's receipt counts. ParityFunding holds this list's digest itself.
WALK_COUNTERS: tuple[str, ...] = (
    'local_quotes', 'plain_quotes', 'pieces', 'near_ties', 'moves_down', 'between_dollars', 'edges', 'edges_on_a_cent',
    'declared_jumps', 'flat_jumps', 'constant_tax', 'paid_inside_the_allowance', 'staircase_runs', 'bisection_steps',
    'cent_searches')
WALK_FIELDS: tuple[str, ...] = (
    'Walk!end', 'Walk!code', 'Walk!piece', 'Walk!detail', 'Walk!convert', 'Walk!draw', 'Walk!lower', 'Walk!funded',
    'Walk!points', 'Walk!point', 'Walk!trace', 'Walk!trace_draw', 'Walk!trace_side', 'Walk!trace_kind',
    'Walk!constant', *(f'Walk!{name}' for name in WALK_COUNTERS))
WALK_MODES: tuple[str, ...] = ('funding', 'table')
# The years of the ``funding`` mode with ``count_years`` (unit K-5d): each pass's walk under its pass number, with the
# walk field list's numbers, then the year's own answer: how it ended and its code, the passes run, and when posted its
# status (1 Funded), request, lower request, convert flag and the posted quote's fields (``QUOTE_PLAIN_FIELDS``).
# ParityFunding holds this list's digest itself.
YEAR_FIELDS: tuple[str, ...] = (
    *WALK_FIELDS, 'Solve!end', 'Solve!code', 'Solve!passes', 'Solve!status', 'Solve!requested', 'Solve!lower',
    'Solve!convert', *(f'Solve!{name}' for name in QUOTE_PLAIN_FIELDS))
# The state at the top of a plan year (unit K-5e, ``annual.State`` of a pooled plan) as the opening mode sends and
# writes it: the balances, each Roth account, each owner's regular contributions, conversions, seasoned amounts and
# first IRA year, the two losses, the two Medicare lookback incomes, the payables, the unpaid spending, the SEPP
# balance, the first workplace Roth years (present, then each owner's present flag and year) and the length of the
# conversion history (whose pairs follow in the transport).
STATE_PLACES: tuple[str, ...] = (
    'taxable', 'basis', 'traditional', 'hsa', 'roth_1', 'roth_2', 'roth_3', 'roth_4', 'regular_1', 'regular_2',
    'conversions_1', 'conversions_2', 'seasoned_1', 'seasoned_2', 'first_ira_year_1', 'first_ira_year_2',
    'federal_loss', 'ca_loss', 'irmaa_magi_1', 'irmaa_magi_2', 'payable', 'spending_payable',
    'cumulative_unpaid_spending', 'sepp_balance', 'workplace_years', 'workplace_year_1_set', 'workplace_year_1',
    'workplace_year_2_set', 'workplace_year_2', 'history')
# The ``opening`` mode (unit K-5e): the year field list (each year's answer and its last pass's walk), the opening
# state VBA starts a run from, then each year's SEPP balance after the loop's rule, surcharge, seasoned conversions,
# count of Roth access layers and each layer, and each place of its facts vector. ParityFunding holds the digest.
OPENING_FIELDS: tuple[str, ...] = (
    *YEAR_FIELDS, *(f'Start!{name}' for name in STATE_PLACES), 'Open!sepp_balance', 'Open!surcharge',
    'Open!seasoned_1', 'Open!seasoned_2', 'Open!layers', 'Open!access', 'Vector!value')

# The market modes of ``ParityMarket`` (unit K-7a, design r3/design-k7.md): each has its own list, whose digest
# ParityMarket holds itself. ``hostmath``: one host answer a probe (M19). ``exact``: a probe's status and values
# (EngineMath_FSum and the path constants, M17 and M18). ``draws``: a setting's status, then per code its 32-bit
# words, normals, account returns and inflation by year, and its last age, medical floor, flexible flag and years
# (M7 to M9). ``words``: no ledger; the words of whole trials are compared as text with the committed reference.
HOST_FIELDS: tuple[str, ...] = ('Host!value',)
EXACT_FIELDS: tuple[str, ...] = ('Exact!status', 'Exact!value')
DRAWS_FIELDS: tuple[str, ...] = ('Draws!status', 'Draws!codes', 'Draws!word', 'Draws!normal', 'Draws!return',
                                 'Draws!inflation', 'Draws!end_age', 'Draws!medical_floor', 'Draws!flexible',
                                 'Draws!years')
WORDS_FIELDS: tuple[str, ...] = ('Words!word',)
# Record uses separate ledgers for numbered workbook positions and per-year funding amounts.
TRIAL_FIELDS = tuple(f'Trial!{index}' for index in range(1, 286))
RECORD_FIELDS = (*TRIAL_FIELDS, *(f'Audit!{name}' for name, _, _ in _funding.FIELDS),
                 'Audit!short', 'Audit!real_shortfall')
# Full uses slot, row, zero, column for numbers and slot, row, column for strings.
FULL_FIELDS = ('Risk_Trials!B8:JZ2040', 'Risk_Trials!A8:A2040', 'Risk_Data!Z6:Z7', 'Risk_Data!Z9:Z14',
               'Funding_Path_Data!B8:GBH10', 'Funding_Path_Data!A8:A10', 'Risk_Data!Z8')
MARKET_MODES: dict[str, tuple[str, ...]] = {'hostmath': HOST_FIELDS, 'exact': EXACT_FIELDS, 'draws': DRAWS_FIELDS,
                                            'words': WORDS_FIELDS, 'record': RECORD_FIELDS, 'full': FULL_FIELDS}

# The written view of mode ``ledger`` (unit K-6, ``ParityLedger``): every registered field of the seven result sheets,
# ``<sheet>!<column>`` in the registry's order (``contracts/ledger_fields.json``, schema 2). ParityLedger holds this
# list's digest itself (K-6b); the digest is pinned in ``tests/test_engine_written_view.py``.
LEDGER_FIELDS: tuple[str, ...] = tuple(f'{item.sheet}!{item.column}' for sheet in _ledger.COLUMNS
                                       for item in _ledger.COLUMNS[sheet])
LEDGER_MODES: tuple[str, ...] = ('ledger',)

# ParityConversion uses a separate manifest with CV_SCHEMA. Its first 22 columns
# put modeled before status, followed by opening values, controls and summary labels.
CONVERSION_FIELDS: tuple[str, ...] = (
    'requested', 'modeled', 'status', 'agi', 'aca_magi', 'poverty_ratio', 'taxable_ss', 'taxable_draw',
    'traditional_draw', 'roth_draw', 'premium_credit', 'net_healthcare', 'federal_regular', 'amt', 'niit',
    'state_tax', 'current_tax', 'shortfall', 'tax_and_net_healthcare', 'cost_change', 'incremental_rate',
    'traditional_left',
    'year', 'age', 'working', 'sepp', 'gross', 'funded', 'converted', 'tax', 'credit', 'margin', 'taxable',
    'traditional', 'roth', 'passes', 'access1', 'access2', 'access3', 'access4',
    'projection_row', 'bound', 'largest', 'spacing', 'grid_outcome', 'custom_outcome',
    'Modeled Roth conversion', 'Current-year tax', 'ACA premium credit', 'Tax and net healthcare',
    'Required cash shortfall', 'Total portfolio withdrawals',
)


def fields_digest(fields: Sequence[str] = FIELDS) -> str:
    """SHA-256 of the ordered field names, one per line."""
    return sha256(''.join(f'{name}\n' for name in fields).encode('ascii')).hexdigest()


def mode_fields(mode: str) -> tuple[str, ...]:
    """The field list a parity mode writes its 1-based indexes into."""
    if mode in FACT_MODES:
        return FACT_FIELDS
    if mode in QUOTE_MODES:
        return QUOTE_FIELDS
    if mode in POLICY_MODES:
        return POLICY_FIELDS
    if mode in PROBE_MODES:
        return PROBE_FIELDS
    if mode in WALK_MODES:
        return WALK_FIELDS
    if mode == 'conversion':
        return CONVERSION_FIELDS
    if mode in MARKET_MODES:
        return MARKET_MODES[mode]
    return STUB_FIELDS if mode in STUB_MODES else FIELDS


def harness_constants() -> list[str]:
    """The five lines of ``ParityHarness.bas`` that hold the digests of the five field lists."""
    return [f'Private Const FIELDS_DIGEST As String = "{fields_digest(FIELDS)}"',
            f'Private Const STUB_FIELDS_DIGEST As String = "{fields_digest(STUB_FIELDS)}"',
            f'Private Const FACT_FIELDS_DIGEST As String = "{fields_digest(FACT_FIELDS)}"',
            f'Private Const QUOTE_FIELDS_DIGEST As String = "{fields_digest(QUOTE_FIELDS)}"',
            f'Private Const POLICY_FIELDS_DIGEST As String = "{fields_digest(POLICY_FIELDS)}"']


def with_constants(source: str) -> str:
    """Return the harness source with its run of digest lines replaced by ``harness_constants``.

    The digest lines must stand together, one after another, exactly once: any other
    source is refused, so nothing else in the module is ever rewritten.
    """
    runs = re.findall(f'(?:{_DIGEST_LINE.pattern})+', source)
    if len(runs) != 1:
        raise ValueError(f'ParityHarness.bas must hold its digest lines in one run, not {len(runs)}.')
    return source.replace(runs[0], ''.join(f'{line}\n' for line in harness_constants()))


def main(arguments: Sequence[str]) -> int:
    """Print the digest lines, or with ``--write`` put them into ``ParityHarness.bas``."""
    if list(arguments) not in ([], ['--write']):
        print('usage: parity_fields.py [--write]', file=sys.stderr)
        return 2
    if arguments:
        HARNESS.write_text(with_constants(HARNESS.read_text(encoding='ascii')), encoding='ascii')
    print('\n'.join(harness_constants()))
    return 0


if __name__ == '__main__':
    raise SystemExit(main(sys.argv[1:]))

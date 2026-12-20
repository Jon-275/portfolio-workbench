"""Every cell the engine writes for a base plan, in Python: the oracle for the VBA written view (design K-6; unit K-6a).

``written_view(model, years)`` gives the seven result sheets of one base plan, rows 5 to 130,
by ``(sheet, row, column)``: the five ledgers of the registry (``Projection``, ``Cash_Flow``,
``Healthcare``, ``Roth_Access``, ``Checks``), and the two sheets only the engine writes,
``Year_Policy`` and ``Funding_Detail``. Row 5 of a ledger is the opening row, then one row a
plan year; ``Year_Policy`` and ``Funding_Detail`` start at row 5 with the first plan year. A
row past the plan's last year is blank (``None``), and a code is written as its text.

Two layers (design K-6, B9): ``values``, before any cell rule, keeping ``-0`` (what the VBA
kernel arrays are compared with by hex); and ``cells``, after the two cell rules of
``cell_numbers`` (``-0`` written as 0 and counted, a subnormal value refused by cell) that
every writer applies.

Each field has exactly one source (``field_source``): an audited key of ``annual``'s ``audit``,
a value of ``YearResult.ledger`` (the year's tax detail, status, seasoned basis and returns,
and the settled pass's funding record), a fact cell of ``facts.saved_rows``, a value of the
year's ``YearTax`` (``policy_view``), a base year (``TaxTables.base_year``), or a named
formula of other fields, which follows the v1.7.0 workbook formula of that column. A field
with no source in the engine is listed in ``NOT_SOURCED`` with its reason and written
blank; ``tests/test_engine_written_view.py`` counts and names it.

M2: the implied portfolio return (``projection.implied_portfolio_return``) is blank in the first plan year and
wherever the prior close plus the year's net cash flow is 0, the v1.7.0 ``IFERROR`` case.
"""

from __future__ import annotations

import re
from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from math import copysign, floor, isfinite
from typing import Any

from cell_numbers import is_negative_zero, refuse_subnormal
from . import ledger, policy_view
from .annual import SHORTFALL
from .facts import saved_rows
from .funding import FundingRecord
from .funding_direct import Counters
from .tax import BASE_YEAR_FIELDS

Key = tuple[str, int, str]
Value = float | str | None
FIRST_ROW, LAST_ROW = ledger.FIRST_ROW, ledger.LAST_ROW
COUNTER_NAMES: tuple[str, ...] = tuple(Counters.__dataclass_fields__)
CODED = ledger.CODES

# The fields with no source in the engine, each with its reason. They are written blank.
NOT_SOURCED: dict[str, str] = {
    'cash_flow.draw_search_width': 'the width of the v1.7.0 cent search (Funding_Calc F - E); the walk has no search '
                                   'interval, so the engine has no value for it (a lead decision: drop or write 0)',
}

# The audited columns of ``annual``'s ``audit`` (the parity field list holds the same; a test pins it), and the
# columns audited for some plans only (payroll, a state quote, a shared state quote) with their source otherwise.
AUDITED: dict[str, tuple[str, ...]] = {
    'Projection': tuple('M P R S T U V W X Y Z AA AC AE AF AI AK AL AR AU AV AZ BA BB BC BD BE BF BG BH BJ BL BN BW BY '
                        'CE CF'.split()),
    'Cash_Flow': tuple('C D E F G H I J M N O P Q R S T V X Y AB AC AR AS AT AU AV AW'.split()),
    'Healthcare': tuple('L P Q R AC AE'.split()),
    'Roth_Access': tuple('N O P Q R S U V W X Y Z AA AB AC AD AE AF AG AH AI AJ AK AL AN AO'.split()),
}
SOMETIMES_AUDITED: dict[str, str] = {'J': 'facts', 'K': 'facts', 'L': 'facts', 'AS': 'ledger.tax', 'AT': 'ledger.tax',
                                     'CC': 'ledger.tax', 'CD': 'ledger.tax'}
# Projection columns read from the year's tax detail (``YearResult.ledger['tax']``), by its attribute.
TAX_FIELDS: dict[str, str] = {
    'AD': 'ordinary_before_ss', 'AH': 'provisional_income', 'AJ': 'ordinary_income', 'AM': 'ordinary_taxable',
    'AN': 'federal_ordinary', 'AO': 'federal_gains', 'AP': 'niit', 'AQ': 'amt', 'BV': 'federal_capital_income',
    'BX': 'ca_capital_income', 'BZ': 'amt_taxable', 'CA': 'amt_preferential', 'CB': 'amt_tentative',
}
_TAX_DEFAULTS = {'AS': 'california_taxable', 'AT': 'california_tax', 'CC': 'california_agi',
                 'CD': 'california_exemption_credit'}
FACT_COLUMNS: dict[str, tuple[str, ...]] = {
    'Projection': ('A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'N', 'O', 'AG', 'AW', 'AX', 'AY', 'BT', 'BU', 'CH'),
    'Healthcare': ('D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'M', 'N', 'O', 'W', 'X'),
}
_FUNDING_RECORD = ('selected_draw', 'posted_request', 'posted_lower_request', 'legal_kind', 'only_draw_is_m',
                   'edge_cent', 'exhaustion_point', 'passes', 'conversion_pass')


def field_source(name: str) -> str:
    """Return a registered field's one source in a plan year row (the field-source table, design K-6 end-state 4).

    ``audit``, ``audit or facts``, ``audit or ledger.tax``, ``facts``, ``ledger.tax``,
    ``ledger.status``, ``ledger.seasoned``, ``ledger.funding``, ``walk``, ``review``,
    ``YearResult``, ``YearTax``, ``TaxTables.base_year``, ``formula`` or ``not sourced``.
    """
    item = ledger.BY_NAME[name]
    sheet, column = item.sheet, item.column
    if name in NOT_SOURCED:
        return 'not sourced'
    if sheet == 'Year_Policy':
        return 'YearResult' if column == 'A' else 'TaxTables.base_year' if name.endswith('_base_year') else 'YearTax'
    if sheet == 'Funding_Detail':
        short = name.split('.', 1)[1]
        if short in ('year', 'age', 'short'):
            return 'YearResult'
        if short.endswith(('_all_passes', '_settled_pass')):
            return 'walk'
        if short.startswith('review_'):
            return 'review'
        if short == 'status':
            return 'ledger.status'
        return 'ledger.funding' if short in _FUNDING_RECORD else 'formula'
    if column in AUDITED.get(sheet, ()):
        return 'audit'
    if sheet == 'Projection' and column in SOMETIMES_AUDITED:
        return f'audit or {SOMETIMES_AUDITED[column]}'
    if sheet == 'Projection' and column in TAX_FIELDS:
        return 'ledger.tax'
    if column in FACT_COLUMNS.get(sheet, ()):
        return 'facts'
    if (sheet, column) == ('Cash_Flow', 'L'):
        return 'ledger.status'
    if sheet == 'Roth_Access' and column in ('L', 'M'):
        return 'ledger.seasoned'
    return 'formula'


@dataclass(frozen=True)
class View:
    """The written view of one base plan: ``values`` (kernel layer) and ``cells`` (after the cell rules).

    ``negative_zeros`` names each cell whose value was ``-0`` and is written as 0. ``rows`` is
    the number of plan years written; ``review`` the review year's row, or ``None``.
    """

    values: dict[Key, Value]
    cells: dict[Key, Value]
    negative_zeros: tuple[Key, ...]
    rows: int
    review: int | None = None


def _excel_round(value: float) -> float:
    """Round half away from zero to a whole number, as the workbook's ROUND(x, 0) does."""
    return copysign(floor(abs(value) + 0.5), value)


def _number(value: Any) -> float:
    """Return a cell's number; a blank or empty text in a numeric input reads as 0, as the workbook's formulas read it."""
    return 0.0 if value is None or value == '' else float(value)


class _Plan:
    """What every row of one plan reads: the entered inputs, the law cells and the plan's fact cells."""

    def __init__(self, model: Any) -> None:
        """Keep the model's inputs and compute its fact cells at the entered rates: a base plan's facts."""
        self.model = model
        self.inputs: Mapping[int, Any] = model.inputs
        self.law: Mapping[str, Any] = model.scenario.tax
        self.opening, self.facts = saved_rows(model.plan_inputs)

    def b(self, row: int) -> float:
        """Return ``Inputs!B<row>`` as a number."""
        return _number(self.inputs.get(row))

    def text(self, row: int) -> Any:
        """Return ``Inputs!B<row>`` as entered."""
        return self.inputs.get(row)

    def tax(self, cell: str) -> float:
        """Return a ``Tax_Tables`` cell as a number."""
        return _number(self.law.get(cell))

    def medical_rate(self) -> float:
        """Return the medical inflation rate the workbook reads: ``B132`` when it holds a number, else ``B14``."""
        value = self.inputs.get(132)
        return float(value) if isinstance(value, (int, float)) and not isinstance(value, bool) else self.b(14)


def _opening(plan: _Plan) -> dict[str, dict[str, Value]]:
    """Return row 5 of the five ledgers: the opening row, by the v1.7.0 row-5 formulas."""
    b = plan.b
    single = plan.text(137) == 'Single'
    household = 'Single' if single else 'Joint'
    share = 1.0 if single else b(90)
    year, age = b(130), b(8)
    p: dict[str, Value] = dict.fromkeys(
        (f.column for f in ledger.COLUMNS['Projection']), 0.0)
    roth: dict[str, Value] = dict.fromkeys((f.column for f in ledger.COLUMNS['Roth_Access']), 0.0)
    roth.update(A=year, B=age, C=0.0 if single else b(9))
    kind = b(28)
    roth['D'] = b(27) * share if kind == 1 else 0.0
    roth['E'] = b(27) * (1 - share) if kind == 1 else 0.0
    roth['F'] = b(27) * share if kind == 2 else 0.0
    roth['G'] = b(27) * (1 - share) if kind == 2 else 0.0
    roth['H'] = b(30) * share if kind == 1 else 0.0
    roth['I'] = b(30) * (1 - share) if kind == 1 else 0.0
    roth['N'] = b(29)
    roth['O'] = 0.0 if single else b(92)
    a5 = roth['A']
    roth['P'] = roth['D'] if (roth['B'] >= 60 and roth['N'] > 0 and a5 >= roth['N'] + 5) else min(
        roth['D'], roth['H'] + roth['L'])
    roth['Q'] = roth['E'] if (roth['C'] >= 60 and roth['O'] > 0 and a5 >= roth['O'] + 5) else min(
        roth['E'], roth['I'] + roth['M'])
    roth['R'] = roth['F'] if (roth['B'] >= max(60, b(95)) and b(95) < 126 and b(93) > 0 and a5 >= b(93) + 5) else 0.0
    roth['S'] = 0.0 if single else (
        roth['G'] if (roth['C'] >= max(60, b(96)) and b(96) < 126 and b(94) > 0 and a5 >= b(94) + 5) else 0.0)
    roth['T'] = roth['P'] + roth['Q'] + roth['R'] + roth['S']
    roth['AC'], roth['AD'] = roth['H'], roth['I']
    roth['AI'], roth['AJ'], roth['AK'], roth['AL'] = roth['D'], roth['E'], roth['F'], roth['G']
    roth['AM'] = roth['AI'] + roth['AJ'] + roth['AK'] + roth['AL']
    p.update(A=0.0, B=year, C=age, D=0.0 if single else b(9), E='Start', F='MFJ' if household == 'Joint' else 'Single',
             G=1.0, H=(1 + b(14)) ** (year - 2026), X=roth['T'], AB=b(51) / b(25) if b(25) > 0 else 0.0,
             BC=b(25), BD=b(51), BE=b(26), BF=roth['AM'], BG=b(31))
    p['BH'] = p['BC'] + p['BE'] + p['BF'] + p['BG']
    p['BI'] = b(26) * b(61)
    p['BJ'] = p['BH'] - p['BI']
    p['BK'] = (max(0.0, b(37) - b(38)) + b(42)) / b(41)
    p['BN'] = p['BH']
    p['BQ'] = 1e12
    p['BW'], p['BY'] = b(127), b(128)
    p['CG'] = 1.0
    p['CH'] = household
    cash: dict[str, Value] = dict.fromkeys((f.column for f in ledger.COLUMNS['Cash_Flow']), 0.0)
    cash.update(A=year, B=age, L='Opening balances')
    cash['AI'] = min(0.0, p['BC'], p['BE'], p['BF'], p['BG'])
    cash['AM'] = _reconciliation(cash)
    health: dict[str, Value] = dict.fromkeys((f.column for f in ledger.COLUMNS['Healthcare']), 0.0)
    health.update(A=year, B=age, C=p['D'], D='Opening balances', E='Opening balances', T='Opening balances', Z=p['F'])
    checks = _checks(year, age, cash)
    return {'Projection': p, 'Cash_Flow': cash, 'Healthcare': health, 'Roth_Access': roth, 'Checks': checks}


def _reconciliation(cash: Mapping[str, Value]) -> str:
    """Return the reconciliation text (``cash_flow.reconciliation``): Review when any check is more than a cent off, else OK."""
    checks = [float(cash[column]) for column in ('AD', 'AE', 'AF', 'AG', 'AH', 'AI', 'AJ', 'AK', 'AL')]
    off = max(checks) > 0.01 or min(checks) < -0.01 or abs(float(cash['AW'])) > 0.01
    return 'Review' if off or cash['L'] == 'Check funding convergence' else 'OK'


def _checks(year: Value, age: Value, cash: Mapping[str, Value]) -> dict[str, Value]:
    """Return a ``Checks`` row: the year, the age and the cash sheet's checks."""
    return {'A': year, 'B': age, 'C': cash['AD'], 'D': cash['AE'], 'E': cash['AF'], 'F': cash['AG'], 'G': cash['AH'],
            'H': cash['AI'], 'I': cash['L'], 'J': cash['AM'], 'K': cash['AJ'], 'L': cash['AK'], 'M': cash['AL']}


def _year_rows(plan: _Plan, position: int, result: Any, prior: Mapping[str, Mapping[str, Value]],
               g_column: Sequence[float]) -> dict[str, dict[str, Value]]:
    """Return one plan year's five ledger rows from its audited values, its ledger extras and its facts."""
    b = plan.b
    audit, extra, cells = result.audit, result.ledger, plan.facts[position]
    tax = extra['tax']
    pp, pr = prior['Projection'], prior['Roth_Access']
    p: dict[str, Value] = {}
    for column in FACT_COLUMNS['Projection']:
        p[column] = cells['Projection', column]
    for column in ('J', 'K', 'L'):
        p[column] = cells['Projection', column]
    p.update(audit['Projection'])
    for column, name in _TAX_DEFAULTS.items():
        if column not in audit['Projection']:
            p[column] = getattr(tax, name)
    for column, name in TAX_FIELDS.items():
        p[column] = getattr(tax, name)
    working = p['E'] == 'Working'
    p['AB'] = float(pp['BD']) / float(pp['BC']) if float(pp['BC']) > 0 else 0.0
    p['BI'] = float(p['BE']) * b(61)
    p['BK'] = (max(0.0, b(37) - b(38)) + b(42)) * float(p['G']) / b(41)
    p['BM'] = 0.0 if working else float(p['BL']) / (b(62) * float(p['G'])) * 4
    net = (float(p['J']) + float(p['K']) + float(p['L']) + float(p['M']) + float(p['BB'])
           - (float(p['V']) + float(p['W'])) - float(p['Y']) - float(p['P']))
    p['BO'] = net
    denominator = float(pp['BH']) + net
    p['BP'] = None if position == 0 or denominator == 0 else float(p['BH']) / denominator - 1
    p['BQ'] = p['BH'] if (float(p['C']) <= b(53) and not working) else 1e12
    p['BR'] = p['Z']
    p['BS'] = 1.0 if float(p['BH']) >= float(p['BK']) else 0.0
    start = max(1, min(position + 2, int(b(45) - b(8) + 1)))
    p['CG'] = max(g_column[start - 1:position + 2])

    roth: dict[str, Value] = {'A': p['B'], 'B': p['C'], 'C': p['D']}
    for column, before in zip('DEFGHIJK', ('AI', 'AJ', 'AK', 'AL', 'AC', 'AD', 'AE', 'AF')):
        roth[column] = pr[before]
    roth['L'], roth['M'] = extra['seasoned']
    roth.update(audit['Roth_Access'])
    roth['T'] = float(roth['P']) + float(roth['Q']) + float(roth['R']) + float(roth['S'])
    roth['AM'] = float(roth['AI']) + float(roth['AJ']) + float(roth['AK']) + float(roth['AL'])
    roth['AP'] = (float(roth['Y']) + float(roth['Z']) + float(roth['AA']) + float(roth['AB'])
                  - (float(roth['U']) + float(roth['V']) + float(roth['W']) + float(roth['X'])))

    health: dict[str, Value] = {'A': p['B'], 'B': p['C'], 'C': p['D']}
    for column in FACT_COLUMNS['Healthcare']:
        health[column] = cells['Healthcare', column]
    health.update(audit['Healthcare'])
    joint = p['CH'] == 'Joint'
    health['S'] = max(0.0, float(health['P']) - float(health['R']))
    health['U'] = float(health['D'] == 'Marketplace' and b(116) == 1 and (float(p['C']) < 65 or b(102) == 4))
    health['V'] = float(health['E'] == 'Marketplace' and b(117) == 1 and (float(p['D']) < 65 or b(103) == 4)
                        and float(p['D']) >= b(72)) if joint else 0.0
    medicare = float(health['W']) + float(health['X'])
    health['Y'] = 0.0 if medicare == 0 else b(123)
    health['Z'] = None if medicare == 0 else plan.text(139)
    health['AA'] = _irmaa(plan, health, p)
    health['AB'] = _qualified_premiums(plan, health, p)
    health['AD'] = float(health['AC']) / float(health['O']) if float(health['O']) > 0 else 0.0
    health['AF'] = max(0.0, float(health['S']) - float(health['AE']))
    health['T'] = _health_status(plan, health, joint, float(pp['BG']))

    cash: dict[str, Value] = {'A': p['B'], 'B': p['C']}
    cash.update(audit['Cash_Flow'])
    cash['K'] = float(cash['H']) + float(cash['I']) + float(cash['J'])
    cash['AA'] = float(cash['H']) + float(cash['I']) + float(cash['J'])
    cash['L'] = extra['status']
    cash['U'] = float(cash['Y']) - float(cash['N']) - float(cash['P']) - float(cash['R']) - float(cash['T'])
    cash['W'] = float(cash['D']) - float(cash['E']) + float(cash['F']) - float(cash['C'])
    cash['Z'] = None
    p['Q'] = max(0.0, float(cash['W']))
    cash['AD'] = (float(cash['C']) + (float(p['V']) + float(p['W']) + float(p['Y']))
                  - (float(cash['N']) + float(cash['P']) + float(cash['R']) + float(cash['T'])))
    cash['AE'] = (float(cash['F']) + float(cash['M'])) - (float(cash['N']) + float(cash['O']))
    cash['AF'] = float(p['BF']) - (float(pp['BF']) + float(roth['AP'])) * (1 + extra['rates'][2])
    cash['AG'] = (float(p['BO']) - (float(p['J']) + float(p['K']) + float(p['L']) + float(p['M']) + float(p['BB']))
                  + (float(p['V']) + float(p['W']) + float(p['Y']) + float(p['P'])))
    cash['AH'] = max(0.0, float(p['Y']) - float(roth['T']))
    cash['AI'] = min(0.0, float(p['BC']), float(p['BE']), float(p['BF']), float(p['BG']))
    cash['AJ'] = float(cash['AC']) - float(health['R'])
    cash['AK'] = max(0.0, float(p['P']) - float(health['Q']))
    cash['AL'] = float(p['BD']) - (max(0.0, float(pp['BD']) - float(p['CE'])) + float(p['CF'])
                                   if float(p['BC']) > 0 else 0.0)
    cash['AM'] = _reconciliation(cash)
    cash['AN'] = float(p['I']) - float(p['J']) - float(p['K'])
    cash['AO'] = p['N']
    cash['AP'] = float(p['O']) * b(86)
    cash['AQ'] = float(p['AG']) * b(89)
    return {'Projection': p, 'Cash_Flow': cash, 'Healthcare': health, 'Roth_Access': roth,
            'Checks': _checks(p['B'], p['C'], cash)}


def _irmaa(plan: _Plan, health: Mapping[str, Value], p: Mapping[str, Value]) -> float:
    """Return ``healthcare.irmaa_per_beneficiary``: the Medicare surcharge a beneficiary pays, by the v1.7.0 formula."""
    magi = float(health['Y'])
    if float(health['W']) + float(health['X']) == 0 or magi < 0:
        return 0.0
    single = health['Z'] == 'Single'
    index = float(p['H'])
    tier = 1
    for row in range(183, 187):
        tier += magi > _excel_round(plan.tax(f'B{row}') * index / 1000) * 1000 * (1 if single else 2)
    top = 1.0 if float(p['B']) <= 2027 else max(1.0, index / (1 + plan.b(14)))
    tier += magi >= _excel_round(plan.tax('B187') * top / 1000) * 1000 * (1 if single else 1.5)
    return plan.tax(f'E{88 + tier}') * index


def _qualified_premiums(plan: _Plan, health: Mapping[str, Value], p: Mapping[str, Value]) -> float:
    """Return ``healthcare.qualified_insurance_premiums``: the premiums an HSA may pay, by the v1.7.0 formula."""
    b = plan.b
    owner_first = b(121) == 1
    joint = p['CH'] == 'Joint'
    if not (b(101) == 1 and p['E'] != 'Working' and (owner_first or joint)):
        return 0.0
    total = (float(health['F']) if health['D'] == 'COBRA' else 0.0) + (float(health['G']) if health['E'] == 'COBRA' else 0.0)
    owner_age = float(p['C']) if owner_first else float(p['D'])
    if owner_age >= 65:
        parts = float(health['W']) * b(108) + (float(health['X']) * b(109) if joint else 0.0)
        total += parts * (1 + plan.medical_rate()) ** float(p['A']) + float(health['L'])
    return total


def _health_status(plan: _Plan, health: Mapping[str, Value], joint: bool, prior_hsa: float) -> str:
    """Return ``healthcare.healthcare_status``, the status text, by the v1.7.0 formula."""
    b = plan.b
    if b(101) == 0:
        return 'Legacy budget'
    f, g, n = float(health['F']), float(health['G']), float(health['N'])
    if ((health['D'] == 'Marketplace' and f <= 0) or (health['E'] == 'Marketplace' and g <= 0)
            or (float(health['U']) + float(health['V']) > 0 and n <= 0)):
        return 'Missing ACA quote'
    if float(health['W']) + float(health['X']) > 0 and float(health['Y']) == -1:
        return 'Missing IRMAA MAGI'
    if (float(health['W']) == 1 and f <= 0) or (float(health['X']) == 1 and g <= 0):
        return 'Missing Medicare cost'
    if not (b(121) == 1 or joint) and prior_hsa > 0:
        return 'Confirm HSA ownership'
    return 'OK'


def _policy_row(model: Any, position: int, year: int) -> dict[str, Value]:
    """Return one plan year's ``Year_Policy`` row from the very ``YearTax`` its quote read."""
    tax = model.periods[position].year_tax
    row: dict[str, Value] = {'year': float(year)}
    row.update(policy_view.federal_policy(tax))
    state = policy_view.state_policy(tax)
    kind = int(state.pop('state_kind'))
    row.update(state)
    row['state_kind'] = CODED['year_policy.state_kind'][kind]
    for name in BASE_YEAR_FIELDS:
        found = model.tables.base_year(name, year)
        row[f'{name}_base_year'] = None if found is None else float(found)
    return row


def _funding_row(result: Any) -> dict[str, Value]:
    """Return one plan year's ``Funding_Detail`` row from its funding record, walk counters and shortfall."""
    record: FundingRecord | None = result.ledger['funding']
    row: dict[str, Value] = {'year': float(result.year), 'age': float(result.age), 'short': float(result.short)}
    unfunded = result.ledger['status'] == 'Unfunded'
    row['status'] = result.ledger['status']
    between = result.walk[-1].between_dollars if result.walk else 0
    under = unfunded and 0 < result.nominal_shortfall < SHORTFALL
    row['shortfall_reason'] = None if not under else (
        'between whole dollars' if between > 0 else 'shortfall under one cent')
    if record is not None:
        row.update(selected_draw=float(record.selected_draw), posted_request=float(record.posted_request),
                   posted_lower_request=float(record.posted_lower), legal_kind=record.kind,
                   only_draw_is_m=float(record.kind == 'mandatory'), edge_cent=float(record.kind == 'edge_cent'),
                   exhaustion_point=float(record.kind == 'exhaustion'), passes=float(record.passes),
                   conversion_pass=float(record.convert))
    total = Counters()
    for counters in result.walk:
        total.add(counters)
    for name in COUNTER_NAMES:
        row[f'{name}_all_passes'] = float(getattr(total, name))
        row[f'{name}_settled_pass'] = float(getattr(result.walk[-1], name)) if result.walk else None
    return row


# The walk's review details, each as a pattern of its words and its code (1-based) in the registry's
# ``funding_detail.review_detail`` table; ``tests/engine_funding_export.WALK_DETAILS`` holds the same (a test pins it).
REVIEW_DETAILS: tuple[tuple[str, int], ...] = (
    (r' reprices to ', 1), (r'^the legal request \S+ below \S+ pays by ', 2), (r' pay as well: a second move down$', 3),
    (r'^the listed request \S+ pays and the walk passed it$', 4), (r' does not advance$', 5),
    (r'^the legal request after ', 6), (r'^more than \d+ local quotes$', 7), (r'^the plain quote cannot price ', 8),
    (r'^the schedules cannot describe the margin at ', 9))


def review_detail(detail: str) -> str:
    """Return the code table's text for a review's detail; words that match no code, or two, are refused.

    The detail is the code's own text (the B19 review seam carries it so) or the walk's words,
    which match exactly one pattern of ``REVIEW_DETAILS``.
    """
    if detail in CODED['funding_detail.review_detail']:
        return detail
    codes = [code for pattern, code in REVIEW_DETAILS if re.search(pattern, detail)]
    if len(codes) != 1:
        raise ValueError(f'The review detail {detail!r} matches {len(codes)} codes of the registry, not one.')
    return CODED['funding_detail.review_detail'][codes[0] - 1]


def _review_row(review: Any) -> dict[str, Value]:
    """Return the review year's ``Funding_Detail`` row: rule, piece, pass and detail; its counters are blank.

    A rule the registry's code table does not name (the constant-tax review, ``ConstantTax``, has no
    code) is refused, never written as free text.
    """
    if review.rule not in CODED['funding_detail.review_rule']:
        raise ValueError(f'The review rule {review.rule!r} has no code in the registry.')
    return {'year': float(review.year), 'status': 'Needs review', 'review_rule': review.rule,
            'review_piece': float(review.piece), 'conversion_pass': float(review.convert),
            'review_detail': review_detail(review.detail)}


def written_view(model: Any, years: Sequence[Any], review: Any = None) -> View:
    """Return every cell the engine writes for a base plan: its opening row and ``years``, then blanks.

    ``years`` are the plan's audited ``YearResult`` rows in order (``model.run(returns,
    audit=True).years``, or a review's ``written`` years); ``review`` is the run's
    ``YearNeedsReview``, whose row the ``Funding_Detail`` sheet shows after them.
    """
    if any(result.audit is None or result.ledger is None for result in years):
        raise ValueError('The written view needs audited years.')
    if len(years) > LAST_ROW - FIRST_ROW:
        raise ValueError('The plan has more years than the ledger rows hold.')
    plan = _Plan(model)
    values: dict[Key, Value] = {}
    prior = _opening(plan)
    for sheet, row in prior.items():
        for column, value in row.items():
            values[sheet, FIRST_ROW, column] = value
    g_column = [float(prior['Projection']['G'])]
    for position, result in enumerate(years):
        g_column.append(float(plan.facts[position]['Projection', 'G']))
        rows = _year_rows(plan, position, result, prior, g_column)
        for sheet, row in rows.items():
            for column, value in row.items():
                values[sheet, FIRST_ROW + 1 + position, column] = value
        for sheet, row in (('Year_Policy', _policy_row(model, position, result.year)),
                           ('Funding_Detail', _funding_row(result))):
            for name, value in row.items():
                values[sheet, FIRST_ROW + position, ledger.BY_NAME[f'{sheet.lower()}.{name}'].column] = value
        prior = rows
    review_row = None
    if review is not None:
        review_row = FIRST_ROW + len(years)
        for name, value in _review_row(review).items():
            values['Funding_Detail', review_row, ledger.BY_NAME[f'funding_detail.{name}'].column] = value
    for fields in ledger.COLUMNS.values():
        for item in fields:
            for row in range(FIRST_ROW, LAST_ROW + 1):
                key = (item.sheet, row, item.column)
                values.setdefault(key, None)
    unknown = [key for key in values if key[2] not in {f.column for f in ledger.COLUMNS[key[0]]}]
    if unknown:
        raise ValueError(f'The written view holds cells the registry does not name: {unknown[:5]}')
    for key, value in values.items():
        if isinstance(value, float) and not isfinite(value):
            raise ValueError(f'{key[0]}!{key[2]}{key[1]} is not a finite number.')
    cells: dict[Key, Value] = {}
    negative: list[Key] = []
    for key, value in values.items():
        if isinstance(value, float):
            refuse_subnormal(f'{key[0]}!{key[2]}{key[1]}', value)
            if is_negative_zero(value):
                negative.append(key)
                value = 0.0
        cells[key] = value
    return View(values, cells, tuple(negative), len(years), review_row)

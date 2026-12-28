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
year's ``YearTax`` (``policy_view``), a base year (``TaxTables.base_year``), a figure of the
year's Medicare surcharge table (``facts.SurchargeTable``), or a named formula of other fields, which follows the v1.7.0 workbook formula of that column. A field
with no source in the engine is listed in ``NOT_SOURCED`` with its reason and written
blank; ``tests/test_engine_written_view.py`` counts and names it. A **staged** field
(``ledger.STAGED``) is one that no rule writes yet: blank in every row, and refused if
anything gives it a value.

M2: the implied portfolio return (``projection.implied_portfolio_return``) is blank in the first plan year and
wherever the prior close plus the year's net cash flow is 0, the v1.7.0 ``IFERROR`` case.
"""

from __future__ import annotations

import re
from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from math import isfinite, ulp
from typing import Any

from cell_numbers import is_negative_zero, refuse_subnormal
from healthcare import TRANSFERRED_HSA
from . import ledger, policy_view
from .annual import SHORTFALL
from .facts import EXEMPT_BASE_YEAR, LIMITS_BASE_YEAR, NOT_SAVING, SURCHARGE_BASE_YEAR, SavingLimits, compound, saved_rows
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

# The columns of ``Checks`` that hold an amount: the nine checks, in their order.
_CHECK_COLUMNS = ('C', 'D', 'E', 'F', 'G', 'H', 'K', 'L', 'M')
# The audited columns of ``annual``'s ``audit``, by their v1.7.0 letters (the parity field list holds the same; a test pins
# it), and the columns audited for some plans only (payroll, a state quote, a shared state quote) with their source otherwise.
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
    'Projection': ('A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'N', 'O', 'AG', 'AW', 'AX', 'AY', 'BT', 'BU', 'CH',
                   'CI', 'CJ', 'CK', 'CL', 'CM', 'CN', 'CO', 'CP', 'CQ', 'CR', 'CS', 'CT', 'CU', 'CV', 'CW', 'CX', 'CY', 'CZ', 'DA', 'DB', 'DC',
                   'DD', 'DE'),
    'Healthcare': ('D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'M', 'N', 'O', 'W', 'X', 'AG', 'AH'),
}
# The Year_Policy names of ``SavingLimits``, in its order. A limit says so in its name; the wage threshold is no limit.
_SAVING_LIMITS = tuple(name if name.endswith('_threshold') else f'{name}_limit' for name in SavingLimits._fields)
# The Year_Policy names of ``EarningsExempt``, in its order.
_EXEMPT = 'earnings_test_exempt_below_fra', 'earnings_test_exempt_fra_year'
# The Year_Policy names of ``SeniorDeductionLaw``'s figures, by its attribute.
_SENIOR = {'senior_deduction_per_person': 'amount', 'senior_phaseout_start_single': 'start_single',
           'senior_phaseout_start_joint': 'start_joint', 'senior_phaseout_rate': 'rate'}
_FUNDING_RECORD = ('selected_draw', 'posted_request', 'posted_lower_request', 'legal_kind', 'only_draw_is_m',
                   'edge_cent', 'exhaustion_point', 'passes', 'conversion_pass')


def code_text(name: str, code: int) -> str:
    """Return the text a code of a coded field shows: ``CODES[name][code - CODE_BASES[name]]``; refuse a code out of range.

    Each table names its base (``ledger.CODE_BASES``): 1, or 0 for the state kinds, whose
    codes are the kernel's own numbers (``EngineStatePolicy``'s ``SK_*``).
    """
    position = code - ledger.CODE_BASES[name]
    table = CODED[name]
    if not 0 <= position < len(table):
        raise ValueError(f'The code {code} of {name} is outside its table.')
    return table[position]


def field_source(name: str) -> str:
    """Return a registered field's one source in a plan year row (the field-source table, design K-6 end-state 4).

    ``audit``, ``audit or facts``, ``audit or ledger.tax``, ``facts``, ``ledger.tax``,
    ``ledger.status``, ``ledger.seasoned``, ``ledger.funding``, ``walk``, ``review``,
    ``YearResult``, ``YearTax``, ``TaxTables.base_year``, ``surcharge`` (the year's ``SurchargeTable``),
    ``senior law`` (``SeniorDeductionLaw`` in the years it covers), ``formula``,
    ``not sourced`` or ``staged``.
    """
    if name in ledger.STAGED:
        return 'staged'
    item = ledger.BY_NAME[name]
    sheet, column = item.sheet, item.v170_column or item.column  # the audit keys an amount by its v1.7.0 column
    if name in NOT_SOURCED:
        return 'not sourced'
    if sheet == 'Year_Policy':
        if name in ('year_policy.rmd_divisor', 'year_policy.contribution_limits_base_year', 'year_policy.earnings_test_base_year',
                    *(f'year_policy.{name}' for name in (*_SAVING_LIMITS, *_EXEMPT))):
            return 'facts'
        if name.startswith('year_policy.surcharge_'):
            return 'surcharge'
        if name.removeprefix('year_policy.') in _SENIOR:
            return 'senior law'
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


def _index(rate: float, periods: float) -> float:
    """Match EngineFacts_Compound and reject fractional or negative indexing periods."""
    if not isfinite(periods) or periods < 0 or int(periods) != periods:
        raise ValueError('A display index requires whole nonnegative periods.')
    return compound(1 + rate, int(periods))


def _report_ratio(amount: float, basis: float, index: float, legacy: bool, *, row: int) -> float:
    """Keep the original operation order. Refuse an unrepresentable result before publishing any ledger."""
    field = ledger.PROJECTION_MAGI_TO_FPL if legacy else ledger.PROJECTION_FI_TARGET
    place = f'{field.sheet}!{field.column}{row}'
    if not (isfinite(index) and index > 0 and isfinite(basis) and basis > 0):
        raise ValueError(f'{place} needs a positive finite index and divisor.')
    divisor = basis * index if legacy else basis
    if divisor == 0 or not isfinite(divisor):
        raise ValueError(f'{place} has an unrepresentable indexed divisor.')
    result = amount / divisor * 4 if legacy else amount * index / divisor
    if not isfinite(result) or (amount != 0 and result == 0):
        raise ValueError(f'{place} is not representable.')
    return result


def _zeros(sheet: str) -> dict[str, Value]:
    """Return the opening row of a ledger before its formulas: 0 in every column but the staged ones, which stay blank."""
    return {field.column: 0.0 for field in ledger.COLUMNS[sheet] if field.name not in ledger.STAGED}


def _audited(sheet: str, values: Mapping[str, Value]) -> dict[str, Value]:
    """Return a sheet's audited values of one year by the columns of today; the audit keys each by its v1.7.0 column."""
    now = {field.v170_column: field.column for field in ledger.COLUMNS[sheet] if field.v170_column}
    return {now[column]: value for column, value in values.items()}


def _opening(plan: _Plan) -> dict[str, dict[str, Value]]:
    """Return row 5 of the five ledgers: the opening row, by the v1.7.0 row-5 formulas."""
    b = plan.b
    single = plan.text(137) == 'Single'
    household = 'Single' if single else 'Joint'
    share = 1.0 if single else b(90)
    year = b(130) if plan.text(130) not in (None, '') else 2026.0
    age = b(8)
    proj = _zeros('Projection')
    access = _zeros('Roth_Access')
    access.update(A=year, B=age, C=0.0 if single else b(9))
    kind = b(28)
    access['D'] = b(27) * share if kind == 1 else 0.0
    access['E'] = b(27) * (1 - share) if kind == 1 else 0.0
    access['F'] = b(27) * share if kind == 2 else 0.0
    access['G'] = b(27) * (1 - share) if kind == 2 else 0.0
    access['H'] = b(30) * share if kind == 1 else 0.0
    access['I'] = b(30) * (1 - share) if kind == 1 else 0.0
    access['N'] = b(29)
    access['O'] = 0.0 if single else b(92)
    a5 = access['A']
    access['P'] = access['D'] if (access['B'] >= 60 and access['N'] > 0 and a5 >= access['N'] + 5) else min(
        access['D'], access['H'] + access['L'])
    access['Q'] = access['E'] if (access['C'] >= 60 and access['O'] > 0 and a5 >= access['O'] + 5) else min(
        access['E'], access['I'] + access['M'])
    access['R'] = access['F'] if (access['B'] >= max(60, b(95)) and b(95) < 126 and b(93) > 0 and a5 >= b(93) + 5) else 0.0
    access['S'] = 0.0 if single else (
        access['G'] if (access['C'] >= max(60, b(96)) and b(96) < 126 and b(94) > 0 and a5 >= b(94) + 5) else 0.0)
    access['T'] = access['P'] + access['Q'] + access['R'] + access['S']
    access['AC'], access['AD'] = access['H'], access['I']
    access['AI'], access['AJ'], access['AK'], access['AL'] = access['D'], access['E'], access['F'], access['G']
    access['AM'] = access['AI'] + access['AJ'] + access['AK'] + access['AL']
    proj.update(A=0.0, B=year, C=age, D=0.0 if single else b(9), E='Start', F='MFJ' if household == 'Joint' else 'Single',
             G=1.0, H=_index(b(14), year - 2026), X=access['T'], AB=b(51) / b(25) if b(25) > 0 else 0.0,
             BC=b(25), BD=b(51), BE=b(26), BF=access['AM'], BG=b(31))
    proj['BH'] = proj['BC'] + proj['BE'] + proj['BF'] + proj['BG']
    proj['BI'] = b(26) * b(61)
    proj['BJ'] = proj['BH'] - proj['BI']
    proj['BK'] = _report_ratio(max(0.0, b(37) - b(38)) + b(42), b(41), 1.0, False, row=FIRST_ROW)
    proj['BN'] = proj['BH']
    proj['BQ'] = 1e12
    proj['BW'], proj['BY'] = b(127), b(128)
    proj['CG'] = 1.0
    proj['CH'] = household
    proj['DG'] = 'Opening balances'
    proj['DA'] = proj['DB'] = 'Opening balances'
    proj['CN'] = proj['CO'] = proj['CP'] = NOT_SAVING
    for column in ('DC', 'DD', 'DE'):
        proj[column] = plan.opening['Projection', column]
    flow = _zeros('Cash_Flow')
    flow.update(A=year, B=age, L='Opening balances')
    errors: dict[str, Value] = dict.fromkeys(_CHECK_COLUMNS, 0.0)
    errors['H'] = min(0.0, proj['BC'], proj['BE'], proj['BF'], proj['BG'])
    care = _zeros('Healthcare')
    care.update(A=year, B=age, C=proj['D'], D='Opening balances', E='Opening balances', T='Opening balances', Z=proj['F'])
    checks = _checks(year, age, flow['L'], flow['AM'], errors)
    return {'Projection': proj, 'Cash_Flow': flow, 'Healthcare': care, 'Roth_Access': access, 'Checks': checks}


def _reconciliation(errors: Mapping[str, Value], obligation: Value, status: Value) -> str:
    """Return the reconciliation text (``checks.reconciliation``): Review when any check is more than a cent off, else OK.

    ``errors`` holds the nine checks by their column of ``Checks``, ``obligation`` the flow sheet's spending obligation
    reconciliation and ``status`` its funding status.
    """
    checks = [float(errors[column]) for column in _CHECK_COLUMNS]
    off = max(checks) > 0.01 or min(checks) < -0.01 or abs(float(obligation)) > 0.01
    return 'Review' if off or status == 'Check funding convergence' else 'OK'


def _checks(year: Value, age: Value, status: Value, obligation: Value, errors: Mapping[str, Value]) -> dict[str, Value]:
    """Return a ``Checks`` row: the year, the age, the nine checks, the funding status and the reconciliation text."""
    return {'A': year, 'B': age, **errors, 'I': status, 'J': _reconciliation(errors, obligation, status)}


def implied_return(position: int, capital: float, closing: float, rates: Sequence[float]) -> float | None:
    """Write BP with separate rules for absent capital and an exactly flat tape.

    Adding the accounts before or after the cash flows can shift the final ratio one
    ULP at unity. Keep the raw formula for sub-dollar capital and every nonzero rate.
    """
    if position == 0 or capital == 0:
        return None
    raw = closing / capital - 1
    if capital >= 1 and tuple(rates) == (0.0,) * 4 and abs(raw) <= ulp(1.0):
        return 0.0
    return raw


def _year_rows(plan: _Plan, position: int, result: Any, prior: Mapping[str, Mapping[str, Value]],
               g_column: Sequence[float], earlier: Sequence[Mapping[str, Value]]) -> dict[str, dict[str, Value]]:
    """Return one plan year's five ledger rows from its audited values, its ledger extras and its facts.

    ``earlier`` holds the ``Projection`` rows of the plan years before this one: the IRMAA
    lookback reads the year two before.
    """
    b = plan.b
    audit, extra, cells = result.audit, result.ledger, plan.facts[position]
    tax = extra['tax']
    proj_before, access_before = prior['Projection'], prior['Roth_Access']
    proj: dict[str, Value] = {}
    for column in FACT_COLUMNS['Projection']:
        proj[column] = cells['Projection', column]
    for column in ('J', 'K', 'L'):
        proj[column] = cells['Projection', column]
    proj.update(audit['Projection'])
    for column, name in _TAX_DEFAULTS.items():
        if column not in audit['Projection']:
            proj[column] = getattr(tax, name)
    for column, name in TAX_FIELDS.items():
        proj[column] = getattr(tax, name)
    working = proj['E'] == 'Working'
    proj['AB'] = float(proj_before['BD']) / float(proj_before['BC']) if float(proj_before['BC']) > 0 else 0.0
    proj['BI'] = float(proj['BE']) * b(61)
    row = FIRST_ROW + 1 + position
    proj['BK'] = _report_ratio(max(0.0, b(37) - b(38)) + b(42), b(41), float(proj['G']), False, row=row)
    proj['BM'] = 0.0 if working else _report_ratio(float(proj['BL']), b(62), float(proj['G']), True, row=row)
    net = (float(proj['J']) + float(proj['K']) + float(proj['L']) + float(proj['M']) + float(proj['BB'])
           - (float(proj['V']) + float(proj['W'])) - float(proj['Y']) - float(proj['P']))
    proj['BO'] = net
    denominator = float(proj_before['BH']) + net
    proj['BP'] = implied_return(position, denominator, float(proj['BH']), extra['rates'])
    proj['BQ'] = proj['BH'] if (float(proj['C']) <= b(53) and not working) else 1e12
    proj['BR'] = proj['Z']
    proj['BS'] = 1.0 if float(proj['BH']) >= float(proj['BK']) else 0.0
    start = max(1, min(position + 2, int(b(45) - b(8) + 1)))
    proj['CG'] = max(g_column[start - 1:position + 2])

    access: dict[str, Value] = {'A': proj['B'], 'B': proj['C'], 'C': proj['D']}
    for column, before in zip('DEFGHIJK', ('AI', 'AJ', 'AK', 'AL', 'AC', 'AD', 'AE', 'AF')):
        access[column] = access_before[before]
    access['L'], access['M'] = extra['seasoned']
    access.update(audit['Roth_Access'])
    access['T'] = float(access['P']) + float(access['Q']) + float(access['R']) + float(access['S'])
    access['AM'] = float(access['AI']) + float(access['AJ']) + float(access['AK']) + float(access['AL'])
    access['AP'] = (float(access['Y']) + float(access['Z']) + float(access['AA']) + float(access['AB'])
                  - (float(access['U']) + float(access['V']) + float(access['W']) + float(access['X'])))

    care: dict[str, Value] = {'A': proj['B'], 'B': proj['C'], 'C': proj['D']}
    for column in FACT_COLUMNS['Healthcare']:
        care[column] = cells['Healthcare', column]
    care.update(audit['Healthcare'])
    joint = proj['CH'] == 'Joint'
    care['S'] = max(0.0, float(care['P']) - float(care['R']))
    care['U'], care['V'] = _credit_eligible(plan, care, proj, joint)
    medicare = float(care['W']) + float(care['X'])
    care['Y'], care['Z'] = _irmaa_lookback(plan, position, medicare, earlier)
    tier = extra['surcharge_tier']
    care['AA'] = plan.model.periods[position].surcharge.amounts[tier] if medicare else 0.0
    proj['DH'], proj['DI'] = _surcharge_tiers(plan, care, proj, float(tier))
    proj['DF'], proj['DG'] = _surcharge_return(plan, position, extra['surcharge_income'])
    proj['DJ'] = plan.model.periods[position].year_tax.senior.at(float(proj['AK']))
    care['AB'] = _qualified_premiums(plan, care, proj)
    care['AD'] = float(care['AC']) / float(care['O']) if float(care['O']) > 0 else 0.0
    care['AF'] = max(0.0, float(care['S']) - float(care['AE']))
    care['T'] = _health_status(plan, care, proj['CH'] == 'Survivor', float(proj_before['BG']), position)

    flow: dict[str, Value] = {'A': proj['B'], 'B': proj['C']}
    flow.update(_audited('Cash_Flow', audit['Cash_Flow']))
    flow['K'] = float(flow['H']) + float(flow['I']) + float(flow['J'])
    flow['AA'] = float(flow['H']) + float(flow['I']) + float(flow['J'])
    flow['L'] = extra['status']
    flow['U'] = float(flow['Y']) - float(flow['N']) - float(flow['P']) - float(flow['R']) - float(flow['T'])
    flow['W'] = float(flow['D']) - float(flow['E']) + float(flow['F']) - float(flow['C'])
    flow['Z'] = None
    proj['Q'] = max(0.0, float(flow['W']))
    errors: dict[str, Value] = {}
    errors['C'] = (float(flow['C']) + (float(proj['V']) + float(proj['W']) + float(proj['Y']))
                   - (float(flow['N']) + float(flow['P']) + float(flow['R']) + float(flow['T'])))
    errors['D'] = (float(flow['F']) + float(flow['M'])) - (float(flow['N']) + float(flow['O']))
    errors['E'] = float(proj['BF']) - (float(proj_before['BF']) + float(access['AP'])) * (1 + extra['rates'][2])
    errors['F'] = (float(proj['BO']) - (float(proj['J']) + float(proj['K']) + float(proj['L']) + float(proj['M']) + float(proj['BB']))
                   + (float(proj['V']) + float(proj['W']) + float(proj['Y']) + float(proj['P'])))
    errors['G'] = max(0.0, float(proj['Y']) - float(access['T']))
    errors['H'] = min(0.0, float(proj['BC']), float(proj['BE']), float(proj['BF']), float(proj['BG']))
    errors['K'] = float(flow['AC']) - float(care['R'])
    errors['L'] = max(0.0, float(proj['P']) - float(care['Q']))
    errors['M'] = float(proj['BD']) - (max(0.0, float(proj_before['BD']) - float(proj['CE'])) + float(proj['CF'])
                                     if float(proj['BC']) > 0 else 0.0)
    flow['AD'] = float(proj['I']) - float(proj['J']) - float(proj['K'])
    flow['AE'] = proj['N']
    flow['AF'] = float(proj['O']) * b(86)
    flow['AG'] = float(proj['AG']) * b(89)
    return {'Projection': proj, 'Cash_Flow': flow, 'Healthcare': care, 'Roth_Access': access,
            'Checks': _checks(proj['B'], proj['C'], flow['L'], flow['AM'], errors)}


def _credit_eligible(plan: _Plan, care: Mapping[str, Value], proj: Mapping[str, Value],
                     joint: bool) -> tuple[float, float]:
    """Return ``healthcare.primary_credit_eligible`` and ``spouse_credit_eligible``, by the v1.7.0 formulas.

    A person on Marketplace cover who asked for the credit is eligible below age 65, or at any
    age when their cover is Marketplace for life (``Inputs!B102`` or ``B103`` 4); the spouse
    only in a joint plan and from the spouse's Marketplace start age (``Inputs!B72``).
    """
    b = plan.b
    primary = float(care['D'] == 'Marketplace' and b(116) == 1 and (float(proj['C']) < 65 or b(102) == 4))
    spouse = float(care['E'] == 'Marketplace' and b(117) == 1 and (float(proj['D']) < 65 or b(103) == 4)
                   and float(proj['D']) >= b(72)) if joint else 0.0
    return primary, spouse


def _irmaa_lookback(plan: _Plan, position: int, medicare: float,
                    earlier: Sequence[Mapping[str, Value]]) -> tuple[float, Value]:
    """Return ``healthcare.irmaa_lookback_magi`` and its filing status, by the v1.7.0 formulas of each row.

    With no Medicare cover, 0 and blank. Otherwise the first plan year reads the entered MAGI
    and status of two years before the plan (``Inputs!B122``, ``B138``), the second those of
    one year before (``B123``, ``B139``), and every later year the plan's own year two before:
    its federal AGI plus tax-exempt interest (``projection.federal_agi`` plus
    ``projection.tax_exempt_interest``) and its filing status (``projection.filing_status``).
    """
    if medicare == 0:
        return 0.0, None
    if position < 2:
        return plan.b(122 + position), plan.text(138 + position)
    before = earlier[position - 2]
    return float(before['AK']) + float(before['AG']), before['F']


def _surcharge_return(plan: _Plan, position: int, tested: float) -> tuple[float, str]:
    """Return ``projection.surcharge_magi_used`` and ``surcharge_lookback_status``: the income the year tests and where it is from.

    The first two plan years test a return a person entered and later years the plan's own year two before. In a year when
    nobody has Medicare nothing is tested: the income is 0 and the status says so.
    """
    period = plan.model.periods[position]
    if not period.medicare_count + period.legacy_irmaa_count:
        return 0.0, 'Not covered'
    return float(tested), 'Entered return' if position < 2 else 'Plan year'


def _surcharge_tiers(plan: _Plan, care: Mapping[str, Value], proj: Mapping[str, Value], tier: float) -> tuple[float, float]:
    """Return ``projection.surcharge_tier_primary`` and ``_spouse``: the year's tier for a covered person, 0 for one who is not.

    With costs by person a person is covered when their Medicare is on ``Healthcare``. With yearly budgets everyone alive
    of 65 or more is, in a year in which somebody pays (``tier`` is 0 in any other).
    """
    if plan.b(101) == 1:
        return tier * float(care['W']), tier * float(care['X'])
    return (tier if float(proj['C']) >= 65 else 0.0,
            tier if proj['CH'] == 'Joint' and float(proj['D']) >= 65 else 0.0)


def _qualified_premiums(plan: _Plan, care: Mapping[str, Value], proj: Mapping[str, Value]) -> float:
    """Return ``healthcare.qualified_insurance_premiums``: the premiums an HSA may pay with costs by person."""
    b = plan.b
    joint = proj['CH'] == 'Joint'
    if b(101) != 1 or proj['E'] == 'Working':
        return 0.0
    total = (float(care['F']) if care['D'] == 'COBRA' else 0.0) + (float(care['G']) if care['E'] == 'COBRA' else 0.0)
    owner_age = float(proj['D']) if b(121) == 2 and joint else float(proj['C'])  # a survivor owns the account
    if owner_age >= 65:
        parts = float(care['W']) * b(108) + (float(care['X']) * b(109) if joint else 0.0)
        total += parts * _index(plan.medical_rate(), float(proj['A'])) + float(care['L'])
    return total


def _health_status(plan: _Plan, care: Mapping[str, Value], survivor: bool, prior_hsa: float, position: int) -> str:
    """Return ``healthcare.healthcare_status``, the status text.

    A missing cost comes first. Then, while the account holds money, the notice that a survivor has the HSA of the spouse
    who died, in both healthcare modes.
    The missing-MAGI test reads an entered MAGI (-1 when not known), so it applies only in the
    first two plan years; v1.7.0 writes it as ``FALSE()`` from the third year on.
    """
    b = plan.b
    transferred = survivor and b(121) == 2 and prior_hsa > 0
    if b(101) == 0:
        return TRANSFERRED_HSA if transferred else 'Legacy budget'
    f, g, n = float(care['F']), float(care['G']), float(care['N'])
    if ((care['D'] == 'Marketplace' and f <= 0) or (care['E'] == 'Marketplace' and g <= 0)
            or (float(care['U']) + float(care['V']) > 0 and n <= 0)):
        return 'Missing ACA quote'
    if position < 2 and float(care['W']) + float(care['X']) > 0 and float(care['Y']) == -1:
        return 'Missing IRMAA MAGI'
    if (float(care['W']) == 1 and f <= 0) or (float(care['X']) == 1 and g <= 0):
        return 'Missing Medicare cost'
    return TRANSFERRED_HSA if transferred else 'OK'


def _policy_row(model: Any, position: int, year: int) -> dict[str, Value]:
    """Return one plan year's ``Year_Policy`` row: the ``YearTax`` its quote read, its RMD divisor and surcharge table, and
    the figures of the law its facts were worked out with."""
    tax = model.periods[position].year_tax
    row: dict[str, Value] = {'year': float(year), 'rmd_divisor': float(model.periods[position].rmd_divisor)}
    table = model.periods[position].surcharge
    for name, figures in (('floor_single', table.single), ('floor_joint', table.joint), ('amount', table.amounts[1:])):
        row.update({f'surcharge_{name}_{place}': float(figure) for place, figure in enumerate(figures, 1)})
    row['surcharge_base_year'] = float(SURCHARGE_BASE_YEAR)
    row.update(zip(_SAVING_LIMITS, model.periods[position].contribution_limits, strict=True))
    row['contribution_limits_base_year'] = float(LIMITS_BASE_YEAR)
    row.update(zip(_EXEMPT, model.periods[position].earnings_test_exempt, strict=True))
    row['earnings_test_base_year'] = float(EXEMPT_BASE_YEAR)
    law = model.senior_law
    row.update({name: float(getattr(law, figure)) if law.in_force(year) else 0.0 for name, figure in _SENIOR.items()})
    row['senior_deduction_qualified_count'] = float(tax.senior.people)
    row.update(policy_view.federal_policy(tax))
    state = policy_view.state_policy(tax)
    kind = int(state.pop('state_kind'))
    row.update(state)
    row['state_kind'] = code_text('year_policy.state_kind', kind)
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
    return code_text('funding_detail.review_detail', codes[0])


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


def kernel_values(model: Any, years: Sequence[Any], review: Any = None) -> dict[Key, Value]:
    """Build the raw base rows for kernel comparisons, including signed zero and subnormal values.

    ``years`` are the plan's audited ``YearResult`` rows in order (a run with its audit on,
    or a review's ``written`` years); ``review`` is the run's
    ``YearNeedsReview``, whose row the ``Funding_Detail`` sheet shows after them.
    """
    if any(result.audit is None or result.ledger is None for result in years):
        raise ValueError('The written view needs audited years.')
    if len(years) > LAST_ROW - FIRST_ROW:
        raise ValueError('The plan has more years than the ledger rows hold.')
    if review is not None:
        if (len(years) >= len(model.periods) or len(years) != len(review.written)
                or any(row is not review.written[k] for k, row in enumerate(years))
                or review.year != model.periods[len(years)].sheet.year
                or any(row.year != model.periods[k].sheet.year for k, row in enumerate(years))):
            raise ValueError('The review must follow its own posted prefix.')
    plan = _Plan(model)
    values: dict[Key, Value] = {}
    prior = _opening(plan)
    for sheet, row in prior.items():
        for column, value in row.items():
            values[sheet, FIRST_ROW, column] = value
    g_column = [float(prior['Projection']['G'])]
    projections: list[Mapping[str, Value]] = []
    for position, result in enumerate(years):
        g_column.append(float(plan.facts[position]['Projection', 'G']))
        rows = _year_rows(plan, position, result, prior, g_column, projections)
        projections.append(rows['Projection'])
        for sheet, row in rows.items():
            for column, value in row.items():
                values[sheet, FIRST_ROW + 1 + position, column] = value
        for sheet, row in (('Year_Policy', _policy_row(model, position, result.year)),
                           ('Funding_Detail', _funding_row(result))):
            for name, value in row.items():
                values[sheet, FIRST_ROW + position, ledger.BY_NAME[f'{sheet.lower()}.{name}'].column] = value
        prior = rows
    if review is not None:
        review_row = FIRST_ROW + len(years)
        for name, value in _review_row(review).items():
            values['Funding_Detail', review_row, ledger.BY_NAME[f'funding_detail.{name}'].column] = value
    later = {(ledger.BY_NAME[name].sheet, ledger.BY_NAME[name].column): name for name in ledger.STAGED}
    for (sheet, number, column), value in values.items():
        if (sheet, column) in later:
            raise ValueError(f'{later[sheet, column]} is staged and holds {value!r} in row {number}.')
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
    return values


def written_view(model: Any, years: Sequence[Any], review: Any = None) -> View:
    """Check every cell for Excel storage and report each signed zero normalized at the write boundary."""
    values = kernel_values(model, years, review)
    review_row = FIRST_ROW + len(years) if review is not None else None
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

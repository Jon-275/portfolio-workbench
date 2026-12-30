"""Price paired market paths and three ranked funding histories from entered plan facts.

Each saved outcome has one ordered return and inflation tape. The paired paths
share one model. A funding history is a fresh replay of the selected path.
"""
from __future__ import annotations

from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass, replace
from hashlib import sha256
from math import isfinite
from struct import pack
from typing import Any

from openpyxl.utils.cell import get_column_letter

from .annual import SHORTFALL, AnnualModel, PathResult
from .facts import assumptions
from .market import PathSpec, path_model, path_specs
from .market_layout import funding_paths, trial
from .native_annual import NativeAnnualModel
from .paths import Guardrail, ReturnPath
from .plan_inputs import PlanInputs
from .report import _first_shortfall, _outcome, _representative_trials


@dataclass(frozen=True)
class RunSettings:
    count: int
    seed: int
    volatility: float
    vary_inflation: bool
    inflation_sd: float
    persistence: float
    lower: float
    upper: float


def _entered_number(value: object) -> float:
    """Return an entered number; a cell that holds none is refused."""
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise ValueError('The plan needs a number in an entered cell that holds none.')
    return value


def _stored_row(cells, row, values):
    for column, value in enumerate(values, 1):
        if value is None:
            continue
        if isinstance(value, (int, float)) and not isfinite(value):
            raise ValueError('A captured financial result is not finite.')
        cells[f'{get_column_letter(column)}{row}'] = value


def _trial_row(code, annual, path, context, timestamp):
    years, last = path.years, path.years[-1]
    gap = _first_shortfall(path, annual.periods)
    end_cash = last.audit['Cash_Flow']
    end_index = annual.periods[-1].cpi
    gap_fields = (None,) * 17
    if gap:
        period = annual.periods[gap['age'] - annual.opening_age - 1]
        gap_fields = (gap['year'], period.cpi, *(gap[key] for key in (
            'total_real', 'unpaid_spending_real', 'unpaid_tax_real', 'required_spending_real', 'tax_due_real',
            'income_available_real', 'income_used_real', 'hsa_used_real', 'hsa_eligible_expense_real',
            'brokerage_available_real', 'brokerage_draw_real', 'traditional_available_real', 'traditional_draw_real',
            'roth_available_real', 'roth_draw_real')))
    positions = [code, context, 1, int(gap is None), path.first_failure_age, path.max_cash_shortfall,
                 path.ending_balance_real, last.nominal_balance, sum(y.real_cut > 0 for y in years),
                 sum(y.real_cut for y in years), *gap_fields, int(timestamp), end_cash['O'] / end_index,
                 end_cash['Q'] / end_index, end_index, gap['total_real'] * gap_fields[1] if gap else None,
                 last.age]
    if len(positions) != trial.ANNUAL_FIRST - 1:
        raise ValueError('Risk trial fields do not match the workbook layout.')
    for column in ('real_balance', 'nominal_balance'):
        positions.extend([path.opening_balance, *(getattr(y, column) for y in years)])
        positions.extend([None] * (trial.ANNUAL_CAPACITY - 1 - len(years)))
    return (*positions, context)


def _funding_year(p: Mapping[str, Any], cash: Mapping[str, Any], health: Mapping[str, Any], cut: float) -> tuple[Any, ...]:
    """Return one year's 38 funding ledger values from its audited amounts by column letter."""
    return (p['B'], p['C'], p['G'], cash['C'], min(cash['C'], cash['N'] + cash['P']),
            p['AW'], p['AX'], p['BA'], cash['D'], cash['F'] + cash['M'], health['Q'], cash['E'],
            cash['N'], cash['P'], cash['H'], cash['I'], cash['J'], p['V'], p['W'], p['Y'],
            p['AA'], p['M'], p['BB'], p['BC'], p['BE'], p['BF'], p['BG'], p['BH'],
            cash['O'], cash['Q'], cash['AU'], cash['AS'], cash['AV'], cut, p['N'], p['I'],
            cash['U'], cash['M'])


class _Unset(dict[str, float]):
    """Hold the amounts of a ledger row that has no flow: every amount not set is zero."""

    def __missing__(self, column: str) -> float:
        """Return zero for an amount the row does not set."""
        return 0


def _opening_year(annual: AnnualModel) -> tuple[object, ...]:
    """Return the opening row of a funding ledger: the year, the age, the balances and no flow.

    The workbook's opening row holds the same: its year, age, a price index of one, the four
    account balances and their total, and zero in every other amount.
    """
    opening = annual.opening_facts
    roth = sum(opening.roth)
    balances = {'BC': opening.taxable, 'BE': opening.traditional, 'BF': roth, 'BG': opening.hsa,
                'BH': opening.taxable + opening.traditional + roth + opening.hsa}
    return _funding_year(_Unset({'B': opening.year, 'C': annual.opening_age, 'G': 1, **balances}), _Unset(), _Unset(), 0)


def _funding_row(code: int, annual: AnnualModel, path: PathResult, context: str) -> tuple[object, ...]:
    """Lay out one funding ledger row: the path's opening year, then each year's audited amounts.

    The amounts are the engine's own results for the path, kept under the workbook's column
    letters; no saved cell is read. A year whose funding does not reconcile stops the run.
    """
    fields = [code, context, 1, *_opening_year(annual)]
    for year, period in zip(path.years, annual.periods, strict=True):
        cut = year.real_cut * period.cpi
        projection = {**year.audit['Projection'], 'B': year.year, 'C': year.age, 'G': period.cpi,
                      'AW': period.core_spending - cut, 'AX': period.one_off,
                      'N': period.social_security, 'I': period.wages}
        cash = year.audit['Cash_Flow']
        residual = cash['Y'] - cash['N'] - cash['P'] - cash['R'] - cash['T']
        if abs(residual) > SHORTFALL or abs(cash['AW']) > SHORTFALL:
            raise ValueError(f'Funding path {code} has an unreconciled year.')
        fields.extend(_funding_year(projection, {**cash, 'U': residual}, year.audit['Healthcare'], cut))
    years = len(path.years) + 1
    if len(fields) != 3 + funding_paths.FIELD_COUNT * years:
        raise ValueError('Funding path fields do not match the workbook layout.')
    fields.extend([None] * (funding_paths.FIELD_COUNT * (trial.ANNUAL_CAPACITY - years)))
    return (*fields, context)


class MarketTapeReceipt:
    """Fingerprint the typed account returns and CPI factors priced in each outcome."""

    def __init__(self) -> None:
        """Keep both leg digests by their saved capture position."""
        self._legs: dict[int, tuple[bytes, bytes]] = {}

    def record(
        self, index: int, code: int, price_tape: Sequence[tuple[int, float]], market: ReturnPath,
    ) -> None:
        """Include the stored position, trial code, calendar year and horizon."""
        if index in self._legs:
            raise ValueError('A market tape already exists for this capture position.')
        header = pack('!III', index, code, len(price_tape))
        account_returns = sha256(header)
        inflation = sha256(header)
        for (year, cpi), rates in zip(price_tape, market, strict=True):
            if len(rates) != 4 or not all(isfinite(rate) for rate in rates):
                raise ValueError('The market tape needs four finite account returns per year.')
            if not isfinite(cpi) or cpi <= 0:
                raise ValueError('The market tape needs a positive finite CPI factor per year.')
            # Both IEEE representations of zero price a zero return.
            account_returns.update(pack('!I4d', year, *(rate or 0.0 for rate in rates)))
            inflation.update(pack('!Id', year, cpi))
        self._legs[index] = (account_returns.digest(), inflation.digest())

    def fingerprints(self, outcomes: int) -> dict[str, str]:
        """Hash every leg in its saved order, independently of calculation order."""
        positions = range(outcomes)
        if outcomes < 1 or self._legs.keys() != set(positions):
            raise ValueError('Market tapes must cover every saved outcome exactly once.')
        account_returns = sha256(b'account-returns-v1\0')
        inflation = sha256(b'cumulative-cpi-v1\0')
        for position in positions:
            return_leg, inflation_leg = self._legs[position]
            account_returns.update(return_leg)
            inflation.update(inflation_leg)
        return {
            'return_tape_sha256': account_returns.hexdigest(),
            'inflation_tape_sha256': inflation.hexdigest(),
        }


def _run_inputs(calendar: NativeAnnualModel, settings: RunSettings) -> PlanInputs:
    """Return the plan's entered inputs with the settings of this market run."""
    inputs = calendar.plan_inputs
    return replace(inputs, risk=replace(
        inputs.risk, pairs=settings.count, seed=settings.seed, volatility=settings.volatility,
        vary_inflation=settings.vary_inflation, inflation_sd=settings.inflation_sd, persistence=settings.persistence,
        inflation_lower=settings.lower, inflation_upper=settings.upper))


def planned_openings(inputs: PlanInputs, calendar: AnnualModel) -> tuple[float, ...]:
    """Return the opening balance of each year of the plan priced at its entered rate, the guardrail's base.

    The base plan is priced like every other path, from the plan's facts at the entered rate,
    which are the plan's own facts: the balances are those of the plan on its base returns.
    """
    entered = PathSpec(0, calendar.baseline_returns, (float(_entered_number(inputs.values[14])),) * len(calendar.ages),
                       calendar.ages[-1], 0.0, False)
    baseline = path_model(inputs, entered)
    return tuple(baseline.planned_openings(baseline.run(baseline.baseline_returns)))


def build_captures(
    calendar: NativeAnnualModel, settings: RunSettings, end_age: int, context: str, timestamp: float,
    progress: Callable[[str], None] | None = print, *, tape: MarketTapeReceipt | None = None,
) -> dict[str, dict[str, object]]:
    """Capture each paired path, required stress and ranked funding ledger.

    ``calendar`` is the plan on its entered prices to ``end_age``. Each path is one of
    ``market.path_specs``. ``market.path_model`` prices it from the plan's facts at the path's
    own prices, to the path's own last age. The stresses to ages 100 and 105 take their later
    years from facts computed from the entered inputs, so no second recalculation is needed.
    The tape holds each priced year and the price factor its ledger ran on: one source, the
    facts' ``compound`` rule, for the tape and the ledger.
    """
    if end_age != calendar.ages[-1]:
        raise ValueError('The market run must end at the plan\'s own last age.')
    inputs = _run_inputs(calendar, settings)
    n = settings.count
    specs = tuple(path_specs(inputs, assumptions(inputs), pairs=n))
    flexible = {'guardrail': Guardrail(*inputs.risk.guardrail), 'planned_openings': planned_openings(inputs, calendar)}

    primary: dict[str, object] = {}
    secondary: dict[str, object] = {}
    outcomes = []

    def capture(index: int, spec: PathSpec, annual: AnnualModel) -> PathResult:
        """Run one path on its priced model and store its row and tape."""
        path = annual.run(spec.returns, audit=True, **(flexible if spec.flexible else {}))
        if tape is not None:
            tape.record(index, spec.code, tuple((period.sheet.year, period.cpi) for period in annual.periods), spec.returns)
        _stored_row(primary, trial.FIRST + index, _trial_row(spec.code, annual, path, context, timestamp))
        return path

    for index in range(n):
        spec = specs[index]
        # A fixed path and its flexible pair share prices, so one model serves both.
        annual = path_model(inputs, spec)
        outcomes.append(_outcome(capture(index, spec, annual), spec.code))
        capture(n + index, specs[n + index], annual)
        if progress and (spec.code % 100 == 0 or spec.code == n):
            progress(f'Calculated {spec.code:,} of {n:,} paired paths.')
    for index in range(2 * n, len(specs)):
        capture(index, specs[index], path_model(inputs, specs[index]))
    for offset, (_, _, code) in enumerate(_representative_trials(outcomes)):
        spec = specs[code - 1]
        annual = path_model(inputs, spec)
        path = annual.run(spec.returns, audit=True)
        _stored_row(secondary, funding_paths.FIRST_ROW + offset, _funding_row(code, annual, path, context))
    return {trial.SHEET: primary, funding_paths.DATA_SHEET: secondary, 'Risk_Data': {
        'Z6': 'complete', 'Z7': timestamp, 'Z8': context,
        'Z9': f'Updated {n:,} paired {"path" if n == 1 else "paths"} and 33 stress cases.', 'Z10': n, 'Z11': settings.seed}}

"""The tax policy a year's quote read, as the ``Year_Policy`` sheet shows it (design K-6, B10; unit K-6a).

``federal_policy`` gives the 54 federal values in the facts registry's order (the values the
VBA ``EnginePolicy_Value`` holds) and ``state_policy`` the 79 state values in
``STATE_POLICY_FIELDS`` order (``EngineStatePolicy_Value``'s), both read from the one priced
``YearTax`` the year's quote used. They read and compute nothing else: the same values the
parity fixtures export (``tests/engine_fixture.federal_values`` and
``tests/engine_policy_fixture.state_values``), held equal to them by hex in
``tests/test_engine_written_view.py``.
"""

from __future__ import annotations

from math import isfinite
from typing import Any

from state_policy import (
    CALIFORNIA_POLICY_V1, KANSAS_SHARED_POLICY, MISSOURI_POLICY, OREGON_SHARED_POLICY,
)
from . import missouri_tax, state_schedules
from .fact_fields import VALUES
from .kansas_tax import KANSAS_JOINT_AMOUNTS, KANSAS_SINGLE_AMOUNTS
from .schedule import NeedsReview
from .shared_state_quote import SharedStateQuote
from .state_quote import CaliforniaQuote, KansasQuote, NoStateIncomeTax
from .tax import YearTax

FEDERAL_FIELDS: tuple[str, ...] = VALUES['policy']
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


def _number(value: object, name: str) -> float:
    """Return a policy value as a double; a flag, text or non-finite value is refused."""
    if isinstance(value, bool) or not isinstance(value, (int, float)) or not isfinite(value):
        raise ValueError(f'The policy value {name} is not a finite number: {value!r}.')
    return float(value)


def federal_policy(tax: YearTax) -> dict[str, float]:
    """Return one priced year's 54 federal policy values by name, in the facts registry's order."""
    found: dict[str, Any] = {'federal_deduction': tax.federal_deduction, 'loss_limit': tax.loss_limit,
                             'senior_deduction_count': tax.senior_deduction_count}
    for chart in ('ordinary', 'gains'):
        for place, floor in enumerate(getattr(tax, f'_{chart}').floors, 1):
            found[f'{chart}_floor_{place}'] = floor
    for band, values in enumerate(tax._aca_bands, 1):
        for part, value in zip(('start', 'end', 'low', 'high'), values, strict=True):
            found[f'aca_band_{band}_{part}'] = value
    for name in FEDERAL_FIELDS:
        if name not in found:
            found[name] = getattr(tax, f'_{name}')
    if set(found) != set(FEDERAL_FIELDS):
        raise ValueError('The federal policy values do not match the facts registry.')
    return {name: _number(found[name], name) for name in FEDERAL_FIELDS}


def state_kind(tax: YearTax) -> int:
    """Return the state kind of a priced year: none 0, California 1, Kansas 2, Oregon 3, Missouri 4, Kansas candidate 5."""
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


def state_policy(tax: YearTax) -> dict[str, float]:
    """Return one priced year's 79 state policy values by name, in ``STATE_POLICY_FIELDS`` order.

    A value the year's state does not have is 0, as ``EngineStatePolicy`` holds it.
    """
    value: dict[str, float] = dict.fromkeys(STATE_POLICY_FIELDS, 0.0)
    for chart, label, length in ((tax._ordinary, 'ordinary', 7), (tax._gains, 'gains', 3)):
        for k in range(length):
            value[f'{label}_rate_{k + 1}'] = chart.rates[k]
            value[f'{label}_base_{k + 1}'] = chart.bases[k]
    state = tax.state
    kind = state_kind(tax)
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
    return {name: _number(value[name], name) for name in STATE_POLICY_FIELDS}

"""Build the engine's base-plan model for one recorded household.

``policy_moves`` runs the model this returns and compares it with the last record and the moves of the
policy units. ``inputs`` is the one place that says what a household recorded for v1.7.0 enters in this
release: the record's expectations never come from here.

The model is built from the household's entered inputs alone: the tracked workbook's formula
view, which is never recalculated, with the record's entered overrides laid over it. Nothing
comes from the record's ``facts`` or from any calculated cell. The tracked file's own
calculated cells belong to the Example plan, so a fact still read from a calculated cell
would be another household's and could not match. This needs no LibreOffice.
"""

from __future__ import annotations

from collections.abc import Mapping
from contextlib import nullcontext
from dataclasses import replace
from types import MappingProxyType
from typing import Any

import python_baseline as baseline
import saved_ledger
import v170_surcharge
from risk_engine.facts import plan_facts
from risk_engine.native_annual import NativeAnnualModel
from risk_engine.plan_inputs import PlanInputs, load_plan_inputs


START_AGE_ROW = 67
# The start age of required withdrawals v1.7.0 filled in for everyone.
OLD_START_AGE = 75


def _as_entered(found: PlanInputs, typed: bool) -> PlanInputs:
    """Return a v1.7.0 plan's inputs with a filled-in start age of 75 read as blank, unless a person ``typed`` it."""
    if typed or found.values[START_AGE_ROW] != OLD_START_AGE:
        return found
    return replace(found, values=MappingProxyType({**found.values, START_AGE_ROW: None}))


def inputs(record: Mapping[str, Any], *, as_recorded: bool = False, typed: bool = False) -> PlanInputs:
    """Return the inputs a stored household has in this release.

    v1.7.0 filled in 75 as the start age of required withdrawals. A stored 75 is that default, not a person's choice,
    so it is read as blank and the law sets the age (task cp5-h7-a). ``typed`` keeps it, for a household that entered
    it. ``as_recorded`` is for a comparison with a v1.7.0 figure: it keeps the age, with household budgets the HSA
    pays every healthcare cost, as it did there (``saved_ledger.as_v170``, task cp5-c1), and no yearly limit binds on
    401(k) or HSA saving (``saved_ledger.no_limits``, tasks cp5-h4-1 and cp5-h4-5), nor do wages withhold a benefit there
    (task cp5-h1-4). It also keeps a claim age this release refuses (``saved_ledger.recorded_inputs``, task cp5-h1-1).
    """
    found = _as_entered((saved_ledger.recorded_inputs if as_recorded else saved_ledger.plan_inputs)(record), as_recorded or typed)
    return saved_ledger.no_limits(replace(found, values=saved_ledger.as_v170(found.values))) if as_recorded else found


def entered(overrides: Mapping[str, Mapping[str, Any]] | None = None) -> PlanInputs:
    """Return the tracked workbook's inputs with ``overrides`` laid over them, as ``inputs`` returns a stored household's."""
    found = saved_ledger.for_this_release(load_plan_inputs(baseline.published_workbook(), overrides=overrides))
    return _as_entered(found, False)


def model(record: Mapping[str, Any], *, as_recorded: bool = False, typed: bool = False, own_claim: bool = False) -> NativeAnnualModel:
    """Return the base-plan model of a stored household, from its entered inputs. See ``inputs`` for the two choices.

    ``own_claim`` keeps a claim age this release refuses, and nothing else of v1.7.0. ``as_recorded`` keeps it too, and
    puts the Medicare surcharge rule of v1.7.0 back (``v170_surcharge``, task cp5-h5a).
    """
    entered = inputs(record, as_recorded=as_recorded, typed=typed)
    if own_claim:
        entered = saved_ledger.with_recorded_claim(entered, record)
    with saved_ledger.any_claim_age() if as_recorded or own_claim else nullcontext():
        facts = plan_facts(entered)
    built = NativeAnnualModel.from_facts(entered, facts)
    assert isinstance(built, NativeAnnualModel)
    if as_recorded:
        v170_surcharge.put_back(built)
    return built

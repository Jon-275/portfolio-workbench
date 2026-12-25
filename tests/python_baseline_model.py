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
from dataclasses import replace
from types import MappingProxyType
from typing import Any

import saved_ledger
from risk_engine.facts import plan_facts
from risk_engine.native_annual import NativeAnnualModel
from risk_engine.plan_inputs import PlanInputs


START_AGE_ROW = 67
# The start age of required withdrawals v1.7.0 filled in for everyone.
OLD_START_AGE = 75


def inputs(record: Mapping[str, Any], *, as_recorded: bool = False) -> PlanInputs:
    """Return the inputs a stored household has in this release.

    v1.7.0 filled in 75 as the start age of required withdrawals. A stored 75 is that default, not a person's choice,
    so it is read as blank and the law sets the age (task cp5-h7-a). ``as_recorded`` keeps it, for a household that
    typed it and for a comparison with a v1.7.0 figure.
    """
    entered = saved_ledger.plan_inputs(record)
    if as_recorded or entered.values[START_AGE_ROW] != OLD_START_AGE:
        return entered
    return replace(entered, values=MappingProxyType({**entered.values, START_AGE_ROW: None}))


def model(record: Mapping[str, Any], *, as_recorded: bool = False) -> NativeAnnualModel:
    """Return the base-plan model of a stored household, from its entered inputs. See ``inputs`` for ``as_recorded``."""
    entered = inputs(record, as_recorded=as_recorded)
    built = NativeAnnualModel.from_facts(entered, plan_facts(entered))
    assert isinstance(built, NativeAnnualModel)
    return built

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
from typing import Any

import saved_ledger
from risk_engine.facts import plan_facts
from risk_engine.native_annual import NativeAnnualModel
from risk_engine.plan_inputs import PlanInputs


def inputs(record: Mapping[str, Any]) -> PlanInputs:
    """Return the inputs a stored household has in this release."""
    return saved_ledger.plan_inputs(record)


def model(record: Mapping[str, Any]) -> NativeAnnualModel:
    """Return the base-plan model of a stored household, from its entered inputs."""
    entered = inputs(record)
    built = NativeAnnualModel.from_facts(entered, plan_facts(entered))
    assert isinstance(built, NativeAnnualModel)
    return built

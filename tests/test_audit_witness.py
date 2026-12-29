"""Reproduce the v1.8 pre-policy gaps without treating them as acceptable results.

The legacy comparison stops at a yielding sale. Its omitted rows remain in scope.
Set FM_REQUIRE_CORRECTED_POLICIES=1 to run the one red expectation directly.
Three are corrected and always checked: H7 (the start age of required withdrawals) since cp5-h7-a, C1 (an HSA pays
only qualified care) since cp5-c1, and H1 (no claim age below 62) since cp5-h1-1.
Current Python is the subject of the tests. The expected side uses only the
fictional scenario, the frozen audit record and independently stated arithmetic.
"""

from __future__ import annotations

from collections import Counter
from decimal import Decimal
from functools import lru_cache
from hashlib import sha256
import json
import os
from pathlib import Path
import unittest
from typing import Any
from unittest.mock import patch

import audit_cases
import python_baseline
import python_baseline_model
from risk_engine import facts, ledger
import saved_ledger

ROOT = Path(__file__).resolve().parent
RECORD = json.loads((ROOT / "audit/v170_cases.json").read_text(encoding="utf-8"))
CASES = {case["id"]: case for case in RECORD["cases"]}


def baseline(key: str) -> dict[str, Any]:
    """Use the versioned input file, never the displayed output as an input."""
    return python_baseline.read("audit-" + key.replace("/", "-"))


@lru_cache(maxsize=None)
def projection(key: str, own_claim: bool = False) -> tuple[Any, Any]:
    """Recalculate the selected household from its entered inputs."""
    model = python_baseline_model.model(baseline(key), own_claim=own_claim)
    return model.periods, model.run(model.baseline_returns, audit=True)


def first(key: str) -> dict[str, dict[str, float]]:
    """Return the first posted year's audit rows, failing on an absent audit."""
    return projection(key)[1].years[0].audit


class HouseholdCoverage(unittest.TestCase):
    """Missing observations, moved exclusions and missing no-gap plans must fail separately."""

    def test_frozen_assertions(self) -> None:
        """Index the observations by case and cell, keeping future dispositions independent."""
        self.assertEqual(RECORD["commit"], "daa3c5618e70bf5820f2cc2790839da5d31c2545")
        self.assertEqual(RECORD["workbook_sha256"],
                         "046192e0e7a4588b45033f08ae8094f4ab03b68bd5fdc6f761c8df63b9842495")
        self.assertEqual(len(RECORD["cases"]), len(CASES))
        rows = [(case["id"], case["inputs"], [(q["cell"], q["v170"]) for q in case["checks"]])
                for case in RECORD["cases"]]
        self.assertEqual(sum(len(cells) for _, _, cells in rows), 190)
        self.assertEqual(len({(key, cell) for key, _, cells in rows for cell, _ in cells}), 190)
        self.assertEqual(sha256(json.dumps(rows, sort_keys=True).encode()).hexdigest(),
                         "8b2afb9869215e00816c2e2a80cf06b715755dc11c262b978cd821687e01e9c5")

    def test_sale_partition_and_replay(self) -> None:
        """Reconstruct the prefix from historical withdrawals, independent of H2_PREFIX."""
        fixtures = json.loads((ROOT / "reference/witness/households.json").read_text(encoding="utf-8"))
        self.assertEqual(set(fixtures), set(CASES))
        self.assertEqual(Counter(f["role"] for f in fixtures.values()), {"witness": 14, "control": 7, "paired": 2})
        before: set[tuple[str, int]] = set()
        after: set[tuple[str, int]] = set()
        for key, fixture in fixtures.items():
            with self.subTest(plan=key):
                paired = key in {"control/smaller", "cohort/cohort73"}
                role = "paired" if paired else "witness" if CASES[key]["finding"] else "control"
                self.assertEqual(fixture["role"], role)
                old = baseline(key)
                self.assertEqual(old["key"], key)
                self.assertEqual(old["ledger"]["first_failure_age"], CASES[key]["engine"]["first_failure_age"])
                years = list(range(2027, 2027 + fixture["years"]))
                self.assertEqual([row["year"] for row in old["ledger"]["years"]], years)
                self.assertEqual([row["year"] for row in old["funding"]], years)
                sale = next((row["year"] for row in old["funding"]
                             if float.fromhex(row["taxable_draw"]) > 0), None)
                prefix = len(years) if sale is None else years.index(sale)
                self.assertEqual(prefix, fixture["before_sale"])
                self.assertEqual(audit_cases.H2_PREFIX[key], (sale, prefix, len(years) - prefix))
                before.update((key, y) for y in years[:prefix])
                after.update((key, y) for y in years[prefix:])
                # This release refuses the plan of H1. Its own claim age is replayed here, so its years stay counted.
                run = projection(key, own_claim=key == "claim/claim45")[1]
                self.assertEqual([row.year for row in run.years], years)
                self.assertEqual(run.first_failure_age, fixture["active_first_gap"])
        self.assertFalse(before & after)
        self.assertEqual((len(before), len(after), len(before | after)), (280, 695, 975))


class PolicyWitnesses(unittest.TestCase):
    """Each desired-rule check is paired with the precise discrepancy it must replace."""

    def assert_open(self, finding: str, actual: object, observed: object, target: object) -> None:
        """Pin the wrong result exactly until its rule lands, then require the target instead."""
        self.assertNotEqual(observed, target, finding)
        if os.environ.get("FM_REQUIRE_CORRECTED_POLICIES") == "1":
            self.assertEqual(actual, target, f"{finding} remains open")
            return
        self.assertEqual(actual, observed, f"{finding} moved. Reconcile and replace the witness at the policy gate.")

    def test_c1_only_qualified_care_is_reimbursed(self) -> None:
        """With no other resources the unpaid bill is the entire remaining gap."""
        key = "control/nonqualified"
        inputs = CASES[key]["inputs"]
        self.assertEqual((inputs["D31"], inputs["D59"], inputs["D124"]), (50000, 50000, 0))
        bill = inputs["D59"]
        qualified = bill * inputs["D124"]
        paid = min(inputs["D31"], qualified)
        row = first(key)
        actual = (row["Healthcare"][ledger.HEALTHCARE_HSA_QUALIFIED_HEALTHCARE.column],
                  row["Projection"][ledger.PROJECTION_HSA_REIMBURSEMENT_FOR_ELIGIBLE_HEALTHCARE.column],
                  row["Projection"][ledger.PROJECTION_ESSENTIAL_FUNDING_SHORTFALL.column],
                  projection(key)[1].first_failure_age)
        self.assertEqual(actual, (qualified, paid, bill - paid, 36))

    def test_h1_unsupported_claim_must_not_produce_a_plan(self) -> None:
        """A projection with zero benefits would still fail. The reader and the engine refuse before projecting."""
        key = "claim/claim45"
        record = baseline(key)
        entered = saved_ledger.recorded_inputs(record)
        self.assertEqual((CASES[key]["inputs"]["D45"], entered.values[45]), (45, 45))
        self.assertRegex(saved_ledger.refusal(record), r"^Plan Inputs!D20: enter a whole Social Security claim age from 62 to 70")
        with patch.object(facts, "_year_cells", side_effect=AssertionError("a year was built")), \
                self.assertRaisesRegex(ValueError, "^Inputs row 45 needs a whole Social Security claim age from 62 to 70"):
            facts.plan_facts(entered)
        self.assertEqual(next(p.social_security for p in projection("age/45")[0] if p.age == 45), 0)

    def test_h7_1954_cohort_uses_age_73(self) -> None:
        """The paired age-73 case uses the same opening dollars and independent divisor."""
        key = "cohort/default75"
        inputs = CASES[key]["inputs"]
        self.assertEqual(2026 - inputs["D8"], 1954)
        expected = float(Decimal(inputs["D26"]) / Decimal("26.5"))
        pair = first("cohort/cohort73")["Projection"]
        self.assertEqual((pair[ledger.PROJECTION_RMD_REQUIRED.column],
                          pair[ledger.PROJECTION_TRADITIONAL_WITHDRAWAL.column]), (expected, expected))
        found = first(key)["Projection"]
        self.assertEqual((found[ledger.PROJECTION_RMD_REQUIRED.column],
                          found[ledger.PROJECTION_TRADITIONAL_WITHDRAWAL.column]), (expected, expected))

    def test_h4_employee_limits_in_the_self_only_fixture(self) -> None:
        """2027 annual caps in dollars, assuming confirmed self-only coverage: the 401(k) one holds since task cp5-h4-1 and the HSA one since cp5-h4-5."""
        key = "age/excess"
        inputs = CASES[key]["inputs"]
        requested = [Decimal(inputs[cell]) * Decimal("1.025") for cell in ("D32", "D34")]
        caps = [min(amount, cap) for amount, cap in zip(requested, (25500, 4500), strict=True)]
        periods, _ = projection(key)
        historical = {c["cell"]: c["v170"] for c in CASES[key]["checks"]}
        gap = ledger.PROJECTION_ESSENTIAL_FUNDING_SHORTFALL
        self.assertEqual(historical[f"{gap.sheet}!{gap.v170_column}6"], 16851.2625)
        # The pay above the limit is now there to spend, so 2027 has no shortfall.
        self.assertEqual(first(key)[gap.sheet][gap.column], 0)
        self.assertEqual((requested[0], periods[0].deferral), (51250, caps[0]))
        self.assertEqual((requested[1], periods[0].hsa_contribution), (15375, caps[1]))

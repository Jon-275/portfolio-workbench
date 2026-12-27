"""Hold the devloop task file's acceptance commands to test modules that exist.

A task's acceptance command names `unittest` modules. A module that is not in
`tests/` yet is allowed only when it is listed below as the planned deliverable
of a later unit, under the tasks that will build it.
"""

from __future__ import annotations

from graphlib import TopologicalSorter
from hashlib import sha256
import json
import os
import sys
from contextlib import redirect_stdout
from io import StringIO
from unittest.mock import patch
import shlex
import subprocess
from typing import NamedTuple
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
TASKS = ROOT / ".devloop" / "tasks.json"

# Modules a later unit's design names as its own new test module, by the
# tasks whose acceptance may name them before they exist.
PLANNED: dict[str, frozenset[str]] = {
    "test_risk_seeded_cases": frozenset({"cp2-h3-2"}),
    "test_risk_conversion_grid": frozenset({"cp2-p6"}),
    "test_nightly_parity_workflow": frozenset({"ops-nightly-parity"}),
    "test_excel_digits_record": frozenset({"measure-excel-17-digit"}),
    "test_engine_quote_parity": frozenset({"cp3-k4"}),
    "test_engine_funding_parity": frozenset({"cp3-k5"}),
    "test_engine_base_plan_parity": frozenset({"cp3-k6"}),
    "test_risk_ls_record": frozenset({"cp2-log1p-stage"}),
    "test_risk_shared_forms": frozenset({"cp2-log1p-stage"}),
    "test_engine_sum_sites": frozenset({"cp3-k7a"}),
    "test_engine_market_refusals": frozenset({"cp3-k7a"}),
    "test_engine_market_parity": frozenset({"cp3-k7a", "cp3-k7"}),
    "test_engine_conversion_parity": frozenset({"cp3-k8a"}),
    "test_engine_conversion_workbook": frozenset({"cp3-k8b"}),
    "test_engine_product_state": frozenset({"cp3-k8b"}),
    "test_engine_cutover": frozenset({"cp3-k9-1", "cp3-k9"}),
    "test_risk_reconcile_shown_run": frozenset({"cp3-k5g"}),
    "test_cp4_gate": frozenset({"cp4-l0", "cp4-l1a1", "cp4-l1a2", "cp4-l1b", "cp4-l2a", "cp4-l2b"}),
    "test_ordered_inputs": frozenset({"cp4-l1a1", "cp4-l1a2", "cp4-l1b"}),
    "test_new_inputs_inactive": frozenset({"cp4-l1a2", "cp4-l1b"}),
    "test_new_fields_inactive": frozenset({"cp4-l2a", "cp4-l2b"}),
    "test_social_security": frozenset({"cp5-h1-1", "cp5-h1-2", "cp5-h1-3", "cp5-h1-4", "cp5-h1-5"}),
    "test_risk_senior_deduction": frozenset({"cp5-m1"}),
    "test_m1_end_state": frozenset({"cp5-m1"}),
    "test_combined_households": frozenset({"cp5-m1"}),
    "test_docs_worked_year": frozenset({"cp6-d1"}),
    "test_docs_figures": frozenset({"cp6-d1", "cp6-u4", "cp6-gate"}),
    "test_cp6_scope": frozenset(
        {"cp6-d1", "cp6-d2", "cp6-u1", "cp6-u2", "cp6-u3", "cp6-u4", "cp6-d2b", "cp6-gate"}
    ),
    "test_vba_declarations": frozenset({"cp6-d2", "cp6-d2b"}),
    "test_engine_step_names": frozenset({"cp6-d2", "cp6-d2b"}),
    "test_plan_inputs_layout": frozenset({"cp6-u1"}),
    "test_summary_assumptions": frozenset({"cp6-u2"}),
    "test_audit_witness": frozenset({"audit-witness"}),
    "test_boundary_bridge": frozenset({"cp2-boundaries"}),
    "test_engine_opening": frozenset({"cp3-k5e"}),
    "test_reachable_seeds": frozenset({"cp3-seeds"}),
    "test_continuous_years": frozenset({"cp3-k5f"}),
    "test_port_state": frozenset({"cp3-k5f"}),
    "test_port_paths": frozenset({"cp3-k5f"}),
    "test_port_transport": frozenset({"cp3-k5f"}),
    "test_engine_written_view": frozenset({"cp3-k6a"}),
    "test_ledger_v170_record": frozenset({"cp3-k6a"}),
    "test_engine_ci_wiring": frozenset({"cp3-k6a", "cp3-k6c"}),
    "test_engine_context": frozenset({"cp3-k6c"}),
    "test_retired_sheet_readers": frozenset({"cp3-k6c"}),
    "test_engine_ledger_parity": frozenset({"cp3-k6b"}),
    "test_base_transaction": frozenset({"cp3-k6d"}),
    "test_market_path_run": frozenset({"cp3-k7b"}),
    "test_market_matrix_receipts": frozenset({"cp3-market-matrix"}),
    "test_product_state_receipts": frozenset({"cp3-state-matrix"}),
    "test_cutover_inventory": frozenset({"cp3-k9-0"}),
    "test_cutover_phase_2": frozenset({"cp3-k9-2"}),
    "test_cutover_phase_3": frozenset({"cp3-k9-3"}),
    "test_cutover_phase_3m": frozenset({"cp3-k9-3m"}),
    "test_cutover_phase_4": frozenset({"cp3-k9-4"}),
    "test_cutover_phase_5": frozenset({"cp3-k9-5"}),
    "test_cutover_phase_6": frozenset({"cp3-k9-6"}),
    "test_cutover_phase_7": frozenset({"cp3-k9-7"}),
    "test_policy_h6_2": frozenset({"cp5-h6-2"}),
    "test_policy_h7_a": frozenset({"cp5-h7-a"}),
    "test_policy_h7_b": frozenset({"cp5-h7-b"}),
    "test_policy_c1": frozenset({"cp5-c1"}),
    "test_policy_h5a": frozenset({"cp5-h5a"}),
    "test_policy_h5b": frozenset({"cp5-h5b"}),
    "test_policy_h4_1": frozenset({"cp5-h4-1"}),
    "test_policy_h4_2": frozenset({"cp5-h4-2"}),
    "test_policy_h4_3": frozenset({"cp5-h4-3"}),
    "test_policy_h4_4": frozenset({"cp5-h4-4"}),
    "test_policy_h4_5": frozenset({"cp5-h4-5"}),
    "test_policy_h1_1": frozenset({"cp5-h1-1"}),
    "test_policy_h1_2": frozenset({"cp5-h1-2"}),
    "test_policy_h1_3": frozenset({"cp5-h1-3"}),
    "test_policy_h1_4": frozenset({"cp5-h1-4"}),
    "test_policy_h1_5": frozenset({"cp5-h1-5"}),
    "test_policy_m1": frozenset({"cp5-m1"}),
    "test_audit_closure": frozenset({"audit-close"}),
    "test_public_freshness": frozenset({"cp6-freshness"}),
    "test_native_release_receipts": frozenset({"cp7-mac"}),
    "test_rc_identity": frozenset({"cp7-r1"}),
    "test_sheet_layers": frozenset({"cp6-u3"}),
}


# The Python the acceptance commands run: the main checkout's `.venv`, by absolute path,
# because the worktrees have no `.venv` of their own (design-k7 L5).
VENV_PYTHON = "/Users/jon/Documents/projects/financial-model/.venv/bin/python"
REQUIRE_CALC = "ENGINE_PARITY_REQUIRE_CALC=1"

# These are independent pins, not generated from the partition runner. Each hash
# covers the ordered full unittest IDs, one per line including the final LF.
class Stage(NamedTuple):
    """One mandatory live wrapper and the exact methods it owns."""

    parent: str
    part: str
    wrapper: str
    count: int
    digest: str


STAGES = {
    "cp3-k6b-base": Stage("cp3-k6b", "first", "test_devloop_k6b_base", 1,
                          "71489a2e4a160f93d37a2260a7ceabcb56378ff157858df6f39b7c47c4711e7c"),
    "cp3-k6b-audit": Stage("cp3-k6b", "audit", "test_devloop_k6b_audit", 1,
                           "e7e01017ba987ef720bf21ed551e020c95b89c1d0a7c06d674e95a8824ea046e"),
    "cp3-k6b": Stage("cp3-k6b", "rest", "test_devloop_k6b_rest", 12,
                     "323985e454c9789434af287e2eccc6b14b6fade7abf1608c418ee3402c67f785"),
    "cp3-k7a-generator": Stage("cp3-k7a", "first", "test_devloop_k7a_generator", 13,
                               "bbfb9fc9299bcff78a897fcf12eee4079eb60230cb01c8a1a6b7d9f97073d35b"),
    "cp3-k7a-mutants": Stage("cp3-k7a", "mutants", "test_devloop_k7a_mutants", 1,
                             "5c801eb1cf667cea1e5e8ff5b1382487094f5a338fba090fae5e94f035aa7826"),
    "cp3-k7a-paths": Stage("cp3-k7a", "paths", "test_devloop_k7a_paths", 7,
                           "e558a48ec96def3ee283690e3745b9e327ee7f120f87d9d0c956dad37c473aa2"),
    "cp3-k7a": Stage("cp3-k7a", "rest", "test_devloop_k7a_rest", 13,
                     "1960e598d95f2cc7adf4df0fa5ab8e76f86c915e83c19ff273fcdf91306b4737"),
}
ORIGINAL_MODULES = {
    "cp3-k6b": ("test_engine_ledger_parity",),
    "cp3-k7a": ("test_engine_sum_sites", "test_engine_market_refusals", "test_engine_market_parity"),
}
MARKET_STAGES = tuple(key for key, stage in STAGES.items() if stage.parent == "cp3-k7a")

# Engine tasks whose acceptance runs Calc: with the variable set, a missing `soffice`
# fails the run instead of skipping it (lead rulings 2026-12-19, K-6..K-9 refresh).
CALC_TASKS = (
    "cp3-k4", *STAGES, "cp3-k5e", "cp3-k5f", "cp3-k5",
    "cp3-k6c", "cp3-k6d", "cp3-k6", "cp3-k7b",
    "cp3-k7", "cp3-k8a", "cp3-k8b", "cp3-k9-1", "cp3-k5g",
    "cp3-k9-2", "cp3-k9-3m", "cp3-k9-4", "cp3-k9-5", "cp3-k9-6",
    "cp3-k9", "cp5-h6-2", "cp5-h7-a", "cp5-h7-b", "cp5-c1",
    "cp5-h5a", "cp5-h5b", "cp5-h4-1", "cp5-h4-2", "cp5-h4-3",
    "cp5-h4-4", "cp5-h4-5", "cp5-h1-1", "cp5-h1-2", "cp5-h1-3",
    "cp5-h1-4", "cp5-h1-5", "cp5-m1", "audit-close", "cp6-speed", "cp6-freshness",
)

# Successful cold invocations including process setup and cleanup, in milliseconds.
MEASURED_MS = {
    "cp3-k6": 1_490_000, "cp3-k7": 735_000, "cp3-k8a": 1_759_000, "cp3-k8b": 1_991_671,
    "cp3-k6b-base": 2_068_424,
    "cp3-k6b-audit": 1_250_187,
    "cp3-k6b": 303_506,
    "cp3-k7a-generator": 575_904,
    "cp3-k7a-mutants": 1_356_276,
    "cp3-k7a-paths": 970_530,
    "cp3-k7a": 637_286,
    "cp3-market-matrix": 147_624,
}

# Timeouts not yet measured: each is the design's estimate times 1.5, or devloop's
# maximum of 3,600 s where there is no estimate or the estimate is above it. Each unit
# replaces its figure with its measured acceptance time times 1.5 and drops it here.
PROVISIONAL_TIMEOUTS: dict[str, tuple[int, str]] = {
    "cp3-k9-1": (3600, "design-k9 gives no estimate for K9-1: devloop's maximum"),
    "cp3-k5g": (3600, "design-k5 section 7 gives no estimate: devloop's maximum"),
}

# Tasks whose design estimate is above devloop's maximum: the timeout is the maximum, and the
# unit that measures it must shard the run or narrow the acceptance command (open item).
OVER_MAXIMUM: tuple[str, ...] = ()

# Reviewed release graph. Keep direct edges even if another path reaches the same gate.
# These are prerequisites, never a source of task status or reviewer approval.
RULED_EDGES: dict[str, frozenset[str]] = {
    "plan-register": frozenset(),
    "cp2-input-cap": frozenset(),
    "cp2-h3-1": frozenset({"cp2-input-cap"}),
    "cp2-s3": frozenset({"cp2-h3-1"}),
    "cp3-k3": frozenset(),
    "cp2-p5": frozenset({"cp2-s3"}),
    "cp2-h3-2": frozenset({"cp2-p5"}),
    "cp2-p6": frozenset({"cp2-p5"}),
    "ops-nightly-parity": frozenset({"cp3-k3"}),
    "fix-oregon-tax-tables": frozenset({"cp2-s3"}),
    "measure-excel-17-digit": frozenset({"cp3-k3"}),
    "cp6-d2r": frozenset(),
    "cp2-p6b": frozenset({"cp2-p6"}),
    "cp2-p6c": frozenset({"cp2-p6b"}),
    "cp2-log1p-stage": frozenset({"cp2-p5", "fix-oregon-tax-tables"}),
    "cp3-k4": frozenset({"cp3-k3", "cp2-s3", "cp2-input-cap"}),
    "cp3-k7a-generator": frozenset({"cp3-k4"}),
    "cp3-k7a-mutants": frozenset({"cp3-k4", "cp3-k7a-generator"}),
    "cp3-k7a-paths": frozenset({"cp3-k4", "cp3-k7a-mutants"}),
    "cp3-k7a": frozenset({"cp3-k4", "cp3-k7a-paths"}),
    "audit-witness": frozenset({"plan-register"}),
    "cp2-boundaries": frozenset({"audit-witness", "cp2-h3-2", "fix-oregon-tax-tables"}),
    "cp3-k5e": frozenset({"plan-register", "cp3-k4", "cp2-p5"}),
    "cp3-seeds": frozenset({"cp3-k5e", "cp2-h3-2"}),
    "cp3-k5f": frozenset({"cp3-k5e", "cp3-seeds"}),
    "cp3-k5": frozenset({"cp3-k4", "cp2-p5", "cp3-k5f"}),
    "cp3-k6a": frozenset({"plan-register", "cp3-k4"}),
    "cp3-k6c": frozenset({"cp3-k6a"}),
    "cp3-k6b-base": frozenset({"cp3-k6a", "cp3-k5"}),
    "cp3-k6b-audit": frozenset({"cp3-k6a", "cp3-k5", "cp3-k6b-base"}),
    "cp3-k6b": frozenset({"cp3-k6a", "cp3-k5", "cp3-k6b-audit"}),
    "cp3-k6d": frozenset({"cp3-k6b", "cp3-k6c"}),
    "cp3-k6": frozenset({"cp3-k5", "cp3-k6d", "audit-witness"}),
    "cp3-k7b": frozenset({"cp3-k7a", "cp3-k6", "cp2-log1p-stage"}),
    "cp3-k7": frozenset({"cp3-k7a", "cp3-k5", "cp3-k6", "cp2-log1p-stage", "cp3-k7b"}),
    "cp3-k8a": frozenset({"cp3-k5", "cp2-p6", "cp2-p6b", "cp2-p6c"}),
    "cp3-k8b": frozenset({"cp3-k8a", "cp3-k6"}),
    "cp3-market-matrix": frozenset({"cp3-k7"}),
    "cp3-state-matrix": frozenset({"cp3-k8b", "cp3-k7"}),
    "cp3-k9-0": frozenset({"cp3-market-matrix", "cp3-state-matrix", "cp2-boundaries"}),
    "cp3-k9-1": frozenset({"cp3-k7", "cp3-k8b", "cp3-k9-0"}),
    "cp3-k5g": frozenset({"cp3-k5", "cp3-k9-1"}),
    "cp3-k9-2": frozenset({"cp3-k5g"}),
    "cp3-k9-3": frozenset({"cp3-k9-2"}),
    "cp3-k9-3m": frozenset({"cp3-k9-3"}),
    "cp3-k9-4": frozenset({"cp3-k9-3m"}),
    "cp3-k9-5": frozenset({"cp3-k9-4"}),
    "cp3-k9-6": frozenset({"cp3-k9-5"}),
    "cp3-k9-7": frozenset({"cp3-k9-6"}),
    "cp3-k9": frozenset({"cp3-k7", "cp3-k8b", "cp3-k5g", "cp3-k9-7"}),
    "cp4-l0": frozenset({"cp3-k9"}),
    "cp4-l1a1": frozenset({"cp4-l0"}),
    "cp4-l1a2": frozenset({"cp4-l1a1"}),
    "cp4-l1b": frozenset({"cp4-l1a2"}),
    "cp4-l2a": frozenset({"cp4-l0"}),
    "cp4-l2b": frozenset({"cp4-l1b", "cp4-l2a"}),
    "cp5-h6-2": frozenset({"cp4-l1b", "cp4-l2b", "audit-witness", "cp2-boundaries"}),
    "cp5-h7-a": frozenset({"cp5-h6-2"}),
    "cp5-h7-b": frozenset({"cp5-h7-a"}),
    "cp5-c1": frozenset({"cp5-h7-b"}),
    "cp5-h5a": frozenset({"cp5-c1"}),
    "cp5-h5b": frozenset({"cp5-h5a"}),
    "cp5-h4-1": frozenset({"cp5-h5b"}),
    "cp5-h4-2": frozenset({"cp5-h4-1"}),
    "cp5-h4-3": frozenset({"cp5-h4-2"}),
    "cp5-h4-4": frozenset({"cp5-h4-3"}),
    "cp5-h4-5": frozenset({"cp5-h4-4"}),
    "cp5-h1-1": frozenset({"cp5-h4-5"}),
    "cp5-h1-2": frozenset({"cp5-h1-1"}),
    "cp5-h1-3": frozenset({"cp5-h1-2"}),
    "cp5-h1-4": frozenset({"cp5-h1-3"}),
    "cp5-h1-5": frozenset({"cp5-h1-4"}),
    "cp5-m1": frozenset({"cp5-h1-5"}),
    "audit-close": frozenset({"cp5-m1"}),
    "cp6-d1": frozenset({"cp4-l1b", "cp4-l2b", "cp2-p5"}),
    "cp6-d2": frozenset({"cp4-l1b", "cp4-l2b", "cp6-d2r"}),
    "cp6-u3": frozenset({"cp4-l1b", "cp4-l2b"}),
    "cp6-u2": frozenset({"cp4-l1b", "cp4-l2b", "cp6-u3"}),
    "cp6-u1": frozenset({"cp4-l1b", "cp4-l2b", "cp5-h7-a", "cp5-h4-5", "cp5-h1-1", "cp6-u3"}),
    "cp6-u4": frozenset({"cp4-l1b", "cp4-l2b", "cp6-u1", "cp6-u2", "cp6-u3"}),
    "cp6-d2b": frozenset({"cp6-d2", "cp5-m1"}),
    "cp6-speed": frozenset({"cp6-d2b"}),
    "cp6-freshness": frozenset({"cp6-u4", "cp6-d2b", "audit-close"}),
    "cp6-gate": frozenset({
        "cp6-d1", "cp6-d2", "cp6-u1", "cp6-u2",
        "cp6-u3", "cp6-u4", "cp6-d2b", "cp6-speed", "cp5-m1",
        "cp6-freshness",
    }),
    "cp7-mac": frozenset({"cp6-gate"}),
    "cp7-r1": frozenset({
        "cp5-m1", "cp6-d1", "cp6-d2", "cp6-u1",
        "cp6-u2", "cp6-u3", "cp6-u4", "cp6-d2r",
        "cp6-d2b", "cp6-gate", "cp2-h3-2", "ops-nightly-parity",
        "fix-oregon-tax-tables", "measure-excel-17-digit", "cp7-mac",
    }),
}

# P-6b's task as the unit's own branch defines it (feat/cp2-p6b-conversion-limits, 657b6595), so
# the two branches carry one definition and the merge keeps it unchanged.
P6B_ON_ITS_BRANCH: dict = {
    "id": "cp2-p6b",
    "title": "P-6b: refuse a B5 that is not a number; largest_shown (B35) and spacing (B37) as public functions",
    "tier": 2,
    "files": ["tools/risk_engine/conversion.py", "tests/test_risk_conversion_grid.py", "changes/**",
              ".devloop/tasks.json"],
    "acceptance": f"PYTHONPATH=tools:tests {VENV_PYTHON} -m unittest test_risk_conversion_grid",
    "depends_on": ["cp2-p6"],
    "timeout": 3600,
}

# The acceptance modules of each task the rulings added or changed, in order.
ACCEPTANCE: dict[str, list[str]] = {
    "audit-witness": ["test_audit_witness"],
    "cp3-seeds": ["test_reachable_seeds"],
    "cp2-boundaries": ["test_boundary_bridge", "test_risk_h3_gate_controls"],
    "cp3-k5e": ["test_engine_packaging", "test_engine_opening", "test_vba_lint"],
    "cp2-p6b": ["test_risk_conversion_grid"],
    "cp2-p6c": ["test_risk_conversion_grid"],
    "cp2-log1p-stage": ["test_risk_ls_record", "test_risk_shared_forms"],
    "cp3-k6": ["test_engine_base_plan_parity"],
    **{key: [stage.wrapper] for key, stage in STAGES.items()},
    "cp3-k7": ["test_devloop_market"],
    "cp3-k8a": ["test_engine_conversion_parity"],
    "cp3-k8b": ["test_devloop_comparison"],
    "cp3-market-matrix": ["test_market_matrix_receipts"],
    "cp3-state-matrix": ["test_product_state_receipts"],
    "cp3-k9-1": ["test_engine_cutover"],
    "cp3-k5g": ["test_risk_reconcile_shown_run", "test_risk_funding_direct"],
    "cp3-k9": ["test_workbook_budget", "test_engine_cutover"],
}

# The tier of each task the rulings added or changed.
TIERS: dict[str, int] = {
    "audit-witness": 1, "cp2-boundaries": 1, "cp3-k5e": 1,
    "cp2-p6b": 2, "cp2-p6c": 2, "cp2-log1p-stage": 1, "cp3-k6": 1, **dict.fromkeys(STAGES, 1), "cp3-k7": 1,
    "cp3-k8a": 1, "cp3-k8b": 1, "cp3-k9-1": 1, "cp3-k5g": 1, "cp3-k9": 1,
}

# Globs each engine unit's design says it edits beyond the old `tools/vba/**`, `tests/**`,
# `workbook/**` (design-k6 risk 10 and its file table, design-k7 L5 with lead ruling 7's candidate
# market route and K-7c's job, design-k8 rev 5 5.3 and section 9, design-k9 section 6).
ENGINE_BASE = frozenset({"tools/vba/**", "tests/**", "workbook/**"})
REQUIRED_FILES: dict[str, frozenset[str]] = {
    "cp3-k6b": frozenset({"tools/vba/**", "tests/**", "tools/engine_fields.py", "tools/risk_engine/fact_fields.py",
                           "tools/vba_modules.py", "tools/risk_engine/ledger_view.py", "tools/ledger_fields.py",
                           "docs/decisions/engine-architecture.md", "contracts/**", ".github/workflows/**",
                           "tests/test_engine_ledger_parity.py", "changes/cp3-k6b.*.md"}),
    "cp3-seeds": frozenset({"tests/test_engine_quote_parity.py", "tests/test_nightly_parity_workflow.py",
                            "tests/test_workbook_ci_scope.py", ".github/workflows/workbook-checks.yml",
                            "tests/test_devloop_tasks.py", "tests/README.md", "tests/vba_seed_cases.py"}),
    "cp3-k5e": frozenset({"tests/test_risk_reconcile_shown_run.py",
                          "tests/engine_funding_mac.py",
                          "tests/README.md", "docs/decisions/engine-architecture.md",
                          "tests/test_workbook_ci_scope.py"}),
    "cp3-k6": ENGINE_BASE | {"tools/*.py", "tools/build_model.sh", "tools/risk_engine/**", "contracts/**",
                             "docs/decisions/**", "docs/development/**", "changes/**", "AGENTS.md",
                             ".github/workflows/**"},
    "cp3-k7a": ENGINE_BASE | {"tools/vba_modules.py", ".github/workflows/**", "docs/decisions/**", "changes/**"},
    "cp3-k7": ENGINE_BASE | {"tools/*.py", "tools/build_model.sh", "tools/vba_modules.py", ".github/workflows/**",
                             "docs/decisions/**", "docs/development/**", "changes/**", "AGENTS.md"},
    "cp3-k8a": ENGINE_BASE | {"tools/vba_modules.py", "tools/vba_lint.py", ".github/workflows/**",
                              "docs/decisions/**", "docs/development/**", "changes/**", "AGENTS.md"},
    "cp3-k8b": ENGINE_BASE | {"tools/*.py", "contracts/**", ".github/workflows/**", "docs/decisions/**",
                              "changes/**", "AGENTS.md"},
    "cp3-k9-1": frozenset({"tools/**", "tests/**", "workbook/**", "docs/**", "changes/**", ".github/workflows/**"}),
    "cp3-k5g": frozenset({"tools/risk_engine/**", "tests/**", "docs/decisions/**", "changes/**"}),
    "cp2-log1p-stage": frozenset({"tools/risk_engine/**", "tests/**", "docs/decisions/**", "changes/**"}),
    # P-6c renames the placeholder task, so it edits this file too (P-6c review).
    "cp2-p6c": frozenset({"tools/risk_engine/conversion.py", "tests/test_risk_conversion_grid.py",
                          "changes/**", ".devloop/tasks.json", "tests/test_devloop_tasks.py"}),
}


def load_tasks() -> dict[str, dict]:
    """Return the task file's tasks by id."""
    return {task["id"]: task for task in json.loads(TASKS.read_text(encoding="utf-8"))["tasks"]}


def reaches(tasks: dict[str, dict], start: str, target: str) -> bool:
    """Say whether `start` depends on `target`, directly or through other tasks."""
    seen: set[str] = set()
    todo = list(tasks[start].get("depends_on", []))
    while todo:
        task_id = todo.pop()
        if task_id == target:
            return True
        if task_id not in seen:
            seen.add(task_id)
            todo.extend(tasks[task_id].get("depends_on", []))
    return False


def acceptance_modules(command: str) -> list[str]:
    """Return the module names that follow `-m unittest` in an acceptance command."""
    words = shlex.split(command)
    for index in range(len(words) - 1):
        if words[index] == "-m" and words[index + 1] == "unittest":
            return [word for word in words[index + 2 :] if not word.startswith("-")]
    raise ValueError(f"no `-m unittest` in {command!r}")


def module_exists(name: str) -> bool:
    """Say whether `name` is a test module in `tests/`, so a tools module cannot pass as one."""
    return (ROOT / "tests" / f"{name}.py").is_file()


def ordered_digest(names: list[str]) -> str:
    """Digest ordered IDs independently of the live worker and its receipts."""
    return sha256(("\n".join(names) + "\n").encode("ascii")).hexdigest()


def probe_stage(key: str) -> list[str]:
    """Inspect the actual wrapper and selection in a cold process without running a test."""
    from importlib import import_module

    stage = STAGES[key]
    with patch("subprocess.Popen", side_effect=AssertionError("Unexpected process during discovery")):
        import devloop_partition as partition
        import devloop_partition_gate as gate

        if gate.ROUTES != {(s.parent, s.part): (task, s.wrapper) for task, s in STAGES.items()}:
            raise ValueError("The live route table differs from the registered wrappers")
        wrapper = import_module(stage.wrapper)
        if (Path(wrapper.__file__).resolve() != ROOT / "tests" / (stage.wrapper + ".py")
                or (wrapper.TASK, wrapper.PART) != (stage.parent, stage.part)
                or not callable(wrapper.load_tests)):
            raise ValueError(f"Wrong wrapper for {key}")
        loader = unittest.TestLoader()
        entry = loader.loadTestsFromModule(wrapper)
        if loader.errors or not isinstance(entry, partition.RequiredSuite) or entry.countTestCases() != 1:
            raise ValueError(f"Missing live entry for {key}: {loader.errors}")
        parts = [s.part for s in STAGES.values() if s.parent == stage.parent]
        if (partition.MODULES[stage.parent] != ORIGINAL_MODULES[stage.parent]
                or list(partition.GROUPS[stage.parent]) != parts):
            raise ValueError(f"Wrong inventory for {key}")
        ids = [case.id() for case in partition.cases(partition.select(stage.parent, stage.part))]
        if len(ids) != stage.count or ordered_digest(ids) != stage.digest:
            raise ValueError(f"Changed selection for {key}: {ids}")
        if key in MARKET_STAGES:
            import test_engine_market_parity as market
            digest = "0e3a2c287b8167a62645f68d0a660dc190f0cdf8e35532e9d75cf96489cf9b20"
            if not market.MUTANTS_WANTED or ordered_digest(list(market.MUTANTS)) != digest:
                raise ValueError(f"Wrong market mutation table for {key}")
    return ids


def staged_ids(key: str) -> list[str]:
    """Set the registered flags before any module import and preserve the full discovery order."""
    env = {k: v for k, v in os.environ.items() if not k.startswith(("FM_", "ENGINE_"))}
    command = shlex.split(load_tasks()[key]["acceptance"])
    for flag in (REQUIRE_CALC, "ENGINE_MARKET_MUTANTS=1"):
        if flag in command[:command.index(VENV_PYTHON)]:
            env[flag.split("=")[0]] = "1"
    env["ENGINE_PARTITION_TASK"] = key
    probe = ("import json, sys; sys.path[:0] = ['tools', 'tests']; "
             "from test_devloop_tasks import probe_stage; print(json.dumps(probe_stage(sys.argv[1])))")
    raw = subprocess.check_output([sys.executable, "-I", "-B", "-c", probe, key], cwd=ROOT, env=env, text=True)
    return json.loads(raw)


class AcceptanceModuleTests(unittest.TestCase):
    """Each acceptance module exists or is a later unit's planned module."""

    def test_every_named_module_exists_or_is_planned(self) -> None:
        """Name every acceptance module that is neither in the tree nor planned for its task."""
        tasks = json.loads(TASKS.read_text(encoding="utf-8"))["tasks"]
        unknown: list[str] = []
        for task in tasks:
            for name in acceptance_modules(task["acceptance"]):
                if module_exists(name):
                    continue
                if task["id"] not in PLANNED.get(name, frozenset()):
                    unknown.append(f"{task['id']}: {name}")
        self.assertEqual(unknown, [], "acceptance names a module that is neither built nor planned")

    def test_delivered_modules_cannot_revert_to_placeholders(self) -> None:
        """A planned name only excuses absence before its first delivery."""
        delivered = {
            "test_risk_seeded_cases", "test_risk_conversion_grid", "test_nightly_parity_workflow",
            "test_excel_digits_record", "test_engine_quote_parity", "test_engine_funding_parity",
            "test_risk_ls_record", "test_risk_shared_forms", "test_engine_sum_sites",
            "test_engine_market_refusals", "test_engine_market_parity", "test_engine_conversion_parity", "test_engine_conversion_workbook", "test_audit_witness",
            "test_boundary_bridge", "test_engine_opening", "test_reachable_seeds",
            "test_continuous_years", "test_port_state", "test_port_paths", "test_port_transport",
            "test_product_state_receipts", "test_market_matrix_receipts", "test_engine_product_state",
            "test_devloop_market", "test_devloop_comparison", "test_conversion_transaction",
            "test_cp4_gate", "test_ordered_inputs", "test_new_inputs_inactive", "test_new_fields_inactive",
            "test_engine_ledger_parity", *(stage.wrapper for stage in STAGES.values()),
        }
        self.assertEqual(sorted(name for name in delivered if not module_exists(name)), [])

    def test_every_planned_module_stays_in_its_acceptance(self) -> None:
        """An allowed module must also be selected, even after its file lands."""
        tasks = load_tasks()
        from devloop_selection import MODULES

        # Each final gate still owns its entire original set through the required chain.
        expanded = {}
        for parent, original in ORIGINAL_MODULES.items():
            ids = []
            for key, stage in STAGES.items():
                if stage.parent != parent:
                    continue
                self.assertEqual(acceptance_modules(tasks[key]["acceptance"]), [stage.wrapper])
                ids.extend(staged_ids(key))
            self.assertEqual(len(ids), len(set(ids)))
            expanded[parent] = tuple(dict.fromkeys(name.split(".")[0] for name in ids))
            self.assertEqual(expanded[parent], original)
        for name, owners in PLANNED.items():
            for owner in sorted(owners):
                with self.subTest(task=owner, module=name):
                    selected = acceptance_modules(tasks[owner]["acceptance"])
                    self.assertIn(name, [*selected, *MODULES.get(owner, ()), *expanded.get(owner, ())])

    def test_the_parser_reads_the_modules(self) -> None:
        """Read the modules after `-m unittest` and skip options such as `-v`."""
        command = "PYTHONPATH=tools:tests python -m unittest test_a -v test_b"
        self.assertEqual(acceptance_modules(command), ["test_a", "test_b"])

    def test_a_tools_module_is_not_a_test_module(self) -> None:
        """Count only `tests/` modules, so a tools module such as `engine_fields` cannot pass."""
        self.assertTrue((ROOT / "tools" / "engine_fields.py").is_file())
        self.assertFalse(module_exists("engine_fields"))
        self.assertTrue(module_exists("test_devloop_tasks"))


class FocusedCommands(unittest.TestCase):
    """Exercise the actual unittest selectors without building or running either host."""

    @staticmethod
    def ids(suite: unittest.TestSuite) -> list[str]:
        """Flatten the suite the CLI would hand to the runner."""
        return [name for item in suite for name in
                (FocusedCommands.ids(item) if isinstance(item, unittest.TestSuite) else [item.id()])]

    def selected(self, task: str, focused: bool) -> list[str]:
        """Use each task's real modules in both modes, recording every selected ID."""
        import engine_parity

        command = load_tasks()[task]["acceptance"]
        env = {"ENGINE_PARITY_REQUIRE_CALC": "1", "ENGINE_MARKET_MUTANTS": "1",
               "ENGINE_READER_EVIDENCE": "/reader", "ENGINE_NATIVE_EVIDENCE": "/native"}
        if focused:
            env = {"ENGINE_PARITY_REQUIRE_CALC": "1", "FM_FOCUSED": "1"}
        with patch.dict(os.environ, env, clear=True), patch.object(engine_parity, "SOFFICE", sys.executable):
            with redirect_stdout(StringIO()) as log:
                suite = unittest.TestLoader().loadTestsFromNames(acceptance_modules(command))
                if task == "cp3-k8b" and focused:
                    import devloop_product_union as union
                    import test_devloop_comparison as wrapper
                    self.assertEqual(self.ids(suite), [wrapper.run_focused.__name__])
                    suite = union.suite("focus")
        ids = self.ids(suite)
        self.assertTrue(ids)
        self.assertEqual(len(ids), len(set(ids)))
        for name in ids:
            self.assertIn(name, log.getvalue())
        return ids

    def test_generator_gate_enables_all_mutants_at_import(self) -> None:
        for key in MARKET_STAGES:
            command = load_tasks()[key]["acceptance"]
            self.assertIn("ENGINE_MARKET_MUTANTS=1", command.split(" -m unittest ")[0].split())
            self.assertIn("ENGINE_PARITY_REQUIRE_CALC=1", command.split(" -m unittest ")[0].split())

    def test_market_selects_both_pair_paths_and_interruption(self) -> None:
        """Do not rerun K7a or silently skip the planted defects in the exhaustive lane."""
        market = "test_engine_market_parity."
        self.assertEqual(self.selected("cp3-k7", True), [
            market + "MarketRuns.test_market_batch_equals_python_end_state",
            market + "PairedBatch.test_independent_full_batches_with_and_without_substitution",
            market + "PairedBatch.test_preflight_and_between_legs",
            market + "BatchOutcomes.test_review_precedence_and_invalid_transitions",
        ])
        full = self.selected("cp3-k7", False)
        self.assertEqual(len(full), 25)
        self.assertIn(market + "MarketRuns.test_each_planted_defect_ends_as_the_table_says", full)
        self.assertEqual(full, self.ids(unittest.TestLoader().loadTestsFromName("test_engine_market_parity")))

    def test_comparison_keeps_real_base_and_two_phase_recovery(self) -> None:
        """The focused command must execute real VBA across success, refusal and cancellation."""
        layout = self.ids(unittest.TestLoader().loadTestsFromName("test_engine_conversion_workbook"))
        self.assertEqual(len(layout), 9)
        focus = self.selected("cp3-k8b", True)
        original = [*layout,
            "test_engine_product_state.ProductState.test_base_success",
            "test_engine_product_state.ProductState.test_base_stops_before_write",
            "test_engine_product_state.ProductState.test_inputs_not_ready_is_invalid",
            "test_conversion_transaction.LiveConversionTransaction.test_two_phase_publication_and_recovery",
        ]
        added = ["test_engine_product_state.ProductState.test_" + name for name in (
            "law_edit_turns_stale", "market_setting_edit_keeps_base_current", "plan_input_edit_turns_stale",
            "restore_brings_back_blank_cells", "restore_fails_too", "second_request_is_busy", "status_precedence",
            "stopped_write_is_not_current", "write_fails_and_restores")]
        self.assertEqual(focus, [*original[:-1], *added, original[-1]])
        self.assertEqual([name for name in focus if name in original], original)
        full = self.selected("cp3-k8b", False)
        with patch.dict(os.environ, ENGINE_NATIVE_EVIDENCE="/native", ENGINE_READER_EVIDENCE="/reader"):
            expected = unittest.TestLoader().loadTestsFromNames(
                ["test_engine_conversion_workbook", "test_engine_product_state", "test_conversion_transaction"])
        self.assertEqual(full, self.ids(expected))
        self.assertEqual(len(full), 53)
        for ids, count, expected_hash in (
            (full, 53, "7dcd82f4b06d7a4e14166d7aee907465ae720b4a958deb0dacfe9d83ca47f327"),
            (original, 13, "af547344342665ace86a3ca98757933d50a4e167554e991ff5648a1c9f942115"),
            ([n for n in full if n not in original], 40, "7d6ff78ebc9ba52ecd97227ff201cc02569e12200a77fe0cf044fb6e10fdabb7"),
            (focus, 22, "c61dbe5513f232b934955765eda9174b9e339f3cc8ff43265c82a1fa53fd3f92"),
            ([n for n in full if n not in focus], 31, "36b2c1fb668185ed41cd4b92fb6f25790b31162dfcf341d94aca36bf612c8efa"),
        ):
            self.assertEqual((len(ids), sha256(("\n".join(ids) + "\n").encode()).hexdigest()), (count, expected_hash))

    def test_both_matrix_routes_still_require_complete_independent_evidence(self) -> None:
        """Focused IDs earn no credit towards either exhaustive receipt count."""
        import market_matrix_receipts
        import product_state_receipts

        self.assertEqual(len(market_matrix_receipts.expected_names()), 156)
        self.assertEqual(product_state_receipts.inventory(), {
            "base": 28, "market": 15, "comparison": 26, "view": 25, "native-base": 12, "native-actions": 20,
        })
        for task, gate in (("cp3-market-matrix", "test_market_matrix_receipts.Acceptance.test_all_receipts"),
                           ("cp3-state-matrix", "test_product_state_receipts.ProductStateReceipts.test_reconcile")):
            command = load_tasks()[task]["acceptance"]
            self.assertNotIn("FM_FOCUSED", command)
            suite = unittest.TestLoader().loadTestsFromNames(acceptance_modules(command))
            self.assertEqual(self.ids(suite).count(gate), 1)
            with patch.dict(os.environ, {"FM_FOCUSED": "1"}, clear=True):
                result = unittest.TestResult()
                unittest.TestLoader().loadTestsFromName(gate).run(result)
                self.assertEqual((result.testsRun, len(result.failures), len(result.errors)), (1, 1, 0))

    def test_missing_host_and_incomplete_evidence_cannot_run(self) -> None:
        """Do not rely on the product module's reader mapping or native-case fallback."""
        import devloop_selection as selection
        import engine_parity

        for task in ("cp3-k7", "cp3-k8b"):
            with patch.dict(os.environ, {"FM_FOCUSED": "1"}, clear=True):
                with self.assertRaisesRegex(ValueError, "ENGINE_PARITY_REQUIRE_CALC"):
                    selection.load(unittest.TestLoader(), task)
                os.environ["ENGINE_PARITY_REQUIRE_CALC"] = "1"
                with patch.object(engine_parity, "SOFFICE", None), self.assertRaisesRegex(ValueError, "soffice"):
                    selection.load(unittest.TestLoader(), task)
        with patch.dict(os.environ, {"ENGINE_PARITY_REQUIRE_CALC": "1"}, clear=True), \
                patch.object(engine_parity, "SOFFICE", sys.executable):
            filtered = unittest.TestLoader()
            filtered.testNamePatterns = ["*positive*"]
            with self.assertRaisesRegex(ValueError, "filters"):
                selection.load(filtered, "cp3-k7")
            with self.assertRaisesRegex(ValueError, "ENGINE_MARKET_MUTANTS"):
                selection.load(unittest.TestLoader(), "cp3-k7")
            for key in ("ENGINE_NATIVE_EVIDENCE", "ENGINE_READER_EVIDENCE"):
                with self.assertRaisesRegex(ValueError, key):
                    selection.load(unittest.TestLoader(), "cp3-k8b")
                os.environ[key] = "/evidence"

    def test_exact_selection_and_zero_skips(self) -> None:
        """A small corpus must partition without duplicates, missing methods or skipped runs."""
        import devloop_selection as selection

        executed: list[str] = []

        class Cases(unittest.TestCase):
            def test_success(self) -> None:
                """Record an answered positive case."""
                executed.append(self.id())

            def test_refusal(self) -> None:
                """Record an answered refusal case."""
                executed.append(self.id())

            def test_skip(self) -> None:
                """An absent host must make the gate fail."""
                self.skipTest("unavailable")

        cases = list(unittest.TestLoader().loadTestsFromTestCase(Cases))
        names = [case.id() for case in cases]
        for bad in ([], names * 2, ["missing"]):
            with self.assertRaises(ValueError):
                selection.choose(cases, bad)
        with self.assertRaises(ValueError):
            selection.choose(cases * 2, names)
        selected, deferred = selection.choose(cases, names[::2])
        self.assertEqual([item.id() for item in selected], names[::2])
        self.assertEqual(deferred, names[1::2])
        result = selection.RequiredSuite(selected).run(unittest.TestResult())
        self.assertTrue(result.wasSuccessful())
        self.assertEqual(executed, names[::2])
        all_cases, none = selection.choose(cases, None)
        self.assertEqual((all_cases, none), (cases, []))
        with self.assertRaisesRegex(AssertionError, "skipped"):
            selection.RequiredSuite(cases).run(unittest.TestResult())


class RefreshRulingTests(unittest.TestCase):
    """The task split, edges, globs and commands of the lead rulings of 2026-12-19."""

    def test_the_split_tasks_exist_and_the_old_conversion_task_is_gone(self) -> None:
        """K-7 and K-8 are split, the two CP2 units and K9-1 and K-5g have tasks, `cp3-k8` is gone."""
        tasks = load_tasks()
        wanted = ["cp2-log1p-stage", "cp2-p6b", "cp2-p6c", "cp3-k5g", "cp3-k7", "cp3-k7a", "cp3-k8a", "cp3-k8b", "cp3-k9-1"]
        self.assertEqual([task_id for task_id in wanted if task_id not in tasks], [])
        self.assertNotIn("cp3-k8", tasks)
        # P-6c (lead ruling 1 of 2026-12-20) is the P-6b follow-up task under its own name: one task, not two.
        self.assertNotIn("cp2-p6b-summary", tasks)

    def test_each_ruled_edge_is_written(self) -> None:
        """Every ruled dependency is a direct `depends_on` entry, and nothing else is."""
        tasks = load_tasks()
        found = {task_id: frozenset(tasks[task_id].get("depends_on", [])) for task_id in RULED_EDGES}
        self.assertEqual(found, RULED_EDGES)

    def test_all_units_reach_release_once(self) -> None:
        """Fail on duplicate tasks or edges, missing prerequisites, cycles and stranded gates."""
        raw = json.loads(TASKS.read_text(encoding="utf-8"))["tasks"]
        self.assertEqual(len(raw), 86)
        self.assertCountEqual([task["id"] for task in raw], list(RULED_EDGES))
        tasks = load_tasks()
        graph = {task["id"]: task.get("depends_on", []) for task in raw}
        self.assertCountEqual(list(TopologicalSorter(graph).static_order()), list(graph))
        for task_id, parents in graph.items():
            with self.subTest(task=task_id):
                self.assertEqual(len(parents), len(set(parents)))
                if task_id != "cp7-r1":
                    self.assertTrue(reaches(tasks, "cp7-r1", task_id))

    def test_recorded_definitions_are_preserved(self) -> None:
        """Require explicit review before invalidating the original eleven task receipts."""
        tasks = load_tasks()
        recorded = (
            "cp2-h3-1", "cp2-h3-2", "cp2-input-cap", "cp2-p5", "cp2-p6", "cp2-s3", "cp3-k3",
            "cp6-d2r", "fix-oregon-tax-tables", "measure-excel-17-digit", "ops-nightly-parity",
        )
        value = json.dumps({key: tasks[key] for key in recorded}, sort_keys=True, separators=(",", ":"))
        self.assertEqual(sha256(value.encode()).hexdigest(),
                         "8bb863b72193410f96b2d136fdff8373cb1f75f66a14e0470f3297b8cea0928e")

    def test_commands_select_whole_modules_and_required_hosts(self) -> None:
        """No filters, empty selections, host fallback or unreviewed focused runs."""
        for key, task in load_tasks().items():
            with self.subTest(task=key):
                command = task["acceptance"]
                modules = acceptance_modules(command)
                self.assertTrue(modules)
                self.assertEqual(len(modules), len(set(modules)))
                for module in modules:
                    self.assertRegex(module, r"^test_[a-z0-9_]+$")
                flags = [REQUIRE_CALC] if key in CALC_TASKS else []
                if key in MARKET_STAGES:
                    flags.append("ENGINE_MARKET_MUTANTS=1")
                if key in {"cp3-k7", "cp3-k8b"}:
                    flags.append("FM_FOCUSED=1")
                expected = [*flags, "PYTHONPATH=tools:tests", VENV_PYTHON, "-m", "unittest", *modules]
                self.assertEqual(shlex.split(command), expected)
                self.assertIn(task["timeout"], range(1, 3601))

    def test_k7a_does_not_wait_for_k6(self) -> None:
        """K-7a needs only merged code, so no chain of dependencies reaches `cp3-k6`."""
        for key in MARKET_STAGES:
            self.assertFalse(reaches(load_tasks(), key, "cp3-k6"))

    def test_k5g_lands_after_k9_1_and_before_the_rest_of_k9(self) -> None:
        """K-5g follows K9-1, and the whole of K-9 waits for it (K-6 L1 and K-9 L1 option (a))."""
        tasks = load_tasks()
        self.assertTrue(reaches(tasks, "cp3-k5g", "cp3-k9-1"))
        self.assertTrue(reaches(tasks, "cp3-k9", "cp3-k5g"))
        self.assertFalse(reaches(tasks, "cp3-k9-1", "cp3-k5g"))

    def test_calc_tasks_require_calc(self) -> None:
        """Each Calc task's command sets the variable first, so a missing `soffice` fails the run."""
        tasks = load_tasks()
        wrong = [task_id for task_id in CALC_TASKS if not tasks[task_id]["acceptance"].startswith(f"{REQUIRE_CALC} ")]
        self.assertEqual(wrong, [])

    def test_every_task_runs_the_absolute_venv(self) -> None:
        """Every task's command runs the main checkout's `.venv` Python by its absolute path."""
        wrong = [task["id"] for task in load_tasks().values()
                 if f" {VENV_PYTHON} -m unittest " not in task["acceptance"]]
        self.assertEqual(wrong, [])

    def test_each_changed_task_names_its_acceptance_modules(self) -> None:
        """Each added or changed task runs exactly its pinned modules, in order."""
        tasks = load_tasks()
        found = {task_id: acceptance_modules(tasks[task_id]["acceptance"]) for task_id in ACCEPTANCE}
        self.assertEqual(found, ACCEPTANCE)

    def test_each_changed_task_has_its_tier(self) -> None:
        """Each added or changed task keeps its pinned tier."""
        tasks = load_tasks()
        self.assertEqual({task_id: tasks[task_id]["tier"] for task_id in TIERS}, TIERS)

    def test_p6b_is_the_definition_on_its_own_branch(self) -> None:
        """`cp2-p6b` equals the task P-6b's branch adds, so one definition lands."""
        self.assertEqual(load_tasks()["cp2-p6b"], P6B_ON_ITS_BRANCH)

    def test_widened_globs_are_present(self) -> None:
        """Each task in `REQUIRED_FILES` lists every glob held there (P-6b is held whole above).

        A path held there that is not a glob is a file of the tree, so a deleted file cannot stay required.
        """
        tasks = load_tasks()
        for key, stage in STAGES.items():
            self.assertEqual(tasks[key]["files"], tasks[stage.parent]["files"])
        missing = {task_id: sorted(globs - set(tasks[task_id]["files"])) for task_id, globs in REQUIRED_FILES.items()}
        self.assertEqual({task_id: gaps for task_id, gaps in missing.items() if gaps}, {})
        paths = {path for globs in REQUIRED_FILES.values() for path in globs if "*" not in path}
        self.assertIn("tests/test_risk_reconcile_shown_run.py", paths)
        self.assertEqual(sorted(path for path in paths if not (ROOT / path).is_file()), [])

    def test_provisional_timeouts_are_written_and_named(self) -> None:
        """Each provisional timeout is the task's own figure, at most devloop's 3,600 s; print each source."""
        tasks = load_tasks()
        # Moving a task to a measured clock must preserve the entire timed population.
        expected = {*STAGES, "cp3-k6", "cp3-k7", "cp3-k8a", "cp3-k8b",
                    "cp3-market-matrix", "cp3-k9-1", "cp3-k5g"}
        self.assertEqual(MEASURED_MS.keys() | PROVISIONAL_TIMEOUTS.keys(), expected)
        self.assertFalse(MEASURED_MS.keys() & PROVISIONAL_TIMEOUTS.keys())
        self.assertLessEqual({*STAGES, "cp3-market-matrix"}, MEASURED_MS.keys())
        for key, elapsed in MEASURED_MS.items():
            required = (3 * elapsed + 1999) // 2000
            self.assertIn(required, range(1, 3601))
            self.assertEqual(tasks[key]["timeout"], required, key)
        found = {task_id: tasks[task_id].get("timeout") for task_id in PROVISIONAL_TIMEOUTS}
        self.assertEqual(found, {task_id: seconds for task_id, (seconds, _) in PROVISIONAL_TIMEOUTS.items()})
        self.assertTrue(all(seconds <= 3600 for seconds, _ in PROVISIONAL_TIMEOUTS.values()))
        over = [task_id for task_id, (seconds, source) in PROVISIONAL_TIMEOUTS.items()
                if "above devloop's 3,600 s maximum" in source]
        self.assertEqual(over, list(OVER_MAXIMUM))
        self.assertTrue(all(PROVISIONAL_TIMEOUTS[task_id][0] == 3600 for task_id in OVER_MAXIMUM))
        for task_id, (seconds, source) in PROVISIONAL_TIMEOUTS.items():
            print(f"provisional timeout {task_id}: {seconds} s ({source})")


if __name__ == "__main__":
    unittest.main()

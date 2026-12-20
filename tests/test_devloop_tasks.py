"""Hold the devloop task file's acceptance commands to test modules that exist.

A task's acceptance command names `unittest` modules. A module that is not in
`tests/` yet is allowed only when it is listed below as the planned deliverable
of a later unit, under the tasks that will build it.
"""

from __future__ import annotations

import json
import shlex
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
    "test_sheet_layers": frozenset({"cp6-u3"}),
}


# The Python the acceptance commands run: the main checkout's `.venv`, by absolute path,
# because the worktrees have no `.venv` of their own (design-k7 L5).
VENV_PYTHON = "/Users/jon/Documents/projects/financial-model/.venv/bin/python"
REQUIRE_CALC = "ENGINE_PARITY_REQUIRE_CALC=1"

# Engine tasks whose acceptance runs Calc: with the variable set, a missing `soffice`
# fails the run instead of skipping it (lead rulings 2026-12-19, K-6..K-9 refresh).
CALC_TASKS = ("cp3-k6", "cp3-k7a", "cp3-k7", "cp3-k8a", "cp3-k8b", "cp3-k9-1")

# Timeouts not yet measured: each is the design's estimate times 1.5, or devloop's
# maximum of 3,600 s where there is no estimate or the estimate is above it. Each unit
# replaces its figure with its measured acceptance time times 1.5 and drops it here.
PROVISIONAL_TIMEOUTS: dict[str, tuple[int, str]] = {
    "cp3-k6": (3510, "design-k6 end-state 8, end-state 1: 13 plans at design-k6's assumed 130 to 180 s per "
                     "candidate case (stated for end-state 3), 2,340 s upper, x 1.5"),
    "cp3-k7a": (1440, "design-k7 L3: focused tests and 3 short batches, 8 to 16 minutes, 960 s upper, x 1.5"),
    "cp3-k7": (3600, "design-k7 L5: n = 5 matrix 0.7 to 1.8 hours on four slots, above devloop's 3,600 s maximum"),
    "cp3-k8a": (1110, "design-k8 6.1: PR run about 740 s, x 1.5"),
    "cp3-k8b": (3600, "design-k6 end-state 8: test_engine_product_state (K-6 end-state 3) about 40 cases x 130 "
                      "to 180 s, 87 to 120 minutes, above devloop's 3,600 s maximum"),
    "cp3-k9-1": (3600, "design-k9 gives no estimate for K9-1: devloop's maximum"),
    "cp3-k5g": (3600, "design-k5 section 7 gives no estimate: devloop's maximum"),
}

# Tasks whose design estimate is above devloop's maximum: the timeout is the maximum, and the
# unit that measures it must shard the run or narrow the acceptance command (open item).
OVER_MAXIMUM = ("cp3-k7", "cp3-k8b")

# The task graph the lead ruled on 2026-12-19 (K-6..K-9 refresh): task, the tasks it
# must depend on directly.
RULED_EDGES: dict[str, frozenset[str]] = {
    "cp3-k7a": frozenset({"cp3-k4"}),
    "cp3-k7": frozenset({"cp3-k7a", "cp3-k5", "cp3-k6", "cp2-log1p-stage"}),
    "cp3-k8a": frozenset({"cp3-k5", "cp2-p6", "cp2-p6b", "cp2-p6c"}),
    "cp3-k8b": frozenset({"cp3-k8a", "cp3-k6"}),
    "cp3-k9-1": frozenset({"cp3-k7", "cp3-k8b"}),
    "cp3-k5g": frozenset({"cp3-k5", "cp3-k9-1"}),
    "cp3-k9": frozenset({"cp3-k7", "cp3-k8b", "cp3-k5g"}),
    "cp2-log1p-stage": frozenset({"cp2-p5", "fix-oregon-tax-tables"}),
    "cp2-p6b": frozenset({"cp2-p6"}),
    "cp2-p6c": frozenset({"cp2-p6b"}),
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
    "cp2-p6b": ["test_risk_conversion_grid"],
    "cp2-p6c": ["test_risk_conversion_grid"],
    "cp2-log1p-stage": ["test_risk_ls_record", "test_risk_shared_forms"],
    "cp3-k6": ["test_engine_base_plan_parity"],
    "cp3-k7a": ["test_engine_sum_sites", "test_engine_market_refusals", "test_engine_market_parity"],
    "cp3-k7": ["test_engine_market_parity"],
    "cp3-k8a": ["test_engine_conversion_parity"],
    "cp3-k8b": ["test_engine_conversion_workbook", "test_engine_product_state"],
    "cp3-k9-1": ["test_engine_cutover"],
    "cp3-k5g": ["test_risk_reconcile_shown_run", "test_risk_funding_direct"],
    "cp3-k9": ["test_workbook_budget", "test_engine_cutover"],
}

# The tier of each task the rulings added or changed.
TIERS: dict[str, int] = {
    "cp2-p6b": 2, "cp2-p6c": 2, "cp2-log1p-stage": 1, "cp3-k6": 1, "cp3-k7a": 1, "cp3-k7": 1,
    "cp3-k8a": 1, "cp3-k8b": 1, "cp3-k9-1": 1, "cp3-k5g": 1, "cp3-k9": 1,
}

# Globs each engine unit's design says it edits beyond the old `tools/vba/**`, `tests/**`,
# `workbook/**` (design-k6 risk 10 and its file table, design-k7 L5 with lead ruling 7's candidate
# market route and K-7c's job, design-k8 rev 5 5.3 and section 9, design-k9 section 6).
ENGINE_BASE = frozenset({"tools/vba/**", "tests/**", "workbook/**"})
REQUIRED_FILES: dict[str, frozenset[str]] = {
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

    def test_the_parser_reads_the_modules(self) -> None:
        """Read the modules after `-m unittest` and skip options such as `-v`."""
        command = "PYTHONPATH=tools:tests python -m unittest test_a -v test_b"
        self.assertEqual(acceptance_modules(command), ["test_a", "test_b"])

    def test_a_tools_module_is_not_a_test_module(self) -> None:
        """Count only `tests/` modules, so a tools module such as `engine_fields` cannot pass."""
        self.assertTrue((ROOT / "tools" / "engine_fields.py").is_file())
        self.assertFalse(module_exists("engine_fields"))
        self.assertTrue(module_exists("test_devloop_tasks"))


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

    def test_k7a_does_not_wait_for_k6(self) -> None:
        """K-7a needs only merged code, so no chain of dependencies reaches `cp3-k6`."""
        self.assertFalse(reaches(load_tasks(), "cp3-k7a", "cp3-k6"))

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
        """Each task in `REQUIRED_FILES` lists every glob held there (P-6b is held whole above)."""
        tasks = load_tasks()
        missing = {task_id: sorted(globs - set(tasks[task_id]["files"])) for task_id, globs in REQUIRED_FILES.items()}
        self.assertEqual({task_id: gaps for task_id, gaps in missing.items() if gaps}, {})

    def test_provisional_timeouts_are_written_and_named(self) -> None:
        """Each provisional timeout is the task's own figure, at most devloop's 3,600 s; print each source."""
        tasks = load_tasks()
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

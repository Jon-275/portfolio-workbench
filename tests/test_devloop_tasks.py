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
    "test_risk_log1p_record": frozenset({"cp2-log1p-stage"}),
    "test_risk_conversion_setup": frozenset({"cp2-p6b"}),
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
    "cp3-k6": (3510, "design-k6 end-state 8: 13 plans at 130 to 180 s each, 2,340 s upper, x 1.5"),
    "cp3-k7a": (1440, "design-k7 L3: focused tests and 3 short batches, 8 to 16 minutes, 960 s upper, x 1.5"),
    "cp3-k7": (3600, "design-k7 L5: n = 5 matrix 0.7 to 1.8 hours on four slots, above the 3,600 s maximum"),
    "cp3-k8a": (1110, "design-k8 6.1: PR run about 740 s, x 1.5"),
    "cp3-k8b": (3600, "design-k8 gives no estimate: devloop's maximum"),
    "cp3-k9-1": (3600, "design-k9 gives no estimate for K9-1: devloop's maximum"),
    "cp3-k5g": (3600, "design-k5 section 7 gives no estimate: devloop's maximum"),
}

# The task graph the lead ruled on 2026-12-19 (K-6..K-9 refresh): task, the tasks it
# must depend on directly.
RULED_EDGES: dict[str, frozenset[str]] = {
    "cp3-k7a": frozenset({"cp3-k4"}),
    "cp3-k7": frozenset({"cp3-k7a", "cp3-k5", "cp3-k6", "cp2-log1p-stage"}),
    "cp3-k8a": frozenset({"cp3-k5", "cp2-p6", "cp2-p6b"}),
    "cp3-k8b": frozenset({"cp3-k8a", "cp3-k6"}),
    "cp3-k9-1": frozenset({"cp3-k7", "cp3-k8b"}),
    "cp3-k5g": frozenset({"cp3-k5", "cp3-k9-1"}),
    "cp3-k9": frozenset({"cp3-k7", "cp3-k8b", "cp3-k5g"}),
    "cp2-log1p-stage": frozenset({"cp2-p5", "fix-oregon-tax-tables"}),
    "cp2-p6b": frozenset({"cp2-p6"}),
}

# Globs each unit's design says it edits beyond the old `tools/vba/**`, `tests/**`,
# `workbook/**` (design-k6 risk 10, design-k7 L5, design-k8 5.3 and section 9).
REQUIRED_FILES: dict[str, frozenset[str]] = {
    "cp3-k6": frozenset({"tools/*.py", "tools/risk_engine/**", "contracts/**", "docs/decisions/**",
                         "docs/development/**", "changes/**", "AGENTS.md", ".github/workflows/**"}),
    "cp3-k7a": frozenset({"tools/vba_modules.py", ".github/workflows/**", "docs/decisions/**", "changes/**"}),
    "cp3-k7": frozenset({"tools/vba_modules.py", ".github/workflows/**", "docs/decisions/**", "changes/**",
                         "AGENTS.md"}),
    "cp3-k8a": frozenset({"tools/vba_modules.py", "tools/vba_lint.py", ".github/workflows/**",
                          "docs/decisions/**", "changes/**", "AGENTS.md"}),
    "cp3-k8b": frozenset({"tools/*.py", "contracts/**", ".github/workflows/**", "docs/decisions/**",
                          "changes/**", "AGENTS.md"}),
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
        wanted = ["cp2-log1p-stage", "cp2-p6b", "cp3-k5g", "cp3-k7", "cp3-k7a", "cp3-k8a", "cp3-k8b", "cp3-k9-1"]
        self.assertEqual([task_id for task_id in wanted if task_id not in tasks], [])
        self.assertNotIn("cp3-k8", tasks)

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

    def test_calc_tasks_require_calc_and_name_the_absolute_venv(self) -> None:
        """Each Calc task's command sets the variable first and runs the main checkout's `.venv` Python."""
        tasks = load_tasks()
        wrong = [task_id for task_id in CALC_TASKS
                 if not tasks[task_id]["acceptance"].startswith(f"{REQUIRE_CALC} ")
                 or f" {VENV_PYTHON} -m unittest " not in tasks[task_id]["acceptance"]]
        self.assertEqual(wrong, [])

    def test_widened_globs_are_present(self) -> None:
        """Each engine task lists every glob its design says it edits, besides the three it had."""
        tasks = load_tasks()
        base = {"tools/vba/**", "tests/**", "workbook/**"}
        missing = {task_id: sorted((globs | base) - set(tasks[task_id]["files"]))
                   for task_id, globs in REQUIRED_FILES.items()}
        self.assertEqual({task_id: gaps for task_id, gaps in missing.items() if gaps}, {})

    def test_provisional_timeouts_are_written_and_named(self) -> None:
        """Each provisional timeout is the task's own figure, at most devloop's 3,600 s; print each source."""
        tasks = load_tasks()
        found = {task_id: tasks[task_id].get("timeout") for task_id in PROVISIONAL_TIMEOUTS}
        self.assertEqual(found, {task_id: seconds for task_id, (seconds, _) in PROVISIONAL_TIMEOUTS.items()})
        self.assertTrue(all(seconds <= 3600 for seconds, _ in PROVISIONAL_TIMEOUTS.values()))
        for task_id, (seconds, source) in PROVISIONAL_TIMEOUTS.items():
            print(f"provisional timeout {task_id}: {seconds} s ({source})")


if __name__ == "__main__":
    unittest.main()

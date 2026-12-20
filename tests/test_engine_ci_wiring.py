"""End-state 8 of unit K-6 (design r3/design-k6.md): every engine test module runs in CI or is listed with a reason.

Each ``tests/test_engine_*.py``, and ``tests/test_retired_sheet_readers.py`` (end-state 7), is named in a job of ``.github/workflows/workbook-checks.yml``
or is on ``NOT_IN_CI`` with its reason. K-6a wires only its Python-only modules into
``structure_and_reports``' engine step; its Calc modules, and the modules whose every part reads
the engine candidate, wait for K-6c's ``engine_base_calc`` job (full route only, not a core
integration job; lead ruling 3 of 2026-12-19). ``CANDIDATE_READERS`` lists the modules that read
the candidate: none may be named in a job that runs on the integration route, where no candidate
is built.
"""

from __future__ import annotations

import re
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
WORKFLOW = ROOT / '.github' / 'workflows' / 'workbook-checks.yml'
UNTIL_K6C = 'until K-6c: needs the candidate artifact'
# The engine modules no job runs yet, each with its reason (all of them K-6's).
NOT_IN_CI: dict[str, str] = {
    'test_engine_base_plan_parity': UNTIL_K6C,
    'test_engine_ledger_parity': 'until K-6b: needs harness mode ledger, then K-6c: runs in engine_base_calc',
    'test_engine_product_state': UNTIL_K6C,
    'test_engine_report_equivalence': UNTIL_K6C,
    'test_engine_shown_verdict': UNTIL_K6C,
    'test_engine_context': f'{UNTIL_K6C} (every part reads the candidate or its generator)',
    'test_retired_sheet_readers': f'{UNTIL_K6C} (every part reads the candidate or its packager)',
}
CANDIDATE_READERS = frozenset({'test_engine_base_plan_parity', 'test_engine_product_state',
                               'test_engine_report_equivalence', 'test_engine_shown_verdict', 'test_engine_context',
                               'test_retired_sheet_readers'})
# The Python-only modules K-6a wires into structure_and_reports' engine step.
K6A_WIRED = ('test_engine_written_view', 'test_engine_ci_wiring', 'test_funding_recorded', 'test_reader_refusal_parity',
             'test_product_version', 'test_ledger_v170_record')
ENGINE_STEP = 'Lint the VBA port rules and test the engine packaging, skeleton and parity harness'


def jobs(text: str) -> dict[str, str]:
    """Return each job of the workflow by name, with its text."""
    body = text.partition('\njobs:\n')[2]
    found: dict[str, str] = {}
    for match in re.finditer(r'^  ([a-z_]+):\n(.*?)(?=^  [a-z_]+:\n|\Z)', body, re.M | re.S):
        found[match[1]] = match[2]
    return found


def named(text: str) -> set[str]:
    """Return the test modules a job's text runs, by ``-p 'name.py'`` or ``-m unittest name``."""
    found: set[str] = set()
    # Accept the workflow's Python invocations, including environment assignments
    # and backslash continuations. Comments and echoed commands are not executable.
    for line in text.replace('\\\n', ' ').splitlines():
        invoked = re.match(r'^\s*(?:run:\s*)?(?:\w+=\S+\s+)*python -m unittest\s+([^#]+)', line)
        if invoked:
            args = invoked[1]
            found.update(re.findall(r"-p '(test_[a-z0-9_]+)\.py'", args))
            found.update(word for word in args.split() if re.fullmatch(r'test_[a-z0-9_]+', word))
    return found


def integration_jobs(text: str) -> set[str]:
    """Return the jobs whose ``if:`` lets them run on the integration route (or that have no ``if:``)."""
    found = set()
    for name, body in jobs(text).items():
        condition = re.search(r'^    if: (.*)$', body, re.M)
        if condition is None or 'integration' in condition[1]:
            found.add(name)
    return found


def step(text: str, name: str) -> str:
    """Return the text of the step called ``name``."""
    start = text.index(f'- name: {name}')
    end = text.find('\n      - name: ', start + 1)
    return text[start:end if end != -1 else len(text)]


class EngineCiWiringTests(unittest.TestCase):
    """Every engine test module is wired or listed; candidate readers stay off the integration route."""

    def test_every_engine_module_is_wired_or_listed(self) -> None:
        """Each ``tests/test_engine_*.py`` is run by a job or is on the not-in-CI list, never both."""
        text = WORKFLOW.read_text(encoding='utf-8')
        wired = set().union(*(named(body) for body in jobs(text).values()))
        modules = {path.stem for path in (ROOT / 'tests').glob('test_engine_*.py')} | {'test_retired_sheet_readers'}
        listed = set(NOT_IN_CI)
        self.assertEqual(sorted(modules - wired - listed), [], 'engine modules neither wired nor listed')
        self.assertEqual(sorted(listed & wired), [], 'listed modules that a job runs')
        self.assertLessEqual(listed, modules)
        for name, reason in NOT_IN_CI.items():
            self.assertTrue(reason.strip(), name)
        print(f'\nengine modules: {len(modules)}; wired {len(modules & wired)}; not in CI {len(listed)}: '
              f'{dict(sorted(NOT_IN_CI.items()))}')

    def test_k6a_modules_run_in_the_engine_step(self) -> None:
        """K-6a's Python-only modules run in structure_and_reports' engine step."""
        text = WORKFLOW.read_text(encoding='utf-8')
        body = jobs(text)['structure_and_reports']
        self.assertLessEqual(set(K6A_WIRED), named(step(body, ENGINE_STEP)))

    def test_no_candidate_reader_runs_on_the_integration_route(self) -> None:
        """A module that reads the candidate is named in no job that runs on the integration route."""
        text = WORKFLOW.read_text(encoding='utf-8')
        found = {name: sorted(named(body) & CANDIDATE_READERS) for name, body in jobs(text).items()
                 if name in integration_jobs(text)}
        self.assertEqual({name: modules for name, modules in found.items() if modules}, {})

    def test_comments_are_not_test_commands(self) -> None:
        """Neither a comment nor a shell message can satisfy a required test."""
        body = jobs(WORKFLOW.read_text(encoding='utf-8'))['structure_and_reports']
        command = "python -m unittest discover -s tests -p 'test_engine_written_view.py'"
        self.assertEqual(body.count(command), 1)
        for prefix in ('# ', 'echo ', 'true # '):
            self.assertNotIn('test_engine_written_view', named(body.replace(command, prefix + command)))

    def test_a_planted_candidate_reader_is_red(self) -> None:
        """Wiring a candidate reader into structure_and_reports is caught."""
        text = WORKFLOW.read_text(encoding='utf-8')
        command = "python -m unittest discover -s tests -p 'test_engine_written_view.py'"
        planted = text.replace(command, command.replace('written_view', 'context'), 1)
        self.assertNotEqual(planted, text)
        body = jobs(planted)['structure_and_reports']
        self.assertIn('structure_and_reports', integration_jobs(planted))
        self.assertIn('test_engine_context', named(body) & CANDIDATE_READERS)


if __name__ == '__main__':
    unittest.main()

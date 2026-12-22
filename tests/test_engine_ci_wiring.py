"""End-state 8 of unit K-6 (design r3/design-k6.md): every engine test module runs in CI or is listed with a reason.

Each ``tests/test_engine_*.py``, and ``tests/test_retired_sheet_readers.py`` (end-state 7), is named in a job of ``.github/workflows/workbook-checks.yml``
or listed with a reason. The context and retired-reader modules each split into a Python
class and an artifact class. Only the latter needs engine_base_calc.
"""

from __future__ import annotations

from collections import Counter
from importlib import import_module
import re
import unittest
from pathlib import Path
from types import ModuleType

ROOT = Path(__file__).resolve().parents[1]
WORKFLOW = ROOT / '.github' / 'workflows' / 'workbook-checks.yml'
# New modules must be wired or named here with the task that wires them.
NOT_IN_CI: dict[str, str] = {
    'test_engine_cutover': 'reads the default engine build; K9-3 moves the fresh workbook jobs to that build and '
                           'adds this module to the cutover part (run locally as the cp3-k9-1 acceptance)',
}
CANDIDATE_READERS = frozenset({'test_engine_base_plan_parity', 'test_engine_product_state', 'test_product_reader_groups',
                               'test_engine_report_equivalence', 'test_engine_shown_verdict', 'test_engine_context',
                               'test_engine_market_status', 'test_engine_denominators', 'test_engine_calendar',
                               'test_retired_sheet_readers', 'test_cutover_market_preview'})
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
            found.update(word.split('.')[0] for word in args.split()
                         if re.fullmatch(r'test_[a-z0-9_]+(?:[.]\w+)*', word))
    return found


def artifact_readers(body: str) -> set[str]:
    """Only the exact generator and static rules selectors can run without the artifact."""
    allowed = {"python -m unittest discover -s tests -p 'test_cutover_market_preview.py' -k PreviewControls",
               "python -m unittest discover -s tests -p 'test_engine_context.py' -k ContextGeneratorTest",
               "python -m unittest discover -s tests -p 'test_retired_sheet_readers.py' -k CandidateRulesTest"}
    remaining = '\n'.join(line for line in body.splitlines() if line.strip() not in allowed)
    return named(remaining) & CANDIDATE_READERS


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

    def test_receipt_controls_run_without_requiring_private_host_evidence(self) -> None:
        """Exercise falsifiers on CI. Reprice the retained captures locally under Devloop."""
        workflow = WORKFLOW.read_text(encoding='utf-8')
        structure = jobs(workflow)['structure_and_reports']
        body = step(structure, ENGINE_STEP)
        for module, selector in [('test_market_matrix_receipts', 'Controls'),
                                 ('test_product_state_receipts', 'ReceiptControls')]:
            commands = [line.strip() for line in body.splitlines() if module in line]
            self.assertEqual(commands, [f"python -m unittest discover -s tests -p '{module}.py' -k {selector}"])

        self.assert_preview_inventory(workflow, body)
        commands = [line.strip() for line in structure.splitlines() if 'test_devloop_' in line]
        counts = {'test_devloop_tasks': 25, 'test_devloop_partition': 20, 'test_devloop_product_union': 14}
        self.assertEqual(commands, [f"python -m unittest discover -s tests -p '{name}.py'" for name in counts])
        for module, total in counts.items():
            loader = unittest.TestLoader()
            suite = loader.loadTestsFromName(module)
            self.assertEqual(loader.errors, [])
            self.assertEqual(suite.countTestCases(), total)

    def assert_preview_inventory(self, workflow: str, offline: str) -> None:
        """Check the three hosted selectors against the reviewed replay IDs without running any case."""
        from ci_results_local import STRUCTURE, reviewed_cases
        import test_market_b3_pilot as pilot
        import test_cutover_market_preview as preview

        routes = (
            (pilot, '', STRUCTURE, {'EvidenceControls': 12, 'PilotControls': 10}),
            (preview, 'PreviewControls', STRUCTURE, {'PreviewControls': 5}),
            (preview, 'CandidateInCalc', 'cutover', {'CandidateInCalc': 1}),
        )
        commands = []
        owned: list[str] = []
        for module, selector, owner, counts in routes:
            command = f"python -m unittest discover -s tests -p '{module.__name__}.py'"
            if selector:
                command += f' -k {selector}'
            commands.append(command)
            expected = reviewed_cases(owner, command)
            self.assertEqual(Counter(name.split('.')[1] for name in expected), counts)
            self.assertEqual(self.preview_cases(module, selector), expected)
            if module is preview:
                owned.extend(expected)
        # Neither filter may leave behind an unowned class or run the same case twice.
        self.assertEqual(self.preview_cases(preview, ''), sorted(owned))
        for section, required in ((offline, commands[:2]), (workflow, commands)):
            actual = [line.strip() for line in section.splitlines()
                      if pilot.__name__ in line or preview.__name__ in line]
            self.assertEqual(actual, required)

    def preview_cases(self, module: ModuleType, selector: str) -> list[str]:
        """Apply unittest's -k substring matching and reject optional methods or loader redirection."""
        self.assertFalse(hasattr(module, 'load_tests'), module.__name__)
        loader = unittest.TestLoader()
        if selector:
            loader.testNamePatterns = [f'*{selector}*']
        suite = loader.loadTestsFromModule(module)
        self.assertEqual(loader.errors, [])
        cases = []
        for group in suite:
            for case in group:
                method = getattr(case, case.id().rsplit('.', 1)[1])
                for item in (type(case), method):
                    self.assertFalse(getattr(item, '__unittest_skip__', False), case.id())
                    self.assertFalse(getattr(item, '__unittest_expecting_failure__', False), case.id())
                cases.append(case.id())
        return cases

    def test_the_product_matrix_has_one_owner_for_every_candidate_check(self) -> None:
        """Check exact grouping, in particular the long-running recovery and refusal witnesses."""
        body = jobs(WORKFLOW.read_text(encoding='utf-8'))['engine_base_calc']
        self.assertIn('fail-fast: false', body)
        groups = ('package', 'base', 'ledgers', 'conversion', 'market', 'market-kernel', 'market-paths',
                  'recovery', 'reports',
                  'reader-0', 'reader-1', 'reader-2', 'reader-3', 'grid-0', 'grid-1', 'grid-2', 'grid-3', 'cutover')
        self.assertIn('part: [' + ', '.join(groups) + ']', body)
        self.assertIn('case "$PART" in', body)
        self.assertIn('PART: ${{ matrix.part }}', body)
        owners = {'package': {'test_engine_chart_cache', 'test_engine_context', 'test_retired_sheet_readers', 'test_engine_shown_verdict'},
                  'base': {'test_engine_base_plan_parity', 'test_base_transaction'},
                  'ledgers': {'test_engine_ledger_parity'},
                  'conversion': {'test_engine_conversion_parity', 'test_conversion_isolation', 'test_conversion_transaction'},
                  'grid-*': {'test_conversion_matrix'},
                  'cutover': {'test_cutover_market_preview'},
                  'market': {'test_engine_market_status', 'test_engine_view_layout', 'test_view_transaction', 'test_market_view',
                             'test_live_market', 'test_live_view'},
                  'market-kernel': {'test_engine_market_parity', 'test_engine_market_mac'},
                  'market-paths': {'test_market_path_run', 'test_market_rows'},
                  'recovery': {'test_engine_calendar', 'test_engine_denominators', 'test_engine_product_state', 'test_california_schedule_capacity',
                               'test_california_forecast_year'},
                  'reports': {'test_engine_report_equivalence'},
                  'reader-*': {'test_product_reader_groups'}}
        for group, expected in owners.items():
            section = body.split(f'              {group})\n', 1)[1].split(';;', 1)[0]
            self.assertEqual(named(section), expected)
            if group == 'cutover':
                self.assertEqual(section.strip(), "python -m unittest discover -s tests -p "
                                 "'test_cutover_market_preview.py' -k CandidateInCalc")
            if group == 'grid-*':
                self.assertEqual(section.count("-k 'test_chained_matrix'"), 1)
                self.assertIn('if [ "$ENGINE_GRID_GROUP" = 0 ]; then', section)
                self.assertEqual(section.count("-k 'test_positive_active_request'"), 1)
        self.assertIn('ENGINE_READER_GROUP="${PART#reader-}"', body)
        self.assertIn('ENGINE_GRID_GROUP="${PART#grid-}"', body)
        self.assertIn('*) exit 2', body)

    def assert_market_coverage(self, text: str) -> None:
        """Check executed classes against every actual method without starting any Calc profiles."""
        from test_engine_market_mac import RouteInLibreOffice
        from test_engine_market_parity import MarketInLibreOffice

        ownership = {'test_engine_market_parity': ('market-kernel', 7, 18),
                     'test_engine_market_mac': ('market-kernel', 4, 1),
                     'test_market_path_run': ('market-paths', 3, 16),
                     'test_market_rows': ('market-paths', 3, 1),
                     'test_market_transaction': ('', 6, 0)}
        jobs_by_name = jobs(text)
        offline = step(jobs_by_name['structure_and_reports'], ENGINE_STEP)
        host = jobs_by_name['engine_base_calc']
        required = step(host, "Check the candidate's context, census and retired-sheet readers")
        self.assertIn("if: ${{ needs.scope.outputs.route == 'full' }}", host)
        self.assertIn("run: bash .github/scripts/install-calc.sh", host)
        for flag in ('ENGINE_PARITY_REQUIRE_CALC', 'ENGINE_MARKET_MUTANTS'):
            self.assertEqual([line for line in required.splitlines() if flag in line], [f"          {flag}: '1'"])
        self.assertNotIn('continue-on-error', host)
        self.assertGreaterEqual(int(re.search(r'timeout-minutes: (\d+)', host)[1]), 150)
        target = {'offline': offline}
        for name in ('market-kernel', 'market-paths'):
            marker = f'              {name})\n'
            self.assertEqual(required.count(marker), 1)
            target[name] = required.split(marker)[1].split(';;', 1)[0]
            # A selector in a disabled conditional or following an early exit is not a test.
            lines = target[name].replace('\\\n', ' ').splitlines()
            self.assertTrue(all(not line.strip() or line.strip().startswith(('#', 'PYTHONPATH=tools:tests python '))
                                for line in lines))
        # Require explicit, unfiltered class selectors. No extra discovery or fallback elsewhere.
        def commands(body: str) -> list[str]:
            """Keep only executable invocations referring to any of these five modules."""
            return [line.strip() for line in body.replace('\\\n', ' ').splitlines() if named(line) & ownership.keys()]

        invocation = 'PYTHONPATH=tools:tests python -m unittest '
        actual = []
        for owner, body in target.items():
            for command in commands(body):
                self.assertTrue(command.startswith(invocation), command)
                for selector in command.removeprefix(invocation).split():
                    module, sep, cls = selector.partition('.')
                    self.assertIn(module, ownership)
                    self.assertEqual(sep, '.')
                    actual.append((owner, module, cls))
        self.assertCountEqual(commands(text), [cmd for body in target.values() for cmd in commands(body)])
        expected = []
        for name, (owner, offline_count, host_count) in ownership.items():
            module = import_module(name)
            counts = Counter()
            for cls in vars(module).values():
                if not (isinstance(cls, type) and issubclass(cls, unittest.TestCase) and cls.__module__ == name):
                    continue
                methods = unittest.TestLoader().getTestCaseNames(cls)
                if not methods:
                    continue
                live = issubclass(cls, (MarketInLibreOffice, RouteInLibreOffice))
                counts[live] += len(methods)
                expected.append((owner if live else 'offline', name, cls.__name__))
                for item in [cls, *(getattr(cls, method) for method in methods)]:
                    self.assertFalse(getattr(item, '__unittest_skip__', False), item)
                    self.assertFalse(getattr(item, '__unittest_expecting_failure__', False), item)
            self.assertEqual((counts[False], counts[True]), (offline_count, host_count), name)
        self.assertCountEqual(actual, expected)

    def test_market_methods_run_once_on_the_correct_route(self) -> None:
        """Every generator, ranked batch, record, physical row and direct transaction test has one owner."""
        self.assert_market_coverage(WORKFLOW.read_text())

    def test_incomplete_or_optional_market_selectors_are_rejected(self) -> None:
        """Reject a dropped draw group, duplicate work, swapped ownership or disabled host enforcement."""
        text = WORKFLOW.read_text()
        host = jobs(text)['engine_base_calc']
        for before, after in [('test_engine_market_parity.MarketRuns', ''),
                              ('market-kernel)\n', 'market-kernel)\n                exit 0\n'),
                              ('test_market_path_run.RecordInCalc', 'test_market_path_run.PathInCalc'),
                              ('test_market_rows.MarketRowsInCalc', 'test_market_rows.MarketRowsContract'),
                              ("ENGINE_MARKET_MUTANTS: '1'", "ENGINE_MARKET_MUTANTS: '0'"),
                              ("ENGINE_PARITY_REQUIRE_CALC: '1'", "ENGINE_PARITY_REQUIRE_CALC: '0'")]:
            self.assertEqual(host.count(before), 1)
            with self.subTest(before=before), self.assertRaises(AssertionError):
                self.assert_market_coverage(text.replace(host, host.replace(before, after)))

    def test_the_three_kernel_checks_share_one_required_calc_run(self) -> None:
        workflow = jobs(WORKFLOW.read_text(encoding='utf-8'))
        owners = [key for key, job in workflow.items() if 'test_engine_kernel_parity' in named(job)]
        self.assertEqual(owners, ['published_workbook_calc'])
        body = workflow[owners[0]]
        self.assertEqual(body.count("-p 'test_engine_kernel_parity.py'"), 1)
        self.assertIn("ENGINE_PARITY_REQUIRE_CALC: '1'", body.split('Run the parity harness')[-1])
        # Preserve 90 minutes for the original job and the nightly 30-minute kernel allowance.
        self.assertGreaterEqual(int(re.search(r'timeout-minutes: (\d+)', body)[1]), 120)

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

    def test_ledger_gate_includes_live_checks(self) -> None:
        """A missing cohort, a placeholder or an omitted recovery suite cannot satisfy the gate."""
        import unittest
        import test_engine_ledger_parity as gate
        import test_written_rows as rows

        methods = set(unittest.defaultTestLoader.getTestCaseNames(gate.LedgerParity))
        required = set(unittest.defaultTestLoader.getTestCaseNames(rows.WrittenInCalc))
        self.assertTrue(required)
        self.assertLessEqual(required | {'test_all_base_ledgers', 'test_injected_report_reasons',
                                         'test_one_cent_spending_steps', 'test_closed_window_table'}, methods)
        for method in methods:
            self.assertFalse(getattr(getattr(gate.LedgerParity, method), '__unittest_expecting_failure__', False))

    def test_all_base_publications_are_required_on_the_full_route(self) -> None:
        """A placeholder or skipped base-plan verification cannot qualify the full route."""
        from test_engine_base_plan_parity import BasePlanParity
        methods = unittest.defaultTestLoader.getTestCaseNames(BasePlanParity)
        self.assertLessEqual({'test_base_plan_end_state', 'test_three_expenses_and_horizon_edits'}, set(methods))
        for target in [BasePlanParity, *(getattr(BasePlanParity, name) for name in methods)]:
            self.assertFalse(getattr(target, '__unittest_expecting_failure__', False))
            self.assertFalse(getattr(target, '__unittest_skip__', False))
        body = jobs(WORKFLOW.read_text())['engine_base_calc']
        self.assertNotIn("-p 'test_written_rows.py' -k WrittenInCalc", body)
        self.assertIn("ENGINE_PARITY_REQUIRE_CALC: '1'", body)
        self.assertLess(body.index('export ENGINE_CANDIDATE'), body.index('test_engine_base_plan_parity.py'))

    def test_conversion_controls_and_host_comparisons_run_once(self) -> None:
        """Separate static controls from the mandatory Calc tests. Refuse a second or unfiltered run."""
        import test_engine_conversion_parity as suite

        workflow = WORKFLOW.read_text(encoding='utf-8')
        checked = jobs(workflow)
        prefix = 'python -m unittest discover -s tests -p '
        targets = {'test_engine_conversion_parity', 'test_engine_conversion_workbook', 'test_conversion_isolation'}
        commands = [(job, line.strip()) for job, block in checked.items() for line in block.splitlines()
                    if named(line) & targets]
        self.assertCountEqual(commands, [
            ('structure_and_reports', prefix + "'test_engine_conversion_parity.py' -k Offline"),
            ('structure_and_reports', prefix + "'test_conversion_isolation.py' -k Offline"),
            ('structure_and_reports', prefix + "'test_engine_conversion_workbook.py'"),
            ('engine_base_calc', prefix + "'test_engine_conversion_parity.py' -k ConversionInCalc"),
            ('engine_base_calc', prefix + "'test_conversion_isolation.py' -k InCalc"),
        ])
        self.assertNotIn('engine_base_calc', integration_jobs(workflow))
        required = step(checked['engine_base_calc'], "Check the candidate's context, census and retired-sheet readers")
        self.assertIn("ENGINE_PARITY_REQUIRE_CALC: '1'", required)
        self.assertIn("'test_engine_conversion_parity.py' -k ConversionInCalc", required)
        self.assertIn("'test_conversion_isolation.py' -k InCalc", required)
        import test_conversion_isolation as isolation

        self.assertEqual(unittest.defaultTestLoader.getTestCaseNames(isolation.InCalc),
                         ['test_conversion_signed_tie_and_fresh_requests'])
        self.assertEqual(len(unittest.defaultTestLoader.getTestCaseNames(isolation.Offline)), 4)
        for target in (isolation.InCalc, isolation.InCalc.test_conversion_signed_tie_and_fresh_requests):
            self.assertFalse(getattr(target, '__unittest_skip__', False))
            self.assertFalse(getattr(target, '__unittest_expecting_failure__', False))
        cases = {name for name, value in vars(suite).items() if isinstance(value, type)
                 and issubclass(value, unittest.TestCase)}
        self.assertEqual(cases, {'Offline', 'ConversionInCalc'})
        methods = unittest.defaultTestLoader.getTestCaseNames(suite.ConversionInCalc)
        self.assertLessEqual({'test_comparisons', 'test_decimal_probes', 'test_reviews_and_recovery'}, set(methods))
        for target in [suite.ConversionInCalc, *(getattr(suite.ConversionInCalc, name) for name in methods)]:
            self.assertFalse(getattr(target, '__unittest_skip__', False))
            self.assertFalse(getattr(target, '__unittest_expecting_failure__', False))

    def test_context_and_retirement_selectors(self) -> None:
        """Run the report and candidate classes and keep candidate consumers on the full route."""
        text = WORKFLOW.read_text(encoding='utf-8')
        for job, module, selector in (
            ('structure_and_reports', 'test_base_transaction', 'BaseTransaction'),
            ('structure_and_reports', 'test_base_transaction', 'CoupledCalculation'),
            ('engine_base_calc', 'test_base_transaction', 'LiveTransaction'),
            ('structure_and_reports', 'test_base_population', 'Population'),
            ('engine_base_calc', 'test_engine_base_plan_parity', 'BasePlanParity'),
            ('structure_and_reports', 'test_written_rows', 'ReportContract'),
            ('engine_base_calc', 'test_engine_ledger_parity', 'LedgerParity'),
            ('structure_and_reports', 'test_engine_context', 'ContextGeneratorTest'),
            ('structure_and_reports', 'test_retired_sheet_readers', 'CandidateRulesTest'),
            ('engine_base_calc', 'test_engine_context', 'CandidateContextTest'),
            ('engine_base_calc', 'test_retired_sheet_readers', 'CandidateWorkbookTest'),
        ):
            command = f"python -m unittest discover -s tests -p '{module}.py' -k {selector}"
            self.assertEqual([line.strip() for line in jobs(text)[job].splitlines()].count(command), 1)
        from test_base_transaction import CoupledCalculation
        self.assertEqual(unittest.TestLoader().getTestCaseNames(CoupledCalculation),
                         ['test_restore_coupled_mode_before_refresh'])
        self.assertIn('test_calc_binary', named(jobs(text)['published_workbook_calc']))
        self.assertNotIn('engine_base_calc', integration_jobs(text))

    def test_no_candidate_reader_runs_on_the_integration_route(self) -> None:
        """A module that reads the candidate is named in no job that runs on the integration route."""
        text = WORKFLOW.read_text(encoding='utf-8')
        found = {name: sorted(artifact_readers(body)) for name, body in jobs(text).items()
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
        self.assertIn('test_engine_context', artifact_readers(body))
        dotted = 'python -m unittest test_engine_context.CandidateContextTest'
        self.assertEqual(artifact_readers(dotted), {'test_engine_context'})
        for selector in ('CandidateContextTest', 'ContextGeneratorTest -k CandidateContextTest'):
            self.assertIn('test_engine_context', artifact_readers(body.replace('ContextGeneratorTest', selector)))


if __name__ == '__main__':
    unittest.main()

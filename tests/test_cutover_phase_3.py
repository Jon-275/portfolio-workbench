"""Phase 3 of the cutover (unit K9-3): the release jobs stop reading the formula model.

Invariants held here, all without LibreOffice and without building a workbook:

- H. The tracked check holds the tracked workbook's approved hash, its privacy and its sheet
  protection, and loads no module that K9-4 or K9-5 deletes.
- I. No workflow command names the tracked workbook or builds a formula variant except the
  tracked check and the commands ``cutover.dispositions.OPEN`` names with a reason.
- J. The workflow's job names are unchanged.
- K. Every command this unit took out of the workflow is in ``cutover.dispositions`` with tests
  that exist or with the commands that replace it, and the rows are counted.
- L. The audit record: 23 households and 190 checks, mapped in full on the recorded v1.7.0
  ledgers, and its chain of records names tests that exist.
- M. The PDF's run tie accepts an engine build, which ships with market risk not run.
- N. The cutover test modules run in the workflow.

This module must not import ``test_audit_cases``: its Calc class starts LibreOffice.
"""
from __future__ import annotations

import ast
from contextlib import redirect_stderr, redirect_stdout
from hashlib import sha256
from io import BytesIO, StringIO
import os
from pathlib import Path
import re
import subprocess
import sys
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl import Workbook

import check_workbook_commit
from cutover import dispositions
from cutover.audit_chain import audit_chain
from cutover.audit_map import audit_inventory
from cutover.check_audit_chain import AuditChain  # noqa: F401  the chain's controls run here
from cutover.check_audit_map import AuditMap  # noqa: F401  the map's controls run here
import example_pdf_acceptance
from release_workbook import WORKBOOK

ROOT = Path(__file__).resolve().parents[1]
WORKFLOW = ROOT / '.github' / 'workflows' / 'workbook-checks.yml'
# Modules K9-4 and K9-5 delete. The tracked check must run without any of them.
DELETED = frozenset({'native_risk', 'native_random', 'native_capture', 'native_capture_layout', 'native_funding_paths',
                     'native_results', 'native_bootstrap', 'native_balance_checks', 'native_layout', 'native_package',
                     'prepare_native_cache', 'funding_search', 'targeting', 'risk_workbook', 'run_risk'})
JOBS = ('scope', 'structure_and_reports', 'risk_tests', 'fresh_workbooks', 'published_workbook_calc',
        'engine_facts_calc', 'engine_funding', 'engine_base_calc', 'input_validation', 'inputs_and_healthcare',
        'release_workbook', 'workbook')
# The workflow's commands before this unit: how many, and the SHA-256 of their sorted lines.
BEFORE = (229, 'd97ca0e0f9aacf7533fcbe0596a958ed42035347f886db4ab17b49fe4efbc923')
AFTER = 217
ROWS = {'retired': 18, 'retired_tests': 2, 'retargeted': 8, 'replacements': 9, 'added': 5, 'open': 2}
# Words that no workflow command may carry after this unit.
GONE = ('R1_RECALCULATE', 'AUDIT_REQUIRE_CALC', 'native_closing_acceptance', 'native_flexible_policy_acceptance',
        'texas_annual_preview_acceptance', 'state_filing_preview_acceptance', 'xlsx_acceptance.py',
        'verify_released_project', '--codes 1,1001,2205', '$RELEASE_RUN"')
# A command that names the tracked workbook or builds a formula variant, by its own text.
FORMULA_MODEL = re.compile(r'\$RELEASE_WORKBOOK|(?<![\w/-])workbook/retirement-model\.xlsm|--test-|--[\w-]+-candidate\b')
INVOKES = re.compile(r'(?:[A-Z_]+=\S+\s+)*(?:env -u PYTHONPATH\s+)?(?:python|node|bash)\s|candidate = Path\(')
RUN = re.compile(r'( +)(?:- )?run: (.*)$')
SUMMARY = {'households': 23, 'years': 975, 'checks': 190, 'checks_by_status': {'open': 190},
           'checks_outside_ledger': 23, 'fields': {'common': 96, 'state': 100}, 'expected': 93660, 'mapped': 93660,
           'findings': 0, 'map_complete': True}


def jobs(text: str) -> dict[str, str]:
    """Return each job of the workflow by name, with its text."""
    body = text.partition('\njobs:\n')[2]
    return {match[1]: match[2] for match in re.finditer(r'^  ([a-z_]+):\n(.*?)(?=^  [a-z_]+:\n|\Z)', body, re.M | re.S)}


def commands(text: str) -> list[str]:
    """Return each command the workflow's run steps start, as 'job: command line' with single spaces.

    A command is a run line that starts Python, Node or Bash, or the line of the matrix step
    that chooses its workbook. A continued line is one command.
    """
    found = []
    for job, body in jobs(text).items():
        block: int | None = None
        for line in body.replace('\\\n', ' ').splitlines():
            if block is not None and (not line.strip() or len(line) - len(line.lstrip()) > block):
                candidate = line
            else:
                block = None
                start = RUN.match(line)
                if start is None:
                    continue
                if start[2] == '|':
                    block = len(start[1])
                    continue
                candidate = start[2]
            candidate = ' '.join(candidate.split())
            if INVOKES.match(candidate):
                found.append(f'{job}: {candidate}')
    return found


def known_tests() -> set[str]:
    """Return every test under tests/ as module.Class.method, read from the sources without importing them."""
    found = set()
    for path in [*(ROOT / 'tests').glob('test_*.py'), *(ROOT / 'tests' / 'cutover').glob('check_*.py')]:
        for group in ast.parse(path.read_bytes()).body:
            if isinstance(group, ast.ClassDef):
                found.update(f'{path.stem}.{group.name}.{method.name}' for method in group.body
                             if isinstance(method, ast.FunctionDef) and method.name.startswith('test_'))
    return found


def book(folder: Path, name: str, *, status: str, engine: bool, run: bool, plan: int = 1_234_567) -> Path:
    """Write a small fictional workbook with the cells the PDF's run tie reads."""
    made = Workbook()
    made.remove(made.active)
    summary = made.create_sheet('Summary')
    summary['B8'] = plan
    summary['B31'] = 'Risk results are current.' if run else 'Market risk has not been run.'
    made.create_sheet('Report_Data')['AE2'] = 43_000
    results = made.create_sheet('Risk_Data')
    results['Z1'] = status
    if run:
        for address, value in {'Z6': 'complete', 'Z8': 'record|TX|', 'Z10': 1000, 'Z11': 2026}.items():
            results[address] = value
    made.create_sheet('Engine_State' if engine else 'Market_Paths')['BB3'] = 'record|TX|'
    settings = made.create_sheet('Risk_Settings')
    settings['B29'], settings['B30'] = 1000, 2026
    path = folder / f'{name}.xlsx'
    made.save(path)
    return path


class TrackedCheck(TestCase):
    """Invariant H: what the tracked check holds, and what it no longer loads."""

    def test_tracked_check_is_hash_privacy_protection(self) -> None:
        """The check passes with the formula model's audits forbidden, and makes its three checks of the release."""
        forbidden = AssertionError('The tracked check ran an audit of the formula model.')
        with patch.object(check_workbook_commit, 'audit_sample_workbook', side_effect=forbidden), \
                patch.object(check_workbook_commit, 'check_native_package', side_effect=forbidden), \
                patch.object(check_workbook_commit, 'check_release_package', side_effect=forbidden), \
                patch.object(check_workbook_commit, 'approved_workbook_receipt',
                             wraps=check_workbook_commit.approved_workbook_receipt) as receipt, \
                patch.object(check_workbook_commit, 'audit_package', wraps=check_workbook_commit.audit_package) as privacy, \
                patch.object(check_workbook_commit, 'check_protection',
                             wraps=check_workbook_commit.check_protection) as protection, \
                redirect_stdout(StringIO()) as printed:
            self.assertEqual(check_workbook_commit.main(tracked=True), 0)
        self.assertEqual(printed.getvalue(), 'Verified 2 tracked workbook files.\n')
        self.assertEqual((receipt.call_count, protection.call_count), (1, 1))
        self.assertEqual([call.kwargs for call in privacy.call_args_list], [{'template': True}, {}])
        self.assertEqual(check_workbook_commit.check_protection(ROOT / WORKBOOK), 34)

    def test_tracked_check_refuses_changed_bytes(self) -> None:
        """One added part in either tracked file changes its hash, and the check refuses it by name."""
        git = check_workbook_commit.git

        def changed(target: str) -> object:
            """Return a git reader that serves one tracked file with a part added."""
            def read(*arguments: str) -> bytes:
                """Answer as git does, except for the target's content."""
                content = git(*arguments)
                if arguments != ('show', f':{target}'):
                    return content
                copy = BytesIO()
                with ZipFile(BytesIO(content)) as source, ZipFile(copy, 'w', ZIP_DEFLATED) as output:
                    for entry in source.infolist():
                        output.writestr(entry, source.read(entry))
                    output.writestr('docProps/note.txt', 'fictional')
                self.assertNotEqual(sha256(copy.getvalue()).digest(), sha256(content).digest())
                return copy.getvalue()
            return read

        for target, message in ((WORKBOOK, 'approved synthetic artifact'),
                                (check_workbook_commit.TEMPLATE, 'approved checksum')):
            with self.subTest(file=target), patch.object(check_workbook_commit, 'git', changed(target)), \
                    redirect_stderr(StringIO()) as refused, redirect_stdout(StringIO()):
                self.assertEqual(check_workbook_commit.main(tracked=True), 1)
                self.assertIn(target, refused.getvalue())
                self.assertIn(message, refused.getvalue())

    def test_tracked_check_imports_nothing_deleted(self) -> None:
        """The check runs on the standard library alone and loads none of the modules K9-4 and K9-5 delete."""
        script = ('import sys; sys.path.insert(0, "tools"); import check_workbook_commit as check; '
                  'code = check.main(tracked=True); print(sorted(set(sys.modules) & set(sys.argv[1:]))); sys.exit(code)')
        done = subprocess.run([sys.executable, '-S', '-B', '-c', script, *sorted(DELETED)], cwd=ROOT, text=True,
                              capture_output=True, env={key: value for key, value in os.environ.items()
                                                        if key != 'PYTHONPATH'}, check=False)
        self.assertEqual((done.returncode, done.stdout, done.stderr),
                         (0, 'Verified 2 tracked workbook files.\n[]\n', ''))


class ReleaseJobs(TestCase):
    """Invariants I to N: the workflow, the disposition rows, the audit record and the PDF's run tie."""

    @classmethod
    def setUpClass(cls) -> None:
        """Read the workflow's commands once."""
        cls.text = WORKFLOW.read_text(encoding='utf-8')
        cls.commands = commands(cls.text)

    def test_workflow_reads_no_formula_model(self) -> None:
        """Only the tracked check and the named open commands still name the tracked workbook or a formula variant."""
        self.assertEqual(tuple(jobs(self.text)), JOBS)
        self.assertEqual([word for word in GONE if any(word in command for command in self.commands)], [])
        self.assertNotIn('RELEASE_RUN=', self.text)
        release = jobs(self.text)['release_workbook']
        self.assertIn('    needs: [scope, fresh_workbooks]\n', release)
        self.assertEqual(release.count('*download_fresh_workbooks'), 1)
        self.assertEqual(release.count('*use_fresh_workbooks'), 1)
        self.assertEqual([command for command in self.commands if 'check_workbook_commit.py' in command],
                         ['release_workbook: python tools/check_workbook_commit.py --tracked'])
        named = {command for command in self.commands if FORMULA_MODEL.search(command)}
        self.assertEqual(sorted(named), sorted(dispositions.OPEN))
        for command, reason in dispositions.OPEN.items():
            self.assertTrue(reason.strip(), command)

    def test_cutover_tests_are_wired(self) -> None:
        """Each cutover module runs in a job; the build's own checks run where the build and Calc are."""
        for job, module in (('structure_and_reports', 'test_cutover_phase_3'), ('release_workbook', 'test_cutover_phase_2'),
                            ('release_workbook', 'test_engine_release_laws'), ('release_workbook', 'test_engine_cutover'),
                            ('release_workbook', 'test_cutover_phase_3m')):
            self.assertIn(f"{job}: python -m unittest discover -s tests -p '{module}.py'", self.commands)
        step = jobs(self.text)['release_workbook'].partition('test_cutover_phase_2.py')[0].rpartition('- name:')[2]
        self.assertIn("ENGINE_PARITY_REQUIRE_CALC: '1'", step)
        self.assertEqual(sorted(dispositions.ADDED), sorted(set(dispositions.ADDED) & set(self.commands)))

    def test_audit_replay_on_frozen_record(self) -> None:
        """The audit's 23 households and 190 checks are mapped in full on the recorded v1.7.0 ledgers."""
        inventory = audit_inventory(ROOT)
        self.assertEqual({key: inventory['summary'][key] for key in SUMMARY}, SUMMARY)
        self.assertEqual(len(inventory['cases']), 23)
        ids = known_tests()
        chain = audit_chain(ROOT, ids)
        named = [pair['test'] for pair in chain['pairs']] + [chain['engine']['test']]
        self.assertEqual(len(named), 9)
        self.assertEqual([name for name in named if name not in ids], [])
        self.assertNotIn('test_audit_cases', sys.modules)

    def test_map_is_complete(self) -> None:
        """Every command of the workflow before this unit is still run, retargeted or retired, each with its row."""
        retired, moved = dispositions.RETIRED, dispositions.RETARGETED
        current = set(self.commands)
        self.assertEqual(len(current), len(self.commands))
        replacements = {new for news, _ in moved.values() for new in news}
        self.assertLessEqual(replacements | set(dispositions.ADDED), current)
        self.assertEqual(set(retired) & set(moved), set())
        self.assertEqual((set(retired) | set(moved)) & current, set())
        before = (current - replacements - set(dispositions.ADDED)) | set(retired) | set(moved)
        self.assertEqual((len(before), sha256('\n'.join(sorted(before)).encode()).hexdigest()), BEFORE)
        self.assertEqual(len(current), AFTER)
        self.assertEqual(dispositions.release_jobs(), ROWS)
        ids = known_tests()
        for name, (targets, reason) in {**retired, **dispositions.RETIRED_TESTS}.items():
            with self.subTest(row=name):
                self.assertTrue(targets and reason.strip())
                self.assertEqual([target for target in targets if target not in ids], [])
        for name, (_, reason) in moved.items():
            self.assertTrue(reason.strip(), name)
        for name in dispositions.RETIRED_TESTS:
            job, _, test = name.partition(': ')
            self.assertIn(test, ids)
            self.assertTrue(any(command.startswith(f'{job}: ') and f"'{test.split('.')[0]}.py' -k " in command
                                for command in current), name)

    def test_pdf_run_tie(self) -> None:
        """An engine build ties to its run with market risk 'none'; a formula workbook still needs 'missing'."""
        check = example_pdf_acceptance.check_run_of_release
        with TemporaryDirectory() as directory, patch.object(example_pdf_acceptance, 'market_cells',
                                                             return_value={('Summary', 'B31')}):
            folder = Path(directory)
            build = book(folder, 'build', status='none', engine=True, run=False)
            run = book(folder, 'run', status='current', engine=True, run=True)
            undone = book(folder, 'undone', status='current', engine=True, run=True, plan=1_234_000)
            self.assertGreater(check(build, run), 0)
            with self.assertRaisesRegex(AssertionError, 'Summary!B8 differs'):
                check(build, undone)
            self.assertEqual(check(build, undone, rules_undone=True), 0)
            formula = book(folder, 'formula', status='missing', engine=False, run=False)
            self.assertGreater(check(formula, run), 0)
            with self.assertRaisesRegex(AssertionError, 'Summary!B8 differs'):
                check(formula, undone, rules_undone=True)
            for name, status, engine in (('engine-missing', 'missing', True), ('formula-none', 'none', False),
                                         ('engine-current', 'current', True)):
                with self.subTest(case=name), self.assertRaisesRegex(AssertionError, 'empty market results'):
                    check(book(folder, name, status=status, engine=engine, run=False), run)
            other = book(folder, 'other', status='current', engine=True, run=True)
            with patch.object(example_pdf_acceptance, 'load_workbook', wraps=example_pdf_acceptance.load_workbook) as loaded:
                self.assertEqual(check(build, other, rules_undone=True), 0)
            self.assertEqual(loaded.call_count, 2)
        release, saved = os.environ.get('RISK_FRESH_WORKBOOK'), os.environ.get('RISK_FRESH_RUN')
        if release and saved:
            self.assertGreater(check(Path(release), Path(saved)), 1000)

"""Phase 3 of the cutover (unit K9-3): the release jobs stop reading the formula model.

Invariants held here, all without LibreOffice and without building a workbook:

- H. The tracked check holds the tracked workbook's approved hash, its privacy and its sheet
  protection, and loads no module that K9-4 or K9-5 deletes.
- I. No workflow command names the tracked workbook or builds a formula variant except the
  tracked check and the commands ``cutover.dispositions.OPEN`` names with a reason.
- J. The workflow's job names are unchanged.
- K. Every command this unit took out of the workflow is in ``cutover.dispositions`` with tests
  that exist or with the commands that replace it, and the rows are counted. A row whose
  replacement runs in Calc only in the full route says so. The commands that read the formula
  model inside their own script or test have no row: they are named and counted.
- L. The audit record: 23 households mapped in full on the recorded v1.7.0 ledgers, and 190
  checks, of which the 167 with a frozen ledger value equal it exactly and the 23 Summary
  checks have none. Its chain of records names tests that exist.
- I14. Each retired payroll and Texas check keeps its case set, and each case names the test of
  its row that prices it, by words in that test's source, or says that none does.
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
from release_workbook import WORKBOOK, EngineReleaseReceipt, approved_workbook_receipt

ROOT = Path(__file__).resolve().parents[1]
WORKFLOW = ROOT / '.github' / 'workflows' / 'workbook-checks.yml'
# Modules of the formula model's build as it stood before K9-4 and K9-5: those two units deleted some and
# kept the rest as authors of the stored results. The tracked check must run without any of them.
DELETED = frozenset({'native_risk', 'native_random', 'native_capture', 'native_capture_layout', 'native_funding_paths',
                     'native_results', 'native_bootstrap', 'native_balance_checks', 'native_layout', 'native_package',
                     'prepare_native_cache', 'funding_search', 'targeting', 'risk_workbook', 'run_risk'})
JOBS = ('scope', 'structure_and_reports', 'risk_tests', 'fresh_workbooks', 'published_workbook_calc',
        'engine_facts_calc', 'engine_funding', 'engine_base_calc', 'input_validation', 'inputs_and_healthcare',
        'release_workbook', 'workbook')
# The workflow's commands before this unit: how many, and the SHA-256 of their sorted lines.
BEFORE = (229, 'd97ca0e0f9aacf7533fcbe0596a958ed42035347f886db4ab17b49fe4efbc923')
# Unit K9-4 retired five more commands, one of them the ordered build that was open, and added its own test: 213.
# Unit K9-5 retired seven (the state rules module, two scripts that built formula variants, the three commands
# that built the draft for the ordered inputs check, one of them the last open row, and the comparison of report
# values with the formula draft), dropped the second payroll selector, which selected tests that are deleted,
# retargeted the ordered inputs check and added its own test: 206. Units K9-6 and K9-7 each added their own test.
# The closeout and tasks cp4-l0, cp4-l1a1, cp4-l1a2, cp4-l2a, cp5-h6-2, cp5-h7-a, cp5-h7-b, cp5-c1,
# cp5-h5a, cp5-h5b, cp5-h4-1 to cp5-h4-5 and cp5-h1-1 each added one. Task cp5-h1-2 added two, cp5-h1-3 to cp5-h1-5 one each, cp5-m1 three, audit-close one, cp6-u3 two, cp6-d1 two, cp6-d2 two, cp6-u2 one, cp6-u1 one, cp6-u4 one, cp6-freshness one, cp6-speed two, cp7-r1 eight, the tab cleanup two, fund width two, fund list one, fund plan three, the state tax on Treasury interest two.
AFTER = 265
ROWS = {'retired': 30, 'retired_tests': 2, 'retargeted': 9, 'replacements': 9, 'added': 66, 'open': 0}
# Words that no workflow command may carry after this unit.
GONE = ('R1_RECALCULATE', 'AUDIT_REQUIRE_CALC', 'native_closing_acceptance', 'native_flexible_policy_acceptance',
        'texas_annual_preview_acceptance', 'state_filing_preview_acceptance', 'xlsx_acceptance.py',
        'verify_released_project', '--codes 1,1001,2205', '$RELEASE_RUN"')
# A command that names the tracked workbook or builds a formula variant, by its own text.
FORMULA_MODEL = re.compile(r'\$RELEASE_WORKBOOK|(?<![\w/-])workbook/portfolioworkbench-model\.xlsm|--test-|--[\w-]+-candidate\b')
INVOKES = re.compile(r'(?:[A-Z_]+=\S+\s+)*(?:env -u PYTHONPATH\s+)?(?:python|node|bash)\s|candidate = Path\(')
RUN = re.compile(r'( +)(?:- )?run: (.*)$')
# How a file's own text shows that it reads the formula model: the transitional fixture, or the tracked workbook.
# The fixture's name is written in two parts so that this file is not one of its readers.
READS = {'fixture': re.compile('fresh_formula' + '_workbook'),
         'tracked': re.compile(r"'workbook' / 'portfolioworkbench-model\.xlsm'|workbook/(?:portfolioworkbench|retirement)-model\.xlsm"
                               r'|FORMULA_PUBLICATION|from release_workbook import WORKBOOK'
                               r'|from fresh_risk_fixture import published_workbook')}
TRACKED_CHECK = 'release_workbook: python tools/check_workbook_commit.py --tracked'
SUMMARY = {'households': 23, 'years': 975, 'checks': 190, 'checks_by_status': {'fixed': 50, 'control': 128, 'refused': 12},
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


def run_files(command: str) -> set[Path]:
    """Return the files under tests/ and tools/ that a workflow command names, by path, pattern or module."""
    text = command.partition(': ')[2]
    found = {ROOT / name for name in re.findall(r'\b(?:tests|tools)/[\w/.-]+\.(?:py|sh)\b', text)}
    folder = re.search(r'-s (\S+)', text)
    for pattern in re.findall(r"-p '([^']+)'", text):
        found.update((ROOT / (folder[1] if folder else 'tests')).glob(pattern))
    if '-m unittest' in text and ' discover ' not in text:
        found.update(ROOT / 'tests' / f'{module}.py' for module in re.findall(r'\b(test_\w+)', text))
    return {path for path in found if path.is_file()}


def sources() -> dict[str, str]:
    """Return every test under tests/ as module.Class.method with its source, read without importing it."""
    found = {}
    for path in [*(ROOT / 'tests').glob('test_*.py'), *(ROOT / 'tests' / 'cutover').glob('check_*.py')]:
        text = path.read_text(encoding='utf-8')
        lines = text.splitlines()
        for group in ast.parse(text).body:
            if isinstance(group, ast.ClassDef):
                found.update({f'{path.stem}.{group.name}.{method.name}':
                              '\n'.join(lines[method.lineno - 1:method.end_lineno]) for method in group.body
                              if isinstance(method, ast.FunctionDef) and method.name.startswith('test_')})
    return found


def known_tests() -> set[str]:
    """Return every test under tests/ as module.Class.method."""
    return set(sources())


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
        engine = isinstance(approved_workbook_receipt(ROOT / WORKBOOK), EngineReleaseReceipt)
        output = 'Verified 2 tracked workbook files.\n'
        if engine:
            output = f'ENGINE_CANDIDATE_SHA256 {sha256((ROOT / WORKBOOK).read_bytes()).hexdigest()}\n' + output
        self.assertEqual(printed.getvalue(), output)
        self.assertEqual((receipt.call_count, protection.call_count), (1, 1))
        self.assertEqual([call.kwargs for call in privacy.call_args_list], [{'template': True}, {}])
        self.assertEqual(check_workbook_commit.check_protection(ROOT / WORKBOOK), 26 if engine else 34)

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

        engine = isinstance(approved_workbook_receipt(ROOT / WORKBOOK), EngineReleaseReceipt)
        refusal = 'Only the engine candidate may carry engine parts' if engine else 'approved synthetic artifact'
        for target, message in ((WORKBOOK, refusal),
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
        # An engine release is audited too, and that audit prints the file's digest first.
        release = ROOT / WORKBOOK
        audited = (f'ENGINE_CANDIDATE_SHA256 {sha256(release.read_bytes()).hexdigest()}\n'
                   if isinstance(approved_workbook_receipt(release), EngineReleaseReceipt) else '')
        self.assertEqual((done.returncode, done.stdout, done.stderr),
                         (0, audited + 'Verified 2 tracked workbook files.\n[]\n', ''))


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

    def test_commands_that_read_the_model_inside_are_counted(self) -> None:
        """The commands with no row that read the formula model inside their own script or test are named and counted."""
        files: dict[str, set[str]] = {kind: set() for kind in READS}
        running: dict[str, set[str]] = {kind: set() for kind in READS}
        for command in self.commands:
            if command == TRACKED_CHECK or command in dispositions.OPEN:
                continue
            for path in run_files(command):
                text = path.read_text(encoding='utf-8')
                for kind, marker in READS.items():
                    if marker.search(text):
                        files[kind].add(path.relative_to(ROOT).as_posix())
                        running[kind].add(command)
        self.assertEqual(sorted(files['fixture']), [f'tests/{module}.py' for module in dispositions.FIXTURE_MODULES])
        self.assertEqual(sorted(files['tracked'] - files['fixture']), list(dispositions.TRACKED_FILES))
        self.assertEqual({'fixture_modules': len(files['fixture']), 'fixture_commands': len(running['fixture']),
                          'tracked_files': len(files['tracked'] - files['fixture']),
                          'tracked_commands': len(running['tracked'] - running['fixture']),
                          'commands': len(running['fixture'] | running['tracked'])}, dispositions.INSIDE)
        # No test module outside the workflow reads the fixture either.
        self.assertEqual(sorted(path.stem for path in (ROOT / 'tests').glob('test_*.py')
                                if READS['fixture'].search(path.read_text(encoding='utf-8'))),
                         list(dispositions.FIXTURE_MODULES))

    def test_cutover_tests_are_wired(self) -> None:
        """Each cutover module runs in a job; the build's own checks run where the build and Calc are."""
        for job, module in (('structure_and_reports', 'test_cutover_phase_3'), ('release_workbook', 'test_cutover_phase_2'),
                            ('release_workbook', 'test_engine_release_laws'), ('release_workbook', 'test_engine_cutover'),
                            ('release_workbook', 'test_cutover_phase_3m'), ('release_workbook', 'test_cutover_phase_4'),
                            ('release_workbook', 'test_cutover_phase_5'), ('release_workbook', 'test_cutover_phase_6'),
                            ('release_workbook', 'test_cutover_phase_7')):
            self.assertIn(f"{job}: python -m unittest discover -s tests -p '{module}.py'", self.commands)
        step = jobs(self.text)['release_workbook'].partition('test_cutover_phase_2.py')[0].rpartition('- name:')[2]
        self.assertIn("ENGINE_PARITY_REQUIRE_CALC: '1'", step)
        self.assertEqual(sorted(dispositions.ADDED), sorted(set(dispositions.ADDED) & set(self.commands)))

    def test_audit_replay_on_frozen_record(self) -> None:
        """The 23 households are mapped in full, and every check with a frozen ledger value equals it exactly."""
        loaded = 'test_audit_cases' in sys.modules  # another module of the same run may have loaded it already
        inventory = audit_inventory(ROOT)
        self.assertEqual({key: inventory['summary'][key] for key in SUMMARY}, SUMMARY)
        self.assertEqual(len(inventory['cases']), 23)
        checks = [check for case in inventory['cases'] for check in case['checks']]
        frozen = [check for check in checks if 'ledger_value' in check]
        unfrozen = [check['cell'].partition('!')[0] for check in checks if 'ledger_value' not in check]
        self.assertEqual([(check['cell'], check['recorded'], check['ledger_value']) for check in frozen
                          if check['recorded'] != check['ledger_value']], [])
        self.assertEqual({'checks': len(checks), 'replayed': len(frozen), 'not_replayed': len(unfrozen)},
                         dispositions.AUDIT)
        self.assertEqual((dispositions.AUDIT, set(unfrozen)),
                         ({'checks': 190, 'replayed': 167, 'not_replayed': 23}, {'Summary'}))
        ids = known_tests()
        chain = audit_chain(ROOT, ids)
        named = [pair['test'] for pair in chain['pairs']] + [chain['engine']['test']]
        self.assertEqual(len(named), 9)
        self.assertEqual([name for name in named if name not in ids], [])
        self.assertEqual('test_audit_cases' in sys.modules, loaded, 'the replay must not load the Calc audit module')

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
        # The release file has a new name since task product-name. The record of the commands before this unit holds the old one.
        before = {command.replace('portfolioworkbench-model.xlsm', 'retirement-model.xlsm') for command in before}
        self.assertEqual((len(before), sha256('\n'.join(sorted(before)).encode()).hexdigest()), BEFORE)
        self.assertEqual(len(current), AFTER)
        self.assertEqual(dispositions.release_jobs(), ROWS)
        ids = known_tests()
        workflow = jobs(self.text)
        for name, (targets, reason) in {**retired, **dispositions.RETIRED_TESTS}.items():
            with self.subTest(row=name):
                # A row with no test says so in its reason and is named in NOT_HELD: two rows, counted.
                self.assertTrue(reason.strip())
                self.assertEqual(not targets, name in dispositions.NOT_HELD)
                if not targets:
                    self.assertIn('Nothing holds this command', reason)
                self.assertEqual([target for target in targets if target not in ids], [])
                # A replacement whose Calc leg runs only in the full route is named as such in its row.
                full = [target for target in targets if target.startswith(dispositions.FULL_ROUTE_ONLY)]
                self.assertEqual('only in the full route' in reason, bool(full))
                for target in full:
                    self.assertIn(target.split('.')[1], reason)
        for target in dispositions.FULL_ROUTE_ONLY:
            home = [job for job in ('engine_funding', 'engine_base_calc') if target.split('.')[0] in workflow[job]]
            self.assertTrue(home, target)
            for job in home:
                self.assertIn("    if: ${{ needs.scope.outputs.route == 'full' }}\n", workflow[job])
        readme = (ROOT / 'docs' / 'maintain' / 'test-reference.md').read_text(encoding='utf-8')
        for words in (f"({dispositions.HELD['survivor']} figures", f"({dispositions.HELD['marketplace']} figures",
                      f"{dispositions.AUDIT['replayed']} of the {dispositions.AUDIT['checks']} checks",
                      f"other {dispositions.AUDIT['not_replayed']} are Summary cells"):
            self.assertTrue(words in ' '.join(readme.split()), f'docs/maintain/test-reference.md does not say: {words}')
        for row in (name for name in retired if 'survivor_floor' in name or 'aca_inflation' in name):
            law = 'survivor' if 'survivor_floor' in row else 'marketplace'
            self.assertIn(f"{dispositions.HELD[law]} figures", retired[row][1])
        for name, (_, reason) in moved.items():
            self.assertTrue(reason.strip(), name)
        self.assertEqual((len(dispositions.NOT_HELD), sorted(set(dispositions.NOT_HELD) - set(retired))), (2, []))
        later = {test for row in dispositions.FORMULA_MODEL_TESTS for test in row.tests}
        for name in dispositions.RETIRED_TESTS:
            job, _, test = name.partition(': ')
            # Unit K9-5 deleted the two payroll tests that this unit only stopped selecting.
            self.assertTrue(test in ids or test in later, name)
            self.assertTrue(any(command.startswith(f'{job}: ') and f"'{test.split('.')[0]}.py' -k " in command
                                for command in current), name)

    def test_retired_law_cases_are_kept(self) -> None:
        """Invariant I14: each retired payroll and Texas check names its cases, and each case its test or its loss."""
        rows = {**dispositions.RETIRED, **dispositions.RETIRED_TESTS}
        law = {name for name, (targets, _) in rows.items()
               if name in dispositions.RETIRED_TESTS or targets is dispositions.TEXAS}
        self.assertEqual((set(dispositions.LAW_CASES), len(law)), (law, 6))
        source = sources()
        kept: set[dispositions.LawCase] = set()
        lost: set[dispositions.LawCase] = set()
        for name, cases in dispositions.LAW_CASES.items():
            self.assertTrue(cases, name)
            for case in cases:
                with self.subTest(row=name, household=case.household):
                    self.assertTrue(case.household and case.states and case.filing and case.law_years)
                    if case.test is None:
                        self.assertTrue(case.words and not isinstance(case.words, tuple))
                        lost.add(case)
                        continue
                    self.assertIn(case.test, rows[name][0])
                    self.assertTrue(case.words and isinstance(case.words, tuple))
                    self.assertEqual([word for word in case.words if word not in source[case.test]], [])
                    kept.add(case)
        self.assertEqual((len(kept), len(lost)), dispositions.LAW_CASE_COUNTS)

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

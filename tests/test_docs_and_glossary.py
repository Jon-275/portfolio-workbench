"""Automated checks for documentation links, glossary acronym coverage and prose hygiene."""

import ast
import json
from pathlib import Path
import re
from subprocess import run
import unittest

from release_workbook import RELEASE_ARTIFACTS


ROOT = Path(__file__).resolve().parents[1]
# One page for each thing a person wants to do. Two of them keep the address they had.
USE_CASE_FOLDER = 'docs/use-cases'
USE_CASES = ('docs/getting-started.md', 'docs/risk-analysis.md') + tuple(
    path.relative_to(ROOT).as_posix() for path in sorted((ROOT / USE_CASE_FOLDER).glob('*.md')))
USER_DOCS = (
    'README.md',
    'docs/README.md',
    'docs/glossary.md',
    'docs/getting-started.md',
    'docs/investing-early.md',
    'docs/model-guide.md',
    'docs/model-methods.md',
    'docs/risk-analysis.md',
    'docs/input-reference.md',
    'docs/portfolio-management.md',
    'docs/workbook-schedules.md',
    'docs/macro-runner.md',
) + tuple(page for page in USE_CASES if page.startswith(USE_CASE_FOLDER))
# One page for each task of a maintainer, led to by the index in tests/README.md. Two of them keep the address they had.
MAINTAINER_INDEX, MAINTAINER_FOLDER = 'tests/README.md', 'docs/maintain'
MAINTAINER_REFERENCE = f'{MAINTAINER_FOLDER}/test-reference.md'
MAINTAINER_TASKS = ('docs/annual-tax-review.md', 'docs/publishing.md') + tuple(
    page for page in (path.relative_to(ROOT).as_posix() for path in sorted((ROOT / MAINTAINER_FOLDER).glob('*.md')))
    if page != MAINTAINER_REFERENCE)
MAINTAINER_DOCS = (MAINTAINER_INDEX, MAINTAINER_REFERENCE) + MAINTAINER_TASKS
ALL_DOCS = USER_DOCS + MAINTAINER_DOCS + tuple(path.relative_to(ROOT).as_posix() for folder in ('docs/development', 'docs/decisions')
          for path in sorted((ROOT / folder).glob('*.md')))
# Spreadsheet column letters and hardware size units that are not financial acronyms.
NON_ACRONYM_TOKENS = {
    'AE', 'AH', 'AI', 'AM', 'AR', 'AW', 'BD', 'CE', 'CF',
    'GB', 'RAM', 'README', 'LICENSE',
    # Words in capitals in the labels of Plan Inputs.
    'CARE', 'LONG', 'TERM', 'TODAY',
}
RETIRED_PHRASES = (
    'choose your path',
    'guided safari',
    'executive verdict',
    'decision takeaway',
    '[top 10]',
    'zero macros',
    'benchmark website',
)


# A development note named by its path, and the address of a file at a past commit or tag.
NAMED_NOTE = re.compile(r'\bdevelopment/([a-z0-9][a-z0-9._-]*\.(?:md|json))\b')
PAST_FILE = re.compile(r'https://github\.com/\S+?/blob/[^\s)"]+')
# These tests use names of notes that do not exist.
MADE_UP_NOTES = ('tests/test_workbook_ci_scope.py', 'tests/cutover/check_documents.py', 'tests/cutover/documents.py')
# Release-facing pages checked for claims from the v1.6 workbook.
RELEASE_FACING = USER_DOCS + ('docs/annual-tax-review.md', 'site/index.html')
STALE_STATE_CLAIMS = (
    r'(?i)\bstate details\b',
    r'(?i)\bprepared (?:missouri |market )?(?:examples?|paths)\b',
    r'(?i)\bmissouri (?:offers|has) two\b',
    r'(?i)\bmissouri examples?\b',
    r'(?i)\bnarrower (?:input )?limits\b',
)


def _slugify_heading(text: str) -> str:
    clean = re.sub(r'`([^`]*)`', r'\1', text.strip().lower())
    clean = re.sub(r'[^\w\s-]', '', clean)
    return re.sub(r'\s+', '-', clean).strip('-')


def _anchors_in_markdown(path: Path) -> set[str]:
    text = path.read_text(encoding='utf-8')
    anchors = set(re.findall(r'<a\s+id=["\']([^"\']+)["\']', text))
    seen: dict[str, int] = {}
    for line in text.splitlines():
        match = re.match(r'^#{1,6}\s+(.+?)\s*$', line)
        if not match:
            continue
        base = _slugify_heading(match.group(1))
        count = seen.get(base, 0)
        seen[base] = count + 1
        anchors.add(base if count == 0 else f'{base}-{count}')
    return anchors


def _plain_text(path: Path) -> str:
    """Return a page's words without HTML tags or Markdown emphasis, so bold numbers still match."""
    text = re.sub(r'<[^>]+>', ' ', path.read_text(encoding='utf-8'))
    return re.sub(r'[ \t]+', ' ', re.sub(r'[*_`]', '', text))


class TestDocsAndGlossary(unittest.TestCase):
    def test_relative_links_and_anchors_resolve(self):
        link_re = re.compile(r'\[[^\]]+\]\(([^)]+)\)')
        for rel in ALL_DOCS:
            source = ROOT / rel
            text = re.sub(r'```.*?```', '', source.read_text(encoding='utf-8'), flags=re.S)
            for raw_target in link_re.findall(text):
                target = raw_target.strip()
                if target.startswith(('http://', 'https://', 'mailto:')):
                    continue
                file_part, _, fragment = target.partition('#')
                resolved = (source.parent / file_part).resolve() if file_part else source.resolve()
                self.assertTrue(
                    resolved.exists(),
                    f'{rel}: broken relative link {raw_target!r} -> {resolved}',
                )
                if fragment and resolved.suffix.lower() == '.md':
                    anchors = _anchors_in_markdown(resolved)
                    self.assertIn(
                        fragment,
                        anchors,
                        f'{rel}: missing #{fragment} in {resolved.relative_to(ROOT)}',
                    )

    def test_user_docs_acronyms_are_defined_in_glossary(self):
        glossary_text = (ROOT / 'docs/glossary.md').read_text(encoding='utf-8')
        defined = set(re.findall(r'\*\*([A-Z]{2,6})\*\*', glossary_text))
        missing: dict[str, list[str]] = {}
        for rel in USER_DOCS:
            text = (ROOT / rel).read_text(encoding='utf-8')
            text = re.sub(r'```.*?```', '', text, flags=re.S)
            text = re.sub(r'`[^`]+`', '', text)
            text = re.sub(r'\]\([^)]+\)', ']()', text)
            for token in sorted(set(re.findall(r'\b[A-Z]{2,6}\b', text))):
                if token in NON_ACRONYM_TOKENS or token in defined:
                    continue
                missing.setdefault(token, []).append(rel)
        self.assertEqual(
            missing,
            {},
            f'Define missing acronyms in docs/glossary.md: {missing}',
        )

    def test_current_walkthroughs_use_the_ordered_input_sheet(self) -> None:
        """Show where to edit and how to calculate after each change."""
        for filename, section in (
            ('docs/risk-analysis.md', '## Before you start'),
            ('docs/maintain/check-in-excel.md', '## Before you start'),
        ):
            with self.subTest(filename=filename):
                text = (ROOT / filename).read_text(encoding='utf-8')
                first_paragraph = text.split(section + '\n\n', 1)[1].split('\n\n', 1)[0]
                self.assertIn('**Plan Inputs**', first_paragraph)

        for filename in ('README.md', 'site/index.html'):
            with self.subTest(filename=filename):
                text = ' '.join(_plain_text(ROOT / filename).split())
                self.assertIn('enable macros to calculate the plan and run market risk', text.lower())
                self.assertRegex(text, r'After (?:each|every) change, choose Calculate plan on Summary')
                self.assertIn('Automatic', text)

    def test_guides_name_the_release_example_scenario(self) -> None:
        """The release opens on scenario 1, and every scenario has the state and filing dropdowns."""
        for filename in RELEASE_FACING:
            with self.subTest(filename=filename):
                text = _plain_text(ROOT / filename)
                for pattern in (r'(?i)\bscenario (?:3|three)\b', r'(?i)\bshows (?:3|three)\b'):
                    found = re.search(pattern, text)
                    self.assertIsNone(found, f'{filename} sends readers to {found and found.group(0)!r}')
        site = (ROOT / 'site/index.html').read_text(encoding='utf-8')
        self.assertIn('Confirm scenario 1, the fictional Texas Single example plan.', site)
        guide = _plain_text(ROOT / 'docs/getting-started.md')
        self.assertIn('shows 1 and Example plan · TX · Single', guide)

    def test_guides_describe_one_engine_for_all_six_states(self) -> None:
        """v1.7 has no State Details sheet, no Missouri prepared examples and no narrower state limits."""
        for filename in RELEASE_FACING:
            with self.subTest(filename=filename):
                text = _plain_text(ROOT / filename)
                for pattern in STALE_STATE_CLAIMS:
                    found = re.search(pattern, text)
                    self.assertIsNone(found, f'{filename} still says {found and found.group(0)!r}')

    def test_user_hub_keeps_maintainer_roadmaps_in_tests_readme(self):
        hub = (ROOT / 'docs/README.md').read_text(encoding='utf-8')
        self.assertIn('(glossary.md)', hub)
        self.assertNotIn('development/', hub)

    def test_every_development_note_named_in_the_repository_exists(self) -> None:
        """Code, tests, guides and the law table name no removed note; an address of a past commit or tag may.

        The records of the release being built come with its workbook. ``test_rc_identity`` requires them from then on.
        """
        coming = {Path(name).name for name, kind in RELEASE_ARTIFACTS.items() if kind == 'record'}
        listed = run(('git', 'ls-files', '-z', '*.py', '*.bas', '*.md', '*.json', '*.yml', '*.html'), cwd=ROOT,
                     check=True, capture_output=True, text=True).stdout.split('\0')
        missing, read = [], 0
        for name in filter(None, listed):
            if name in MADE_UP_NOTES or name.startswith('changes/') or not (ROOT / name).is_file():
                continue
            for note in NAMED_NOTE.findall(PAST_FILE.sub('', (ROOT / name).read_text(encoding='utf-8'))):
                read += 1
                if note not in coming and not (ROOT / 'docs/development' / note).is_file():
                    missing.append(f'{name}: {note}')
        self.assertGreater(read, 20)
        self.assertEqual(missing, [])

    def test_no_retired_phrases_or_tool_attribution(self):
        banned_tools = re.compile(
            r'\b(claude|chatgpt|copilot|cursor|hermes|codex|openai|anthropic|llm)\b',
            re.I,
        )
        for rel in USER_DOCS:
            text = (ROOT / rel).read_text(encoding='utf-8')
            lower = text.lower()
            for phrase in RETIRED_PHRASES:
                self.assertNotIn(phrase, lower, f'{rel} contains retired phrase {phrase!r}')
            self.assertIsNone(
                banned_tools.search(text),
                f'{rel} contains coding-tool attribution',
            )


# The sections of a page for one goal, in this order. Reference sections can follow.
FORM = ('Before you start', 'Steps', 'What you should see', 'If it differs', 'Next')
# The guides say what the workbook does now. A limit is a plain statement, not a plan.
LATER = re.compile(r'\b(pilot|roadmap|road map|coming soon|not yet (?:built|supported|proven|available|modeled|included)|'
                   r'(?:planned|future|later|next) (?:release|version|design|engine|workbook|work)s?|'
                   r'design (?:record|document|note|plan)s?|will be (?:added|supported|built|included)|under development)\b', re.I)
RECORDS = re.compile(r'\]\([^)]*(?:development|decisions)/')
GREEK = re.compile(r'\\(alpha|beta|gamma|delta|theta|kappa|lambda|mu|nu|pi|rho|sigma|tau|varphi|psi|omega|ell)(?![A-Za-z])')


def _equations(text: str) -> list[str]:
    """Return the equations of a page: what stands between ``$`` and a backtick."""
    return re.findall(r'\$`([^`\n]+)`\$', text)


class TestPageForm(unittest.TestCase):
    """Each goal has one page of one form, and the guides describe the workbook as it is."""

    def test_each_goal_has_one_page_of_one_form(self) -> None:
        """A page says its goal first, then has the five sections in order, with numbered steps."""
        self.assertEqual(len(USE_CASES), 13)
        for page in USE_CASES:
            with self.subTest(page=page):
                text = (ROOT / page).read_text(encoding='utf-8')
                self.assertRegex(text, r'\A# [^\n]+\n\n\*\*Goal:\*\* [^\n]+\n')
                parts = re.findall(r'^## (.+)$', text, re.M)
                self.assertEqual(tuple(parts[:len(FORM)]), FORM)
                steps = text.split('\n## Steps\n', 1)[1].split('\n## ', 1)[0]
                self.assertRegex(steps, r'(?m)^1\. ')
                self.assertRegex(text.split('\n## Next\n', 1)[1].split('\n## ', 1)[0], r'\]\(')

    def test_the_index_and_the_front_page_lead_to_each_goal(self) -> None:
        """The index links each page of a goal, and the front page links the index."""
        index = (ROOT / 'docs/README.md').read_text(encoding='utf-8')
        for page in USE_CASES:
            with self.subTest(page=page):
                self.assertIn(f"]({page.removeprefix('docs/')})", index)
        self.assertIn('](docs/README.md', (ROOT / 'README.md').read_text(encoding='utf-8'))

    def test_the_guides_describe_the_present_workbook_only(self) -> None:
        """No guide names later work, a pilot or a design, and none sends a reader to the records of the maintainers."""
        for page in USER_DOCS:
            text = (ROOT / page).read_text(encoding='utf-8')
            for name, rule in (('later work', LATER), ('a record', RECORDS)):
                with self.subTest(page=page, rule=name):
                    self.assertEqual([match[0] for match in rule.finditer(text)], [])

    def test_equations_are_closed_and_their_letters_are_explained(self) -> None:
        """Equations stand in the line like text, in the form GitHub shows safely beside dollar amounts. Each Greek letter is in the table of symbols."""
        table = (ROOT / 'docs/model-methods.md').read_text(encoding='utf-8').partition('\n## Symbols\n')[2].partition('\n## ')[0]
        explained = {letter for row in table.splitlines() if row.startswith('| $`') for letter in GREEK.findall(row.split(' | ')[0])}
        self.assertTrue(explained)
        for page in USER_DOCS:
            text = (ROOT / page).read_text(encoding='utf-8')
            found = _equations(text)
            with self.subTest(page=page):
                self.assertEqual(text.count('$`'), text.count('`$'))
                self.assertNotIn('$$', text)
                self.assertNotIn('```math', text, 'a block is centered')
                for equation in found:
                    self.assertEqual(equation.count('{'), equation.count('}'), equation)
                    self.assertEqual(equation.count(r'\left'), equation.count(r'\right'), equation)
                self.assertEqual({letter for equation in found for letter in GREEK.findall(equation)} - explained, set())

    def test_diagrams_have_a_label_at_each_step(self) -> None:
        """Each flow diagram has a direction, a quoted label for each step and no step that leads nowhere known."""
        drawn = 0
        for page in USER_DOCS + MAINTAINER_DOCS:
            for block in re.findall(r'^ *```mermaid\n(.*?)^ *```', (ROOT / page).read_text(encoding='utf-8'), re.M | re.S):
                drawn += 1
                with self.subTest(page=page, diagram=block.splitlines()[1].strip()):
                    self.assertRegex(block, r'\A *flowchart (?:TD|LR)\n')
                    labels = re.findall(r'\b([A-Z]\d?)[\[{]"[^"]+"[\]}]', block)
                    self.assertEqual(len(labels), len(set(labels)))
                    bare = re.sub(r'"[^"]*"|\|[^|]*\|', '', block.split('\n', 1)[1])
                    self.assertEqual(set(re.findall(r'\b[A-Z]\d?\b', bare)), set(labels))
        self.assertGreaterEqual(drawn, 13)


def _shell_lines(text: str) -> list[str]:
    """Return the commands of a page's shell blocks, each on one line."""
    blocks = re.findall(r'^ *```sh\n(.*?)^ *```', text, re.M | re.S)
    return [line.strip() for block in blocks for line in block.replace('\\\n', ' ').splitlines() if line.strip()]


def _holds_test(name: str) -> bool:
    """Say whether a module, a class of it or a method of that class is a test of this repository."""
    module, *inner = name.split('.')
    path = ROOT / 'tests' / f'{module}.py'
    if not path.is_file():
        return False
    body: list[ast.stmt] = ast.parse(path.read_text(encoding='utf-8')).body
    for part in inner:
        found = next((node for node in body if isinstance(node, (ast.ClassDef, ast.FunctionDef)) and node.name == part), None)
        if found is None:
            return False
        body = found.body
    return True


def _command_faults(line: str) -> list[str]:
    """Name each script, option and test of a command that the repository does not hold."""
    faults: list[str] = []
    for command in re.split(r'&&|;|\|', line):
        script = re.search(r'(?:tools|tests)/[\w./-]+\.(?:py|sh)\b', command)
        if script:
            path = ROOT / script[0]
            source = path.read_text(encoding='utf-8') if path.is_file() else ''
            faults += [] if source else [script[0]]
            faults += [f'{script[0]} {option}' for option in re.findall(r'(?<=\s)--[a-z][a-z0-9-]+', command[script.end():])
                       if source and f"'{option}'" not in source and f'"{option}"' not in source]
        elif '-m unittest' in command:
            faults += [name for name in re.findall(r'(?<=\s)test_[\w.]+', command) if not _holds_test(name)]
    return faults


class TestMaintainerPages(unittest.TestCase):
    """Each maintainer task has one page of the form the user guides have, with commands that exist."""

    def test_each_task_has_one_page_of_one_form_and_the_index_leads_to_it(self) -> None:
        """A page says its goal first, then has the five sections in order, with numbered steps."""
        self.assertEqual(len(MAINTAINER_TASKS), 9)
        index = (ROOT / MAINTAINER_INDEX).read_text(encoding='utf-8')
        for page in MAINTAINER_DOCS[1:]:
            self.assertIn(f'](../{page})', index)
        for page in MAINTAINER_TASKS:
            with self.subTest(page=page):
                text = (ROOT / page).read_text(encoding='utf-8')
                self.assertRegex(text, r'\A# [^\n]+\n\n\*\*Goal:\*\* [^\n]+\n')
                self.assertEqual(tuple(re.findall(r'^## (.+)$', text, re.M)[:len(FORM)]), FORM)
                self.assertRegex(text.split('\n## Steps\n', 1)[1].split('\n## ', 1)[0], r'(?m)^1\. ')
                self.assertRegex(text.split('\n## Next\n', 1)[1].split('\n## ', 1)[0], r'\]\(')

    def test_the_pages_describe_the_present_checks_only(self) -> None:
        """No page names later work, a pilot or a design."""
        for page in MAINTAINER_DOCS:
            with self.subTest(page=page):
                text = re.sub(r'\]\([^)]*\)', '', (ROOT / page).read_text(encoding='utf-8'))
                self.assertEqual([match[0] for match in LATER.finditer(text)], [])

    def test_each_command_names_a_script_an_option_and_a_test_that_exist(self) -> None:
        """A command that was removed or renamed cannot stay in a page."""
        self.assertEqual(_command_faults('python tests/no_such.py --all'), ['tests/no_such.py'])
        self.assertEqual(_command_faults('python tools/fund_risk.py --write && python tools/fund_risk.py --made-up'),
                         ['tools/fund_risk.py --made-up'])
        self.assertEqual(_command_faults('X=1 python -m unittest test_funds test_funds.NoSuchClass test_no_such'),
                         ['test_funds.NoSuchClass', 'test_no_such'])
        seen = 0
        for page in MAINTAINER_DOCS:
            for line in _shell_lines((ROOT / page).read_text(encoding='utf-8')):
                seen += 1
                with self.subTest(page=page, command=line):
                    self.assertEqual(_command_faults(line), [])
        self.assertGreater(seen, 80)

    def test_each_file_and_test_a_page_names_exists(self) -> None:
        """A name in code type is a file, a folder or a test of this repository, or a pattern that finds one."""
        for page in MAINTAINER_DOCS:
            text = re.sub(r'```.*?```', '', (ROOT / page).read_text(encoding='utf-8'), flags=re.S)
            for name in re.findall(r'`([^`\n]+)`', text):
                with self.subTest(page=page, name=name):
                    if re.fullmatch(r'test_[\w*.]+', name):
                        self.assertTrue([*(ROOT / 'tests').glob(f'{name}.py')] or _holds_test(name))
                    elif re.fullmatch(r'(?:tools|tests|docs|site|workbook|contracts|dev)/[\w./*-]+', name):
                        self.assertTrue([*ROOT.glob(name.rstrip('/'))])


NUMBER_WORDS = ('zero', 'one', 'two', 'three', 'four', 'five', 'six', 'seven', 'eight', 'nine', 'ten')


def _facts_test_counts(module: str) -> tuple[int, int]:
    """Return a facts test module's counts of tests that need no Calc and tests in Calc.

    The source is read, not imported, so the documentation job needs no installed packages.
    """
    tree = ast.parse((ROOT / 'tests' / f'{module}.py').read_text(encoding='utf-8'))
    no_calc = in_calc = 0
    for node in tree.body:
        if not isinstance(node, ast.ClassDef):
            continue
        if not any(isinstance(base, ast.Name) and base.id == 'TestCase' for base in node.bases):
            continue
        tests = sum(isinstance(item, ast.FunctionDef) and item.name.startswith('test')
                    for item in node.body)
        if node.name.endswith('InLibreOffice'):
            in_calc += tests
        else:
            no_calc += tests
    return no_calc, in_calc


class TestFactsTestCounts(unittest.TestCase):
    """The guide and the workflow note give the facts route test counts the modules hold."""

    def test_guide_rows_give_the_facts_test_counts(self) -> None:
        guide = (ROOT / 'docs/maintain/test-reference.md').read_text(encoding='utf-8')
        no_calc, in_calc = _facts_test_counts('test_engine_facts_export')
        row = re.search(r'^\| `test_engine_facts_export` .*$', guide, re.M)
        assert row is not None
        self.assertIn(f'({in_calc} tests in Calc; {no_calc} tests that need no Calc)', row.group(0))
        self.assertIn(f'Calc for {in_calc} |', row.group(0))
        no_calc, in_calc = _facts_test_counts('test_engine_facts_mac')
        row = re.search(r'^\| `test_engine_facts_mac` .*$', guide, re.M)
        assert row is not None
        self.assertIn(f'({no_calc} tests that need no Calc; {in_calc} in Calc)', row.group(0))
        self.assertIn(f'Calc for {in_calc} |', row.group(0))

    def test_workflow_note_gives_the_facts_skip_counts(self) -> None:
        workflow = (ROOT / '.github/workflows/workbook-checks.yml').read_text(encoding='utf-8')
        note = ' '.join(line.strip().lstrip('#').strip() for line in workflow.splitlines()
                        if line.strip().startswith('#'))
        _, export_calc = _facts_test_counts('test_engine_facts_export')
        _, mac_calc = _facts_test_counts('test_engine_facts_mac')
        self.assertIn(f'test_engine_facts_export its {NUMBER_WORDS[export_calc]} facts parity tests', note)
        self.assertIn(f'test_engine_facts_mac skips its {NUMBER_WORDS[mac_calc]} Calc tests', note)


RECORD = ROOT / 'docs/decisions/engine-architecture.md'


def _rule_21_section() -> str:
    """Return the text of the record's rule 21 header section, up to the next heading."""
    text = RECORD.read_text(encoding='utf-8')
    match = re.search(r'^### Rule 21 headers\n(.*?)(?=^#{2,3} )', text, re.M | re.S)
    assert match is not None, 'the record has no "Rule 21 headers" section'
    return match.group(1)


def _defines(dotted: str) -> bool:
    """Say whether a ``package.module:qualname`` name is a function or method of a file under tools/.

    The qualname is a top-level function, or a class and a method of it joined by a dot.
    """
    module, _, qualname = dotted.partition(':')
    path = ROOT / 'tools' / (module.replace('.', '/') + '.py')
    if not path.exists() or not qualname:
        return False
    body: list[ast.stmt] = ast.parse(path.read_text(encoding='utf-8')).body
    *owners, name = qualname.split('.')
    for owner in owners:
        found = [node for node in body if isinstance(node, ast.ClassDef) and node.name == owner]
        if not found:
            return False
        body = found[0].body
    return any(isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)) and node.name == name for node in body)


class TestPortRule21Record(unittest.TestCase):
    """The record's port rule 21 names the header fields, and its example resolves."""

    def test_the_rule_row_names_the_fields_and_points_to_the_section(self) -> None:
        text = RECORD.read_text(encoding='utf-8')
        row = re.search(r'^\| 21 \| .*$', text, re.M)
        assert row is not None
        for part in ('`Rule:`', '`Source:`', '`Python:`', '(#rule-21-headers)',
                     'Raw-text scan for the comment line. `test_vba_declarations` and `test_engine_step_names` '
                     'for the fields'):
            self.assertIn(part, row.group(0))

    def test_the_section_names_the_four_source_kinds(self) -> None:
        section = _rule_21_section()
        for kind in ('`law:<id>`', '`table:<id>`', '`record:<anchor>`', '`doc:<path>#<anchor>`'):
            self.assertIn(kind, section)

    def test_vba_record_sources_resolve(self) -> None:
        """Resolve every record citation in the existing VBA source headers."""
        anchors = _anchors_in_markdown(RECORD)
        referenced = set()
        for path in sorted((ROOT / 'tools/vba').rglob('*.bas')):
            for number, line in enumerate(path.read_text(encoding='utf-8').splitlines(), 1):
                if not line.lstrip().startswith("' Source:"):
                    continue
                for item in line.split(':', 1)[1].split(','):
                    kind, _, target = item.strip().partition(':')
                    if kind == 'record':
                        referenced.add(target)
                        with self.subTest(module=path.name, line=number):
                            self.assertIn(target, anchors)
        self.assertTrue(referenced, 'No VBA record citations found')

    def test_the_example_header_has_every_field_and_resolves(self) -> None:
        block = re.search(r'```vba\n(.*?)```', _rule_21_section(), re.S)
        assert block is not None, 'the section has no vba example'
        header = [line[2:] for line in block.group(1).splitlines() if line.startswith("' ")]
        fields = {key: value.strip() for key, _, value in (line.partition(':') for line in header)
                  if key in ('Rule', 'Source', 'Python')}
        self.assertEqual(set(fields), {'Rule', 'Source', 'Python'})
        self.assertNotIn(header[0].partition(':')[0], fields, 'the first line says what the procedure does')
        law_ids = {item['id'] for item in json.loads(
            (ROOT / 'tests/reference/law.json').read_text(encoding='utf-8'))['fixtures']}
        anchors = _anchors_in_markdown(RECORD)
        for item in (part.strip() for part in fields['Source'].split(',')):
            kind, _, name = item.partition(':')
            self.assertIn(kind, ('law', 'record'), f'{item}: the example cites only kinds that resolve today')
            self.assertIn(name, law_ids if kind == 'law' else anchors, item)
        self.assertTrue(_defines(fields['Python']), fields['Python'])
        procedure = re.search(r'^Public (?:Sub|Function) (\w+)', block.group(1), re.M)
        assert procedure is not None
        module = procedure.group(1).split('_')[0]
        source = (ROOT / 'tools/vba/engine' / f'{module}.bas').read_text(encoding='ascii')
        self.assertIn(procedure.group(0), source, 'the example is a real engine procedure')

    def test_a_python_name_resolves_to_a_function_or_a_method(self) -> None:
        section = _rule_21_section()
        method = re.search(r'`(risk_engine\.[\w.]+:\w+\.\w+)`', section)
        assert method is not None, 'the section gives a method as an example of module:qualname'
        self.assertIn('as `module:qualname`', section)
        self.assertTrue(_defines(method.group(1)), method.group(1))
        self.assertTrue(_defines('risk_engine.facts:plan_facts'))
        for missing in ('risk_engine.tax:TaxTables.for_years', 'risk_engine.tax:TaxTable.for_year',
                        'risk_engine.taxes:TaxTables.for_year', 'risk_engine.tax:'):
            self.assertFalse(_defines(missing), missing)

    def test_the_section_names_every_open_gap(self) -> None:
        section = ' '.join(_rule_21_section().split())
        self.assertIn('not a comment-only line with text. A bare `\'` line, code with a comment after it and a '
                      'blank line each count as no header. It does not read the fields.', section)
        for gap in ("The lint's list of rules left to review does not name rule 21.",
                    'All seven source blocks have a rule, so any `table:` id can be cited: `rmd_start_age`, '
                    '`uniform_lifetime`, `medicare_surcharge`, `contribution_limits`, `social_security_claim_factors`, '
                    '`earnings_test_exempt` and `senior_deduction`',
                    'A header whose first line is a field or is empty does not pass.',
                    'the kept Excel receipt holds the text of `ParityCodec`'):
            self.assertIn(gap, section)
        record = ' '.join(RECORD.read_text(encoding='utf-8').split())
        self.assertIn('Two tests check the header fields of rule 21, not the lint '
                      '(see [rule 21 headers](#rule-21-headers)).', record)
        guide = ' '.join((ROOT / 'docs/maintain/test-reference.md').read_text(encoding='utf-8').split())
        self.assertIn('**Not in that list: the header fields of rule 21.**', guide)


if __name__ == '__main__':
    unittest.main()

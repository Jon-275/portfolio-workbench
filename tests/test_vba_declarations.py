"""Hold every VBA procedure to the header fields of port rule 21 (docs/decisions/engine-architecture.md).

Every procedure needs a full header. After the modules change, one command writes the counts in the engine
record and the new steps of the register:

    PYTHONPATH=tools:tests .venv/bin/python tests/test_vba_declarations.py --write

It prints each new step and each procedure that needs a header. It never changes or removes a registered step.
"""
from __future__ import annotations

from collections.abc import Callable
from contextlib import redirect_stdout
from io import StringIO
import json
from pathlib import Path
import re
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'tools'))

import law_sources
from test_docs_and_glossary import _anchors_in_markdown
from test_engine_step_names import REGISTER, names_a_function, registered_steps
from vba_declarations import HEADER_FIELDS, QUALNAME, header_fields, header_findings, procedure_headers
import vba_modules

RECORD = ROOT / 'docs' / 'decisions' / 'engine-architecture.md'
COUNTS = re.compile(r'^- Counts: .*$', re.MULTILINE)


def source_resolver() -> Callable[[str], bool]:
    """Return the check that one item of a ``Source:`` line names something that exists."""
    fixtures = json.loads((ROOT / 'tests' / 'reference' / 'law.json').read_text(encoding='utf-8'))['fixtures']
    known: dict[str, set[str]] = {'law': {item['id'] for item in fixtures}, 'table': set(law_sources.BLOCKS),
                                  'record': _anchors_in_markdown(RECORD)}

    def resolves(item: str) -> bool:
        """Say whether one source has a known kind and an id or anchor of that kind."""
        kind, _, target = item.partition(':')
        if kind != 'doc':
            return target in known.get(kind, set())
        path, _, anchor = target.partition('#')
        file = (ROOT / path).resolve()
        return file.is_relative_to(ROOT / 'docs') and file.is_file() and anchor in _anchors_in_markdown(file)

    return resolves


def tree_sources() -> dict[str, str]:
    """Return the text of every engine and harness module."""
    return vba_modules.sources((*vba_modules.ENGINE, *vba_modules.HARNESS))


def counts(steps: dict[str, str]) -> str:
    """Return the line of the engine record that counts the headers."""
    sources = tree_sources()
    headers = {f'{module}.{name}': header for module, source in sources.items()
               for name, header in procedure_headers(source)}
    fields = {name: header_fields(header) for name, header in headers.items()}
    have = {field: sum(bool(found[field]) for found in fields.values()) for field in HEADER_FIELDS}
    return (f'- Counts: the {len(sources)} linted modules hold {len(headers)} procedures: {have["Rule"]} have a `Rule:` '
            f'line, {have["Source"]} a `Source:` line and {have["Python"]} a `Python:` line. {len(steps)} are registered '
            'steps.')


def write() -> None:
    """Register the new steps, then write the counts from the tree."""
    record = RECORD.read_text(encoding='utf-8')
    if len(COUNTS.findall(record)) != 1:
        raise ValueError(f'The record needs one "- Counts:" line, found {len(COUNTS.findall(record))}.')
    sources, steps = tree_sources(), registered_steps()
    for module, source in sources.items():
        for name, header in procedure_headers(source):
            fields, step = header_fields(header), f'{module}.{name}'
            named = fields['Python']
            if (step not in steps and fields['Rule'] and fields['Source'] and len(named) == 1
                    and QUALNAME.fullmatch(named[0]) and names_a_function(named[0])):
                steps[step] = named[0]
                print(f'new step: {step} = {named[0]}')
    REGISTER.write_text(json.dumps(steps, indent=2, sort_keys=True) + '\n', encoding='ascii')
    findings = header_findings(sources, steps, source_resolver())
    for name in sorted(findings):
        print(f'needs a header: {name}')
    RECORD.write_text(COUNTS.sub(lambda match: counts(steps), record), encoding='utf-8')
    print(f'{len(findings)} need a header, {len(steps)} steps')


GOOD = """' Adds two amounts.
' Rule: a total is the plain sum.
' Source: record:parity-contract, table:medicare_surcharge
Public Function Total() As Double
End Function
"""


class HeaderFindingTests(unittest.TestCase):
    """The field check on small fictional snippets, each with one fault."""

    def findings(self, source: str, steps: dict[str, str] | None = None) -> dict[str, list[str]]:
        """Check one fictional module against a register."""
        return header_findings({'Sample': source}, steps or {}, source_resolver())

    def test_a_full_header_passes_with_and_without_a_step(self) -> None:
        self.assertEqual(self.findings(GOOD), {})
        step = GOOD.replace('Public', "' Python: risk_engine.facts:plan_facts\nPublic")
        self.assertEqual(self.findings(step, {'Sample.Total': 'risk_engine.facts:plan_facts'}), {})

    def test_each_fault_is_found_in_public_and_private_procedures(self) -> None:
        python = "' Python: risk_engine.facts:plan_facts\n"
        faults: dict[str, tuple[str, str, dict[str, str]]] = {
            'no rule': (GOOD.replace("' Rule: a total is the plain sum.\n", ''), '`Rule:`', {}),
            'empty rule': (GOOD.replace(' a total is the plain sum.', ''), '`Rule:`', {}),
            'two rules': (GOOD.replace("' Source", "' Rule: another.\n' Source"), '`Rule:`', {}),
            'no source': (re.sub("' Source.*\n", '', GOOD), '`Source:`', {}),
            'no header': (GOOD.partition('medicare_surcharge\n')[2], '`Source:`', {}),
            'header cut off': (GOOD.replace('Public', '\nPublic'), '`Source:`', {}),
            'unknown anchor': (GOOD.replace('parity-contract', 'no-such-section'), 'no-such-section', {}),
            'plain address': (GOOD.replace('record:parity-contract', 'https://www.irs.gov'), 'irs.gov', {}),
            'source cut by a comma': (GOOD.replace('surcharge\n', 'surcharge,\n'), "''", {}),
            'unregistered step': (GOOD.replace('Public', f'{python}Public'), 'register', {}),
            'step with another name': (GOOD.replace('Public', f'{python}Public'), 'register',
                                       {'Sample.Total': 'risk_engine.facts:assumptions'}),
            'step without its line': (GOOD, 'register', {'Sample.Total': 'risk_engine.facts:plan_facts'}),
        }
        for fault, (source, said, steps) in faults.items():
            for text in (source, source.replace('Public', 'Private')):
                with self.subTest(fault=fault):
                    found = self.findings(text, steps)
                    self.assertEqual(list(found), ['Sample.Total'])
                    self.assertIn(said, ' '.join(found['Sample.Total']))

    def test_a_comment_that_hides_its_next_line_is_found(self) -> None:
        # The line reader of the lint says which comments go on in the next line; its own test holds the forms.
        for text in (GOOD.replace('plain sum.', 'plain sum _'), GOOD.replace('amounts.', 'amounts _'),
                     GOOD.replace('a total is the plain sum.', '_'), GOOD.replace('surcharge\n', 'surcharge _\n')):
            with self.subTest(text=text):
                self.assertIn('Sample', self.findings(text))

    def test_a_header_that_starts_with_a_field_is_found(self) -> None:
        for text in (GOOD.replace("' Adds two amounts.\n", ''), GOOD.replace(' Adds two amounts.', ''),
                     GOOD.replace("' Adds two amounts.\n", '').replace('Public', "' Adds two amounts.\nPublic")):
            with self.subTest(text=text):
                self.assertEqual(self.findings(text), {'Sample.Total': ['Its first line does not say what it does.']})

    def test_a_registered_step_with_no_procedure_is_found(self) -> None:
        found = self.findings(GOOD, {'Sample.Gone': 'risk_engine.facts:plan_facts'})
        self.assertEqual(list(found), ['Sample.Gone'])

    def test_procedure_headers_reads_comments_as_the_lint_does(self) -> None:
        source = ("Option Explicit\n' Not a header.\nDim kept As Long\n"
                  "' Keeps a value.\nRem Rule: keep it.\n'\n' Source: record:parity-contract\n"
                  "Public Function Kept() As Long\nEnd Function\n\nPrivate Sub Bare()\nEnd Sub\n")
        self.assertEqual(procedure_headers(source),
                         [('Kept', ['Keeps a value.', 'Rule: keep it.', '', 'Source: record:parity-contract']),
                          ('Bare', [])])
        self.assertTrue(QUALNAME.fullmatch('risk_engine.tax:TaxTables.for_year'))
        self.assertIsNone(QUALNAME.fullmatch('the ValueError facts raises'))

    def test_each_kind_of_source_resolves_only_when_it_exists(self) -> None:
        resolves = source_resolver()
        for item in ('law:ss.delayed.rate', 'table:senior_deduction', 'record:parity-contract',
                     'doc:docs/decisions/engine-architecture.md#parity-contract'):
            self.assertTrue(resolves(item), item)
            self.assertFalse(resolves(f'{item}-gone'), item)
        for item in ('', 'senior_deduction', 'record:', 'doc:tests/README.md#commands', 'doc:docs/no-such-file.md#x'):
            self.assertFalse(resolves(item), item)


class WriteTests(unittest.TestCase):
    """The command on a fictional module, with every file it writes in a temporary folder."""

    def run_write(self, record: str) -> tuple[dict[str, str], str]:
        """Run the command where one procedure is finished, one has no header and one is a new step."""
        source = (GOOD.replace('Total', 'Done') + "\n' Fresh.\nPrivate Sub Fresh()\nEnd Sub\n"
                  + GOOD.replace('Total', 'Ported').replace('Public', "' Python: risk_engine.facts:plan_facts\nPublic"))
        with TemporaryDirectory() as folder:
            files = {name: Path(folder) / name for name in ('register', 'record')}
            for path, text in zip(files.values(), ('{}\n', record), strict=True):
                path.write_text(text, encoding='utf-8')
            printed = StringIO()
            with (patch.multiple(sys.modules[__name__], RECORD=files['record'], REGISTER=files['register'],
                                 tree_sources=lambda: {'Sample': source}, source_resolver=lambda: lambda item: True),
                  patch('test_engine_step_names.REGISTER', files['register']), redirect_stdout(printed)):
                try:
                    write()
                except ValueError as error:
                    print(error)
            return {name: path.read_text(encoding='utf-8') for name, path in files.items()}, printed.getvalue()

    def test_the_command_writes_the_new_steps_and_the_counts(self) -> None:
        files, printed = self.run_write('- Counts: none.\n')
        self.assertIn('needs a header: Sample.Fresh\n', printed)
        self.assertNotIn('Sample.Done', printed)
        self.assertEqual(json.loads(files['register']), {'Sample.Ported': 'risk_engine.facts:plan_facts'})
        self.assertIn('new step: Sample.Ported = risk_engine.facts:plan_facts\n', printed)
        self.assertIn('3 procedures', files['record'])

    def test_the_command_writes_nothing_when_the_record_has_no_count_line(self) -> None:
        for record in ('No line.\n', '- Counts: one.\n- Counts: two.\n'):
            files, printed = self.run_write(record)
            self.assertIn('one "- Counts:" line', printed)
            self.assertEqual((files['register'], files['record']), ('{}\n', record))


class RepositoryHeaderTests(unittest.TestCase):
    """The headers of the engine and harness modules."""

    def test_every_procedure_has_a_full_header(self) -> None:
        self.assertEqual(header_findings(tree_sources(), registered_steps(), source_resolver()), {})

    def test_the_record_counts_the_headers(self) -> None:
        self.assertEqual(COUNTS.findall(RECORD.read_text(encoding='utf-8')), [counts(registered_steps())])


if __name__ == '__main__':
    if sys.argv[1:] == ['--write']:
        write()
    else:
        unittest.main()

"""Hold every VBA procedure to the header fields of port rule 21 (docs/decisions/engine-architecture.md).

``WAITING`` names the procedures that do not pass yet. Plan unit D-2b writes their headers. The list can
only shrink: a listed procedure that passes or is gone fails the test, and so does an unlisted one that
does not pass. After the modules change, one command writes ``WAITING``, the counts in the engine record
and the new steps of the register:

    PYTHONPATH=tools:tests .venv/bin/python tests/test_vba_declarations.py --write

It never changes or removes a registered step and never raises ``WAITING_MOST``.
"""
from __future__ import annotations

from collections.abc import Callable
import json
from pathlib import Path
import re
import sys
from textwrap import fill
import unittest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'tools'))

import law_sources
from test_docs_and_glossary import _anchors_in_markdown
from test_engine_step_names import REGISTER, names_a_function, registered_steps
from vba_declarations import QUALNAME, header_fields, header_findings, procedure_headers
import vba_modules

RECORD = ROOT / 'docs' / 'decisions' / 'engine-architecture.md'
COUNTS = re.compile(r'^- Counts: .*$', re.MULTILINE)
WAITING_MOST = 0
# Each module, then its procedures.
WAITING = """
"""


def waiting() -> set[str]:
    """Return the procedures of ``WAITING`` as ``Module.Procedure``."""
    names: set[str] = set()
    module = ''
    for word in WAITING.split():
        if word.endswith(':'):
            module = word[:-1]
        else:
            names.add(f'{module}.{word}')
    return names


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
    findings = header_findings(sources, steps, source_resolver())
    headers = {f'{module}.{name}': header for module, source in sources.items()
               for name, header in procedure_headers(source)}
    fields = {name: header_fields(header) for name, header in headers.items()}
    have = {field: sum(bool(found[field]) for found in fields.values()) for field in ('Rule', 'Source', 'Python')}
    bare = sum(not (found['Rule'] and found['Source']) for found in fields.values())
    silent = sum(bool(header) and header[0].partition(':')[0] in have for header in headers.values())
    return (f'- Counts: the {len(sources)} linted modules hold {len(headers)} procedures: {have["Rule"]} have a `Rule:` '
            f'line, {have["Source"]} a `Source:` line and {have["Python"]} a `Python:` line. {len(steps)} are registered '
            f'steps. {len(findings)} wait for plan unit D-2b: {bare} lack a `Rule:` or `Source:` line, and '
            f'{len(findings) - bare} have both but break another part of the rule, such as a `Python:` line that names '
            f'no function that exists. {silent} headers start with a field, so no line says what the procedure does: no '
            'test refuses that.')


def write() -> None:
    """Register the new steps, then write ``WAITING`` and the counts from the tree."""
    steps = registered_steps() if REGISTER.exists() else {}
    for module, source in tree_sources().items():
        for name, header in procedure_headers(source):
            fields = header_fields(header)
            named = fields['Python']
            if (fields['Rule'] and fields['Source'] and len(named) == 1 and QUALNAME.fullmatch(named[0])
                    and names_a_function(named[0])):
                steps.setdefault(f'{module}.{name}', named[0])
    REGISTER.write_text(json.dumps(steps, indent=2, sort_keys=True) + '\n', encoding='ascii')
    # A registered step never waits: its fault stays a failure.
    names = set(header_findings(tree_sources(), steps, source_resolver())) - set(steps)
    block = '\n'.join(fill(f'{module}: ' + ' '.join(name.partition('.')[2] for name in sorted(names)
                                                    if name.startswith(f'{module}.')), 118, subsequent_indent='    ')
                      for module in tree_sources() if any(name.startswith(f'{module}.') for name in names))
    path = Path(__file__)
    text = path.read_text(encoding='ascii')
    path.write_text(re.sub(r'(?<=^WAITING = """\n).*?(?=^""")', lambda match: f'{block}\n' if block else '', text,
                           count=1, flags=re.MULTILINE | re.DOTALL), encoding='ascii')
    record, found = COUNTS.subn(lambda match: counts(steps), RECORD.read_text(encoding='utf-8'))
    if found != 1:
        raise ValueError(f'The record needs one "- Counts:" line, found {found}.')
    RECORD.write_text(record, encoding='utf-8')
    print(f'{len(names)} wait ({WAITING_MOST} at most), {len(steps)} steps')
    print('added to the list:', *sorted(names - waiting()))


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


class RepositoryHeaderTests(unittest.TestCase):
    """The headers of the engine and harness modules."""

    def test_only_the_listed_procedures_wait_for_a_header(self) -> None:
        findings = header_findings(tree_sources(), registered_steps(), source_resolver())
        listed = waiting()
        self.assertEqual({name: said for name, said in findings.items() if name not in listed}, {},
                         'these need a full header')
        self.assertEqual(sorted(listed - set(findings)), [], 'these pass or are gone: take them out of WAITING')
        self.assertLessEqual(len(listed), WAITING_MOST, 'WAITING can only shrink')

    def test_the_record_counts_the_headers(self) -> None:
        self.assertEqual(COUNTS.findall(RECORD.read_text(encoding='utf-8')), [counts(registered_steps())])


if __name__ == '__main__':
    if sys.argv[1:] == ['--write']:
        write()
    else:
        unittest.main()

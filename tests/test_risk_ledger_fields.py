"""The ledger field registry: one name for every column of the annual sheets.

Invariants, written before the code:

1. The registry holds the 222 v1.7.0 fields of the five release sheets: Projection 86, Cash_Flow 49,
   Healthcare 32, Roth_Access 42 and Checks 13; from schema 2 (unit K-6a), 192 fields of
   the two sheets only the engine writes: Year_Policy 145 and Funding_Detail 47, with no
   v1.7.0 column; and from schema 4 (task cp4-l2a), 64 staged fields after those of their sheet:
   Projection 28, Healthcare 2 and Year_Policy 34 (``test_new_fields_inactive`` holds them).
   A sheet has one field a column and one column a field.
1b. Every text field of an engine sheet has a code table, and no release field has one; the
   funding tables are the funding walk's own register (``engine_funding_export``) and the
   state kinds are the kernel's (``EngineStatePolicy``'s ``SK_*``). Each table names its base,
   the code of its first text (``code_bases``): 1, except ``year_policy.state_kind``, whose
   codes are the kernel's own numbers from 0. A writer shows ``table[code - base]``.
2. A field's v1.7.0 column and header are row 4 of each of the twelve frozen v1.7.0 records,
   and every header in those rows is registered. The records hold no Checks sheet, so its 13
   fields are compared with the tracked workbook only.
3. A field's current column and header are row 4 of the workbook the tree authors, and every header
   there is registered. The tracked workbook is v1.7.0's, so it is held to the v1.7.0 view.
4. A name, its sheet and its v1.7.0 column never change: their digest is pinned here.
5. A name is its header under the one naming rule of ``tools/ledger_fields.py``.
6. ``tools/risk_engine/ledger.py`` and the VBA constants are a pure function of the registry;
   the committed Python file equals a fresh write.
7. No file under ``tools`` or ``tests`` gains a hand-written ledger coordinate. The census is a
   ratchet: ``tests/ledger_coordinate_census.json`` holds the most each file may have, a count
   may fall, and a rise or a new file fails unless the pin gives it a count and a reason. The
   counts the census began with never add up to more than ``CENSUS_START``.
8. Nothing that builds the workbook reads the registry: under ``tools`` only the generated
   constants and the engine's written view (``risk_engine.ledger_view``, unit K-6a), which builds
   no workbook, import it.

No test here starts LibreOffice or changes a workbook.
"""

from __future__ import annotations

import ast
import inspect
import io
import json
import re
from collections import Counter
from collections.abc import Mapping
from contextlib import redirect_stderr, redirect_stdout
from dataclasses import replace
from hashlib import sha256
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any
from unittest import TestCase, main
from unittest.mock import patch

from fresh_risk_fixture import published_workbook

import cp4_gate
import ledger_fields
import shared_state_baseline
from ledger_fields import Field
from risk_engine import ledger
from vba_declarations import RESERVED
from workbook_formulas import FormulaView
from xlsx_read import Workbook

ROOT = Path(__file__).resolve().parents[1]
RELEASE_COUNTS = {'Projection': 86, 'Cash_Flow': 49, 'Healthcare': 32, 'Roth_Access': 42, 'Checks': 13}
COUNTS = RELEASE_COUNTS | {'Projection': 114, 'Cash_Flow': 39, 'Healthcare': 34, 'Year_Policy': 179, 'Funding_Detail': 47}
# The hand-written coordinates counted when the census began (integration/1.8.0 at 464c026b); the pins never exceed it.
CENSUS_START = 597
# Name, sheet and v1.7.0 column of the 222 fields, the retired ones among them. A field added later has no v1.7.0
# column and is left out, so this value changes only if a v1.7.0 field is renamed or dropped from the registry.
V170_NAMES = '2447eb257d1c603e7451729e8817682b1b43c38e9e7d3f1a7513ffb08b606452'
# The naming rule: these parts of a header are rewritten, then every run of other characters
# becomes one underscore. The first three put the person first or name the count of plan years;
# the next two put the noun before a number, so that every name starts with a letter.
SPELLED_OUT = (
    ('Age You', 'primary age'), ('Age Sp.', 'spouse age'), ('Yr', 'plan year number'),
    ('401(k) deferrals', 'deferrals 401k'), ('72(t) SEPP payment', 'sepp 72t payment'),
    ('Payroll tax by earner', 'payroll tax'), ('contrib.', 'contribution'), ('a/c', 'account'), ('Fed ', 'federal '),
    (' std ', ' standard '), ('Non-SS', 'non social security'), ("today's $", 'todays dollars'),
    (' as % of ', ' to '), (' / ', ' to '),
    # Declared as "HSA contribution excess" in CP4. The heading says it in plain words and the name stays.
    ('amount not saved', 'contribution excess'),
    # Declared as "Employer unmade" in CP4. The heading says it in plain words and the name stays.
    ('Match not made', 'employer unmade'),
)
Rows = dict[str, dict[str, str]]
Cells = Mapping[str, object]


def named(header: str) -> str:
    """Return the field part of a name for a row-4 header, by the naming rule; a unit in brackets at its end is no part."""
    header = re.sub(r' \([^()]*\)$', '', header)
    for written, spelled in SPELLED_OUT:
        header = header.replace(written, spelled)
    return re.sub(r'[^a-z0-9]+', '_', header.lower()).strip('_')


def at(sheet: str, cell: str) -> str:
    """Join a sheet and a cell, so that this file writes no coordinate the census would count."""
    return f'{sheet}!{cell}'


def split(address: str) -> tuple[str, int]:
    """Split a cell address into its column letter and row number."""
    match = re.fullmatch(r'([A-Z]+)([0-9]+)', address)
    assert match is not None, address
    return match.group(1), int(match.group(2))


def header_row(cells: Cells) -> dict[str, str]:
    """Return the row-4 text of one sheet by column letter."""
    return {column: str(value) for address, value in cells.items()
            for column, row in (split(address),) if row == ledger_fields.HEADER_ROW}


def tracked_cells() -> dict[str, dict[str, object]]:
    """Read the saved cells of the five ledger sheets of the tracked workbook."""
    with Workbook(published_workbook()) as book:
        return {sheet: {cell.coordinate: cell.value for row in book[sheet].iter_rows() for cell in row
                        if cell.value is not None}
                for sheet in ledger_fields.RELEASE_SHEETS}


def reads_registry(path: Path) -> bool:
    """Say whether a Python file imports the registry or its generated constants."""
    modules = ('ledger_fields', 'risk_engine.ledger')
    for node in ast.walk(ast.parse(path.read_text())):
        if isinstance(node, ast.Import) and any(alias.name in modules for alias in node.names):
            return True
        if isinstance(node, ast.ImportFrom):
            module = node.module or ''
            if module in modules or (node.level > 0 and module == 'ledger'):
                return True
            package = module == 'risk_engine' or (node.level > 0 and not module)
            if package and any(alias.name == 'ledger' for alias in node.names):
                return True
    return False


def kind(value: object) -> str:
    """Say whether a saved value is text, a whole number or another number."""
    if isinstance(value, str) and value.lstrip('-').startswith('0x'):
        value = float.fromhex(value)
    if isinstance(value, str):
        return 'text'
    assert isinstance(value, (int, float)) and not isinstance(value, bool), value
    return 'integer' if float(value).is_integer() else 'number'


class RegistryTests(TestCase):
    """The registry file agrees with the frozen records and the tracked workbook."""

    @classmethod
    def setUpClass(cls) -> None:
        """Load the registry, the twelve records and the tracked workbook once."""
        cls.every = ledger_fields.load()
        cls.fields = tuple(field for field in cls.every if field.v170_column)
        cls.gone, cls.frozen = ledger_fields.retired(), ledger_fields.v170()
        cls.records = {case.name: shared_state_baseline.read(case) for case in shared_state_baseline.CASES}
        cls.tracked = tracked_cells()

    def test_the_registry_holds_every_field_of_the_seven_sheets(self) -> None:
        """Invariant 1: 242 release fields, 212 of them v1.7.0's and 30 new, and 226 engine fields, in order; ten v1.7.0 fields are retired."""
        self.assertEqual(dict(Counter(field.sheet for field in self.every)), COUNTS)
        self.assertEqual((len(self.fields), len(self.gone), len(self.frozen), len(self.every)), (212, 10, 222, 468))
        self.assertEqual(ledger_fields.problems(self.every), [])
        self.assertEqual([field.v170_column for field in self.every if field.sheet in ledger_fields.ENGINE_SHEETS],
                         [''] * 226)
        self.assertEqual({field.name for field in self.every if field.sheet in ledger_fields.RELEASE_SHEETS} -
                         {field.name for field in self.fields},
                         {name for name in ledger_fields.staged() if not name.startswith('year_policy.')}
                         | {'projection.senior_deduction'} | {f'projection.rmd_start_age_{name}' for name in ('statutory', 'used', 'basis')}
                         | {f'healthcare.hsa_qualified_{name}_portion' for name in ('budget', 'ltc')}
                         | {f'projection.surcharge_tier_{name}' for name in ('primary', 'spouse')}
                         | {'projection.surcharge_magi_used', 'projection.surcharge_lookback_status'}
                         | {f'projection.{name}_{person}' for name in ('deferral_excess', 'employer_unmade', 'contribution_status')
                            for person in ('primary', 'spouse')}
                         | {f'projection.hsa_contribution_{name}' for name in ('excess', 'status')}
                         | {f'projection.benefit_{name}' for name in ('index_primary', 'index_spouse', 'gross_primary', 'gross_spouse',
                                                                      'gross_total', 'withheld_primary', 'withheld_spouse',
                                                                      'withheld_total', 'received_primary', 'received_spouse',
                                                                      'timing_status_primary', 'timing_status_spouse')})
        order = [(ledger_fields.SHEETS.index(field.sheet), field.index) for field in self.every]
        self.assertEqual(order, sorted(order))
        for sheet, count in COUNTS.items():
            self.assertEqual([field.index for field in self.every if field.sheet == sheet], list(range(1, count + 1)))

    def test_the_engine_sheets_keep_the_unit_rule_and_their_code_tables(self) -> None:
        """Invariant 1b: the type follows the unit, and the code tables are the walk's and the policy's own."""
        import engine_funding_export
        from risk_engine.funding import LEGAL_KINDS
        for field in self.every:
            if field.sheet in ledger_fields.ENGINE_SHEETS:
                with self.subTest(field=field.name):
                    self.assertEqual(field.type == 'integer', field.unit in ('age', 'year', 'count', 'flag'))
        tables = ledger_fields.codes()
        self.assertEqual(sorted(tables), sorted(field.name for field in self.every
                                                if field.sheet in ledger_fields.ENGINE_SHEETS and field.type == 'text'))
        self.assertEqual(tables, ledger.CODES)
        rules = tables['funding_detail.review_rule']
        self.assertEqual({rule: rules.index(rule) + 1 for rule in rules}, engine_funding_export.WALK_RULES)
        self.assertEqual(len(tables['funding_detail.review_detail']), len(engine_funding_export.WALK_DETAILS))
        self.assertEqual(sorted(code for _, code in engine_funding_export.WALK_DETAILS),
                         list(range(1, len(engine_funding_export.WALK_DETAILS) + 1)))
        self.assertEqual(tables['funding_detail.legal_kind'], LEGAL_KINDS)
        # The state kinds are EngineStatePolicy's SK_* constants, by name, from base 0; every other table is from 1.
        bases = ledger_fields.code_bases()
        self.assertEqual(bases, {**dict.fromkeys(tables, 1), 'year_policy.state_kind': 0})
        self.assertEqual(ledger.CODE_BASES, bases)
        policy = (ROOT / 'tools' / 'vba' / 'engine' / 'EngineStatePolicy.bas').read_text(encoding='utf-8')
        kernel = {name: int(value) for name, value in re.findall(r'^Public Const SK_(\w+) As Long = (\d+)', policy, re.M)}
        named = {'NONE': 'none', 'CALIFORNIA': 'California', 'KANSAS': 'Kansas', 'OREGON': 'Oregon',
                 'MISSOURI': 'Missouri', 'KANSAS_CANDIDATE': 'Kansas candidate'}
        self.assertEqual(set(kernel), set(named))
        for name, number in kernel.items():
            self.assertEqual(tables['year_policy.state_kind'][number - bases['year_policy.state_kind']], named[name])
        self.assertEqual(tables['year_policy.state_kind'], ('none', 'California', 'Kansas', 'Oregon', 'Missouri',
                                                            'Kansas candidate'))
        self.assertEqual(ledger_fields.base_problems(tables, {**bases, 'year_policy.state_kind': 2}),
                         ['code_bases: year_policy.state_kind must be 0 or 1'])
        self.assertEqual(ledger_fields.base_problems(tables, {name: 1 for name in tables if name != 'funding_detail.status'}),
                         ['code_bases must name a base for each code table and nothing else'])
        broken = [replace(field, name='funding_detail.extra', header='Extra', column='AV', index=48, unit='text', type='text')
                  for field in self.every if field.name == 'funding_detail.status']
        self.assertEqual(ledger_fields.code_problems([*self.every, *broken], dict(tables)),
                         ['codes: funding_detail.extra is text on an engine sheet and has no code table'])
        self.assertEqual(ledger_fields.code_problems(self.every, {**tables, 'projection.phase': ('Working',)}),
                         ['codes: projection.phase is on a release sheet, which keeps its texts'])
        self.assertEqual(ledger_fields.code_problems(self.every, {**tables, 'funding_detail.year': ('a', 'a')}),
                         ["codes: 'funding_detail.year' is not a text field", 'codes: funding_detail.year must list unique ASCII texts'])

    def test_the_release_fields_are_the_five_sheets(self) -> None:
        """Invariant 1 for the v1.7.0 fields: 222 on the five release sheets, first in sheet and column order."""
        self.assertEqual(dict(Counter(item.sheet for item in self.frozen)), RELEASE_COUNTS)
        self.assertEqual(len(self.frozen), 222)
        self.assertEqual(ledger_fields.problems(self.fields), [])
        order = [(ledger_fields.SHEETS.index(field.sheet), field.index) for field in self.fields]
        self.assertEqual(order, sorted(order))
        for sheet, count in RELEASE_COUNTS.items():
            self.assertEqual([ledger_fields.column_index(item.column) for item in self.frozen if item.sheet == sheet],
                             list(range(1, count + 1)))

    def test_v170_columns_and_headers_are_row_4_of_the_twelve_frozen_records(self) -> None:
        """Invariant 2: each record's row 4 is the registry's v1.7.0 view, in both directions."""
        self.assertEqual(len(self.records), 12)
        recorded = [field for field in self.fields if field.sheet != 'Checks']
        compared = 0
        for name, sheets in self.records.items():
            with self.subTest(record=name):
                self.assertEqual(sorted(sheets), sorted(set(ledger_fields.RELEASE_SHEETS) - {'Checks'}))
                rows = {sheet: header_row(cells) for sheet, cells in sheets.items()}
                self.assertEqual(ledger_fields.header_problems(recorded, rows, v170=True, source=name, gone=self.gone), [])
                compared += sum(map(len, rows.values()))
        # 209 headers in each of twelve records; the 13 Checks fields are in no record.
        self.assertEqual((compared, sum(item.sheet == 'Checks' for item in self.frozen)), (12 * 209, 13))

    def test_current_columns_and_headers_are_row_4_of_the_tracked_workbook(self) -> None:
        """Invariant 3: the tracked workbook, still v1.7.0, holds the 222 v1.7.0 headers, and none has moved but on Cash_Flow."""
        rows = {sheet: header_row(cells) for sheet, cells in self.tracked.items()}
        self.assertEqual(sum(map(len, rows.values())), 222)
        # The tracked workbook is the only frozen source for Checks.
        self.assertEqual(ledger_fields.header_problems(self.every, rows, v170=True, source='tracked', gone=self.gone), [])
        still = [sheet for sheet in ledger_fields.RELEASE_SHEETS if sheet != 'Cash_Flow']
        self.assertEqual(ledger_fields.header_problems(self.fields, rows, v170=False, source='tracked', sheets=still), [])

    def test_current_columns_and_headers_are_row_4_of_the_authored_workbook(self) -> None:
        """Invariant 3: row 4 of the seven ledger sheets this tree authors is the registry's current view, both ways."""
        with FormulaView(cp4_gate.authored()) as view:
            rows = {sheet: header_row({address: cell.value for address, cell in view.sheet(sheet).items() if cell.value is not None})
                    for sheet in ledger_fields.SHEETS}
        self.assertEqual({sheet: len(row) for sheet, row in rows.items()}, COUNTS)
        self.assertEqual(ledger_fields.header_problems(self.every, rows, v170=False, source='authored',
                                                       sheets=ledger_fields.SHEETS), [])

    def test_a_name_and_its_v170_column_never_change(self) -> None:
        """Invariant 4: the names, sheets and v1.7.0 columns of the v1.7.0 fields are pinned."""
        lines = [f'{item.name}\t{item.sheet}\t{item.column}' for item in self.frozen]
        self.assertEqual(len(lines), 222)
        self.assertEqual(sha256('\n'.join(lines).encode('ascii')).hexdigest(), V170_NAMES)

    def test_each_name_is_its_header_under_the_naming_rule(self) -> None:
        """Invariant 5: a name is the sheet in lower case, a dot and the header spelled out."""
        for field in (*self.every, *self.gone):
            with self.subTest(field=field.name):
                self.assertEqual(field.name, f'{field.sheet.lower()}.{named(field.header)}')
        used = {written for written, _ in SPELLED_OUT for field in self.every if written in field.header}
        self.assertEqual(used, {written for written, _ in SPELLED_OUT}, 'every rewrite of the rule is in use')

    def test_each_type_and_unit_fits_the_saved_values(self) -> None:
        """A text field holds only text, a whole-number field only whole numbers, a number field no text."""
        allowed = {'text': {'text'}, 'integer': {'integer'}, 'number': {'integer', 'number'}}
        books = dict(self.records) | {'tracked': self.tracked}
        checked = 0
        for item in self.frozen:
            field = item.field
            seen: Counter[str] = Counter()
            for cells in books.values():
                for row in range(ledger_fields.FIRST_ROW, ledger_fields.LAST_ROW + 1):
                    value = cells.get(item.sheet, {}).get(f'{item.column}{row}')
                    if value is not None and value != '':
                        seen[kind(value)] += 1
            with self.subTest(field=item.name):
                self.assertTrue(seen, 'a field has saved values to compare')
                self.assertLessEqual(set(seen), allowed[field.type], dict(seen))
                self.assertEqual(field.type == 'integer', field.unit in ('age', 'year', 'count', 'flag'))
            checked += sum(seen.values())
        self.assertGreater(checked, 100_000)

    def test_each_broken_rule_is_named(self) -> None:
        """``problems`` names a bad name, sheet, unit, type, writer, column, header and each duplicate."""
        first, second = self.fields[8], self.fields[9]
        cases = {
            'a name is': replace(first, name='projection.Gross Wages'),
            'projection.401k_deferrals: a name is': replace(first, name='projection.401k_deferrals'),
            'a name is the sheet': replace(first, name='cash_flow.gross_wages'),
            'unknown sheet': replace(first, sheet='Summary', name='summary.gross_wages'),
            'unknown unit': replace(first, unit='dollars'),
            'unknown type': replace(first, type='float'),
            'unknown writer': replace(first, written_by='quote'),
            'disagree': replace(first, index=first.index + 1),
            'is not a column letter': replace(first, v170_column='9'),
            'must be ASCII text': replace(first, header=''),
            'both be text or neither': replace(first, unit='text'),
            'name projection.deferrals_401k is used 2 times': replace(first, name=second.name),
            'constant PROJECTION_DEFERRALS_401K is used 2 times': replace(first, name=second.name),
            f'column {at("Projection", "J")} is used 2 times': replace(first, column='J', index=10),
            f'v1.7.0 column {at("Projection", "J")} is used 2 times': replace(first, v170_column='J'),
            'header Projection: 401(k) deferrals is used 2 times': replace(first, header=second.header),
        }
        for message, broken in cases.items():
            with self.subTest(message=message):
                found = ledger_fields.problems([broken, *self.fields[9:]])
                self.assertTrue(any(message in problem for problem in found), found)
        later = replace(first, name='projection.added_later', column='CI', index=87, v170_column='', header='Added later')
        self.assertEqual(ledger_fields.problems([*self.fields, later]), [])

    def test_a_stale_header_row_is_named(self) -> None:
        """``header_problems`` names a moved field, a changed header, an unregistered one and a missing sheet."""
        rows: Rows = {sheet: header_row(cells) for sheet, cells in self.tracked.items()}

        def found(changed: Rows, *, v170: bool = True) -> list[str]:
            """Compare the registry with changed header rows."""
            return ledger_fields.header_problems(self.fields, changed, v170=v170, source='case', gone=self.gone)

        self.assertEqual(found(rows), [])
        shifted = found(rows, v170=False)
        # The columns of today against the v1.7.0 workbook: ten hold another field there, and ten have none.
        self.assertEqual(len(shifted), 20)
        self.assertEqual(shifted[0], f"case: {at('Cash_Flow', 'AD4')} is 'Cash balance error', not 'Pay after pre-tax savings' "
                                   '(cash_flow.pay_after_pre_tax_savings)')

        renamed = rows | {'Projection': rows['Projection'] | {'I': 'Pay'}}
        self.assertEqual(found(renamed),
                         [f"case: {at('Projection', 'I4')} is 'Pay', not 'Gross wages' (projection.gross_wages)"])
        extra = rows | {'Checks': rows['Checks'] | {'N': 'New check'}}
        self.assertEqual(found(extra), [f"case: {at('Checks', 'N4')} 'New check' is not in the registry"])
        short = rows | {'Checks': {column: text for column, text in rows['Checks'].items() if column != 'M'}}
        self.assertEqual(found(short), [f'case: checks.taxable_basis_reconciliation has no header at {at("Checks", "M4")}'])
        self.assertEqual(found({sheet: row for sheet, row in rows.items() if sheet != 'Checks'}),
                         ['case: no Checks sheet for 13 registered fields'])
        # A field that moved keeps its v1.7.0 column: the old record still matches, the new workbook must too.
        moved = [replace(field, column='CI', index=87) if field.name == 'projection.gross_wages' else field
                 for field in self.fields]
        self.assertEqual(ledger_fields.header_problems(moved, rows, v170=True, source='case', gone=self.gone), [])
        self.assertEqual(len(ledger_fields.header_problems(moved, rows, v170=False, source='case')), 2 + len(shifted))

    def test_a_registry_file_that_breaks_a_rule_does_not_load(self) -> None:
        """``load`` refuses a wrong layout row, a missing key and a broken field, naming each."""
        record = json.loads(ledger_fields.REGISTRY.read_text())
        with TemporaryDirectory() as temporary:
            path = Path(temporary) / 'ledger_fields.json'
            for message, change in (
                ('header_row is 3, not 4', lambda r: r.update(header_row=3)),
                ('field 1 must hold exactly the text keys', lambda r: r['fields'][0].pop('unit')),
                ('codes must be an object of code tables', lambda r: r.pop('codes')),
                ('schema is 1, not 5', lambda r: r.update(schema=1)),
                ("column 'a' is not a column letter", lambda r: r['fields'][0].update(column='a')),
                ('unknown writer', lambda r: r['fields'][0].update(written_by='quote')),
            ):
                broken = json.loads(json.dumps(record))
                change(broken)
                path.write_text(json.dumps(broken))
                with self.subTest(message=message), self.assertRaisesRegex(ValueError, re.escape(message)):
                    ledger_fields.load(path)


    def test_a_retired_field_keeps_its_v170_address(self) -> None:
        """A column taken away stays known by its old name and place, with the field that holds its value; a broken entry is refused."""
        record = json.loads(ledger_fields.REGISTRY.read_text(encoding='ascii'))
        gone = next(entry for entry in record['fields'] if entry['name'] == 'healthcare.year')
        kept = {key: gone[key] for key in ('name', 'sheet', 'v170_column', 'header', 'unit', 'type')} | {'now': 'roth_access.year'}
        record['fields'].remove(gone)
        before = [(item.name, item.sheet, item.column, item.header) for item in ledger_fields.v170()]
        self.assertEqual(len(before), 222)
        cases: tuple[tuple[Any, str], ...] = (
            (None, 'retired must be a list of v1.7.0 fields'),
            ([{**kept, 'now': 'checks.nothing'}], "'checks.nothing', which is not a v1.7.0 field"),
            ([{**kept, 'now': 'projection.rmd_start_age_used'}], 'which is not a v1.7.0 field'),
            ([{**kept, 'now': 'healthcare.primary_age'}], 'which has another header, unit or type'),
            ([{**kept, 'type': 'number'}], 'which has another header, unit or type'),
            ([{**kept, 'v170_column': 'B'}], f'v1.7.0 column {at("Healthcare", "B")} is used 2 times'),
            ([{**kept, 'v170_column': '9'}], "'9' is not a column letter"),
            ([kept, {**kept, 'v170_column': 'BB'}], 'name healthcare.year is used 2 times'),
            ([{**kept, 'name': 'healthcare.primary_age'}], 'healthcare.primary_age is a field of the registry'),
            ([{**kept, 'name': 'checks.other'}], 'checks.other is not named by the rule'),
            ([{**kept, 'sheet': 'Year_Policy', 'name': 'year_policy.other'}], 'is not on a sheet of v1.7.0'),
            ([{key: value for key, value in kept.items() if key != 'now'}], 'must hold exactly the text keys'))
        with TemporaryDirectory() as temporary:
            path = Path(temporary) / 'ledger_fields.json'
            others = [entry for entry in record['retired']]
            path.write_text(json.dumps(record | {'retired': [*others, kept]}), encoding='ascii')
            self.assertNotIn('healthcare.year', {field.name for field in ledger_fields.load(path)})
            after = ledger_fields.v170(path)
            self.assertEqual([(item.name, item.sheet, item.column, item.header) for item in after], before)
            self.assertEqual({item.field.name for item in after if item.name == 'healthcare.year'}, {'roth_access.year'})
            for changed, message in cases:
                path.write_text(json.dumps(record | {'retired': changed if changed is None else [*others, *changed]}), encoding='ascii')
                with self.subTest(message=message), self.assertRaisesRegex(ValueError, re.escape(message)):
                    ledger_fields.load(path)
            path.write_text(json.dumps({key: value for key, value in record.items() if key != 'retired'}), encoding='ascii')
            with self.assertRaisesRegex(ValueError, 'retired must be a list'):
                ledger_fields.load(path)


class GeneratedTests(TestCase):
    """The generated constants are a fresh, complete write of the registry."""

    @classmethod
    def setUpClass(cls) -> None:
        """Load the registry once."""
        cls.fields = ledger_fields.load()
        cls.release = tuple(field for field in cls.fields if field.sheet in ledger_fields.RELEASE_SHEETS)

    def test_the_committed_constants_are_fresh(self) -> None:
        """Invariant 6: the committed file equals a fresh write and ``--check`` passes."""
        self.assertEqual(ledger_fields.GENERATED.read_text(), ledger_fields.emit(self.fields))
        self.assertFalse(ledger_fields.stale())
        self.assertEqual(ledger_fields.main(['--check']), 0)

    def test_a_hand_edit_or_a_registry_change_makes_the_constants_stale(self) -> None:
        """``--check`` fails after a hand edit, a missing file or a registry change, and a write repairs it."""
        with TemporaryDirectory() as temporary:
            registry, generated = Path(temporary) / 'ledger_fields.json', Path(temporary) / 'ledger.py'
            registry.write_text(ledger_fields.REGISTRY.read_text())
            self.assertTrue(ledger_fields.stale(registry, generated))
            generated.write_text(ledger_fields.emit(self.fields))
            self.assertFalse(ledger_fields.stale(registry, generated))
            generated.write_text(generated.read_text().replace("'Projection', 'I', 'I', 9", "'Projection', 'J', 'I', 9"))
            self.assertTrue(ledger_fields.stale(registry, generated))
            errors = io.StringIO()
            module = Path(temporary) / 'EngineLedgerFields.bas'
            with patch.object(ledger_fields, 'GENERATED', generated), patch.object(ledger_fields, 'VBA_GENERATED', module):
                with redirect_stderr(errors):
                    self.assertEqual(ledger_fields.main(['--check']), 1)
                self.assertIn('ledger.py is stale', errors.getvalue())
                self.assertEqual(ledger_fields.main([]), 0)
                self.assertEqual(ledger_fields.main(['--check']), 0)
                self.assertEqual(module.read_text(encoding='ascii'), ledger_fields.emit_vba(self.fields))
                for mutation in ('missing', 'field', 'label'):
                    with self.subTest(mutation=mutation):
                        if mutation == 'missing':
                            module.unlink()
                        else:
                            source = module.read_text()
                            wrong = source.replace('PROJECTION_GROSS_WAGES As Long = 9', 'PROJECTION_GROSS_WAGES As Long = 8')
                            if mutation == 'label':
                                wrong = source.replace('Funded|Unfunded', 'Unfunded|Funded')
                            self.assertNotEqual(wrong, source)
                            module.write_text(wrong)
                        with redirect_stderr(errors):
                            self.assertEqual(ledger_fields.main(['--check']), 1)
                        self.assertIn('EngineLedgerFields.bas is stale', errors.getvalue())
                        self.assertEqual(ledger_fields.main([]), 0)
                        self.assertEqual(ledger_fields.main(['--check']), 0)
            self.assertEqual(generated.read_text(), ledger_fields.GENERATED.read_text())
            generated.write_text(ledger_fields.emit(self.fields))
            alternate = json.loads(registry.read_text())
            alternate['code_bases']['year_policy.state_kind'] = 1
            alternate['codes']['funding_detail.status'][0] = 'Paid'
            registry.write_text(json.dumps(alternate))
            revised = ledger_fields.emit_vba(self.fields, path=registry)
            self.assertIn('YEAR_POLICY_STATE_KIND_CODE_BASE As Long = 1', revised)
            self.assertIn('Paid|Unfunded|Needs review', revised)
            self.assertTrue(ledger_fields.stale(registry, generated))
            registry.write_text(ledger_fields.REGISTRY.read_text().replace('"Gross wages"', '"Pay"'))
            self.assertTrue(ledger_fields.stale(registry, generated))

    def test_the_python_constants_hold_every_field(self) -> None:
        """One constant a field, ``BY_NAME`` by name and ``COLUMNS`` from the left of each sheet."""
        self.assertEqual(list(ledger.BY_NAME.values()), list(self.fields))
        self.assertEqual(list(ledger.COLUMNS), list(ledger_fields.SHEETS))
        for sheet, fields in ledger.COLUMNS.items():
            self.assertEqual(fields, tuple(field for field in self.fields if field.sheet == sheet))
        for field in self.fields:
            self.assertIs(getattr(ledger, ledger_fields.constant(field.name)), ledger.BY_NAME[field.name])
        self.assertIsInstance(ledger.PROJECTION_GROSS_WAGES, Field)
        self.assertEqual((ledger.PROJECTION_GROSS_WAGES.column, ledger.PROJECTION_GROSS_WAGES.index), ('I', 9))
        self.assertEqual((ledger.HEADER_ROW, ledger.FIRST_ROW, ledger.LAST_ROW), (4, 5, 130))

    def test_conversion_fields_and_occupied_rows(self) -> None:
        """One blank separator, a repeated 22-column grid and 26 registered single values."""
        fields = ledger_fields.comparison_fields()
        self.assertEqual(len(fields), 48)
        self.assertEqual([f.name.partition('.')[2] for f in fields[:22]], [
            'requested', 'modeled', 'status', 'agi', 'aca_magi', 'poverty_ratio', 'taxable_ss', 'taxable_draw',
            'traditional_draw', 'roth_draw', 'premium_credit', 'net_healthcare', 'federal_regular', 'amt', 'niit',
            'state_tax', 'current_tax', 'shortfall', 'tax_and_net_healthcare', 'cost_change', 'incremental_rate',
            'traditional_left'])
        self.assertEqual([(f.column, f.row) for f in fields],
                         [(col, row) for row, n in ((0, 22), (58, 8), (59, 18))
                          for col in 'ABCDEFGHIJKLMNOPQRSTUV'[:n]])
        for f in fields:
            for row in (4, 5, 55, 56, 57, 58, 59, 60, 130):
                if (row == f.row if f.row else row in (4, 5, 55, 57)):
                    self.assertEqual(ledger_fields.ref(f.name, row), at("'Conversion Detail'", f'${f.column}${row}'))
                else:
                    with self.assertRaises(ValueError):
                        ledger_fields.ref(f.name, row)
        self.assertEqual([f.name for f in fields[22:30]], ['conversion_detail.' + k for k in (
            'projection_row', 'year', 'age', 'upper_bound', 'largest_shown', 'spacing', 'grid_outcome', 'custom_outcome')])
        self.assertEqual([f.name for f in fields[30:]], [f'conversion_detail.{section}_{key}'
                         for section in ('active', 'custom', 'change') for key in ('modeled', 'current_tax', 'premium_credit',
                         'tax_and_net_healthcare', 'shortfall', 'withdrawals')])

    def test_conversion_slots_with_collisions_or_a_filled_separator_are_invalid(self) -> None:
        """No two comparison values can occupy the same cell or use the same name."""
        with TemporaryDirectory() as temp:
            path = Path(temp) / 'broken.json'
            for mutate in (lambda s: s.update(first_row=6), lambda s: s.update(last_row=130),
                           lambda s: s['cells'][0].update(row=56), lambda s: s['cells'].pop(),
                           lambda s: s['columns'][0].update(column='B'),
                           lambda s: s['columns'][0].update(name=s['cells'][0]['name'])):
                record = json.loads(ledger_fields.REGISTRY.read_text())
                mutate(record['sheet_rows']['Conversion Detail'])
                path.write_text(json.dumps(record))
                with self.assertRaises(ValueError):
                    ledger_fields.load(path)

    def test_the_vba_constants_are_valid_and_complete(self) -> None:
        """Each field is one ASCII ``Public Const`` with a legal, unique VBA name and its column number."""
        source = ledger_fields.emit_vba(self.fields)
        self.assertTrue(source.isascii())
        self.assertTrue(source.startswith('Attribute VB_Name = "EngineLedgerFields"\nOption Explicit\n'))
        constants = dict(re.findall(r'^Public Const ([A-Za-z0-9_]+) As Long = ([0-9]+)$', source, re.MULTILINE))
        texts = dict(re.findall(r'^Public Const ([A-Za-z0-9_]+) As String = "([^"]*)"$', source, re.MULTILINE))
        self.assertEqual(source.count('Public Const'), len(constants) + len(texts))
        expected = {ledger_fields.constant(field.name): str(field.index) for field in self.fields}
        expected |= {'LEDGER_HEADER_ROW': '4', 'LEDGER_FIRST_ROW': '5', 'LEDGER_LAST_ROW': '130'}
        self.assertEqual(texts, {f'{ledger_fields.constant(name)}_CODES': '|'.join(table)
                                 for name, table in ledger_fields.codes().items()})
        expected |= {f'{ledger_fields.constant(name)}_CODE_BASE': str(base)
                     for name, base in ledger_fields.code_bases().items()}
        expected |= {'FLOW_AT': '114', 'CARE_AT': '153', 'ROTH_AT': '187', 'CHECKS_AT': '229',
                     'POLICY_AT': '242', 'DETAIL_AT': '421', 'LEDGER_WIDTH': '468'}
        expected |= {'LEDGER_CONVERSION_FIRST_ROW': '5', 'LEDGER_CONVERSION_LAST_ROW': '59',
                     'LEDGER_CONVERSION_BLANK_ROW': '56', 'LEDGER_CONVERSION_CUSTOM_ROW': '57'}
        for field in ledger_fields.comparison_fields():
            symbol = ledger_fields.constant(field.name)
            expected[symbol] = str(ledger_fields.column_index(field.column))
            if field.row:
                expected[symbol + '_ROW'] = str(field.row)
        self.assertEqual(constants, expected)
        self.assertEqual(len({name.lower() for name in [*constants, *texts]}), 471 + 6 + 6 + 7 + 78, 'VBA names ignore case')
        for name in [*constants, *texts]:
            self.assertRegex(name, r'^[A-Z][A-Z0-9_]{0,254}$')
            self.assertNotIn(name.lower(), RESERVED)
        self.assertLessEqual(max(map(len, source.splitlines())), 1023)

    def test_a_report_reference_comes_from_the_name(self) -> None:
        """``ref`` gives the absolute cell of a field and refuses an unknown name or row."""
        self.assertEqual(ledger_fields.ref('projection.gross_wages', 6), at('Projection', '$I$6'))
        self.assertEqual(ledger_fields.ref('checks.reconciliation', 130), at('Checks', '$J$130'))
        for field in self.fields:
            self.assertEqual(ledger_fields.ref(field.name, 5), f'{field.sheet}!${field.column}$5')
        with self.assertRaises(KeyError):
            ledger_fields.ref('projection.wages', 6)
        outside: list[Any] = [3, 131, True, 6.0]
        for row in outside:
            with self.subTest(row=row), self.assertRaises(ValueError):
                ledger_fields.ref('projection.gross_wages', row)

    def test_the_command_prints_and_rejects(self) -> None:
        """``--names`` lists all 516 fields, ``--vba`` the module, and an unknown option is refused."""
        for option, lines in (('--names', 516), ('--vba', len(ledger_fields.emit_vba(self.fields).splitlines()))):
            output = io.StringIO()
            with redirect_stdout(output):
                self.assertEqual(ledger_fields.main([option]), 0)
            self.assertEqual(len(output.getvalue().splitlines()), lines)
        with redirect_stderr(io.StringIO()):
            self.assertEqual(ledger_fields.main(['--write']), 2)
        output, before = io.StringIO(), ledger_fields.CENSUS.read_bytes()
        with redirect_stdout(output):
            self.assertEqual(ledger_fields.main(['--census']), 0)
        self.assertIn('hand-written ledger coordinates in', output.getvalue())
        self.assertIn('Conversion Detail: 1210 slots, 1170 field positions, 40 reserved blanks', output.getvalue())
        self.assertEqual(ledger_fields.CENSUS.read_bytes(), before, 'the census command writes nothing')


class CensusTests(TestCase):
    """Hand-written ledger coordinates are counted, named by file and not allowed to grow."""

    def test_no_file_gains_a_hand_written_coordinate(self) -> None:
        """Invariant 7: every file is at or below its allowance, and no file is unlisted."""
        pinned = json.loads(ledger_fields.CENSUS.read_text())
        found = ledger_fields.coordinate_census()
        self.assertEqual(ledger_fields.census_problems(found['files'], pinned), [],
                         'use the registry name, or give the rise a count and a reason under "raised"')
        self.assertEqual((pinned['rule'], pinned['folders']), (ledger_fields.CENSUS_RULE, list(ledger_fields.CENSUS_FOLDERS)))
        self.assertEqual(found['total'], sum(found['files'].values()))
        self.assertEqual(set(found['not_text_by_suffix']), {'.gz'}, 'only the packed records are not read as text')
        for generated in ('tools/ledger_fields.py', 'tests/test_risk_ledger_fields.py', 'tools/risk_engine/ledger.py'):
            self.assertNotIn(generated, found['files'])
        print('\ncoordinate census: ' + ledger_fields.census_report(found, pinned).replace('\n', '; '))

    def test_the_counts_the_census_began_with_are_never_raised(self) -> None:
        """The pinned counts add up to no more than the census began with; anything above is a reasoned rise."""
        pinned = json.loads(ledger_fields.CENSUS.read_text())
        self.assertLessEqual(sum(pinned['files'].values()), CENSUS_START)
        self.assertTrue(all(type(count) is int and count > 0 for count in pinned['files'].values()))
        # Stage S2 and the reconcile ruling of 2026-12-16 add 17, each with its reason; the S4 reconciliation
        # (lead ruling of 2026-12-17) added 12, the cells its receipts and refusals printed, and unit K-5g
        # leaves 6 of them: the cells the refusals of test_risk_reconcile_shown_run.py print.
        # Schema 3 adds the 17 existing references to Conversion Detail now counted for the first time.
        # The transaction receipt also checks the warning above the retained comparison.
        # The engine cutover checks add 29 in nine test-side files: the reviewed link destinations and output
        # rectangles, and the cells that their refusals and reports print.
        # Unit K9-3 adds 2: the retired-step rows name the trial cells the old scripts read and no engine test holds.
        # Unit K9-4 takes 5 away: the Appendix index lost its links to five trial sheets. It also lowers the counts
        # the census began with by 88, to 508, in the 14 files that are deleted or no longer write a trial sheet.
        # Unit K9-5 lowers them by 13, to 495, in five files: one deleted with the formula model, and four that
        # no longer write or read a ledger formula and so have none left.
        # Task cp4-l2a adds 6: its declaration to the CP4 gate holds three output areas as they were and as they are.
        # Task cp5-h7-a adds 3: its audit record names the three checks of the 1954 owner that are now fixed.
        # Task cp5-c1 adds 9: its audit record and its test name the ledger cells of the four checks that are now fixed.
        # Task cp5-h5a adds 2: its audit record and its test name the check of the Medicare surcharge that is now fixed.
        # Task cp5-m1 adds 12: its audit record names the checks of the deduction for people of 65 or over that are now fixed.
        # Task cp5-h4-5 adds 2: its audit record names the two checks of HSA saving that are now fixed.
        # Task audit-close adds 20: its audit record names the checks that moved with earlier units and are now fixed.
        self.assertEqual(sum(rise['count'] for rise in pinned['raised'].values()), 231)
        self.assertEqual(sum(pinned['files'].values()), 495)
        self.assertEqual(sorted(pinned['raised']), sorted([
            'tests/cutover/navigation.py', 'tests/cutover/output_areas.py', 'tests/cutover/check_output_areas.py',
            'tests/cutover/check_audit_map.py', 'tests/cutover/check_example_values.py', 'tests/cutover/check_host_fields.py',
            'tests/cutover/check_shipped_ledger.py', 'tests/test_engine_cutover.py', 'tests/test_native_filing_bootstrap.py',
            'tests/cutover/dispositions.py', 'tests/cp4_declared_fields.py',
            'tests/product_context.py', 'tests/shown_verdict.py', 'tests/reader_refusal_census.json',
            'tests/product_faults.py', 'tests/test_product_faults.py',
            'tests/conversion_transaction.py', 'tests/phase2-fixtures.json', 'tests/test_decision_layout.py', 'tests/test_engine_conversion_workbook.py',
            'tools/conversion_context.py', 'tools/decision_layout.py', 'tools/report_layout.py',
            'tests/README.md', 'tests/engine_fixture_workbook.py', 'tests/golden/expected_moves/cp5-c1.json',
            'tests/golden/expected_moves/audit-close.json',
            'tests/golden/expected_moves/cp5-h4-1.json', 'tests/golden/expected_moves/cp5-h4-5.json', 'tests/golden/expected_moves/cp5-h5a.json', 'tests/golden/expected_moves/cp5-h7-a.json', 'tests/golden/expected_moves/cp5-m1.json', 'tests/golden/facts_reconciliation.json',
            'tests/precision_moves.py', 'tests/reference/short.json', 'tests/test_audit_cases.py', 'tests/test_engine_fixture.py',
            'tests/test_policy_c1.py', 'tests/test_policy_h5a.py', 'tests/test_risk_facts.py', 'tests/test_risk_reconcile_first_sale.py',
            'tests/test_risk_reconcile_shown_run.py',
            'tools/risk_engine/annual.py',
            'tools/risk_engine/facts.py',
            'tools/risk_engine/plan_inputs.py']))

    def test_the_ratchet_lets_a_count_fall_and_refuses_a_rise_or_a_new_file(self) -> None:
        """A lower count passes; one more, an unlisted file and a rise without a reason are each named."""
        reason = 'A reason long enough to say why the registry name cannot be used.'
        pinned = {'files': {'tools/a.py': 3, 'tests/b.py': 2}, 'raised': {'tests/b.py': {'count': 1, 'reason': reason},
                                                                         'tests/new.json': {'count': 4, 'reason': reason}}}
        self.assertEqual(ledger_fields.census_allowance(pinned), {'tools/a.py': 3, 'tests/b.py': 3, 'tests/new.json': 4})
        self.assertEqual(ledger_fields.census_problems({'tools/a.py': 3, 'tests/b.py': 3, 'tests/new.json': 4}, pinned), [])
        self.assertEqual(ledger_fields.census_problems({'tools/a.py': 1}, pinned), [])
        risen = ledger_fields.census_problems({'tools/a.py': 4, 'tests/b.py': 4, 'tests/other.py': 1}, pinned)
        self.assertEqual(len(risen), 3)
        self.assertIn('tools/a.py: 4 hand-written ledger coordinates, 3 allowed', risen)
        self.assertTrue(any('tests/other.py' in problem and 'does not list' in problem for problem in risen))
        for rise in ({'count': 1, 'reason': 'short'}, {'count': 0, 'reason': reason}, {'count': 1}, {'count': 1.0, 'reason': reason}):
            with self.subTest(rise=rise):
                unreasoned = {'files': {}, 'raised': {'tools/c.py': rise}}
                self.assertEqual(len(ledger_fields.census_problems({}, unreasoned)), 1)
        report = ledger_fields.census_report({'total': 1, 'files_with_coordinates': 1, 'not_text_by_suffix': {},
                                              'files': {'tools/a.py': 1}}, pinned)
        self.assertIn('tools/a.py has 1 of 3', report)

    def test_the_census_counts_each_written_form_and_nothing_else(self) -> None:
        """Each way of writing a sheet and column counts once; names, words and built references do not."""
        vba = 'Worksheets("{}").Range({})'
        counted = [
            at("'Conversion Detail'", '$C$57'), at('Projection', '$G$5'), at('Projection', 'BN6'), at("'Cash_Flow'", 'C6'), at('Projection', 'G{row}'),
            at('Healthcare', 'K'), at('Roth_Access', '$T$6:$T$130'), at('Checks', 'J'), at("'Checks'", 'N6'),
            vba.format('Projection', '"BH5"'), vba.format('Cash_Flow', '"$D$5"'),
        ]
        ignored = [
            at('Inputs', '$B$70'), at('Projection', '${column}$5'), at('Projection', '{column}6'), 'Projection sheet',
            at('Projection', 'Gross'), vba.format('Projection', 'ADDRESS'), at('Tax_Tables', 'A214'),
            "projection['BT']", at('Report_Data', '$Q$2'),
        ]
        with TemporaryDirectory() as temporary:
            root = Path(temporary)
            for folder in ('tools', 'tests', 'tools/.hidden', 'tests/__pycache__', 'docs'):
                (root / folder).mkdir(parents=True)
            (root / 'tools' / 'author.py').write_text('\n'.join(counted + ignored))
            (root / 'tests' / 'clean.py').write_text('\n'.join(ignored))
            (root / 'tests' / 'record.json').write_text(json.dumps({'cell': counted[0]}))
            (root / 'tests' / 'packed.gz').write_bytes(b'\x1f\x8b\xff\xfe')
            for skipped in ('tools/.hidden/a.py', 'tests/__pycache__/a.py', 'docs/a.md', 'tests/pin.json'):
                (root / skipped).write_text(counted[0])
            census = ledger_fields.coordinate_census(root, pin=root / 'tests' / 'pin.json')
            self.assertEqual(census['files'], {'tools/author.py': len(counted), 'tests/record.json': 1})
            self.assertEqual((census['total'], census['files_with_coordinates']), (12, 2))
            self.assertEqual(census['not_text_by_suffix'], {'.gz': 1})
            (root / 'tests' / 'clean.py').write_text(counted[1])
            self.assertEqual(ledger_fields.coordinate_census(root, pin=root / 'tests' / 'pin.json')['total'], 13)

    def test_nothing_that_builds_the_workbook_reads_the_registry(self) -> None:
        """Invariant 8: limit registry imports to the ledger and one candidate layout adapter."""
        readers = [str(path.relative_to(ROOT)) for path in sorted((ROOT / 'tools').rglob('*.py')) if reads_registry(path)]
        self.assertEqual(readers, ['tools/candidate_layout.py', 'tools/risk_engine/ledger.py',
                                   'tools/risk_engine/ledger_view.py'])
        adapter = ast.parse((ROOT / 'tools/candidate_layout.py').read_text())
        imports = {a.name for node in ast.walk(adapter) if isinstance(node, ast.Import) for a in node.names}
        self.assertEqual(imports, {'ledger_fields'})
        self.assertEqual({node.module for node in ast.walk(adapter) if isinstance(node, ast.ImportFrom)}, {'functools'})
        self.assertEqual({node.attr for node in ast.walk(adapter) if isinstance(node, ast.Attribute)},
                         {'HEADER_ROW', 'FIRST_ROW', 'LAST_ROW', 'SHEETS', 'load', 'sheet', 'column', 'header', 'name',
                          'comparison_fields', 'row', 'staged', 'v170_column', 'unit'})
        with TemporaryDirectory() as temporary:
            for line in ('import ledger_fields', 'from ledger_fields import ref', 'import risk_engine.ledger',
                         'from risk_engine import annual, ledger', 'from . import (\n    annual,\n    ledger,\n)',
                         'from .ledger import BY_NAME', 'from risk_engine.ledger import COLUMNS'):
                path = Path(temporary) / 'author.py'
                path.write_text(line + '\n')
                with self.subTest(line=line):
                    self.assertTrue(reads_registry(path))
            path.write_text('import json\nfrom risk_engine import annual\nledger = {}\n')
            self.assertFalse(reads_registry(path))


if __name__ == '__main__':
    main()

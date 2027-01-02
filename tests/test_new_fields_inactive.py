"""Staged ledger fields and law source blocks: placed in the workbook, used by no rule (tasks cp4-l2a and cp4-l2b).

A field is **staged** while the registry's ``staged`` map names the task that will activate it. It has a name,
a place, a unit and a type, and both engines leave it blank in every row. Its CP5 task takes it out of the map
in the change that writes it. Since task cp5-m1 nothing is staged: the map is empty, every field is written and
every block has a rule. The checks stay, and the controls plant a staged field (``PLANTED``) to show that they see one.

Invariants:

- F1. Registry schema 5: a field keeps its 8 keys, and ``staged`` maps a field name to a task id. A staged
  field is registered and has no v1.7.0 column. Here every one of them also comes after the last CP3 column
  of its sheet, and its task is in ``.devloop/tasks.json`` and is the one ``WRITTEN_BY_TASK`` lists. No key of
  the registry is repeated.
- F2. The 404 fields of CP3 keep their name, sheet and column. CP3 had 414. The tab cleanup took away ten columns of
  Cash_Flow that repeated Checks and moved the ten after them left, and nothing else.
- F3. Both engines write a staged field blank in every row of every plan. In Python the view holds ``None``
  and refuses a value; in VBA a generated procedure sets the cell kinds back to blank after ``RowKinds``
  has made each release sheet's columns numbers. ``EngineLedger`` sets a kind by a column's name only, or by a
  loop from 1 to a named column, so no other line can reach a staged place unseen.
- F4. The generated constants of both languages, and the writer's sheet areas, equal a fresh write.
- F5. The authored build shows each staged column: its header in row 4, "Not used yet" in row 3, and blank
  cells in rows 5 to 130. The ledger's grey rule keeps its CP3 area, and no formula of the workbook (cell,
  name, format, validation or chart) reads a staged column.

A **source block** is a table of law figures at the foot of ``Tax_Tables``, listed in ``tools/law_sources.py``:

- T1. Each block has an id, a range of its own at row 410 or below, a status, the task that will use it, and for
  each figure a source with its title, address and the day it was read. The authored sheet holds exactly the blocks.
- T2. The law cells of rows 1 to 265 and the state tax table keep every value and formula.
- T3. The figures agree with what the sources say of one another. A figure that could not be confirmed is blank and
  named. ``tests/law_block_check.py`` compares each figure with the reading of a second person.
- T4. Both engines read the blocks: a figure is a number or blank, and a text, a logical value, an error or a
  formula is refused. No formula, Python rule or VBA rule uses one.
- T5. Each figure has a place in the digest, of schema v8, and a segment of its own in the live context. A changed
  figure changes both and no result.
- T6. Each block says "Not used yet".

``policy_moves`` holds the other side: no figure, formula, literal or name moves but those a policy unit names.
"""

from __future__ import annotations

from collections import Counter
from collections.abc import Iterator, Mapping
from contextlib import closing
from dataclasses import replace
from fractions import Fraction
from functools import cache
from hashlib import sha256
import json
from pathlib import Path
import re
from tempfile import TemporaryDirectory
from typing import Any
from unittest import TestCase
from unittest.mock import patch
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree
from openpyxl import load_workbook

import contribution_policy
import cp4_gate as gate
import engine_context
import fund_overlay
import input_order
import law_sources
import ledger_fields
import ledger_layouts
from ledger_fields import Field
import precision_moves
import python_baseline
import python_baseline_model
import report_tables
import tab_cleanup
from risk_engine import ledger, ledger_view, scenario as reader
from risk_engine.plan_inputs import PlanInputs, _Book, load_plan_inputs
from risk_engine.scenario import Scenario, ScenarioError
from test_new_inputs_inactive import figures, payload_of
from workbook_formulas import Area, FormulaView, address_of, column_letter, references
from xlsx_values import sheet_parts

ROOT = Path(__file__).resolve().parents[1]
ENGINE = ROOT / 'tools' / 'vba' / 'engine'
X = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
CP3_WIDTHS = {'Projection': 86, 'Cash_Flow': 39, 'Healthcare': 32, 'Roth_Access': 42, 'Checks': 13,
              'Year_Policy': 145, 'Funding_Detail': 47}
STAGED_WIDTHS: dict[str, int] = {}
# The fields that were staged at CP4 and that a task has written since, in the registry's order.
WRITTEN = {
    'cp5-h7-a': (
        'projection.rmd_start_age_statutory projection.rmd_start_age_used projection.rmd_start_age_basis '
        'year_policy.rmd_divisor'
    ),
    'cp5-c1': 'healthcare.hsa_qualified_budget_portion healthcare.hsa_qualified_ltc_portion',
    'cp5-h5a': (
        'projection.surcharge_tier_primary projection.surcharge_tier_spouse year_policy.surcharge_floor_single_1 '
        'year_policy.surcharge_floor_single_2 year_policy.surcharge_floor_single_3 year_policy.surcharge_floor_single_4 '
        'year_policy.surcharge_floor_single_5 year_policy.surcharge_floor_joint_1 year_policy.surcharge_floor_joint_2 '
        'year_policy.surcharge_floor_joint_3 year_policy.surcharge_floor_joint_4 year_policy.surcharge_floor_joint_5 '
        'year_policy.surcharge_amount_1 year_policy.surcharge_amount_2 year_policy.surcharge_amount_3 '
        'year_policy.surcharge_amount_4 year_policy.surcharge_amount_5 year_policy.surcharge_base_year'
    ),
    'cp5-h5b': 'projection.surcharge_magi_used projection.surcharge_lookback_status',
    'cp5-h4-1': (
        'projection.deferral_excess_primary projection.deferral_excess_spouse projection.contribution_status_primary '
        'projection.contribution_status_spouse year_policy.deferral_limit year_policy.contribution_limits_base_year'
    ),
    'cp5-h4-2': 'year_policy.catch_up_limit year_policy.catch_up_60_63_limit',
    'cp5-h4-3': 'projection.employer_unmade_primary projection.employer_unmade_spouse year_policy.annual_additions_limit',
    'cp5-h4-4': 'year_policy.roth_catch_up_wage_threshold',
    'cp5-h4-5': (
        'projection.hsa_contribution_excess projection.hsa_contribution_status year_policy.hsa_self_only_limit '
        'year_policy.hsa_family_limit year_policy.hsa_catch_up_limit'
    ),
    'cp5-h1-2': (
        'projection.benefit_index_primary projection.benefit_index_spouse projection.benefit_gross_primary '
        'projection.benefit_gross_spouse projection.benefit_gross_total'
    ),
    'cp5-h1-4': (
        'projection.benefit_withheld_primary projection.benefit_withheld_spouse projection.benefit_received_primary '
        'projection.benefit_received_spouse projection.benefit_withheld_total projection.benefit_timing_status_primary '
        'projection.benefit_timing_status_spouse year_policy.earnings_test_exempt_below_fra '
        'year_policy.earnings_test_exempt_fra_year year_policy.earnings_test_base_year'
    ),
    'cp5-m1': (
        'projection.senior_deduction year_policy.senior_deduction_per_person year_policy.senior_phaseout_start_single '
        'year_policy.senior_phaseout_start_joint year_policy.senior_phaseout_rate '
        'year_policy.senior_deduction_qualified_count'
    ),
}
WRITTEN_NAMES = frozenset(name for names in WRITTEN.values() for name in names.split())
# The last column the grey rule for old results covers: the last one that is written.
GREYED_TO = {'Projection': 'DJ', 'Healthcare': 'AH', 'Year_Policy': 'FW'}
# Name, sheet and column of the 414 fields of CP3, a line each, in the registry's order, and of the 404 that are left.
CP3_FIELDS = 'cd4e54a6ee4c9d02d1255f043807b7b454e9ba220da72b8bd4f5459e2ce5a5b8'
CP3_FIELDS_LEFT = '9ca9f7b298f641d81302d08b147b22f0d6882f12bb8f09190cb54abfd3029042'
# The task that will write each staged field, held apart from the registry. A task takes its own fields out.
WRITTEN_BY_TASK: dict[str, str] = {}
# Two fields the controls stage again: the last column of each sheet that had one.
PLANTED = {'projection.senior_deduction': 'cp5-m1', 'year_policy.senior_deduction_qualified_count': 'cp5-m1'}
AREAS = {'Projection': '$A$5:$DJ$130', 'Cash_Flow': '$A$5:$AM$130', 'Healthcare': '$A$5:$AH$130', 'Roth_Access': '$A$5:$AP$130',
         'Checks': '$A$5:$M$130', 'Year_Policy': '$A$5:$FW$130', 'Funding_Detail': '$A$5:$AU$130'}
MARKER = 'Not used yet'
USED = {'contribution_limits': 'cp5-h4-1', 'medicare_surcharge': 'cp5-h5a', 'social_security_claim_factors': 'cp5-h1-3',
        'earnings_test_exempt': 'cp5-h1-4', 'senior_deduction': 'cp5-m1', 'rmd_start_age': 'cp5-h7-a', 'uniform_lifetime': 'cp5-h7-a'}  # The blocks a rule uses, with its task.
# The blocks in their order, with the count of figures of each, held apart from the registry.
FIGURES = {'contribution_limits': 20, 'medicare_surcharge': 45, 'social_security_claim_factors': 13, 'earnings_test_exempt': 2,
           'senior_deduction': 6, 'rmd_start_age': 11, 'uniform_lifetime': 1}
# What names the registry of the source blocks, or what a reader gives of them, in the source of either engine.
BLOCK_WORDS = (*law_sources.BLOCKS, 'law_sources', 'source_entries', 'LoadSources', 'Engine_In_Sources')
LAST_CP3_ROW = 407  # The last row of the state tax table.
# Every cell of Tax_Tables to row 407 as cp4-l2a left it: address, value and formula, a line each, in their order.
LAW_AND_STATE_CELLS = '5ed9d7c93b87fb520db616a2165ff30c6215509f305dfa6448b843b1e09749a4'
# What task cp5-h5a changed there, before and after: the amount CMS published, and that no plan year uses the 2026 table.
# Task cp6-u1 changed the note D76, which sent people to the hidden Inputs sheet. The tab cleanup then cleared the first three.
CORRECTED = {'C93': (446.4, 446.3),
             'A87': ('Medicare income surcharges · 2026', 'Medicare income surcharges · 2026 · not used by the plan'),
             'A181': ('Medicare income thresholds · Single · 2026', 'Medicare income thresholds · Single · 2026 · not used by the plan'),
             'D76': ('Used to estimate qualified dividends, including reinvested amounts, for NIIT. Change this assumption on Inputs.',
                     'Qualified dividends, including reinvested amounts, count for NIIT. Your own yield for a fund goes on Fund_List, column L.'),
             'A25': ('OBBBA senior deduction, per taxpayer 65+ (NOT modelled)', 'Deduction for age 65+, per person (for reference)'),
             'D25': ('Phases out 6% above $150,000 MAGI (MFJ). Excluded from the model - add manually if relevant.',
                     'The plan includes this deduction. It reads the amounts from the table further down this sheet.'),
             'A47': ('California excludes Social Security and taxes capital gains as ordinary income. The model adds back HSA contributions. '
                     'Annual California tax on HSA earnings is excluded; see README.',
                     'California excludes Social Security and taxes capital gains as ordinary income. The model adds back HSA contributions. '
                     'Annual California tax on HSA earnings is excluded.')}
PRIMARY = ('https://www.irs.gov/', 'https://www.cms.gov/', 'https://www.govinfo.gov/', 'https://www.congress.gov/',
           'https://www.law.cornell.edu/uscode/', 'https://www.law.cornell.edu/cfr/')
RECORD = ROOT / 'docs' / 'decisions' / 'engine-architecture.md'
# The tags whose text is a formula in a worksheet or chart part, beside a cell's own.
FORMULA_TAGS = ('formula', 'formula1', 'formula2', 'f')


def staged_fields() -> list[Field]:
    """Return the staged fields in the registry's order."""
    named = ledger_fields.staged()
    return [field for field in ledger_fields.load() if field.name in named]


def wrong_tasks(staged: Mapping[str, str]) -> list[str]:
    """Name each field whose task in a staged map is not the one listed here, in the map's order."""
    listed = {name: task for task, names in WRITTEN_BY_TASK.items() for name in names.split()}
    return [f'{name}: {staged.get(name)}, listed {listed.get(name)}' for name in dict.fromkeys((*staged, *listed))
            if staged.get(name) != listed.get(name)]


def cp3_digest(fields: list[Field]) -> str:
    """Hash the name, sheet and column of each field that CP3 had."""
    named = ledger_fields.staged().keys() | WRITTEN_NAMES
    lines = [f'{field.name}\t{field.sheet}\t{field.column}' for field in fields if field.name not in named]
    return sha256('\n'.join(lines).encode('ascii')).hexdigest()


def staged_positions() -> list[int]:
    """Return the place, in a row of the five release sheets, of each staged field on one of them."""
    release = [field for field in ledger_fields.load() if field.sheet in ledger_fields.RELEASE_SHEETS]
    return [place for place, field in enumerate(release, 1) if field.name in ledger_fields.staged()]


def constants(source: str) -> dict[str, int]:
    """Read the whole-number constants of a VBA module."""
    return {name: int(value) for name, value in re.findall(r'^Public Const (\w+) As Long = (\d+)$', source, re.MULTILINE)}


def blank_positions(source: str) -> list[int]:
    """Read the places the generated procedure of a VBA module sets to blank; refuse any other statement in it."""
    held = constants(source)
    body = source.split('Public Sub EngineLedgerFields_BlankStaged(', 1)[1].split('\n', 1)[1].split('End Sub', 1)[0]
    found = []
    for line in body.splitlines():
        match = re.fullmatch(r'    kinds\(r, (?:(\w+) \+ )?(\w+)\) = ENGINE_CELL_BLANK', line)
        if match is None:
            raise ValueError(f'The procedure of the staged kinds holds another statement: {line!r}')
        found.append((held[match[1]] if match[1] else 0) + held[match[2]])
    return found


def written_kinds(source: str, held: Mapping[str, int]) -> list[int]:
    """Give every place of a ledger row whose cell kind the text of EngineLedger sets, loops included.

    A place is written as a named column, with its sheet's offset if it has one, or as the counter of a loop from 1 to
    a named column, or from one named column to another. Any other form is refused, a number above all: no reader could tell which field it is.
    """
    found, first, last = [], '', ''
    for line in source.splitlines():
        code = line.split("'", 1)[0]
        if re.match(r'\s*(For j|Next j|j) ?(=|$)', code, re.IGNORECASE):  # The counter is known inside its loop only.
            loop = re.fullmatch(r'\s*For j = (1|[A-Z][A-Z0-9_]*) To ([A-Z][A-Z0-9_]*)\s*', code)
            first, last = (loop[1], loop[2]) if loop and (loop[1] == '1' or loop[1] in held) else ('', '')
        if not re.search(r'\bkinds\s*\(', code, re.IGNORECASE) or re.match(r'(Private|Public) Sub |    ReDim kinds\(', code):
            continue
        match = re.fullmatch(r'\s*kinds\(r, (?:([A-Z]+_AT) \+ )?(j|[A-Z][A-Z0-9_]*)\) = ENGINE_CELL_(?:BLANK|NUMBER|TEXT)\s*', code)
        column = '' if match is None else last if match[2] == 'j' else match[2]
        if match is None or column not in held or (match[1] or column) not in held:
            raise ValueError(f'EngineLedger sets a kind by something else than a named column: {line.strip()!r}')
        offset = held[match[1]] if match[1] else 0
        start = held[column] if match[2] != 'j' else 1 if first == '1' else held[first]
        found += range(offset + start, offset + held[column] + 1)
    return found


@cache
def plan_and_years() -> tuple[Any, tuple[Any, ...]]:
    """Price the first recorded plan and return its model and audited years."""
    model = python_baseline_model.model(python_baseline.read(precision_moves.names('households')[0]))
    return model, tuple(model.run(model.baseline_returns, audit=True).years)


def formulas(view: FormulaView) -> Iterator[tuple[str, str, str]]:
    """Give every formula of a workbook with the sheet it is read from and where it stands."""
    for sheet in view.sheetnames:
        for address, cell in view.sheet(sheet).items():
            if cell.formula is not None:
                yield sheet, address, cell.formula
    for name, text in view.names.items():
        if not name.startswith('Engine_Out_'):
            yield view.sheetnames[0], f'name {name}', text
    for (sheet, name), text in view.local_names.items():
        yield sheet, f'name {name}', text
    owners = {part: sheet for sheet, part in view.parts.items()}
    for part in view.archive.namelist():
        if part not in owners and not part.startswith('xl/charts/chart'):
            continue
        for node in etree.fromstring(view.archive.read(part)).iter(etree.Element):
            if (etree.QName(node).localname in FORMULA_TAGS and node.text
                    and etree.QName(node.getparent()).localname != 'c'):
                yield owners.get(part, view.sheetnames[0]), part, node.text


def staged_readers(view: FormulaView) -> tuple[list[str], int]:
    """Name each formula that reads a staged column, and count the formulas looked at."""
    staged = {(field.sheet, field.index) for field in staged_fields()}
    sheets = {sheet for sheet, _ in staged}

    def reads(area: Area) -> bool:
        """Say whether a range holds a cell of a staged column."""
        return area.sheet in sheets and any((area.sheet, column) in staged for column in range(area.min_col, min(area.max_col, 999) + 1))

    found, count = [], 0
    for sheet, place, text in formulas(view):
        count += 1
        if any(reads(area) for area in references(text, sheet, view)):
            found.append(f'{sheet} {place}: {text}')
    return found, count


class Registry(TestCase):
    """The registry's staged map and the fields that were there before it."""

    def test_schema_and_staged_map(self) -> None:
        """F1: no field is staged, and those that were fill the columns after the last CP3 column of their sheets."""
        record, staged = json.loads(ledger_fields.REGISTRY.read_text(encoding='ascii')), ledger_fields.staged()
        self.assertEqual((record['schema'], ledger_fields.SCHEMA), (5, 5))
        self.assertEqual(record['staged'], staged)
        fields = staged_fields()
        self.assertEqual((len(staged), dict(Counter(field.sheet for field in fields))), (0, STAGED_WIDTHS))
        written = [field for field in ledger_fields.load() if field.name in WRITTEN_NAMES]
        self.assertEqual(sorted(field.name for field in written), sorted(WRITTEN_NAMES))
        for sheet in dict.fromkeys(field.sheet for field in (*fields, *written)):
            width, first = STAGED_WIDTHS.get(sheet, 0), CP3_WIDTHS[sheet] + 1
            later = sorted(field.index for field in (*fields, *written) if field.sheet == sheet)
            self.assertEqual(later, list(range(first, first + len(later))))
            self.assertEqual(len(later), width + sum(field.sheet == sheet for field in written))
        self.assertEqual({field.v170_column for field in written}, {''})
        tasks = {task['id'] for task in json.loads((ROOT / '.devloop' / 'tasks.json').read_text(encoding='utf-8'))['tasks']}
        self.assertLessEqual(set(WRITTEN), tasks)
        self.assertEqual(wrong_tasks(staged), [])

    def test_each_broken_rule_of_the_map_is_named(self) -> None:
        """A map that is no map, an unknown field, a v1.7.0 field, a value that is no task id and a repeated key are each refused."""
        record, staged = json.loads(ledger_fields.REGISTRY.read_text(encoding='ascii')), ledger_fields.staged()
        first = next(iter(PLANTED))
        cases: tuple[tuple[Any, str], ...] = (
            (None, 'staged must be an object of field names and task ids'),
            ([first], 'staged must be an object of field names and task ids'),
            (staged | {'projection.nothing': 'cp5-m1'}, "staged: 'projection.nothing' is not a registered field"),
            (staged | {'projection.gross_wages': 'cp5-m1'}, 'staged: projection.gross_wages is a v1.7.0 field, which is written'),
            (staged | {first: 'later'}, f"staged: {first} names 'later', which is not a task id"),
            (staged | {first: 5}, f'staged: {first} names 5, which is not a task id'))
        with TemporaryDirectory() as temporary:
            path = Path(temporary) / 'ledger_fields.json'
            for changed, message in cases:
                path.write_text(json.dumps(record | {'staged': changed}), encoding='ascii')
                with self.subTest(message=message), self.assertRaisesRegex(ValueError, re.escape(message)):
                    ledger_fields.load(path)
            # JSON keeps the last of two equal keys, so the first would be lost without a word.
            text, pair = ledger_fields.REGISTRY.read_text(encoding='ascii'), f'"{first}": "cp5-m1"'
            for key, old, new in ((first, '"staged": {', f'"staged": {{{pair}, {pair.replace("m1", "h5b")}'),
                                  ('staged', '"code_bases": {', '"staged": {}, "code_bases": {')):
                self.assertEqual(text.count(old), 1)
                path.write_text(text.replace(old, new), encoding='ascii')
                for read in (ledger_fields.load, ledger_fields.comparison_fields):
                    with self.subTest(key=key, read=read.__name__), self.assertRaisesRegex(ValueError, f'repeats the key {key!r}'):
                        read(path)

    def test_cp3_fields_do_not_move(self) -> None:
        """F2: the 404 fields of CP3 keep their name, sheet and column; put back the ten columns and it is the list of CP3."""
        fields = list(ledger_fields.load())
        self.assertEqual(dict(Counter(field.sheet for field in fields
                                      if field.name not in ledger_fields.staged() and field.name not in WRITTEN_NAMES)), CP3_WIDTHS)
        self.assertEqual(cp3_digest(fields), CP3_FIELDS_LEFT)
        # Cash_Flow with every field at its v1.7.0 column, the retired ones in their place before the ones that moved.
        kept = [replace(field, column=field.v170_column) if field.sheet == 'Cash_Flow' else field for field in fields]
        gone = [replace(ledger.BY_NAME[item.now], name=item.name, sheet=item.sheet, column=item.v170_column)
                for item in ledger_fields.retired()]
        first = [field.name for field in fields].index('cash_flow.pay_after_pre_tax_savings')
        self.assertEqual(cp3_digest([*kept[:first], *gone, *kept[first:]]), CP3_FIELDS)

    def test_constants_are_fresh(self) -> None:
        """F4: the Python constants, the VBA constants and the writer's areas are what the generators write now."""
        fields = ledger_fields.load()
        self.assertEqual(ledger_fields.GENERATED.read_text(encoding='ascii'), ledger_fields.emit(fields))
        self.assertEqual((ENGINE / 'EngineLedgerFields.bas').read_text(encoding='ascii'), ledger_fields.emit_vba(fields))
        self.assertIn(report_tables.render(), (ENGINE / 'EngineWriter.bas').read_text(encoding='ascii'))
        self.assertEqual(ledger.STAGED, ledger_fields.staged())
        for area in AREAS.values():
            self.assertIn(f'expected = "{area}"', report_tables.render())


class View(TestCase):
    """The Python view of the staged fields."""

    def test_staged_fields_are_blank_everywhere(self) -> None:
        """F3 in Python: no field is staged, and each view of the 55 recorded plans and the example's four readings has every cell."""
        places = [(field.sheet, field.column) for field in staged_fields()]
        self.assertEqual(places, [])
        plans = [*gate.plan_views(), *((f'example {name}', gate.example(name).view) for name in gate.READINGS)]
        self.assertEqual(len(plans), 59)
        for plan, view in plans:
            with self.subTest(plan=plan):
                self.assertEqual(len(view.cells), 468 * 126)
                for cells in (view.values, view.cells):
                    held = [(sheet, row, column) for sheet, column in places
                            for row in range(ledger.FIRST_ROW, ledger.LAST_ROW + 1) if cells[sheet, row, column] is not None]
                    self.assertEqual(held, [])

    def test_a_sourced_field_cannot_be_staged(self) -> None:
        """A field has a source or is staged, never both: the view refuses a staged field that something writes."""
        self.assertEqual(ledger.STAGED, {})
        self.assertEqual([name for name in ledger.BY_NAME if ledger_view.field_source(name) == 'staged'], list(ledger.STAGED))
        self.assertFalse(ledger.STAGED.keys() & ledger_view.NOT_SOURCED.keys())
        model, years = plan_and_years()
        for name in ('projection.gross_wages', 'healthcare.irmaa_lookback_magi', 'year_policy.loss_limit', 'funding_detail.status'):
            with self.subTest(name=name), patch.dict(ledger.STAGED, {name: 'cp5-m1'}):
                with self.assertRaisesRegex(ValueError, f'{name} is staged and holds'):
                    ledger_view.kernel_values(model, years)


class Vba(TestCase):
    """The VBA engine's side, read from its text; the Calc parity checks run it."""

    def test_staged_kinds_are_blank(self) -> None:
        """F3 in VBA: the generated list is the staged places of the release sheets, now none, applied after the number loop."""
        source = (ENGINE / 'EngineLedgerFields.bas').read_text(encoding='ascii')
        self.assertEqual(blank_positions(source), staged_positions())
        self.assertEqual(staged_positions(), [])
        rows = (ENGINE / 'EngineLedger.bas').read_text(encoding='ascii').split('Private Sub RowKinds(', 1)[1].split('End Sub', 1)[0]
        numbers = '    For j = 1 To POLICY_AT\n        kinds(r, j) = ENGINE_CELL_NUMBER\n    Next j\n'
        self.assertIn(numbers + '    EngineLedgerFields_BlankStaged r, kinds\n', rows)
        self.assertEqual(rows.count('ENGINE_CELL_NUMBER'), 1)
        # Beside that loop, which the generated procedure follows, no line of the engine sets a staged place's kind.
        held, ledger_rows = constants(source), (ENGINE / 'EngineLedger.bas').read_text(encoding='ascii')
        every = [place for place, name in enumerate(ledger.BY_NAME, 1) if name in ledger.STAGED]
        self.assertEqual(every, [])
        self.assertEqual(ledger_rows.count(numbers), 1)
        written = written_kinds(ledger_rows.replace(numbers, ''), held)
        self.assertGreater(len(written), 145 + 16 + 47)
        self.assertFalse(set(written) & set(every))
        for path in sorted(ENGINE.glob('*.bas')):
            if path.name not in ('EngineLedger.bas', 'EngineLedgerFields.bas'):
                with self.subTest(module=path.name):  # EngineCompare's kinds are its three settings, one index each.
                    self.assertNotRegex(path.read_text(encoding='ascii'), r'(?i)\bkinds\s*\([^()\n]*,[^()\n]*\)\s*=')

    def test_no_module_names_a_staged_field(self) -> None:
        """The two engine sheets start blank, so a staged column of theirs is blank while no module names it."""
        staged = {ledger_fields.constant(name) for name in ledger_fields.staged()}
        for path in sorted(ENGINE.glob('*.bas')):
            if path.name != 'EngineLedgerFields.bas':
                with self.subTest(module=path.name):
                    self.assertFalse(staged & set(re.findall(r'\w+', path.read_text(encoding='ascii'))))

    def test_the_refused_ratios_name_the_inputs_by_label(self) -> None:
        """The two refusals of the ledger's ratios name the inputs as Plan Inputs labels them, never by a row."""
        source = (ENGINE / 'EngineLedger.bas').read_text(encoding='ascii')
        self.assertNotRegex(source, r'"[^"\n]*\brow \d')
        with FormulaView(gate.authored()) as view:
            labels = {str(cell.value) for cell in view.sheet('Plan Inputs').values() if isinstance(cell.value, str)}
        for label in ('Legacy Marketplace income reference', 'Safe withdrawal rate', 'Inflation (CPI)'):
            self.assertIn(label, labels)
        self.assertIn('Check Legacy Marketplace income reference and Inflation (CPI) in Plan Inputs.', source)
        self.assertIn('Check Safe withdrawal rate and Inflation (CPI) in Plan Inputs.', source)


class Build(TestCase):
    """The authored workbook."""

    def test_headers_markers_and_ranges(self) -> None:
        """F5: each staged column has its header, its marker, 126 blank cells and a width; each sheet its area."""
        with FormulaView(gate.authored()) as view:
            for field in staged_fields():
                with self.subTest(field=field.name):
                    self.assertEqual(view.cell(field.sheet, f'{field.column}4').value, field.header)
                    self.assertEqual(view.cell(field.sheet, f'{field.column}3').value, MARKER)
            for sheet in GREYED_TO:
                with self.subTest(sheet=sheet):
                    self.check_columns(view, sheet)
            for sheet, area in AREAS.items():
                self.assertEqual(view.names[f'Engine_Out_{sheet}'], f'{sheet}!{area}')
            markers = Counter(sheet for sheet in ledger_fields.SHEETS for cell in view.sheet(sheet).values() if cell.value == MARKER)
            self.assertEqual(dict(markers), STAGED_WIDTHS)

    def check_columns(self, view: FormulaView, sheet: str) -> None:
        """Check the staged columns of one sheet: blank cells, the format of a like column, widths and the grey rule."""
        root = etree.fromstring(view.archive.read(view.parts[sheet]))
        cells = {node.get('r'): node for node in root.iter(f'{X}c')}
        release = sheet in ledger_fields.RELEASE_SHEETS
        own = [field for field in ledger_fields.load() if field.sheet == sheet]
        widths = {column for node in root.iter(f'{X}col') for column in range(int(node.get('min')), int(node.get('max')) + 1)}
        for field in own[CP3_WIDTHS[sheet]:]:
            self.assertIn(field.index, widths)
            column = [cells.get(f'{field.column}{row}') for row in range(ledger.FIRST_ROW, ledger.LAST_ROW + 1)]
            self.assertFalse([node.get('r') for node in column if node is not None and len(node)])
            if release:
                self.assertEqual(cells[f'{field.column}4'].get('s'), cells['A4'].get('s'))
                like = {cells[f'{other.column}5'].get('s') for other in own[:CP3_WIDTHS[sheet]] if other.unit == field.unit}
                styles = {None if node is None else node.get('s') for node in column}
                self.assertEqual(len(styles), 1)
                self.assertLessEqual(styles, like)
        columns = [int(node.get('min')) for node in root.iter(f'{X}col')]
        self.assertEqual(columns, sorted(columns))
        for row in root.iter(f'{X}row'):
            places = [address_of(node.get('r'))[0] for node in row]
            self.assertEqual(places, sorted(places))
        greyed = [node.getparent().get('sqref') for node in root.iter(f'{X}cfRule')
                  if 'Engine_BaseStatus<>"current"' in (node.findtext(f'{X}formula') or '')]
        self.assertEqual(greyed, [f'A5:{GREYED_TO[sheet]}130'])

    def test_no_formula_reads_a_staged_column(self) -> None:
        """F5: no cell, name, conditional format, validation or chart of the workbook reads a staged column."""
        with FormulaView(gate.authored()) as view:
            found, count = staged_readers(view)
        self.assertEqual(found, [])
        self.assertGreater(count, 28_000 + sum(tab_cleanup.FORMULAS.values()))


def row_of(address: str) -> int:
    """Return the row of a cell address."""
    return address_of(address)[1]


def registry_problems(blocks: Mapping[str, law_sources.Block]) -> list[str]:
    """Name each block whose range, sources, figures or task break T1 or T3."""
    tasks = {task['id'] for task in json.loads((ROOT / '.devloop' / 'tasks.json').read_text(encoding='utf-8'))['tasks']}
    problems, last = [], LAST_CP3_ROW
    for key, block in blocks.items():
        cited = {name for row in block.table for name in row.sources}
        listed = {source.name for source in block.sources}
        problems += [f'{key}: {text}' for text, wrong in (
            ('has another id', block.id != key), ('starts above row 410', block.first < law_sources.FIRST_ROW),
            ('stands on the block or table above it', block.first <= last), ('names no known task', block.unit not in tasks),
            ('cites a source it does not list, or lists one it does not cite', cited != listed),
            ('has a source with no title, day or primary address', not all(
                source.title and source.read and source.url.startswith(PRIMARY) for source in block.sources))) if wrong]
        problems += [f'{key}: {row.label} has no source' for row in block.table if not row.sources]
        last = max(last, block.last)
    return problems


def block_readers(view: FormulaView) -> tuple[list[str], int]:
    """Name each formula that reads a row of Tax_Tables below the state table, and count the formulas looked at."""
    found, count = [], 0
    for sheet, place, text in formulas(view):
        count += 1
        if any(area.sheet == law_sources.SHEET and area.max_row > LAST_CP3_ROW for area in references(text, sheet, view)):
            found.append(f'{sheet} {place}: {text}')
    return found, count


def with_sources(entered: Mapping[str, Any]) -> PlanInputs:
    """Read the example of this tree's build with some figures of the source blocks replaced."""
    return load_plan_inputs(gate.authored(), overrides={law_sources.SHEET: entered})


def block_words(source: str) -> list[str]:
    """What a source text names of the blocks: a word of the registry, the ``sources`` of an object, or a figure's address."""
    return ([word for word in BLOCK_WORDS if re.search(rf'\b{word}\b', source)]
            + ['.sources'] * bool(re.search(r'\.sources\b', source))
            + [place for place in dict.fromkeys(re.findall(r'\b[A-H]\d{3}\b', source.replace('$', ''))) if place in law_sources.FIGURES])


def sheet_words(source: str) -> list[str]:
    """What the code of a VBA module, its comments left out, names of the sheet of the blocks and of the input ranges."""
    code = '\n'.join(line.split("'", 1)[0] for line in source.splitlines())
    return [word for word in ('Tax_Tables', 'Engine_In_') if word in code]


def saved_scenario() -> Scenario:
    """Read the example of this tree's build as a saved workbook, with the calculated cells of the tracked one."""
    # The tracked file still holds 75 as the start age; the build leaves it blank. It has no row for the basis of the benefit.
    active = {f'B{entry.row}': entry.carry for entry in input_order.STAGED if not entry.optional} | {'B67': None, 'B148': 1}
    with (closing(load_workbook(gate.authored(), read_only=True)) as entries,
          TemporaryDirectory() as folder):
        # The build has the shorter Cash_Flow, so the saved cells are put in its columns.
        example = Path(folder) / 'example.xlsm'
        ledger_layouts.present_layout(python_baseline.published_workbook(), example)
        with closing(load_workbook(example, read_only=True, data_only=True)) as saved:
            # The saved cells are the five asset classes', so the build holds those as funds.
            return reader._read(_Book(entries, fund_overlay.with_classes({})), _Book(saved, {'Inputs': active}), '0' * 64, native_state_runtime=True)


def with_cell(place: str, cell: str, folder: Path) -> Path:
    """Copy this tree's build with the type and content of one figure cell replaced in the file itself."""
    book = folder / 'cell.xlsx'
    with ZipFile(gate.authored()) as source, ZipFile(book, 'x', ZIP_DEFLATED) as output:
        part = sheet_parts(source)[law_sources.SHEET]
        for item in source.infolist():
            data = source.read(item)
            if item.filename == part:
                data, count = re.subn(rf'<c r="{place}"([^>]*?)(?: t="n")?><v>[^<]*</v></c>'.encode(),
                                      rf'<c r="{place}"\1{cell}</c>'.encode(), data)
                if count != 1:
                    raise ValueError(f'{place}: expected one number cell, found {count}.')
            output.writestr(item, data)
    return book


def unresolved_tables(source: str) -> list[str]:
    """Name each ``table:`` id in the headers of a VBA module that is not a registered block."""
    cited = [name for line in re.findall(r"^' Source: (.*)$", source, re.MULTILINE) for name in re.findall(r'\btable:([\w-]+)', line)]
    return [name for name in cited if name not in law_sources.BLOCKS]


class Tables(TestCase):
    """The law source blocks."""

    def test_blocks_are_registered(self) -> None:
        """T1, T6: the registry is whole, and the authored sheet holds its blocks and nothing else below the state table."""
        blocks = law_sources.BLOCKS
        self.assertEqual(registry_problems(blocks), [])
        self.assertEqual({key: len(block.figures) for key, block in blocks.items()}, FIGURES)
        self.assertEqual({key: block.unit for key, block in blocks.items() if block.status != MARKER}, USED)
        self.assertEqual({blocks[key].status for key in USED}, {'Used by the plan'})
        due = {f'{column}{number}': value for block in blocks.values() for number, cells in enumerate(block.rows, block.first)
               for column, value in zip(law_sources.COLUMNS, cells, strict=True) if value is not None}
        with FormulaView(gate.authored()) as view:
            below = {address: cell for address, cell in view.sheet(law_sources.SHEET).items() if row_of(address) > LAST_CP3_ROW}
        self.assertEqual([address for address, cell in below.items() if cell.is_formula], [])
        self.assertEqual({address: cell.value for address, cell in below.items() if cell.value is not None}, due)
        self.assertEqual({address: due[address] for block in blocks.values() for address in block.figures},
                         {address: value for address, value in due.items() if not isinstance(value, str)})

    def test_the_law_block_and_state_table_do_not_move(self) -> None:
        """T2: every value and formula of Tax_Tables to row 407 is as it was before the blocks, but for the cells of ``CORRECTED`` and
        those the tab cleanup cleared, which are put back here from the record of L06."""
        with FormulaView(gate.authored()) as view:
            held = {address: (cell.value, cell.formula) for address, cell in view.sheet(law_sources.SHEET).items()
                    if row_of(address) <= LAST_CP3_ROW and (cell.value is not None or cell.formula is not None)}
        cleared = {address: (None, value[1:]) if str(value).startswith('=') else (value, None)
                   for address, value in tab_cleanup.cleared_values().items()}
        self.assertEqual(held.keys() & cleared.keys(), set())
        held.update(cleared)
        self.assertEqual({address: held[address][0] for address in CORRECTED}, {address: new for address, (_, new) in CORRECTED.items()})
        lines = [f'{address}\t{(CORRECTED[address][0] if address in CORRECTED else value)!r}\t{formula}'
                 for address, (value, formula) in sorted(held.items())]
        self.assertEqual(sha256('\n'.join(lines).encode()).hexdigest(), LAW_AND_STATE_CELLS)

    def test_values_are_the_sources(self) -> None:
        """T3: the figures follow the rules their sources state, and the published limits read before for another module."""
        self.assertEqual([row.label for block in law_sources.BLOCKS.values() for row in block.table
                          if row.note == law_sources.UNAVAILABLE], [])
        held = {key: {row.label: row.figures for row in block.table} for key, block in law_sources.BLOCKS.items()}
        limits = held['contribution_limits']
        for place, year in enumerate((2026, 2027)):
            published = contribution_policy.published_limits(year)
            for label, cents in (
                    ('Deferral limit', published.elective_deferral_cents), ('Catch-up limit', published.standard_catch_up_cents),
                    ('Catch-up limit, ages 60 to 63', published.age_60_to_63_catch_up_cents),
                    ('Total additions limit', published.annual_additions_cents),
                    ('Roth catch-up wage threshold', published.prior_pay_roth_threshold_cents),
                    ('HSA limit, self-only', published.hsa_self_only_cents), ('HSA limit, family', published.hsa_family_cents)):
                with self.subTest(label=label, year=year):
                    self.assertEqual(limits[label][place] * 100, cents)
        for step, labels in (('Step: deferral and both catch-ups', ('Deferral limit', 'Catch-up limit')),
                             ('Step: total additions', ('Total additions limit',)),
                             ('Step: Roth catch-up wage threshold', ('Roth catch-up wage threshold',)),
                             ('Step: HSA limits', ('HSA limit, self-only', 'HSA limit, family'))):
            self.assertEqual({amount % limits[step][0] for label in labels for amount in limits[label]}, {0}, step)
        self.check_medicare(held['medicare_surcharge'])
        month, factors = Fraction(1, 100), held['social_security_claim_factors']
        for age in range(62, 71):
            early, late = max(0, 67 - age) * 12, max(0, age - 67) * 12
            cut = month * (Fraction(5, 9) * min(early, 36) + Fraction(5, 12) * max(0, early - 36))
            self.assertEqual(factors[f'Claim at {age}, factor x 3,600'], (3600 * (1 - cut + month * Fraction(2, 3) * late),))
        self.assertEqual([months for label, (months,) in factors.items() if 'months' in label], [67 * 12 - gap for gap in (6, 4, 2, 0)])
        ages = [figures for label, figures in held['rmd_start_age'].items() if label.startswith('Born')]
        self.assertEqual([(None if first is None else first - 1) for first, _, _ in ages[1:]], [last for _, last, _ in ages[:-1]])

    def check_medicare(self, held: Mapping[str, tuple[Any, ...]]) -> None:
        """Hold the surcharge table to its own rules, and to the older table of 2026."""
        def column(label: str, year: int) -> list[Any]:
            """Return the five figures of a label in one year."""
            return [held[f'{label} {tier}'][year] for tier in range(1, 6)]

        for year in (0, 1):
            single, joint = column('Single floor', year), column('Joint floor', year)
            self.assertEqual(joint, [floor * 2 for floor in single[:4]] + [single[4] * 3 // 2])
            self.assertEqual({floor % held['Floor rounding'][0] for floor in single}, {0})
            self.assertTrue(all(floor >= held[f'Statutory minimum of Single floor {tier}'][0] for tier, floor in enumerate(single[:4], 1)))
        law = tab_cleanup.cleared_values()  # The older table, as it was until the tab cleanup.
        differs = {f'{name}{row + tier}': (law[f'{name}{row + tier}'], figure)
                   for label, name, row in (('Joint floor', 'B', 89), ('Single floor', 'B', 182), ('Part B add-on, tier', 'C', 89),
                                            ('Part D add-on, tier', 'D', 89))
                   for tier, figure in enumerate(column(label, 0), 1) if law[f'{name}{row + tier}'] != figure}
        # Until task cp5-h5a the old table had 446.40 in C93, which moved a result.
        self.assertEqual(differs, {})

    def test_only_the_named_rules_read_a_block(self) -> None:
        """T4: beside the context and the range name, only the start-age notice reads a block, and one engine module for each rule.

        Its cells show the law's start age, its basis and whether that age is an estimate, from ``rmd_start_age``, a used
        block (task cp5-h7-a). The third is a helper of the notice, which is over 800 characters whole.
        """
        with FormulaView(gate.authored()) as view:
            found, count = block_readers(view)
        lines = {line.split(':', 1)[0]: line for line in found if line.startswith('Inputs ')}
        self.assertEqual(list(lines), ['Inputs E155', 'Inputs G155', 'Inputs L226'])
        used = {place for key in USED for place in law_sources.BLOCKS[key].figures}
        self.assertLessEqual(set(re.findall(r'Tax_Tables!([$A-Z\d]+)', ' '.join(lines.values()).replace(':$D$524', ''))),
                             {f'${place[0]}${place[1:]}' for place in used})
        # One segment of the live context (column L), one error check (column M) and one entry of the market list (column BB) for
        # each figure, and the range VBA reads.
        self.assertEqual(Counter(re.sub(r'\d+$', '', line.split(':', 1)[0]) for line in found),
                         {'Engine_State L': len(law_sources.FIGURES), 'Engine_State M': len(law_sources.FIGURES), 'Engine_State BB': len(law_sources.FIGURES), 'Inputs E': 1, 'Inputs G': 1, 'Inputs L': 1,
                          f'{view.sheetnames[0]} name Engine_In_Sources': 1})
        self.assertGreater(count, 28_000 + sum(tab_cleanup.FORMULAS.values()))
        python = {str(path.relative_to(ROOT / 'tools')): block_words(path.read_text(encoding='utf-8'))
                  for path in sorted((ROOT / 'tools').rglob('*.py'))}
        self.assertGreater(len(python), 130)
        # The ledger column of the senior deduction (cp4-l2a) has the name of the block, and the packager has sources of VBA.
        # The start age and its notice read their two blocks (cp5-h7-a), each by the address of its cells. The surcharge has one
        # such address, that of its rounding, and corrects a cell above the blocks (cp5-h5a). The limits have the address of each
        # one and of its step, and a field of a year's facts has the name of their block (cp5-h4-1). The claim factors and the full
        # retirement ages have the first and last address of each list, in their refusal (cp5-h1-3).
        # The exempt amounts have the address of each one, and a year's facts have the name of their block (cp5-h1-4).
        # The deduction for people of 65 or over has the address of each figure (cp5-m1).
        # The market list of native_capture takes every figure, as the live context does.
        self.assertEqual({name: words for name, words in python.items() if words}, {
            'engine_context.py': ['law_sources', 'LoadSources'], 'native_capture.py': ['law_sources'], 'plan_notices.py': ['rmd_start_age', 'law_sources'],
            'risk_engine/annual.py': ['contribution_limits', 'earnings_test_exempt'],
            'risk_engine/fact_fields.py': ['contribution_limits', 'earnings_test_exempt'],
            'risk_engine/ledger_view.py': ['contribution_limits', 'earnings_test_exempt'], 'risk_engine/ledger.py': ['senior_deduction'],
            'risk_engine/facts.py': ['contribution_limits', 'earnings_test_exempt', '.sources', 'B525', 'B535', 'B465', 'C413', 'B421', 'C414',
                                     'C415', 'C416', 'B422', 'C417', 'B423',
                                     'C418', 'B424', 'C419', 'C420', 'B507', 'B508', 'B509', 'B510',
                                     'B511', 'B512', 'B476', 'B484', 'B485', 'B488', 'B498', 'B499'], 'law_sources.py': [*law_sources.BLOCKS, '.sources'],
            'package_macro.py': ['.sources'], 'tax_policy.py': ['law_sources'], 'workbook_protection.py': ['law_sources'],
            'risk_engine/plan_inputs.py': ['source_entries'],
            'risk_engine/scenario.py': ['law_sources', 'source_entries']})
        vba = {path.stem: path.read_text(encoding='ascii') for path in sorted(ENGINE.glob('*.bas'))}
        self.assertEqual(len(vba), 33)
        self.assertEqual({name for name, text in vba.items() if block_words(text) or sheet_words(text)}, {'EngineFacts', 'EnginePlan', 'EnginePolicy', 'EngineSheetRead', 'EngineLedger', 'EngineYear'})
        # These two only cite a block, for what they do with a year's tier or its deduction. EngineFacts cites it for who is covered.
        for name, cited in (('EngineLedger', ['medicare_surcharge', 'senior_deduction']), ('EngineYear', ['medicare_surcharge'])):
            self.assertEqual((block_words(vba[name]), sheet_words(vba[name])), (cited, []))
        self.assertEqual(block_words(vba['EngineFacts']), ['contribution_limits', 'medicare_surcharge', 'social_security_claim_factors', 'earnings_test_exempt', 'rmd_start_age',
                                                            'uniform_lifetime', 'B476', 'B484', 'B485', 'B488', 'D521', 'D524', 'B525', 'B535'])
        self.assertEqual(block_words(vba['EnginePolicy']), ['medicare_surcharge', 'senior_deduction', 'B512', 'B511'])
        self.assertEqual((block_words(vba['EnginePlan']), sheet_words(vba['EnginePlan'])), (['LoadSources', '.sources'], []))
        # Each rule reads its figures in one module of each engine.
        self.assertEqual([name for name in vba if re.search(r'\bEnginePlan_Source\(', vba[name])], ['EngineFacts', 'EnginePlan', 'EnginePolicy'])

    def test_both_engines_read_and_ignore(self) -> None:
        """T4: both readers take every figure of the registry, keep a blank blank, and refuse anything else."""
        self.assertEqual(with_sources({}).sources, law_sources.FIGURES)
        for block in law_sources.BLOCKS.values():
            place = next(iter(block.figures))
            for entered, held in ((None, None), ('', None), (0, 0), (0.5, 0.5)):
                with self.subTest(place=place, entered=entered):
                    self.assertEqual(with_sources({place: entered}).sources, {**law_sources.FIGURES, place: held})
            for entered in ('6000', True, '=1'):
                with self.subTest(place=place, entered=entered), self.assertRaisesRegex(ScenarioError, rf'^Tax_Tables!{place}: '):
                    with_sources({place: entered})
        # In a saved file: a formula, one that gives the published figure included, and an error.
        for cell in ('><f>24500</f><v>24500</v>', ' t="e"><v>#N/A</v>'):
            with self.subTest(cell=cell), TemporaryDirectory() as folder:
                book = with_cell('B413', cell, Path(folder))
                with self.assertRaisesRegex(ScenarioError, r'^Tax_Tables!B413: formula error or expected a literal value'):
                    load_plan_inputs(book)
        source = (ENGINE / 'EngineSheetRead.bas').read_text(encoding='ascii')
        check = source.split('Private Sub LoadSources(', 1)[1].split('End Sub', 1)[0]
        self.assertEqual(re.findall(r'\b[B-H]\d{3}\b', check), list(law_sources.FIGURES))
        self.assertIn(f'    ReadBaseArea "Sources", "Tax_Tables", "{law_sources.AREA}", jurisdiction\n', source)

    def test_the_saved_reader_hashes_the_figures(self) -> None:
        """T5: the reader of a saved workbook puts the same figures in its digest, and a reader that drops them is seen."""
        held = {place: float(value) for place, value in law_sources.FIGURES.items()}
        payload = payload_of(saved_scenario)
        self.assertEqual((payload['schema'], payload['sources']), ('risk-scenario-v9', held))
        with patch.object(reader, 'source_entries', return_value=None):
            self.assertNotIn('sources', payload_of(saved_scenario))

    def test_a_source_value_moves_the_fingerprint_only(self) -> None:
        """T5: each figure has its place in the digest and its segment; a rule uses each block."""
        payload = payload_of(lambda: with_sources({}))
        self.assertEqual((payload['schema'], payload['sources']),
                         ('risk-scenario-v9', {place: float(value) for place, value in law_sources.FIGURES.items()}))
        plain = with_sources({})
        for block in law_sources.BLOCKS.values():
            place = next(iter(block.figures))
            with self.subTest(place=place):
                self.assertEqual(len({plain.digest, *(with_sources({place: value}).digest for value in (None, 0, 1))}), 4)
        self.assertEqual(set(USED), set(law_sources.BLOCKS))
        state = gate.found_build()['literals'][engine_context.STATE_SHEET]
        context = [text.strip('"') for cell, text in state.items() if cell.startswith(engine_context.SEGMENT_SOURCE_COLUMN)]
        self.assertEqual([context.count(f'Tax_Tables!{place}') for place in law_sources.FIGURES], [1] * sum(FIGURES.values()))
        self.assertLessEqual(len(law_sources.FIGURES), 106)
        self.assertEqual(state[engine_context.CELLS['Engine_ChunkCount']], '8')

    def test_table_ids_resolve(self) -> None:
        """Each ``table:`` id in a VBA header is a registered block, and the engine record names every block."""
        for path in (*sorted(ENGINE.glob('*.bas')), *sorted((ROOT / 'tools' / 'vba' / 'harness').glob('*.bas'))):
            self.assertEqual(unresolved_tables(path.read_text(encoding='ascii')), [], path.name)
        section = RECORD.read_text(encoding='utf-8').split('### Rule 21 headers', 1)[1].split('\n## ', 1)[0]
        self.assertEqual([key for key in law_sources.BLOCKS if f'`{key}`' not in section], [])


class Record(TestCase):
    """The CP4 gate record in the engine record."""

    def test_the_cp4_record_states_the_counts(self) -> None:
        """T8: each count of the record is the tree's: the declared lists, the staged items, the build and its budget."""
        found, blocks = gate.declared(), law_sources.BLOCKS.values()
        with FormulaView(gate.authored()) as view:
            cells = sum(cell.is_formula for sheet in view.sheetnames for cell in view.sheet(sheet).values())
        budget = json.loads((ROOT / 'tests' / 'workbook_budget.json').read_text(encoding='utf-8'))
        table = dict(re.findall(r'^\| ([^|]+?) \| ([\d,]+) \|', RECORD.read_text(encoding='utf-8').split(
            '## The CP4 gate record', 1)[1].split('\n## ', 1)[0], re.MULTILINE))
        self.assertEqual({name: int(count.replace(',', '')) for name, count in table.items()}, {
            'Entries declared to the gate': sum(len(getattr(found, name)) for name in found.__dataclass_fields__ if name != 'fingerprint'),
            'Staged inputs': len(found.staged_inputs), 'Staged ledger fields': len(found.staged_fields),
            'Law source blocks': len(found.staged_blocks), 'Figures in the blocks': sum(len(block.figures) for block in blocks),
            'Figures that could not be confirmed': 0, 'VBA modules that differ from CP3': len(found.modules),
            'Formula cells': cells, 'Formula cells allowed in `build`': budget['build']['formula_cells'],
            'Sheet XML bytes allowed in `build`': budget['build']['sheet_xml_bytes'],
            'Sheet XML bytes allowed in `engine_candidate`': budget['engine_candidate']['sheet_xml_bytes']})


class Controls(TestCase):
    """Each check above fails on the fault it is for."""

    def test_a_staged_value_is_seen(self) -> None:
        """A value written to a staged field stops the view, and a missing or extra VBA line changes the list."""
        model, years = plan_and_years()
        for name in PLANTED:
            with patch.dict(ledger.STAGED, {name: 'cp5-m1'}), self.assertRaisesRegex(ValueError, f'{name} is staged and holds'):
                ledger_view.kernel_values(model, years)
        line = '    kinds(r, PROJECTION_SENIOR_DEDUCTION) = ENGINE_CELL_BLANK\n'
        with patch.object(ledger_fields, 'staged', return_value=PLANTED):
            source = ledger_fields.emit_vba(ledger_fields.load())
            self.assertEqual((blank_positions(source), staged_positions()), ([114], [114]))
        self.assertEqual(source.count(line), 1)
        self.assertEqual(blank_positions(source.replace(line, '')), [])
        self.assertEqual(source.replace(line, ''), (ENGINE / 'EngineLedgerFields.bas').read_text(encoding='ascii'))
        with self.assertRaisesRegex(ValueError, 'another statement'):
            blank_positions(source.replace(line, line.replace('BLANK', 'NUMBER')))
        held, rows = constants(source), (ENGINE / 'EngineLedger.bas').read_text(encoding='ascii')
        text = '    kinds(r, PROJECTION_PHASE) = ENGINE_CELL_TEXT\n'
        self.assertEqual(rows.count(text), 1)
        for planted in ('kinds(r, 90) = 1', 'kinds(r, POLICY_AT + 146) = 1', 'kinds(r, 90) = ENGINE_CELL_NUMBER',
                        'If r > 0 Then Kinds(r, 90) = ENGINE_CELL_NUMBER', 'kinds(r, k) = ENGINE_CELL_NUMBER',
                        'j = 146\n    kinds(r, POLICY_AT + j) = ENGINE_CELL_NUMBER'):
            with self.subTest(planted=planted), self.assertRaisesRegex(ValueError, 'something else than a named column'):
                written_kinds(rows.replace(text, f'{text}    {planted}\n'), held)
        for planted, place in (('kinds(r, POLICY_AT + YEAR_POLICY_RMD_DIVISOR) = ENGINE_CELL_NUMBER', 242 + 174),
                               ('For j = 1 To YEAR_POLICY_DEFERRAL_LIMIT\n    kinds(r, POLICY_AT + j) = ENGINE_CELL_NUMBER', 242 + 146)):
            with self.subTest(planted=planted):
                self.assertIn(place, written_kinds(rows.replace(text, f'{text}    {planted}\n'), held))

    def test_a_moved_field_and_a_stale_block_are_seen(self) -> None:
        """A CP3 field moved one column changes the digest, and a registry that differs makes each output stale."""
        fields = list(ledger_fields.load())
        moved = [replace(field, column='J', index=10) if field.name == 'projection.gross_wages' else field for field in fields]
        self.assertNotEqual(cp3_digest(moved), CP3_FIELDS_LEFT)
        self.assertEqual(wrong_tasks(PLANTED), [f'{name}: cp5-m1, listed None' for name in PLANTED])
        self.assertNotEqual(ledger_fields.emit_vba(moved), (ENGINE / 'EngineLedgerFields.bas').read_text(encoding='ascii'))
        shorter = {sheet: columns[:-1] if sheet == 'Year_Policy' else columns for sheet, columns in ledger.COLUMNS.items()}
        with patch.object(ledger, 'COLUMNS', shorter):
            self.assertNotIn(report_tables.render(), (ENGINE / 'EngineWriter.bas').read_text(encoding='ascii'))

    def test_a_reader_of_a_staged_column_is_seen(self) -> None:
        """A formula, a whole-column range and a name that reach a staged column are each named; a CP3 column is not."""
        self.enterContext(patch.object(ledger_fields, 'staged', return_value=PLANTED))
        last, first = staged_fields()[-1], staged_fields()[0]
        before = column_letter(first.index - 1)
        cases = ((f'SUM({last.sheet}!{last.column}5:{last.column}9)', 1), (f'{first.sheet}!A5:{first.column}5', 1),
                 (f'Engine_Out_{first.sheet}', 1), (f'SUM({first.sheet}!A5:{before}130)', 0))
        with FormulaView(gate.authored()) as view:
            for text, count in cases:
                with self.subTest(text=text), patch(f'{__name__}.formulas', return_value=[('Summary', 'A1', text)]):
                    self.assertEqual((len(staged_readers(view)[0]), staged_readers(view)[1]), (count, 1))

    def test_a_broken_block_is_seen(self) -> None:
        """A block on the state table or on another, a figure with no source, an unknown task or address: each is named."""
        blocks, key = law_sources.BLOCKS, 'medicare_surcharge'
        block = blocks[key]
        for changed, text in (
                (replace(block, first=400), 'starts above row 410'), (replace(block, first=430), 'stands on the block'),
                (replace(block, id='other'), 'another id'), (replace(block, unit='cp5-none'), 'no known task'),
                (replace(block, table=(replace(block.table[0], sources=()), *block.table[1:])), 'Single floor 1 has no source'),
                (replace(block, sources=block.sources[1:]), 'cites a source it does not list'),
                (replace(block, sources=(replace(block.sources[0], url='https://example.com/'), *block.sources[1:])), 'primary address')):
            with self.subTest(text=text):
                self.assertIn(text, '; '.join(registry_problems(blocks | {key: changed})))

    def test_a_reader_of_a_block_is_seen(self) -> None:
        """A formula or a name that reaches a block is named, the state table is not, and so is a header with an unknown block."""
        with FormulaView(gate.authored()) as view:
            for text, count in (('Tax_Tables!B413', 1), ('SUM(Tax_Tables!A1:H410)', 1), ('Tax_Tables!H407', 0)):
                with self.subTest(text=text), patch(f'{__name__}.formulas', return_value=[('Summary', 'A1', text)]):
                    self.assertEqual(len(block_readers(view)[0]), count)
        for text, words in (('from law_sources import FIGURES', ['law_sources']), ("sheet['B441']", ['B441']),
                            ('inputs.sources[place]', ['.sources']), ("sheet['B263']", [])):
            self.assertEqual(block_words(text), words, text)
        self.assertEqual(sheet_words('x = Worksheets("Tax_Tables")'), ['Tax_Tables'])
        self.assertEqual(sheet_words("x = 1 ' Tax_Tables!B5"), [])
        self.assertEqual(unresolved_tables("' Source: law:x, table:medicare_surcharge\n' Source: table:medicare\n"), ['medicare'])

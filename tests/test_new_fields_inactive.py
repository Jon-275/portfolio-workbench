"""Staged ledger fields: 64 registered columns that no rule writes yet (task cp4-l2a).

A field is **staged** while the registry's ``staged`` map names the task that will activate it. It has a name,
a place, a unit and a type, and both engines leave it blank in every row. Its CP5 task takes it out of the map
in the change that writes it.

Invariants:

- F1. Registry schema 4: a field keeps its 8 keys, and ``staged`` maps a field name to a task id. A staged
  field is registered and has no v1.7.0 column. Here every one of them also comes after the last CP3 column
  of its sheet, and its task is in ``.devloop/tasks.json`` and is the one ``WRITTEN_BY_TASK`` lists. No key of
  the registry is repeated.
- F2. The 414 fields of CP3 keep their name, sheet and column.
- F3. Both engines write a staged field blank in every row of every plan. In Python the view holds ``None``
  and refuses a value; in VBA a generated procedure sets the cell kinds back to blank after ``RowKinds``
  has made each release sheet's columns numbers. ``EngineLedger`` sets a kind by a column's name only, or by a
  loop from 1 to a named column, so no other line can reach a staged place unseen.
- F4. The generated constants of both languages, and the writer's sheet areas, equal a fresh write.
- F5. The authored build shows each staged column: its header in row 4, "Not used yet" in row 3, and blank
  cells in rows 5 to 130. The ledger's grey rule keeps its CP3 area, and no formula of the workbook (cell,
  name, format, validation or chart) reads a staged column.

``test_cp4_gate`` holds the other side: no figure, formula, literal or name moves but the declared ones.
"""

from __future__ import annotations

from collections import Counter
from collections.abc import Iterator, Mapping
from dataclasses import replace
from functools import cache
from hashlib import sha256
import json
from pathlib import Path
import re
from tempfile import TemporaryDirectory
from typing import Any
from unittest import TestCase
from unittest.mock import patch

from lxml import etree

import cp4_gate as gate
import ledger_fields
from ledger_fields import Field
import precision_moves
import python_baseline
import python_baseline_model
import report_tables
from risk_engine import ledger, ledger_view
from workbook_formulas import Area, FormulaView, address_of, column_letter, references

ROOT = Path(__file__).resolve().parents[1]
ENGINE = ROOT / 'tools' / 'vba' / 'engine'
X = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
CP3_WIDTHS = {'Projection': 86, 'Cash_Flow': 49, 'Healthcare': 32, 'Roth_Access': 42, 'Checks': 13,
              'Year_Policy': 145, 'Funding_Detail': 47}
STAGED_WIDTHS = {'Projection': 28, 'Healthcare': 2, 'Year_Policy': 34}
# Name, sheet and column of the 414 fields of CP3, a line each, in the registry's order.
CP3_FIELDS = 'cd4e54a6ee4c9d02d1255f043807b7b454e9ba220da72b8bd4f5459e2ce5a5b8'
# The task that will write each staged field, held apart from the registry. A task takes its own fields out.
WRITTEN_BY_TASK = {
    'cp5-c1': 'healthcare.hsa_qualified_budget_portion healthcare.hsa_qualified_ltc_portion',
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
    'cp5-h5a': (
        'projection.surcharge_tier_primary projection.surcharge_tier_spouse year_policy.surcharge_floor_single_1 '
        'year_policy.surcharge_floor_single_2 year_policy.surcharge_floor_single_3 year_policy.surcharge_floor_single_4 '
        'year_policy.surcharge_floor_single_5 year_policy.surcharge_floor_joint_1 year_policy.surcharge_floor_joint_2 '
        'year_policy.surcharge_floor_joint_3 year_policy.surcharge_floor_joint_4 year_policy.surcharge_floor_joint_5 '
        'year_policy.surcharge_amount_1 year_policy.surcharge_amount_2 year_policy.surcharge_amount_3 '
        'year_policy.surcharge_amount_4 year_policy.surcharge_amount_5 year_policy.surcharge_base_year'
    ),
    'cp5-h5b': 'projection.surcharge_magi_used projection.surcharge_lookback_status',
    'cp5-h7-a': (
        'projection.rmd_start_age_statutory projection.rmd_start_age_used projection.rmd_start_age_basis '
        'year_policy.rmd_divisor'
    ),
    'cp5-m1': (
        'projection.senior_deduction year_policy.senior_deduction_per_person year_policy.senior_phaseout_start_single '
        'year_policy.senior_phaseout_start_joint year_policy.senior_phaseout_rate '
        'year_policy.senior_deduction_qualified_count'
    ),
}
AREAS = {'Projection': '$A$5:$DJ$130', 'Cash_Flow': '$A$5:$AW$130', 'Healthcare': '$A$5:$AH$130', 'Roth_Access': '$A$5:$AP$130',
         'Checks': '$A$5:$M$130', 'Year_Policy': '$A$5:$FW$130', 'Funding_Detail': '$A$5:$AU$130'}
MARKER = 'Not used yet'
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
    """Hash the name, sheet and column of each field that is not staged."""
    named = ledger_fields.staged()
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
    a named column. Any other form is refused, a number above all: no reader could tell which field it is.
    """
    found, last = [], ''
    for line in source.splitlines():
        code = line.split("'", 1)[0]
        if re.match(r'\s*(For j|Next j|j) ?(=|$)', code, re.IGNORECASE):  # The counter is known inside its loop only.
            loop = re.fullmatch(r'\s*For j = 1 To (\w+)\s*', code)
            last = loop[1] if loop else ''
        if not re.search(r'\bkinds\s*\(', code, re.IGNORECASE) or re.match(r'(Private|Public) Sub |    ReDim kinds\(', code):
            continue
        match = re.fullmatch(r'\s*kinds\(r, (?:([A-Z]+_AT) \+ )?(j|[A-Z][A-Z0-9_]*)\) = ENGINE_CELL_(?:BLANK|NUMBER|TEXT)\s*', code)
        column = '' if match is None else last if match[2] == 'j' else match[2]
        if match is None or column not in held or (match[1] or column) not in held:
            raise ValueError(f'EngineLedger sets a kind by something else than a named column: {line.strip()!r}')
        offset = held[match[1]] if match[1] else 0
        found += range(offset + 1, offset + held[column] + 1) if match[2] == 'j' else [offset + held[column]]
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
        """F1: 64 staged fields after the last CP3 column of three sheets, each with a task that will write it."""
        record, staged = json.loads(ledger_fields.REGISTRY.read_text(encoding='ascii')), ledger_fields.staged()
        self.assertEqual((record['schema'], ledger_fields.SCHEMA), (4, 4))
        self.assertEqual(record['staged'], staged)
        fields = staged_fields()
        self.assertEqual((len(staged), dict(Counter(field.sheet for field in fields))), (64, STAGED_WIDTHS))
        for sheet, width in STAGED_WIDTHS.items():
            first = CP3_WIDTHS[sheet] + 1
            self.assertEqual([field.index for field in fields if field.sheet == sheet], list(range(first, first + width)))
        self.assertEqual({field.v170_column for field in fields}, {''})
        self.assertEqual({field.sheet for field in fields if field.type == 'text'}, {'Projection'})
        self.assertEqual(sum(field.type == 'text' for field in fields), 7)
        tasks = {task['id'] for task in json.loads((ROOT / '.devloop' / 'tasks.json').read_text(encoding='utf-8'))['tasks']}
        self.assertLessEqual(set(staged.values()), tasks)
        self.assertEqual({task.split('-')[0] for task in staged.values()}, {'cp5'})
        self.assertEqual(wrong_tasks(staged), [])

    def test_each_broken_rule_of_the_map_is_named(self) -> None:
        """A map that is no map, an unknown field, a v1.7.0 field, a value that is no task id and a repeated key are each refused."""
        record, staged = json.loads(ledger_fields.REGISTRY.read_text(encoding='ascii')), ledger_fields.staged()
        first = next(iter(staged))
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
            text, last = ledger_fields.REGISTRY.read_text(encoding='ascii'), '"projection.senior_deduction": "cp5-m1"'
            for key, old, new in (('projection.senior_deduction', last, f'{last}, {last.replace("m1", "h5b")}'),
                                  ('staged', '"code_bases": {', '"staged": {}, "code_bases": {')):
                self.assertEqual(text.count(old), 1)
                path.write_text(text.replace(old, new), encoding='ascii')
                for read in (ledger_fields.load, ledger_fields.comparison_fields):
                    with self.subTest(key=key, read=read.__name__), self.assertRaisesRegex(ValueError, f'repeats the key {key!r}'):
                        read(path)

    def test_cp3_fields_do_not_move(self) -> None:
        """F2: the 414 fields of CP3 keep their name, sheet and column."""
        fields = list(ledger_fields.load())
        self.assertEqual(dict(Counter(field.sheet for field in fields if field.name not in ledger_fields.staged())), CP3_WIDTHS)
        self.assertEqual(cp3_digest(fields), CP3_FIELDS)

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
        """F3 in Python: 64 fields blank in 126 rows of the 55 recorded plans and of the example's four readings."""
        places = [(field.sheet, field.column) for field in staged_fields()]
        self.assertEqual(len(places), 64)
        plans = [*gate.plan_views(), *((f'example {name}', gate.example(name).view) for name in gate.READINGS)]
        self.assertEqual(len(plans), 59)
        for plan, view in plans:
            with self.subTest(plan=plan):
                self.assertEqual(len(view.cells), 478 * 126)
                for cells in (view.values, view.cells):
                    held = [(sheet, row, column) for sheet, column in places
                            for row in range(ledger.FIRST_ROW, ledger.LAST_ROW + 1) if cells[sheet, row, column] is not None]
                    self.assertEqual(held, [])

    def test_a_sourced_field_cannot_be_staged(self) -> None:
        """A field has a source or is staged, never both: the view refuses a staged field that something writes."""
        self.assertEqual({ledger_view.field_source(name) for name in ledger.STAGED}, {'staged'})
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
        """F3 in VBA: the generated list is the 30 staged places of the release sheets, applied after the number loop."""
        source = (ENGINE / 'EngineLedgerFields.bas').read_text(encoding='ascii')
        self.assertEqual(blank_positions(source), staged_positions())
        self.assertEqual(staged_positions(), [*range(87, 115), 196, 197])
        rows = (ENGINE / 'EngineLedger.bas').read_text(encoding='ascii').split('Private Sub RowKinds(', 1)[1].split('End Sub', 1)[0]
        numbers = '    For j = 1 To POLICY_AT\n        kinds(r, j) = ENGINE_CELL_NUMBER\n    Next j\n'
        self.assertIn(numbers + '    EngineLedgerFields_BlankStaged r, kinds\n', rows)
        self.assertEqual(rows.count('ENGINE_CELL_NUMBER'), 1)
        # Beside that loop, which the generated procedure follows, no line of the engine sets a staged place's kind.
        held, ledger_rows = constants(source), (ENGINE / 'EngineLedger.bas').read_text(encoding='ascii')
        every = [place for place, name in enumerate(ledger.BY_NAME, 1) if name in ledger.STAGED]
        self.assertEqual(len(every), 64)
        self.assertEqual(ledger_rows.count(numbers), 1)
        written = written_kinds(ledger_rows.replace(numbers, ''), held)
        self.assertGreater(len(written), 145 + 47)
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
            for sheet in STAGED_WIDTHS:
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
        self.assertEqual(greyed, [f'A5:{column_letter(CP3_WIDTHS[sheet])}130'])

    def test_no_formula_reads_a_staged_column(self) -> None:
        """F5: no cell, name, conditional format, validation or chart of the workbook reads a staged column."""
        with FormulaView(gate.authored()) as view:
            found, count = staged_readers(view)
        self.assertEqual(found, [])
        self.assertGreater(count, 28_000)


class Controls(TestCase):
    """Each check above fails on the fault it is for."""

    def test_a_staged_value_is_seen(self) -> None:
        """A value written to a staged field stops the view, and a missing or extra VBA line changes the list."""
        model, years = plan_and_years()
        field = staged_fields()[0]
        opening = ledger_view._opening

        def planted(plan: Any) -> Mapping[str, dict[str, Any]]:
            """Give the opening rows with a zero in one staged field."""
            rows = opening(plan)
            rows[field.sheet][field.column] = 0.0
            return rows

        with patch.object(ledger_view, '_opening', planted), self.assertRaisesRegex(ValueError, f'{field.name} is staged and holds'):
            ledger_view.kernel_values(model, years)
        source = (ENGINE / 'EngineLedgerFields.bas').read_text(encoding='ascii')
        line = '    kinds(r, PROJECTION_DEFERRAL_EXCESS_PRIMARY) = ENGINE_CELL_BLANK\n'
        self.assertEqual(blank_positions(source.replace(line, '')), staged_positions()[1:])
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
        for planted, place in (('kinds(r, POLICY_AT + YEAR_POLICY_RMD_DIVISOR) = ENGINE_CELL_NUMBER', 252 + 174),
                               ('For j = 1 To YEAR_POLICY_DEFERRAL_LIMIT\n    kinds(r, POLICY_AT + j) = ENGINE_CELL_NUMBER', 252 + 146)):
            with self.subTest(planted=planted):
                self.assertIn(place, written_kinds(rows.replace(text, f'{text}    {planted}\n'), held))

    def test_a_moved_field_and_a_stale_block_are_seen(self) -> None:
        """A CP3 field moved one column changes the digest, and a registry that differs makes each output stale."""
        fields = list(ledger_fields.load())
        moved = [replace(field, column='J', index=10) if field.name == 'projection.gross_wages' else field for field in fields]
        self.assertNotEqual(cp3_digest(moved), CP3_FIELDS)
        self.assertEqual(wrong_tasks(ledger_fields.staged() | {'year_policy.rmd_divisor': 'cp5-m1'}),
                         ['year_policy.rmd_divisor: cp5-m1, listed cp5-h7-a'])
        self.assertNotEqual(ledger_fields.emit_vba(moved), (ENGINE / 'EngineLedgerFields.bas').read_text(encoding='ascii'))
        shorter = {sheet: columns[:-1] if sheet == 'Year_Policy' else columns for sheet, columns in ledger.COLUMNS.items()}
        with patch.object(ledger, 'COLUMNS', shorter):
            self.assertNotIn(report_tables.render(), (ENGINE / 'EngineWriter.bas').read_text(encoding='ascii'))

    def test_a_reader_of_a_staged_column_is_seen(self) -> None:
        """A formula, a whole-column range and a name that reach a staged column are each named; a CP3 column is not."""
        last, first = staged_fields()[-1], staged_fields()[0]
        before = column_letter(first.index - 1)
        cases = ((f'SUM({last.sheet}!{last.column}5:{last.column}9)', 1), (f'{first.sheet}!A5:{first.column}5', 1),
                 (f'Engine_Out_{first.sheet}', 1), (f'SUM({first.sheet}!A5:{before}130)', 0))
        with FormulaView(gate.authored()) as view:
            for text, count in cases:
                with self.subTest(text=text), patch(f'{__name__}.formulas', return_value=[('Summary', 'A1', text)]):
                    self.assertEqual((len(staged_readers(view)[0]), staged_readers(view)[1]), (count, 1))

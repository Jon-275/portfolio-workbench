"""Hold the visible order of Plan Inputs, its two layout versions and the input rows that no rule reads yet.

Invariants:

- I1. The current map is one to one: each entry cell of ``Inputs`` has one visible cell, and keeps its address.
- I2. The v1 map is the one the tracked v1.7.0 workbook holds.
- I3. A workbook is read through the map its own marker names. An unknown marker, or one that is not the map of
  the workbook's links, is refused.
- I4. No input is on a row number that both engines use for an investment return measure.
- I5. A workbook or record with no cell for a staged input stands for that input's carry value, and so does the
  dormant spouse of a Single plan.
- I6. Both engines read each staged row, by lists made from one source, and none of the lists that feed a rule names
  it. ``test_new_inputs_inactive`` holds that no value moves a figure.
- I7. On v2 a person enters a birth year, and ``Inputs`` rows 8 and 9 stay the ages: the opening year less that
  year. A blank stays blank. On v1 the entry is the age. Every reader and writer of ``Inputs`` deals in ages.
- I8. A birth year that gives an age outside 0 to 125 is refused by the name of its visible cell, and a bad opening
  year is named before it.
- I9. An edit of ``Inputs`` that moves the opening year keeps the ages of the workbook it is made in, whoever writes it.
- I10. Each staged row accepts the values ``VALUES`` lists, in Excel's entry rule and in the check of ``Inputs`` column
  I alike. A blank is accepted where the row may be blank, and is not a 0.
- I11. ``Inputs!B154`` is "OK" or the first of those checks that is not, ``B70`` needs it, and the first cell of ``Plan
  Inputs`` that speaks shows it after every older message. The spouse rows are checked only in a Joint plan.
- I12. Column H of ``Plan Inputs`` is the status column, and the section index stands in column J.

``policy_moves`` holds that nothing else in the workbook moves. It does not hold that a visible
label is on the row whose entry feeds the input of that name, which ``Build`` does, nor the entry rules, number
formats, widths, locks and links of ``Plan Inputs``, which ``Editor``, ``Validation`` and ``Status`` do.
"""

from __future__ import annotations

from collections.abc import Callable, Mapping
from copy import deepcopy
import json
from pathlib import Path
import re
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from typing import Any, NamedTuple
from unittest import TestCase, main
from zipfile import ZipFile

from lxml import etree

import cp4_gate
import engine_context
import engine_denominators
import input_order
import plan_notices
from model_acceptance import check_release_package
import python_baseline as baseline
import saved_ledger
from risk_engine import fact_fields
from risk_engine.plan_inputs import PlanInputs, load_plan_inputs
from risk_engine.scenario import SCENARIO_INPUT_ROWS, ScenarioError
from reader_refusal_census_cases import moved_entries
from workbook_formulas import FormulaView
from workbook_privacy import audit_fixture
from xlsx_acceptance import prepare_xlsx
from xlsx_read import Workbook
from xlsx_values import X, sheet_parts, write_values

ROOT = Path(__file__).resolve().parents[1]
READER = ROOT / 'tools' / 'vba' / 'engine' / 'EngineSheetRead.bas'
V1, V2, V3 = input_order.V1_VERSION, input_order.V2_VERSION, input_order.NATIVE_VERSION
# The three rows whose label changed when funds took the place of the asset classes.
FUND_LABELS = {15: 'Investment mix during working years', 16: 'Investment mix in retirement', 131: 'Adviser or account fee (not fund fees)'}
STAGED_ROWS = tuple(range(143, 154))
# HSA coverage has a rule since cp5-h4-5, the shares since cp5-c1, last year's wages since cp5-h4-4, the spouse's benefit since cp5-h1-2,
# the basis of each benefit since cp5-h1-3 and the birth months since cp5-h1-4.
USED_ROWS = tuple(range(143, 154))
BIRTH_YEARS = {f'{column}{row}' for column in 'DEF' for row in (8, 9)}
RELAY = re.compile(r"=?IF\(ISBLANK\('Plan Inputs'!\$([A-F])\$(\d+)\),\"\",'Plan Inputs'!\$\1\$\2\)")

AGE_RELAY = re.compile(r"=?IF\(ISBLANK\('Plan Inputs'!\$([DEF])\$(\d+)\),\"\",IF\(COUNT\('Plan Inputs'!\$\1\$\2,\$B\$130\)=2,"
                       r"\$B\$130-'Plan Inputs'!\$\1\$\2,'Plan Inputs'!\$\1\$\2\)\)")


# What each staged row accepts and what it refuses: blank, zero, a value inside, the ends, one past them, a part of a
# whole number and a text. ``ordered_inputs_acceptance`` enters the same values in Calc.
_CHOICE = ((None, 1, 2), (0, 3, 1.5, '1'))
_SHARE = ((0, 0.35, 1), (None, -0.01, 1.01, '35%'))
_MONTH = ((None, 1, 12), (0, 13, 6.5, '7'))
_WAGES = ((None, 0, 1e12), (-1, 1e12 + 1, '700'))
VALUES: dict[int, tuple[tuple[Any, ...], tuple[Any, ...]]] = {
    143: _CHOICE, 144: _SHARE, 145: _SHARE, 146: ((0, 24000, 1e12), (None, -1, 1e12 + 1, '9000')),
    147: ((62, 67, 70), (None, 61, 71, 66.5, '67')), 148: _CHOICE, 149: _CHOICE, 150: _MONTH, 151: _MONTH, 152: _WAGES, 153: _WAGES,
}
JOINT_ONLY = (146, 147, 149, 151, 153)
# What the plan status says of each row, before the place it adds.
ASKED = {143: 'Enter 1 or 2', 144: 'Enter a percentage from 0% to 100%', 145: 'Enter a percentage from 0% to 100%',
         146: 'Enter an amount from 0 to 1 trillion', 147: 'Enter a whole Social Security claim age from 62 to 70', 148: 'Enter 1 or 2', 149: 'Enter 1 or 2',
         150: 'Enter a whole month from 1 to 12', 151: 'Enter a whole month from 1 to 12',
         152: 'Enter an amount from 0 to 1 trillion', 153: 'Enter an amount from 0 to 1 trillion'}

# What it adds after the place, for a claim that is made or late, for no benefit (cp5-h1-1) and for a month that is not needed (cp5-h1-4).
ADDED = {147: '. If your spouse has claimed, enter the age then. If they claimed after 70, or are over 70 and have not, enter 70. '
              'With no benefit, enter 0 for it and any of these ages.',
         150: ' unless you claim Social Security before 67 and have wages in the year you reach 67.',
         151: ' unless your spouse claims Social Security before 67 and has wages in the year they reach 67.',
         **dict.fromkeys((148, 149), ' if there is no benefit.')}
# The rows the check of a basis reads: the amount, the person's age and their claim age. Then the rows it names on Plan Inputs.
BASIS = {148: (44, 8, 45, 25, 21), 149: (146, 9, 147, 26, 23)}
# When a birth month may not be blank: the person claims before 67 and has wages and a benefit in the year they reach it (cp5-h1-4).
NEEDED = {
    150: 'IF(COUNT(B8,B10,B12,B13,B44,B45,B53)=7,AND(B8<67,B45<67,B10>67,B53>=67,B12>0,B13>-1,IF(COUNTIF(B137,"Joint"),IF(COUNT(B11,B54,B55,B126,'
         'B146)=5,IF(B54<67,B55*(B44+B146)>0,AND(B44>0,OR(B11=1,B126>0))),FALSE),B44>0)),FALSE)',
    151: 'IF(COUNT(B8,B9,B10,B11,B12,B13,B53,B54,B126,B146,B147)=11,AND(B9<67,B147<67,B146>0,B12>0,B13>-1,B11<>1,B126<1,B8+67-B9<B10,'
         'B8+67-B9<=B53,B8+67-B9<=B54),FALSE)'}


def said_of(row: int) -> str:
    """The message of the plan status for a staged row with a value it refuses."""
    blank = ', or leave it blank' if None in VALUES[row][0] else ''
    return f'{ASKED[row]} on Plan Inputs row {input_order.ROWS[row]}{blank}{ADDED.get(row, '')}'


class Range(NamedTuple):
    """The values an entry rule or a check accepts."""

    low: float
    high: float
    whole: bool
    blank: bool

    def accepts(self, value: object) -> bool:
        """Whether a cell with this value is accepted, a text never."""
        if value is None:
            return self.blank
        return isinstance(value, (int, float)) and self.low <= value <= self.high and (not self.whole or value == int(value))


def text_of(cells: Mapping[str, str], address: str) -> str | None:
    """A recorded literal text without its quotes, or none for an empty cell."""
    held = cells.get(address)
    return None if held is None else held.strip('"')


def on_return_keys(rows: tuple[int, ...]) -> list[int]:
    """The rows that both engines already use for an investment return measure."""
    return [row for row in rows if row in input_order.RETURN_MEASURE_ROWS]


def editor(root: Any, styles: Any, version: str) -> dict[tuple[str, str], object]:
    """The entry rule and number format of each input by its ``Inputs`` address, and where each link lands.

    A rule names the inputs it reads by their ``Inputs`` addresses, and a link lands on a text, or in a row with none on
    the input of that row.
    """
    logical = {visible: source for source, visible in input_order.LAYOUTS[version].items()}

    def named(text: str | None) -> str:
        """A formula of a rule with each visible cell as its input. A cell of another sheet stays."""
        return re.sub(r'\w+![$A-Z\d:]+|\$?\b([A-Z]{1,2})\$?(\d+)\b',
                      lambda at: logical[at[1] + at[2]] if at[1] else at[0], text or '')

    codes = {code.get('numFmtId'): code.get('formatCode') for code in styles.iter(X + 'numFmt')}
    formats, cells = styles.find(X + 'cellXfs'), {cell.get('r'): cell for cell in root.iter(X + 'c')}
    found: dict[tuple[str, str], object] = {}
    for rule in root.iter(X + 'dataValidation'):
        kept = {name: value for name, value in rule.attrib.items() if name != 'sqref'}
        for visible in rule.get('sqref').split():
            found['rule', logical[visible]] = (kept, named(rule.findtext(X + 'formula1')), named(rule.findtext(X + 'formula2')))
    for visible, source in logical.items():
        number = formats[int(cells[visible].get('s', '0'))].get('numFmtId')
        found['format', source] = codes.get(number, number)
    for link in root.iter(X + 'hyperlink'):
        sheet, _, target = link.get('location').rpartition('!')
        if sheet.strip("'") == input_order.SHEET:
            place = 'top' if int(link.get('ref')[1:]) < input_order.SECTION_START else 'index'
            landed = ''.join(cells[target].itertext()) if target in cells else ''
            landed = landed or logical[f'A{target[1:]}']
            found['link', f'{place}: {"".join(cells[link.get("ref")].itertext())}'] = landed
    return found


def editor_of(book: Path) -> tuple[Any, Any]:
    """Read the parts of a workbook that hold the look of ``Plan Inputs``: the sheet and the styles."""
    with ZipFile(book) as archive:
        return tuple(etree.fromstring(archive.read(part)) for part in (sheet_parts(archive)[input_order.SHEET], 'xl/styles.xml'))


def with_values(source: Path, target: Path, cells: Mapping[str, Mapping[str, Any]]) -> Path:
    """Copy a workbook with some entered values replaced."""
    write_values(source, target, {sheet: dict(values) for sheet, values in cells.items()})
    return target


class Maps(TestCase):
    """I1, I2 and I4: the two layout maps."""

    def test_v2_is_one_to_one(self) -> None:
        """Each entry has its own visible cell: 109 a scenario and 355 in all, with 33 for the staged rows."""
        entries = input_order.ENTRIES
        self.assertIs(input_order.LAYOUTS[V3], entries)
        self.assertEqual((len(entries), len(set(entries.values()))), (355, 355))
        for column in 'DEF':
            self.assertEqual(sum(source[0] == column for source in entries), 109)
        self.assertTrue(all(source[0] == visible[0] for source, visible in entries.items()))
        self.assertEqual({source for source in entries if int(source[1:]) in STAGED_ROWS},
                         {f'{column}{row}' for row in STAGED_ROWS for column in 'DEF'})
        self.assertEqual(tuple(staged.row for staged in input_order.STAGED), STAGED_ROWS)
        household = [source for source, visible in sorted(input_order.ROWS.items(), key=lambda pair: pair[1]) if visible < 18]
        self.assertEqual(household, [130, 136, 137, 7, 8, 150, 9, 151, 10, 53])

    def test_v1_is_the_tracked_workbook(self) -> None:
        """The frozen map is the 322 links the tracked workbook holds, and its marker is v1."""
        with FormulaView(baseline.published_workbook()) as view:
            self.assertEqual(view.cell('Inputs', input_order.MARKER).value, V1)
            found = {address: found[1] + found[2] for address, cell in view.sheet('Inputs').items()
                     if cell.is_formula and (found := RELAY.fullmatch(cell.formula or ''))}
        self.assertEqual(len(found), 322)
        self.assertEqual(found, input_order.V1_ENTRIES)

    def test_existing_entries_keep_their_logical_cells(self) -> None:
        """Every v1 entry keeps its Inputs cell, label and unit but for five. Only these rows go to another section."""
        self.assertEqual(set(input_order.ENTRIES) - set(input_order.V1_ENTRIES), set(input_order.CARRY))
        self.assertLess(set(input_order.V1_ENTRIES), set(input_order.ENTRIES))
        was, now = (build['literals']['Inputs'] for build in (cp4_gate.recorded_build(), cp4_gate.found_build()))
        for row in input_order.ROWS.keys() - set(STAGED_ROWS):
            for column in 'AC':
                if f'{column}{row}' in ('A44', 'C55'):
                    continue  # The primary's own benefit, and a share in place of dollars (cp5-h1-2).
                label = json.dumps(FUND_LABELS[row]) if column == 'A' and row in FUND_LABELS else was.get(f'{column}{row}')
                self.assertEqual(now.get(f'{column}{row}'), label, row)
        section = {row: name for name, rows in input_order.SECTIONS for row in rows}
        self.assertEqual({section[row] for row in (138, 139, 140, 141, 122, 123)}, {'Spending and healthcare'})
        self.assertEqual((section[121], section[124]), ('Savings and contributions', 'Survivor and long-term care'))

    def test_no_staged_row_on_a_return_key(self) -> None:
        """No entry is on a return measure's row, and a planted input on row 17 is named."""
        self.assertEqual(on_return_keys(tuple(input_order.ROWS)), [])
        self.assertEqual(on_return_keys((17, *STAGED_ROWS)), [17])


class Version(TestCase):
    """I3: the marker chooses the map at every reader."""

    def test_marker_and_sites(self) -> None:
        """The build is v3, and each reader refuses an unknown marker and a marker that is not of its links."""
        build = cp4_gate.authored()
        with FormulaView(build) as view:
            self.assertEqual(view.cell('Inputs', input_order.MARKER).value, V3)
        self.assertEqual(input_order.layout_of(SimpleNamespace(parts={'Inputs': 'xl/worksheets/sheet1.xml'})), {'ordered': False, 'version': V3})
        for marker in (None, 1, 'ordered-inputs-native-v4'):
            with self.subTest(marker=marker), self.assertRaisesRegex(ValueError, 'unknown layout version'):
                input_order.known_version(marker)
        for marker, row in ((V1, 105), (V2, 49), (V3, 49)):
            self.assertEqual(input_order.entry_checks('ISFORMULA(Inputs!D122)', marker), f"ISFORMULA('Plan Inputs'!$D${row})")
        with TemporaryDirectory() as folder:
            for name, source, marker, said in (('v1 marker on v3 links', build, V1, 'calculation link'), ('v2 marker on v3 links', build, V2, 'calculation link'),
                                               ('v2 marker on v1 links', baseline.published_workbook(), V2, 'calculation link'),
                                               ('v3 marker on v1 links', baseline.published_workbook(), V3, 'calculation link'),
                                               ('unknown marker', build, 'ordered-inputs-native-v4', 'layout version')):
                book = with_values(source, Path(folder) / f'{name}{source.suffix}', {'Inputs': {input_order.MARKER: marker}})
                with self.subTest(name), self.assertRaisesRegex(ScenarioError, said):
                    load_plan_inputs(book)
                if marker not in input_order.LAYOUTS:
                    with self.subTest(name, site='writer'), self.assertRaisesRegex(ValueError, 'unknown layout version'):
                        with_values(book, Path(folder) / 'again.xlsx', {'Inputs': {'D25': 1}})
                with self.subTest(name, site='privacy'), Workbook(book) as opened, self.assertRaises(ValueError):
                    audit_fixture(opened, state_filing_candidate=True)

    def test_an_edit_goes_to_the_cell_of_the_files_own_layout(self) -> None:
        """One edit of Inputs!D25 is written at D22 of the tracked workbook and at D28 of a new build."""
        with TemporaryDirectory() as folder:
            for source, visible in ((baseline.published_workbook(), 'D22'), (cp4_gate.authored(), 'D28')):
                book = with_values(source, Path(folder) / f'{visible}{source.suffix}', {'Inputs': {'B4': 1, 'D25': 7654.25}})
                with self.subTest(visible), FormulaView(book) as view:
                    self.assertEqual(view.cell(input_order.SHEET, visible).value, 7654.25)
                    self.assertEqual(load_plan_inputs(book).values[25], 7654.25)
        self.assertEqual(moved_entries({'D22': 1, 'C128': 2}, V1, V3), {'D28': 1, 'C139': 2})

    def test_tracked_workbook_reads_as_before(self) -> None:
        """The recorded households load from the tracked v1 workbook to their recorded entries and v6 digests."""
        for household in baseline.households():
            record = baseline.read(household.name)
            with self.subTest(household.name):
                inputs = saved_ledger.plan_inputs(record)
                self.assertEqual(dict(inputs.values), saved_ledger.entered_rows(record) | saved_ledger.carried_rows()
                                 | saved_ledger.twin_rows(record))
                # A refused household is read as its twin, whose own entries its digest covers.
                self.assertEqual(inputs.digest == record['input_digest'], not saved_ledger.refusal(record))


class BirthYears(TestCase):
    """I7 and I8: a birth year is entered on v2, and everything that reads ``Inputs`` still reads an age."""

    def test_the_links_give_ages(self) -> None:
        """Each v2 link of rows 8 and 9 takes the birth year from the opening year, and a v1 link hands on the age."""
        relays = cp4_gate.found_build()['sheets']['Inputs']
        for source in sorted(BIRTH_YEARS):
            with self.subTest(source):
                found = AGE_RELAY.fullmatch(relays[source])
                self.assertIsNotNone(found)
                self.assertEqual(found and found[1] + found[2], input_order.ENTRIES[source])
                self.assertRegex(input_order.relay(source, V1), RELAY)
        self.assertEqual(input_order.BIRTH_YEARS, {V1: frozenset(), V2: BIRTH_YEARS, V3: BIRTH_YEARS})

    def test_the_example_keeps_its_ages(self) -> None:
        """The entered years give 35 and 33 in each scenario, and the oldest and youngest accepted ages are read."""
        build = cp4_gate.authored()
        with FormulaView(build) as view:
            self.assertEqual([view.cell(input_order.SHEET, f'{column}{row}').value for row in (12, 14) for column in 'DEF'],
                             [1991] * 3 + [1993] * 3)
        for scenario in (1, 2, 3):
            values = load_plan_inputs(build, overrides={input_order.SHEET: {'B4': scenario}}).values
            self.assertEqual((values[8], values[9]), (35, 0 if scenario == 1 else 33), 'scenario 1 is a Single plan')
        for year, age in ((2026, 0), (1901, 125)):
            values = load_plan_inputs(build, overrides={input_order.SHEET: {'B4': 2, 'E14': year}}).values
            self.assertEqual(values[9], age)

    def test_ages_follow_the_opening_year(self) -> None:
        """A later opening year makes both people older by as much, and the inputs are no longer those of the saved result."""
        build = cp4_gate.authored()
        was, now = (load_plan_inputs(build, overrides={input_order.SHEET: {'B4': 2, 'B8': year}}) for year in (2026, 2028))
        self.assertEqual((now.values[130], now.values[8], now.values[9]), (2028, 37, 35))
        self.assertNotEqual(was.digest, now.digest)

    def test_a_bad_birth_year_is_named_by_its_cell(self) -> None:
        """The reader names the visible cell of a bad year, the opening year before it, and no spouse of a Single plan."""
        build = cp4_gate.authored()
        reason = 'enter a whole birth year that gives an age from 0 to 125 in the opening year'
        for cell in ('E12', 'E14'):
            for value in (2027, 1900, 1991.5, 35, '1991', None):
                with self.subTest(cell=cell, value=value), self.assertRaisesRegex(ScenarioError, f'^Plan Inputs!{cell}: {reason}'):
                    load_plan_inputs(build, overrides={input_order.SHEET: {'B4': 2, cell: value}})
        for opening in (None, 2025, '2026'):
            with self.subTest(opening=opening), self.assertRaisesRegex(ScenarioError, '^Plan Inputs!B8: '):
                load_plan_inputs(build, overrides={input_order.SHEET: {'B8': opening}})
        single = load_plan_inputs(build, overrides={input_order.SHEET: {'B4': 2, 'E10': 'Single', 'E14': 2027}})
        self.assertEqual(single.values[9], 0)
        with self.assertRaisesRegex(ScenarioError, '^Inputs!D8: '):
            load_plan_inputs(baseline.published_workbook(), overrides={input_order.SHEET: {'D12': 126}})

    def test_an_age_is_written_as_the_birth_year(self) -> None:
        """One edit of the ages gives the same ages on both layouts, and an edit of the opening year alone keeps them."""
        for edit, ages in (({'E8': 60, 'E9': 58}, (60, 58)), ({'B130': 2030, 'E8': 60}, (60, 33)), ({'B130': 2030}, (35, 33))):
            for source in (baseline.published_workbook(), cp4_gate.authored()):
                with self.subTest(edit=edit, source=source.name), TemporaryDirectory() as folder:
                    values = load_plan_inputs(with_values(source, Path(folder) / f'book{source.suffix}', {'Inputs': {'B4': 2, **edit}})).values
                    self.assertEqual((values[8], values[9]), ages)
        self.assertEqual(input_order.fixture_entries({'D8': 60, 'B130': 2030}),
                         {'D12': 1970, 'B8': 2030, **{f'{c}12': 1995 for c in 'EF'}, **{f'{c}14': 1997 for c in 'DEF'}})
        self.assertEqual(input_order.fixture_entries({'D8': '', 'E9': None, 'F9': '=33'}), {'D12': '', 'E14': None, 'F14': '=33'})
        self.assertEqual(input_order.fixture_entries({'D8': 60}, V1), {'D12': 60})

    def test_a_new_opening_year_keeps_the_ages_of_the_workbook(self) -> None:
        """A workbook whose ages are not the example's keeps them when an edit of Inputs moves the opening year."""
        writers: tuple[Callable[[Path, Path, dict[str, dict[str, Any]]], object], ...] = (with_values, prepare_xlsx)
        for source in (baseline.published_workbook(), cp4_gate.authored()):
            for write in writers:
                with self.subTest(source=source.name, write=write.__name__), TemporaryDirectory() as folder:
                    older, moved = (Path(folder) / f'{name}{source.suffix}' for name in ('older', 'moved'))
                    with_values(source, older, {'Inputs': {'B4': 2, 'E8': 60, 'E9': 58}})
                    write(older, moved, {'Inputs': {'B130': 2028}})
                    values = load_plan_inputs(moved).values
                    self.assertEqual((values[130], values[8], values[9]), (2028, 60, 58))

    def test_the_sheet_asks_for_a_birth_year(self) -> None:
        """The entry rule, the messages of the plan status and the active cell all speak of the birth year."""
        build = cp4_gate.found_build()
        with ZipFile(cp4_gate.authored()) as archive:
            root = etree.fromstring(archive.read(sheet_parts(archive)[input_order.SHEET]))
            formats = etree.fromstring(archive.read('xl/styles.xml')).find(X + 'cellXfs')
        # A year shows as 1991, not as 1,991: number format 1 is a plain whole number.
        styles = {cell.get('r'): int(cell.get('s', '0')) for cell in root.iter(X + 'c')}
        self.assertEqual({formats[styles[f'{column}{row}']].get('numFmtId') for column in 'BDEF' for row in (12, 14)}, {'1'})
        rules = {cell: rule for rule in root.iter(X + 'dataValidation') for cell in (rule.get('sqref') or '').split()}
        for source in sorted(BIRTH_YEARS):
            rule = rules[input_order.ENTRIES[source]]
            self.assertEqual((rule.get('type'), rule.get('operator'), rule.findtext(X + 'formula1'), rule.findtext(X + 'formula2')),
                             ('whole', 'between', '$B$8-125', '$B$8'))
            self.assertIn('birth year', rule.get('error') or '')
        # The one rule that asks whether a retired year is shown takes the age from the birth year.
        for column in 'DEF':
            cell, last, retirement, birth = (input_order.ENTRIES[f'{column}{row}'] for row in (62, 53, 10, 8))
            self.assertEqual(rules[cell].findtext(X + 'formula1'),
                             f'AND(ISNUMBER({cell}),{cell}>=0,OR({cell}>0,{last}<MAX({retirement},$B$8-{birth}+1)))')
        status = cp4_gate.whole_formulas(build['sheets'], 'Inputs')['B71']
        first = [status.index(text) for text in ('Enter the opening year', 'Enter your birth year on Plan Inputs row 12',
                                                 'Check your birth year on Plan Inputs row 12', 'Enter your spouse’s birth year on Plan Inputs row 14',
                                                 'Check your spouse’s birth year on Plan Inputs row 14')]
        self.assertEqual(first, sorted(first))
        self.assertNotIn('Enter your current age', status)
        for visible in (12, 14):
            entry = f'INDEX(D{visible}:F{visible},1,$B$4)'
            self.assertEqual(build['sheets'][input_order.SHEET][f'B{visible}'], f'IFERROR(IF(OR(ISBLANK({entry}),{entry}=""),"",{entry}),"")')


class Carry(TestCase):
    """I5: what a staged input stands for where there is no cell for it."""

    def test_defaults(self) -> None:
        """A v1 workbook and a saved record give the carry values, and a Single plan ignores spouse cells."""
        carried = {143: '', 144: 0, 145: 0, 146: 0, 147: 67, 148: '', 149: '', 150: '', 151: '', 152: '', 153: ''}
        with FormulaView(baseline.published_workbook()) as view:
            entered = {int(source[1:]): view.cell(input_order.SHEET, visible).value
                       for source, visible in input_order.LAYOUTS[V1].items() if source[0] == 'E'}
        saved = saved_ledger.entered_rows(baseline.read(baseline.EXAMPLE))
        for name, rows in (('v1 workbook', entered), ('saved record', saved)):
            for joint in (True, False):
                with self.subTest(name, joint=joint):
                    self.assertEqual(input_order.staged_values(rows, joint=joint), carried)
        given: dict[int, object] = {143: 2, 144: .5, 145: .25, 146: 9000, 147: 63, 148: 1, 149: 2, 150: 4, 151: 9, 152: 0, 153: 700}
        self.assertEqual(input_order.staged_values(given, joint=True), given)
        self.assertEqual(input_order.staged_values(given, joint=False), given | {146: 0, 147: 67, 149: '', 151: '', 153: ''})

    def test_the_build_holds_the_carry_values(self) -> None:
        """Every scenario of a new build starts from them, so the example is the one the older workbook held. Its benefit is at the claim age."""
        example = {**input_order.CARRY, 'D148': 1, 'E148': 1, 'F148': 1}
        self.assertEqual(input_order.EXAMPLE_STAGED, example)
        with FormulaView(cp4_gate.authored()) as view:
            for source, value in example.items():
                found = view.cell(input_order.SHEET, input_order.ENTRIES[source]).value
                self.assertEqual('' if found is None else found, value, source)


class Scenarios(TestCase):
    """The scenario selector reads each scenario's own column."""

    def test_three_scenarios_and_the_selector(self) -> None:
        """Three scenarios with one title keep their own values through 1, 2, 3 and back to 1."""
        column = {1: 'D', 2: 'E', 3: 'F'}
        cells = {f'{letter}{row}': value for number, letter in column.items()
                 for row, value in ((7, 'Same title'), (25, 1000. * number), (124, number / 10), (44, 100. * number))}
        cells |= {f'{letter}{row}': number for number, letter in column.items() for row in (150, 152)}
        with TemporaryDirectory() as folder:
            found: list[PlanInputs] = []
            for step, selected in enumerate((1, 2, 3, 1)):
                book = with_values(cp4_gate.authored(), Path(folder) / f'{step}.xlsx', {'Inputs': {'B4': selected, **cells}})
                inputs = load_plan_inputs(book)
                found.append(inputs)
                with self.subTest(selected=selected):
                    self.assertEqual([inputs.values[row] for row in (25, 124, 44, 150, 152)],
                                     [1000. * selected, selected / 10, 100. * selected, selected, selected])
                with FormulaView(book) as view:
                    for source, value in cells.items():
                        self.assertEqual(view.cell(input_order.SHEET, input_order.ENTRIES[source]).value, value, source)
        self.assertEqual(found[0], found[3])
        self.assertEqual(len({inputs.digest for inputs in found}), 3)


class Editor(TestCase):
    """What a person meets on ``Plan Inputs`` beside the texts: the entry rules, the number formats and the links."""

    def test_rules_formats_and_links_are_the_tracked_workbooks(self) -> None:
        """Each older input has the rule and format it had, and each section link lands on its heading.

        Six things differ, each by name: an age is now a birth year, a plain whole number no later than the opening
        year; the safe withdrawal rate must be above 0; the Marketplace income reference must be when the plan shows
        a retired year; the start age of required withdrawals is from 72 to 120 or blank; a Social Security claim age is
        from 62 to 70 (cp5-h1-1); and a mix is one of eight names, where it was 1, 2 or 3. The engine build asks for the last three, and the tracked workbook was built without them.
        """
        was = editor(*editor_of(baseline.published_workbook()), V1)
        root, styles = editor_of(cp4_gate.authored())

        def moved(root: Any) -> set[tuple[str, str]]:
            """Name what is not the tracked workbook's."""
            now = editor(root, styles, V3)
            return {key for key in was.keys() | now.keys() if was.get(key) != now.get(key) and key[1] not in input_order.CARRY}

        rules = {source for kind, source in was if kind == 'rule'}
        self.assertEqual(len(rules), 311)
        self.assertEqual(set(input_order.V1_ENTRIES) - rules, {'D7', 'E7', 'F7', *(f'A{row}' for row in range(75, 83))}, 'texts')
        named = {*(('rule', f'{column}{row}') for column in 'DEF' for row in (8, 9, 15, 16, 41, 45, 62, 67)), *(('format', source) for source in BIRTH_YEARS)}
        self.assertEqual(moved(root), named)
        found = {what: landed for (kind, what), landed in editor(root, styles, V3).items() if kind == 'link'}
        first = input_order.SECTIONS[0][0]
        self.assertEqual({what: landed for what, landed in found.items() if what.partition(': ')[2] != landed},
                         {'top: Section index': first, 'top: Advanced inputs': 'Investment and cost assumptions',
                          'top: One-time expenses': 'A82', 'index: One-time expenses': 'A82'}, 'the last row shows the whole table')
        self.assertEqual({what for what in found if what.startswith('index')}, {f'index: {title}' for title, _ in input_order.SECTIONS})

        def planted(change: Callable[[Any], None]) -> set[tuple[str, str]]:
            """Name what a change of the sheet moves beside the differences above."""
            changed = deepcopy(root)
            change(changed)
            return moved(changed) - named

        def of(root: Any, tag: str, attribute: str, value: str) -> Any:
            """The one element with this attribute."""
            (node,) = [node for node in root.iter(X + tag) if node.get(attribute) == value]
            return node

        saved, stock, retired = (input_order.ENTRIES[source] for source in ('D25', 'D15', 'D10'))
        self.assertEqual(planted(lambda sheet: setattr(of(sheet, 'dataValidation', 'sqref', retired).find(X + 'formula2'), 'text', '4')),
                         {('rule', 'D10')}, 'a widened rule')
        self.assertEqual(planted(lambda sheet: of(sheet, 'dataValidation', 'sqref', saved).getparent().remove(
            of(sheet, 'dataValidation', 'sqref', saved))), {('rule', 'D25')}, 'a dropped rule')
        self.assertEqual(planted(lambda sheet: of(sheet, 'c', 'r', saved).set('s', of(sheet, 'c', 'r', stock).get('s'))),
                         {('format', 'D25')}, 'a wrong format')
        index = next(link.get('ref') for link in root.iter(X + 'hyperlink') if link.get('location').endswith(
            f"!A{input_order.HEADINGS['Pay and retirement income']}"))
        self.assertEqual(planted(lambda sheet: of(sheet, 'hyperlink', 'ref', index).set('location', "'Plan Inputs'!A17")),
                         {('link', 'index: Pay and retirement income')}, 'a wrong link')


class Checks(TestCase):
    """The checks a published workbook passes, at the new rows and the new layout."""

    def test_the_new_rows_hold_no_private_value(self) -> None:
        """The privacy check passes the build, and refuses any value in a new row but the one the build holds."""
        with Workbook(cp4_gate.authored()) as book:
            audit_fixture(book, state_filing_candidate=True)
        with TemporaryDirectory() as folder:
            for staged in input_order.STAGED:
                visible = input_order.ENTRIES[f'D{staged.row}']
                book_path = with_values(cp4_gate.authored(), Path(folder) / f'{visible}.xlsx', {input_order.SHEET: {visible: 9}})
                with self.subTest(visible), Workbook(book_path) as book, self.assertRaisesRegex(
                        ValueError, f'^Plan Inputs!{visible} differs from the synthetic example'):
                    audit_fixture(book, state_filing_candidate=True)

    def test_a_new_release_has_the_current_layout(self) -> None:
        """A new build with the older marker is refused as a release, and the tracked workbook keeps its own."""
        check_release_package(baseline.published_workbook())
        with TemporaryDirectory() as folder:
            book = with_values(cp4_gate.authored(), Path(folder) / 'older.xlsx', {'Inputs': {input_order.MARKER: V1}})
            with self.assertRaisesRegex(AssertionError, 'layout'):
                check_release_package(book)


class Build(TestCase):
    """The staged rows, and the pairing of each visible label with the input its row feeds."""

    def test_rows_are_placed(self) -> None:
        """Each staged row has its label, unit, note, links and active cell. Rows 155 to 159 are notices, and 160 is what reports show."""
        build = cp4_gate.found_build()
        texts, formulas = build['literals'], build['sheets']
        for staged in input_order.STAGED:
            with self.subTest(staged.key):
                visible, row = input_order.ROWS[staged.row], staged.row
                for column, text in (('A', staged.label), ('C', staged.unit), ('G', staged.note)):
                    self.assertEqual(text_of(texts['Inputs'], f'{column}{row}'), text)
                    # The claim age is an age on the page. The hidden sheet keeps the word the release uses there.
                    shown = 'age' if (staged.key, column) == ('spouse_claim_age', 'C') else text
                    self.assertEqual(text_of(texts[input_order.SHEET], f'{column}{visible}'), shown)
                self.assertEqual(formulas['Inputs'][f'B{row}'], f'INDEX($D{row}:$F{row},1,$B$4)')
                self.assertEqual(formulas[input_order.SHEET][f'B{visible}'], f'Inputs!B{row}')
                for column in 'DEF':
                    self.assertEqual(formulas['Inputs'][f'{column}{row}'], input_order.relay(f'{column}{row}')[1:])
        month = ('1 to 12. Needed for a claim before 67 with wages in the year of age 67: the earnings test counts the months before this one. '
                 'Blank = not needed.')
        self.assertEqual([text_of(texts['Inputs'], f'G{row}') for row in (150, 151)], [month, f'Joint only. {month}'])
        # Rows 8 and 9 hold the age reached in the opening year, which the birth year gives.
        self.assertEqual([text for cell, text in texts['Inputs'].items() if 'start of the opening year' in text], [])
        notices = ({'A155', 'A156', 'A157', 'A158', 'A159', 'A160'},
                   {'B158', 'B159', 'D159', 'E159', *(f'{column}{row}' for row in (155, 157) for column in 'BCDEFG'), *(f'{column}156' for column in 'BCDE'),
                    *(f'{column}160' for column in 'BCDEF')})
        for cells, notice in zip((texts['Inputs'], formulas['Inputs']), notices, strict=True):
            self.assertEqual({address for address in cells if re.fullmatch(r'[A-Z]+(15[5-9]|160)', address)}, notice)

    def test_each_label_is_on_the_row_that_feeds_its_input(self) -> None:
        """Read through the links alone, every visible label is the one its input has always had, but for the primary's own benefit and the fee.

        The two mixes are chosen by name, so their links are no plain ones: they are read by their row.
        """
        build = cp4_gate.found_build()
        visible = {**build['literals'][input_order.SHEET], **build['sheets'][input_order.SHEET]}
        logical = {**build['literals']['Inputs'], **build['sheets']['Inputs']}
        older = {**cp4_gate.recorded_build()['literals'][input_order.SHEET], **cp4_gate.recorded_build()['sheets'][input_order.SHEET]}
        staged = {entry.row: entry.label for entry in input_order.STAGED}
        paired = 0
        for source, formula in build['sheets']['Inputs'].items():
            found = (AGE_RELAY if source in BIRTH_YEARS else RELAY).fullmatch(formula)
            row = int(source[1:])
            if found is None or source == 'B4' or row in range(75, 83):
                continue
            label = text_of(visible, f'A{found[2]}')
            with self.subTest(source=source, label=label):
                if row in staged:
                    self.assertEqual(label, staged[row])
                elif row in (8, 9):
                    self.assertEqual(label, {8: 'Your birth year', 9: 'Spouse birth year (Joint only)'}[row])
                elif row == 44:
                    self.assertEqual((label, text_of(logical, 'A44')), ('Your Social Security, annual benefit',) * 2)
                elif row in FUND_LABELS:
                    self.assertEqual((label, text_of(logical, f'A{row}')), (FUND_LABELS[row],) * 2)
                else:
                    self.assertEqual(label, text_of(older, f'A{input_order.V1_ENTRIES[source][1:]}'))
                    self.assertIn(label, (text_of(logical, f'A{row}'), input_order.LABELS.get(row)))
                if row in (8, 9):
                    self.assertNotIn('Inputs!', visible[f'B{found[2]}'])
                elif source[0] != 'B':
                    self.assertRegex(visible[f'B{found[2]}'], rf'\bInputs!B{row}\b')
            paired += 1
        self.assertEqual(paired, 355 - 1 - 24 - 6)
        for row in (15, 16):
            shown = input_order.ROWS[row]
            self.assertEqual((text_of(visible, f'A{shown}'), text_of(logical, f'A{row}')), (FUND_LABELS[row],) * 2)
            self.assertEqual({column for column in 'DEF' if f"'{input_order.SHEET}'!${column}${shown}" in build['sheets']['Inputs'][f'{column}{row}']}, set('DEF'))
            self.assertRegex(visible[f'B{shown}'], rf'\bInputs!B{row}\b')

    def test_a_long_note_has_a_taller_row(self) -> None:
        """A note that needs more than two lines has room for them, counted at 70 characters to a line. No other entry row changes height."""
        texts = cp4_gate.found_build()['literals'][input_order.SHEET]
        with ZipFile(cp4_gate.authored()) as archive:
            root = etree.fromstring(archive.read(sheet_parts(archive)[input_order.SHEET]))
        heights = {int(row.get('r')): float(row.get('ht')) for row in root.iter(X + 'row')}
        tall = {row for row in input_order.ROWS.values() if len(text_of(texts, f'G{row}') or '') > 140}
        self.assertEqual(tall, {13, 15, 19, 21, 22, 23, 24, 25, 26, 33, 37, 39, *range(47, 53), 60})
        self.assertEqual({row: heights[row] for row in input_order.ROWS.values()},
                         {row: 58. if row == 22 else 44. if row in tall else 31. for row in input_order.ROWS.values()})

    def test_messages_name_current_rows(self) -> None:
        """Every visible row a message names is where the layout map puts that entry."""
        rate, reference, start, claim = (input_order.ROWS[row] for row in (41, 62, 67, 45))
        source = READER.read_text(encoding='utf-8')
        named = re.findall(r'(safe withdrawal rate|Marketplace income reference|whole age from 72 to 120|claim age from 62 to 70) on Plan Inputs row (\d+)',
                           ' '.join((source, engine_denominators._RATE, engine_denominators._REFERENCE)))
        self.assertEqual({(what, int(row)) for what, row in named},
                         {('safe withdrawal rate', rate), ('Marketplace income reference', reference),
                          ('whole age from 72 to 120', start), ('claim age from 62 to 70', claim)})
        # The reader's eight messages about a past return are generated from the same map (cp5-h5b).
        history = re.findall(r'"(\d+): [^"]+ return[^"]* on Plan Inputs row (\d+)[.]"', source)
        self.assertEqual(sorted({int(row) for row, _ in history}), list(range(47, 53)))
        self.assertEqual([row for row, line in history if row != line], [])
        self.assertEqual(len(named) + 8, len(re.findall(r'Plan Inputs row \d+', source)) + 2)
        # The driver of the Excel checks finds two entries by their place in Engine_State. No check in Calc runs it.
        driver = Path(__file__).with_name('engine_state_mac.applescript').read_text(encoding='utf-8')
        places = dict(re.findall(r'"K(\d+)" of statusSheet\) is not "(Plan Inputs![A-Z]+\d+)"', driver))
        held = cp4_gate.found_build()['literals'][engine_context.STATE_SHEET]
        self.assertEqual(places, {row: held[f'K{row}'].strip('"') for row in places})
        self.assertEqual((len(places), set(re.findall(r'"L(\d+)" of statusSheet', driver))), (2, set(places)))


class Reader(TestCase):
    """I6: the lists both engines read the staged rows by."""

    def test_staged_rows_are_wired(self) -> None:
        """The Plan block ends at the last staged row in the registry, the workbook and VBA, and one list names the blanks."""
        self.assertEqual(set(STAGED_ROWS) & set(SCENARIO_INPUT_ROWS), set())
        self.assertLessEqual(set(STAGED_ROWS), set(engine_context.plan_rows()))
        self.assertEqual({engine_context.PLAN_ROW_TOTAL, fact_fields.PLAN_ROW_TOTAL, STAGED_ROWS[-1]}, {153})
        self.assertEqual(engine_context.block_areas()['Plan'], 'Inputs!$B$1:$B$153')
        blank = [row for row in STAGED_ROWS if None in VALUES[row][0]]
        self.assertEqual(input_order.OPTIONAL_BLANKS, (67, 122, 123, 138, 139, 140, 141, *blank))
        mapping = engine_context.reader_mapping()
        self.assertIn(mapping, READER.read_text(encoding='ascii'))
        self.assertIn(f"        Case {', '.join(map(str, input_order.OPTIONAL_BLANKS))}\n            PlanBlank = True\n", mapping)


class Validation(TestCase):
    """I10: what may be typed in a staged row, and what the plan status says of a value that was pasted."""

    def test_each_rule(self) -> None:
        """Each row's entry rule and its check accept the listed values, refuse the others and ask for the same."""
        checks = cp4_gate.found_build()['sheets']['Inputs']
        with ZipFile(cp4_gate.authored()) as archive:
            root = etree.fromstring(archive.read(sheet_parts(archive)[input_order.SHEET]))
            formats = etree.fromstring(archive.read('xl/styles.xml')).find(X + 'cellXfs')
        styles = {cell.get('r'): int(cell.get('s', '0')) for cell in root.iter(X + 'c')}
        rules = [(rule, cell) for rule in root.iter(X + 'dataValidation') for cell in (rule.get('sqref') or '').split()]
        self.assertEqual(tuple(VALUES), STAGED_ROWS)
        for row, (accepted, refused) in VALUES.items():
            shown, asked = input_order.ROWS[row], said_of(row)
            for column in 'DEF':
                (rule,) = [rule for rule, cell in rules if cell == f'{column}{shown}']
                typed = Range(float(rule.findtext(X + 'formula1')), float(rule.findtext(X + 'formula2')),
                              rule.get('type') == 'whole', rule.get('allowBlank') == '1')
                self.assertEqual((rule.get('operator'), rule.get('errorStyle'), rule.get('showErrorMessage')), ('between', 'stop', '1'))
                self.assertEqual(rule.get('error'), asked.replace(f' on Plan Inputs row {shown}', '').removesuffix('.') + '.')
                with self.subTest(row=row, column=column):
                    self.assertEqual([value for value in (*accepted, *refused) if typed.accepts(value)], list(accepted))
            cell = f'B{row}'
            whole = f',{cell}=INT({cell})' if typed.whole else ''
            blank = f'IF(ISTEXT({cell}),{cell}="",FALSE)' if typed.blank else 'FALSE'
            message, right = f'"{asked}"', f'IF(ISNUMBER({cell}),AND({cell}>={typed.low:.0f},{cell}<={typed.high:.0f}{whole}),{blank})'
            if row in BASIS:
                amount, age, claim, basis_shown, amount_shown = BASIS[row]
                right = right.replace(blank, f'IF(ISTEXT({cell}),AND({cell}="",COUNTIF(B{amount},">0")=0),FALSE)')
                expected = (f'IF({right},IF(IF(COUNT(B{age},B{claim})=2,AND({cell}=2,COUNTIF(B{amount},">0"),B{age}>=B{claim}),FALSE),'
                            f'"Enter 1 on Plan Inputs row {basis_shown}, and on row {amount_shown} the yearly amount before any is withheld '
                            f'for wages, or at claim age if not claimed yet. That age is reached by the opening year.","OK"),{message})')
                if row in JOINT_ONLY:
                    expected = f'IF(IF(ISTEXT(B137),EXACT(B137,"Joint"),FALSE),{expected},"OK")'
            else:
                if row in NEEDED:
                    right = right.replace(f'{cell}="",FALSE)', f'IF({cell}="",NOT({NEEDED[row]}),FALSE),FALSE)')
                if row in JOINT_ONLY:
                    message = f'IF(ISTEXT(B137),IF(EXACT(B137,"Joint"),{message},"OK"),"OK")'
                expected = f'IF({right},"OK",{message})'
            self.assertEqual(checks[f'I{row}'], expected)
            # A share is shown as the one for long-term care is, an amount as an opening balance, the rest as whole numbers.
            like = {144: 124, 145: 124, 146: 25, 152: 25, 153: 25}.get(row)
            code = '1' if like is None else formats[styles[f'D{input_order.ROWS[like]}']].get('numFmtId')
            with self.subTest(row=row, format=code):
                self.assertEqual({formats[styles[f'{column}{shown}']].get('numFmtId') for column in 'BDEF'}, {code})


class Chain(TestCase):
    """I11: a staged value that is refused blocks the plan, and nothing else in the readiness checks changes."""

    def test_readiness(self) -> None:
        """B154 takes the checks in row order, B70 and A3 read it last, and the older checks keep their text."""
        build = cp4_gate.found_build()
        whole = cp4_gate.whole_formulas(build['sheets'], 'Inputs')
        chain = '"OK"'
        for row in reversed((121, 124, *STAGED_ROWS)):
            chain = f'IF(I{row}<>"OK",I{row},{chain})'
        self.assertEqual(whole['B154'], chain)
        self.assertEqual(whole['B70'], 'IF(AND(B71="OK",B84="OK",B99="OK",B125="OK",B129="OK",B133="OK",B154="OK"),B53-B8+1,0)')
        shown = build['sheets'][input_order.SHEET]['A3']
        named = re.findall(r'Inputs!B(\d+)<>"OK"', shown)
        self.assertEqual(named, ['71', '129', '133', '84', '99', '125'])
        self.assertTrue(shown.startswith(f'IF(Inputs!B70>0,{plan_notices.ready()},'))
        self.assertTrue(shown.endswith('IF(Inputs!B125<>"OK",Inputs!B125,Inputs!B154)' + ')' * 6))
        for text in (whole['B154'], shown, *(whole[f'I{row}'] for row in (121, 124, *STAGED_ROWS))):
            self.assertLessEqual(len(text), 500)
            self.assertNotIn('IFERROR', text)
        # The policy chain holds that only a named cell changes. These checks are cut into helper cells and may not be one.
        frozen = {('Inputs', cell) for cell in ('B71', 'B84', 'B99', 'B125', 'B129', 'B142')} | {('Engine_State', 'B4')}
        for entry in cp4_gate.declared().formulas:
            if entry.task != 'cp4-l1a1':
                self.assertEqual({(entry.sheet, cell) for cell in cp4_gate.addresses(entry.cells)} & frozen, set())


class Status(TestCase):
    """I12: the status column beside each input, and the section index after it."""

    def test_status_column(self) -> None:
        """Column H has a heading, room for a sentence of 200 characters and ten formulas: six notices, two ages and two limits. The index is in column J."""
        build = cp4_gate.found_build()
        texts = {cell: text.strip('"') for cell, text in build['literals'][input_order.SHEET].items()}
        with ZipFile(cp4_gate.authored()) as archive:
            root = etree.fromstring(archive.read(sheet_parts(archive)[input_order.SHEET]))
            formats = etree.fromstring(archive.read('xl/styles.xml')).find(X + 'cellXfs')
        links = {link.get('ref'): (link.get('location') or '').rpartition('!')[2] for link in root.iter(X + 'hyperlink')}
        index = {f'J{place}': title for place, (title, _) in enumerate(input_order.SECTIONS, 8)}
        self.assertEqual((texts['H6'], texts['J7']), ('Status', 'Find a section'))
        self.assertEqual({cell: text for cell, text in texts.items() if re.fullmatch(r'[H-Z]\d+', cell)},
                         {'H6': 'Status', 'J7': 'Find a section', **index,
                          **{f'H{input_order.ROWS[row]}': 'Not used yet' for row in STAGED_ROWS if row not in USED_ROWS}})
        self.assertEqual([cell for cell in build['sheets'][input_order.SHEET] if cell[0] > 'G'], ['H12', 'H14', 'H22', 'H32', 'H34', 'H37', 'H38', 'H39', 'H45', 'H92'])
        self.assertEqual(links['B5'], 'J8')
        self.assertEqual({cell for cell in links if cell[0] > 'G'}, set(index))
        for cell, title in index.items():
            last = f'G{input_order.EXPENSE_FIRST + 7}'
            self.assertEqual(links[cell], last if title == 'One-time expenses' else f'A{input_order.HEADINGS[title]}')
        widths = {place: float(column.get('width')) for column in root.iter(X + 'col')
                  for place in range(int(column.get('min')), int(column.get('max')) + 1)}
        self.assertGreaterEqual(2 * widths[8], 180, 'two lines, which every entry row has room for, hold 200 characters')
        styles = {cell.get('r'): formats[int(cell.get('s', '0'))] for cell in root.iter(X + 'c')}
        for row in STAGED_ROWS:
            if row in USED_ROWS:
                continue
            self.assertEqual(styles[f'H{input_order.ROWS[row]}'].find(X + 'alignment').get('wrapText'), '1')
        # Only the three entry cells of each row may be typed in on the protected sheet, and the headings stay in view.
        unlocked = {cell for cell, style in styles.items() for lock in style.iter(X + 'protection') if lock.get('locked') == '0'}
        for row in STAGED_ROWS:
            shown = input_order.ROWS[row]
            self.assertEqual({cell for cell in unlocked if cell[1:] == str(shown)}, {f'{column}{shown}' for column in 'DEF'})
        (pane,) = root.iter(X + 'pane')
        self.assertEqual([pane.get(name) for name in ('ySplit', 'topLeftCell', 'state')], ['6', 'A7', 'frozen'])


class Notes(TestCase):
    """The notes beside the staged rows. The policy chain holds the older texts next to them."""

    def test_notes(self) -> None:
        """Each note says what to enter, and what a blank means where one is accepted. It promises no rule."""
        for staged in input_order.STAGED:
            with self.subTest(staged.key):
                self.assertEqual(re.search('Blank (= no|uses)', staged.note) is not None, None in VALUES[staged.row][0])
                self.assertEqual(staged.note.startswith('Joint only. '), staged.row in JOINT_ONLY)
                self.assertNotRegex(staged.note, '(?i)not used|the plan|the model|will ')


if __name__ == '__main__':
    main()

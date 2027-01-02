"""B7b examples. Edit physical inputs on the opening plan and require the exact Python rejection site."""

from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass
from pathlib import Path
from traceback import extract_tb
from typing import Any

import fund_layout
import input_order
import irmaa_history
from example_inputs import MIX_EXAMPLES
from openpyxl import load_workbook

from risk_engine import facts, plan_inputs
from risk_engine.money_cap import InputAboveCap
from risk_engine.scenario import ScenarioError

PLAN = input_order.SHEET
MIX, LIST = fund_layout.ASSET_SHEET, fund_layout.FUND_SHEET
RISK = 'Risk_Settings'
INVALID = 'Check the active plan inputs.'
RATE = f'Enter a positive safe withdrawal rate on Plan Inputs row {input_order.ROWS[41]}.'
REFERENCE = ('Enter a positive legacy Marketplace income reference on '
             f'Plan Inputs row {input_order.ROWS[62]} for retirement.')
START_AGE = (f'Enter a whole age from 72 to 120 on Plan Inputs row {input_order.ROWS[input_order.START_AGE_ROW]}, '
             'or leave it blank.')
CLAIM_AGE = (f'Enter a whole Social Security claim age from 62 to 70 on Plan Inputs row {input_order.ROWS[45]}. If you have '
             'claimed, enter your age then. If you claimed after 70, or are over 70 and have not claimed, enter 70. With no benefit, '
             'enter 0 for it and any of these ages.')
STAGED = input_order.STAGED[0].refusal
STARTED = input_order.BENEFITS[0].started
REFUSALS = (*(staged.refusal for staged in input_order.STAGED), *(benefit.started for benefit in input_order.BENEFITS))
# What both engines and the workbook say of a past return: its status, its income and its year, by the row a person sees.
NO_STATUS, NO_INCOME, NO_YEAR = (
    f'{irmaa_history.error_message(entry, kind, f" on Plan Inputs row {input_order.ROWS[irmaa_history.error_row(entry, kind)]}")}.'
    for entry, kind in ((irmaa_history.HISTORY[0], 'status'), (irmaa_history.HISTORY[0], 'magi'), (irmaa_history.HISTORY[1], 'year')))
# A scenario number out of range has no mix, and the funds are read before the cells with errors.
SELECTOR = 'Choose an investment mix from the list on Plan Inputs.'
MARKET = 'Check the market assumptions.'
CHOOSE_MIX = 'Choose an investment mix from the list on Plan Inputs.'
VALID = 'accepted'


def moved_entries(cells: Mapping[str, object], was: str, now: str) -> dict[str, object]:
    """Move edits of visible cells from one layout version to where another keeps the same entries."""
    logical = {visible: source for source, visible in input_order.LAYOUTS[was].items()}
    values = {logical[address]: value for address, value in cells.items()}
    opening = values.get('B130', input_order.EXAMPLE_ENTRIES['B130'])
    return input_order.fixture_entries({
        source: input_order.age_or_birth_year(value, opening) if source in input_order.BIRTH_YEARS[was] else value
        for source, value in values.items()}, now)


@dataclass(frozen=True)
class Probe:
    name: str
    sheet: str
    edits: dict[str, Any]
    python: str
    vba: str = INVALID

    @property
    def route(self) -> str:
        return 'market' if self.sheet == RISK else 'base'

    def entered(self, version: str) -> dict[str, Any]:
        """The edits at the addresses of a workbook of this layout version."""
        return moved_entries(self.edits, input_order.NATIVE_VERSION, version) if self.sheet == PLAN else self.edits

    @property
    def mapping(self) -> str:
        return 'invalid' if self.vba in (INVALID, SELECTOR, RATE, REFERENCE, START_AGE, CLAIM_AGE, NO_STATUS, NO_INCOME, NO_YEAR, *REFUSALS) \
            or self.vba.startswith('Calculation error at Inputs!') or self.vba in FUND_TEXTS else 'vba'


# The sentences on a fund or a mix. The sheet has them too and gives the plan no years, so Inputs!B70 is 0.
FUND_TEXTS: set[str] = {CHOOSE_MIX}


def plan(name: str, edits: dict[str, Any], python: str, vba: str = INVALID) -> Probe:
    """Author logical addresses, then enter each value at its visible address on Plan Inputs."""
    return Probe(name, PLAN, input_order.fixture_entries(edits), python, vba)


def fund(name: str, sheet: str, edits: dict[str, Any], text: str) -> Probe:
    """A fund or mix that is refused in one sentence, the same from both engines."""
    FUND_TEXTS.add(text)
    return Probe(name, sheet, edits, text, text)


NUMBER = 'expected a finite number.'
INTEGER = 'integer outside the supported range.'
RANGE = 'expected a fraction from zero to one.'
BIRTH_YEAR = 'enter a whole birth year that gives an age from 0 to 125 in the opening year.'
HISTORY = {'D8': 64, 'D101': 1, 'D104': 65, 'D138': 'Single', 'D122': 0, 'D140': 2025,
           'D139': 'Single', 'D123': 0, 'D141': 2026}
# The first two funds of the example in each other's row, with their shares of all three mixes.
REORDERED = {'A6': 'VEA', 'A7': 'VTI', **{
    f'{column}{start + place}': shares[1 - place] for start, (_, shares) in zip(fund_layout.MIX_ROWS, MIX_EXAMPLES, strict=True)
    for place in (0, 1) for column in fund_layout.ACCOUNT_COLUMNS}}
OVERLAP = 'Tax_Tables!B522 needs the year after Tax_Tables!C521.'
UNORDERED = 'Tax_Tables!{} needs a whole year that is not before the first birth year of its row.'
PROBES = (
    # Calc's market formula accepts the logical literal. The subsequent typed VBA read refuses it.
    Probe('logical', RISK, {'B5': True}, 'Risk_Settings!B5: unsupported cell type.', 'Enter a number at Risk_Settings!B5'),
    Probe('guard-text', RISK, {'B6': 'bad'}, f'Risk_Settings!B6: {NUMBER}', MARKET),
    Probe('stress-years', RISK, {'B5': 126}, f'Risk_Settings!B5: {INTEGER}', MARKET),
    Probe('guard-fraction', RISK, {'B6': 1.1}, f'Risk_Settings!B6: {RANGE}', MARKET),
    Probe('stress-text', RISK, {'B14': 'bad'}, f'Risk_Settings!B14: {NUMBER}', MARKET),
    Probe('stress-order', RISK, {'B14': -0.18},
          'Risk_Settings!B14:B26: expected strictly increasing returns of at least minus 100%.',
          'Enter strictly increasing stress returns.'),
    Probe('basis', RISK, {'B9': 3}, f'Risk_Settings!B9: {INTEGER}', MARKET),
    Probe('pairs-text', RISK, {'B29': 'bad'}, f'Risk_Settings!B29: {NUMBER}', MARKET),
    Probe('pair-count', RISK, {'B29': 1000001}, f'Risk_Settings!B29: {INTEGER}', MARKET),
    Probe('seed', RISK, {'B30': -1}, f'Risk_Settings!B30: {INTEGER}', MARKET),
    plan('selector', {'B4': 4}, f'Inputs!B4: {INTEGER}', SELECTOR),
    plan('jurisdiction', {'D136': 'ZZ'}, 'Inputs!D136: unsupported or missing state tax jurisdiction.'),
    plan('filing', {'D137': 'Other'}, 'Inputs!D137: expected Joint or Single.'),
    plan('age', {'D8': 126}, f'Plan Inputs!D12: {BIRTH_YEAR}'),
    plan('retirement-age', {'D10': 126}, f'Inputs!D10: {INTEGER}'),
    plan('age-formula', {'D8': '=1991'}, 'Plan Inputs!D12: formula error or expected a literal value.',
         'Remove the formula at Plan Inputs!D12'),
    plan('title', {'D7': None}, 'Inputs!D7: expected a scenario name.'),
    plan('blank-pay', {'D12': None}, f'Inputs!D12: {NUMBER}'),
    plan('care', {'D101': 2}, f'Inputs!B101: {INTEGER}'),
    plan('survivor', {'D137': 'Joint', 'D55': 1.25}, 'Inputs!D55: expected a share from zero to one.'),
    plan('year', {'B130': 2025}, f'Plan Inputs!B8: {INTEGER}'),
    plan('fee', {'B131': 'bad'}, f'Inputs!B131: {NUMBER}'),
    plan('medical', {'B132': 'bad'}, f'Inputs!B132: {NUMBER}'),
    plan('fee-range', {'B131': 1}, 'Inputs!B131:B132: fee or healthcare inflation is outside the supported range.'),
    plan('history', {**HISTORY, 'D138': None}, f'Plan Inputs!D47: {NO_STATUS}', NO_STATUS),
    plan('history-income', {**HISTORY, 'D122': -1}, f'Plan Inputs!D49: {NO_INCOME}', NO_INCOME),
    plan('history-year', {**HISTORY, 'D141': 2025}, f'Plan Inputs!D51: {NO_YEAR}', NO_YEAR),
    plan('end', {'D53': 34}, f'Inputs!B53: {INTEGER}'),
    plan('pay', {'D12': -1}, 'Inputs!B12: expected a nonnegative amount.'),
    plan('fraction', {'D61': 1.25}, f'Inputs!B61: {RANGE}'),
    plan('inflation', {'D14': -1, 'B132': 0}, 'Inputs!B13:B14: wage growth or inflation is outside the supported range.'),
    plan('outside', {'D87': 70, 'D88': 69}, 'Inputs!B87:B88: outside income ends before it starts.'),
    plan('roth', {'D30': 8001}, 'Inputs!B27:B30: accessible Roth IRA basis exceeds its opening balance.'),
    # The tax guard zeros B70 before the reader can reach its taxable-basis fallback.
    plan('taxable', {'D25': 0}, 'Inputs!B25/B51: taxable basis requires an opening taxable account.'),
    plan('single', {'D97': 2}, 'Inputs!B97: a Single plan requires the primary account owner.'),
    plan('cap', {'D25': 1000000000001},
         'InputAboveCap: Inputs!D25 is 1,000,000,000,001. A money input must be a number from -1,000,000,000,000 to 1,000,000,000,000 dollars.',
         'InputAboveCap: Inputs!B25 is above the cap.'),
    Probe('extra-expense', 'Inputs', {'B83': 2028}, 'Inputs!B83:C83: move one-time expenses to rows 75–82.'),
    plan('missing-year', {'C75': 10}, f'Inputs!B75: {NUMBER}'),
    plan('expense-year', {'B75': 1800}, f'Inputs!B75: {INTEGER}'),
    plan('expense-text', {'B75': 2028, 'C75': 'bad'}, f'Inputs!C75: {NUMBER}'),
    plan('expense', {'B75': 2028, 'C75': -1}, 'Inputs!C75: expected a nonnegative expense.'),
    # The funds and the mixes. Both engines and the sheet say the same sentence (``risk_engine.funds``).
    fund('fund-text', LIST, {'I5': 'bad'}, 'VTI has a return that is not a number.'),
    fund('fund-income', LIST, {'K34': 0.5}, "SGOV's income yield is above its return. Lower the yield or raise the return."),
    fund('fund-twice', MIX, {'A7': 'VTI'}, 'VTI is listed twice. Keep one.'),
    fund('fund-unknown', MIX, {'A6': 'ZZZZ'}, 'ZZZZ is not in Fund_List. Check its spelling and capital letters.'),
    fund('fund-missing', MIX, {'A6': None}, 'My mix 1 has 45% in row 24, but row 6 has no fund. Choose a fund or enter 0%.'),
    fund('mix-total', MIX, {'B24': 0}, 'Taxable adds to 55% in My mix 1. Make it 100%.'),
    plan('mix-choice', {'D15': 9}, CHOOSE_MIX, CHOOSE_MIX),
    Probe('fund-formula', LIST, {'I5': '=0.07'}, 'Fund_List!I5: formula error or expected a literal value.',
          'Remove the formula at Fund_List!I5'),
    Probe('fund-order', MIX, REORDERED, VALID, VALID),
    plan('withdrawal-zero', {'D41': 0}, 'Inputs!B41: enter a positive safe withdrawal rate.', RATE),
    plan('reference-zero', {'D62': 0}, 'Inputs!B62: enter a positive legacy Marketplace income reference for retirement.',
         REFERENCE),
    plan('start-age', {'D67': 71},
         'Plan Inputs!D92: enter a whole age from 72 to 120, or leave it blank for the age the law sets.', START_AGE),
    plan('claim-age', {'D45': 61},
         'Plan Inputs!D22: enter a whole Social Security claim age from 62 to 70. If you have claimed, enter your age then. '
         'If you claimed after 70, or are over 70 and have not claimed, enter 70. With no benefit, enter 0 for it and any of these '
         'ages.', CLAIM_AGE),
    # The status of the rows with a check of their own zeros B70, and VBA stops with its text.
    plan('staged', {'D143': 3}, f'Plan Inputs!D37: {STAGED}.', STAGED),
    plan('staged-formula', {'D143': '=1'}, 'Plan Inputs!D37: formula error or expected a literal value.',
         'Remove the formula at Plan Inputs!D37'),
    # A law figure that no rule uses yet. No formula checks its type, so the VBA read is what refuses a text.
    Probe('source', 'Tax_Tables', {'B413': '24500'}, 'Tax_Tables!B413: expected a number.', 'Expected a number at Tax_Tables!B413'),
    # The birth years of the start ages: ranges that overlap, one that ends before it starts, and a part of a year.
    Probe('birth-years-overlap', 'Tax_Tables', {'C521': 1960}, OVERLAP, OVERLAP),
    Probe('birth-years-order', 'Tax_Tables', {'C522': 1950}, UNORDERED.format('C522'), UNORDERED.format('C522')),
    Probe('birth-year-part', 'Tax_Tables', {'C523': 1959.5}, UNORDERED.format('C523'), UNORDERED.format('C523')),
    # An amount at full retirement age, in a year that reaches the claim age (cp5-h1-3).
    plan('claim-age-reached', {'D8': 62, 'D45': 62, 'D148': 2}, f'Plan Inputs!D25: {STARTED}', STARTED),
    # A Medicare start age above 126. The workbook refused it before; the Python reader does since cp6-u2.
    plan('medicare-age', {'D101': 1, 'D104': 127}, f'Inputs!D104: {INTEGER}'),
)


def python_probe(book: Any, probe: Probe) -> tuple[str, set[tuple[str, int, int]]]:
    """Run the actual formula-view reader. Preserve formula type on deliberately inserted expressions."""
    version = input_order.known_version(book['Inputs'][input_order.MARKER].value)
    view = plan_inputs._Book(book, {probe.sheet: probe.entered(version)})
    for cell in view[probe.sheet].entries.values():
        if isinstance(cell.value, str) and cell.value.startswith('='):
            cell.data_type = 'f'
    try:
        found = plan_inputs.read_plan_inputs(view)
    except (ScenarioError, InputAboveCap) as error:
        calls = {(Path(frame.filename).stem, frame.lineno, frame.colno) for frame in extract_tb(error.__traceback__)}
        return str(error), calls
    # The figures behind the start age are read here and judged with the plan's facts, before any year is worked out.
    try:
        facts.rmd_start(found)
    except ValueError as error:
        return str(error), set()
    return VALID, set()


def check_protected(path: Path, book: Any) -> None:
    """Prove that the layout and policy metadata excluded from plan edits are actually locked."""
    from openpyxl.utils.cell import coordinate_to_tuple
    from engine_fixture_workbook import read_protection
    from risk_engine import scenario as reader

    controls = {
        'Inputs': ('A129', 'A13', 'A136', 'B136', 'B128', 'B133', 'A137', 'A142', 'B142', input_order.MARKER,
                   *(f'B{r}' for r in reader.irmaa_history.HISTORY_ENTRY_ROWS),
                   *(f'B{r}' for r, _ in reader.FILING_SELECTOR_FORMULAS),
                   *input_order.LAYOUTS[input_order.known_version(book['Inputs'][input_order.MARKER].value)]),
        'Tax_Tables': ('A230', reader.WORKBOOK_FILING_SCHEMA_LABEL_CELL, reader.WORKBOOK_FILING_SCHEMA_CELL,
                       *(r for r, _ in reader._multi_state_markers(True))),
        'Projection': ('CG4', 'CF4', 'CH4'),
        # The readiness cells and the assumption record, on the sheet this workbook keeps them on.
        reader._market_controls(book): ('AL3', 'AL4', 'AL5', 'AL6', 'BB3'),
        'Risk_Data': ('Z2',),
        MIX: ('B99',),
    }
    settings = read_protection(path)
    for sheet, cells in controls.items():
        if settings[sheet].get('sheet') != '1':
            raise ValueError(f'{sheet} must be protected.')
        rows, columns = zip(*(coordinate_to_tuple(address) for address in cells), strict=True)
        saved = book[sheet].iter_rows(max_row=max(rows), max_col=max(columns))
        locked = {cell.coordinate for row in saved for cell in row
                  if hasattr(cell, 'coordinate') and cell.protection.locked}
        if missing := set(cells) - locked:
            raise ValueError(f'Editable schema entries on {sheet} require a fresh refusal mapping: {sorted(missing)}')


def prove_python(book: Path) -> dict[str, set[str]]:
    """Check the reason and the actual call site, including where two guards share a message or a line."""
    import reader_refusal_census as census

    locations = census.locations()
    source = load_workbook(book, read_only=True, keep_links=False)
    try:
        plan_inputs.read_plan_inputs(source)
        check_protected(book, source)
        result = {}
        for probe in PROBES:
            reason, calls = python_probe(source, probe)
            if reason != probe.python:
                raise AssertionError(f'{probe.name}: expected {probe.python!r}, got {reason!r}.')
            result[probe.name] = {site for site, location in locations.items() if location in calls}
        return result
    finally:
        source.close()

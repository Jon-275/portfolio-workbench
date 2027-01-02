"""Milestone L07 (checkpoint CP6) changes what the workbook says and how it looks, and no figure.

Three statements, held for every task of L07:

- S1. Each figure the engine gives is the one ``golden/policy_final`` holds. The task audit-close writes that record when L06
  closes, and the comparison is its own (``test_audit_closure``).
- S2. The build this tree authors is the build at the end of L06 but for the cells named in ``DISPLAY`` and the looks named in
  ``LOOKS``. The last build of L06 is what the policy movement chain adds up to (``policy_moves``).
- S3. Each VBA module, its comments left out, has the code of the close of L06 (``CODE``).

Together they say that no figure moved: S1 for the Python engine, S3 for the VBA engine and S2 for the cells both read. They
start no spreadsheet program.

S1 is for the recorded plans; the rule tests hold the rest. There is no digest of the Python engine.

The Python reader keeps the texts of ``Tax_Tables`` beside its figures, and the final record holds them. A note that ``DISPLAY`` names on
that sheet is no figure, so S1 leaves out its text and nothing else: each named note must differ in every reading, from one text to another.
A new build holds the example's five asset classes as funds (``fund_overlay``), so S1 also leaves out the five new names and the five marks of
the early-loss tests, each with its one value (``FUND_FIELDS``). The tab cleanup of v1.8.0 cleared cells of that sheet that no rule reads (``tab_cleanup``). S1 lets exactly those go from the inputs, each
one from every reading, and with them the digest of the inputs, which ``test_tab_cleanup`` holds.

S2 compares the looks, the highlights and the protection of a sheet, but not those of ``Plan Inputs``, ``Inputs`` and ``Engine_State``,
which the chain does not hold. ``test_ordered_inputs`` and ``test_plan_inputs_layout`` hold the looks of the first. ``test_engine_cutover`` holds the highlights of the
entries, and ``test_cutover_phase_6`` the protection of every sheet.

A task changes its own rows of ``DISPLAY`` and ``LOOKS`` or its own line of ``CODE``, and gives the reason in its change note.

    PYTHONPATH=tools:tests python tests/test_cp6_scope.py --code      prints the lines of CODE for this tree
"""
from __future__ import annotations

import sys
from collections.abc import Iterable, Mapping
from hashlib import sha256
from typing import Any
from unittest import TestCase, main

import cp4_gate as gate
import fund_overlay
import policy_moves as chain
import tab_cleanup
import vba_lint
from vba_modules import HARNESS, sources

# Two pages of text and links. Each of their cells and looks may change, and they hold no formula.
TEXT_SHEETS = ('Start Here', 'Appendix')
# The plan of funds took the place of the five asset classes after L07. test_fund_plan holds the first and test_fund_data the second.
FUND_SHEETS = ('Asset_Allocation', 'Fund_List')
# The cells L07 may change on any other sheet: addresses and ranges by sheet, and defined names under 'names'.
DISPLAY: dict[str, tuple[str, ...]] = {
    # cp6-u2: the result line, how to read the results, the print area that takes them in, and two texts of state.
    # fund plan: the names of the mixes and of the fee, the funds of the plan with their figures, and the note that a test changes nothing.
    # fund guides: the educational statement, and the early losses are those of stock and property funds.
    'Summary': ('B4', 'B189:I192', 'B32', 'B81:B83', 'B150', 'B158:B160', 'F145:F147'),
    # AL4 is read whole here. The build keeps its middle, with the text about the plan's length, in BF57.
    # tab cleanup: the lists of entries are shorter by the cleared numbers. test_tab_cleanup holds what is left of them.
    # market key: the 11 entry rows and 98 law figures of v1.8.0 follow the older rows of the market list. test_engine_context holds the list.
    # fund plan: the list has the entries of the funds and mixes, the context two more parts, and the Mix block is gone.
    # version: B1 is the version of the release.
    'Engine_State': ('B1', 'B2', 'B3', 'B5', 'B101', 'AL4', 'F13:I13', 'H104:J104', 'A22', 'B23:F40', 'K212:N1233', 'AO8:AY32', 'BA132:BC1166', 'BB3',
                     'BD47:BD77'),
    # fund plan: a mix is chosen by its name, and the fee is an adviser's. J1 is the version of the layout.
    'Inputs': ('A15:A16', 'A131', 'B71', 'D15:F16', 'G15:G16', 'G131', 'J1'),
    # cp6-u1: the units, three notes that say an entry is shared, six that name the guide, two ages and two limits. No entry, link or
    # rule is among them. On five other sheets, texts that name the page and the button a person sees.
    'Plan Inputs': ('C8', 'C11', 'C16:C17', 'C19', 'C22', 'C24', 'C36', 'C48:C49', 'C51:C52', 'C56:C61', 'C65:C67', 'C69:C70', 'C73',
                    'C75', 'C79:C88', 'C91:C93', 'C96:C97', 'C99:C118', 'C120', 'C122', 'C126', 'C129', 'G8', 'G60:G61',
                    'G100:G101', 'G106:G107', 'G114:G115',
                    'H12', 'H14', 'H32', 'H34',
                    # fund plan: the two mixes by name, and the fee, which starts at 0.
                    'A56:B57', 'D56:G57', 'A60:B60',
                    # use-case guides: the names of scenarios 2 and 3 say whose plan they are.
                    'E11:F11'),
    # Tab cleanup: the verdict counts the OK texts of Checks, which Cash_Flow repeated. test_retired_sheet_readers holds the rest of it.
    # use-case guides: B50 counts every entry of a scenario, also the state, the filing status and the past returns.
    'Planning Metrics': ('A2', 'B25', 'C30', 'B50'),
    # Tab cleanup: ten columns that repeated Checks are gone and ten moved left. test_tab_cleanup_ledger holds the sheet, and the
    # Python registry its headers.
    'Cash_Flow': ('A2', 'AD1:AW4'),
    'Income_Targeting': ('B7',),
    'Path_Ledger': ('A4',),
    'Annual Detail': ('B3',),
    # cp6-freshness: what the market pages say when the plan or the last run is out of date.
    # cp6-look-fixes: three links stand one column to the left, where they have room.
    # tab cleanup: row 31 has the code of each path (test_tab_cleanup).
    # fund plan: both say so when the early-loss tests lower no fund the plan holds, and which funds they lower.
    # fund guides: the title of the tests and of their return, here and in K1 of Risk_Data.
    'Risk Results': ('B3', 'J2:J4', 'K2:K4', 'B31:J31', 'B36:B39'),
    'Risk_Data': ('K1',),
    'Risk_Settings': ('C5', 'A27', 'A43:A44'),
    'Risk_Trials': ('A3',),
    'Funding_Path_Data': ('A2:A3',),  # tab cleanup: A2 no longer names the sheet that went.
    # tab cleanup: A467 no longer names the table that went. A25 and D25 said that the plan has no deduction from age 65, and A47 named a README.
    'Tax_Tables': ('D76', 'A467', 'A25', 'D25', 'A47'),
    # fund plan: the contexts are longer, and the engine reads the mix from the entries.
    'names': ('Summary!_xlnm.Print_Area', 'Engine_Out_Cash_Flow', 'Engine_InputErrors', 'Engine_BaseContext', 'Engine_ConversionContext',
              'Engine_ConversionLiveContext', 'Engine_LiveContext', 'Engine_In_Mix'),
}
# The parts of a sheet's look that may change on every sheet (the tab colour), and those of one sheet by its name.
TAB = 'sheetPr'
LOOKS: dict[str, tuple[str, ...]] = {
    # cp6-u2: the new cells, their merges and row heights, and the last row. test_summary_assumptions holds the rest of the look.
    # cp6-look-fixes: the size of the chart's age title.
    # fund plan: the lines about the funds and the note are among the texts that turn grey.
    # fund guides: the foot of the two sheets made for printing. test_summary_assumptions holds its words.
    'Summary': ('dimension', 'sheetData', 'mergeCells', 'drawing', 'conditionalFormatting', 'headerFooter'),
    'Annual Detail': ('headerFooter',),
    # cp6-freshness: a text of state above the stored rows, which turn grey when they are old, and no grey on a text of state.
    # test_public_freshness holds the rules.
    # cp6-signature-display: only the two assumption columns per sheet change style. COLUMN_LOOKS holds the entire column list.
    # tab cleanup: these two, Risk_Data and Report_Data are hidden.
    'Risk_Trials': ('sheetData', 'mergeCells', 'conditionalFormatting', 'cols', 'visibility'),
    'Funding_Path_Data': ('sheetData', 'mergeCells', 'conditionalFormatting', 'cols', 'visibility'),
    # tab cleanup: the merged cells of row 31.
    'Risk Results': ('conditionalFormatting', 'sheetData', 'hyperlinks', 'mergeCells'),
    # cp6-look-fixes: each row height is marked as set, and the longest note has a taller row. test_sheet_layers holds both.
    # tab cleanup: the cleared rows are hidden and have no merged ranges. test_tab_cleanup holds them.
    'Tax_Tables': ('sheetData', 'mergeCells'),
    'Risk_Settings': ('conditionalFormatting', 'mergeCells', 'sheetData'),  # fund plan: the note in row 27.
    # cp6-shown-sheet: the row that keeps the run's record has a set height. test_engine_cutover holds it.
    # Tab cleanup: the ten hidden columns are gone, and the ranges, merges and links of the ten that moved follow them.
    'Cash_Flow': ('cols', 'conditionalFormatting', 'dimension', 'hyperlinks', 'mergeCells', 'sheetData'),
    # tab cleanup: the columns of the paths with spending cuts are gone from the widths, the stripes, the merged titles and the links.
    'Risk_Data': ('sheetData', 'cols', 'conditionalFormatting', 'dimension', 'hyperlinks', 'mergeCells', 'visibility'),
    # tab cleanup: its two links are gone, and the grey of a result that is not current names only the cells that are left.
    'Report_Data': ('sheetData', 'conditionalFormatting', 'hyperlinks', 'mergeCells', 'visibility'),
}
# Column layouts of L06 with the General schedule style on B and JZ or GBH. test_report_structure checks the alignment.
COLUMN_LOOKS = {
    'Risk_Trials': '4e3a6b58314b24ca295db2b1953eedf108f78f10f3d85beb34c3d1a7773c450c',
    'Funding_Path_Data': 'ff147860e7a2fb5757526c1ff167750eabceac4eb2d9496071aab4d942f45fc0',
}
# The digest of each module's code at the close of L06 (``--code``), but for a line that names the task of L07 that changed it.
CODE: dict[str, str] = {
    'EngineTypes': '101c4f215488e7329f4294ce28df9ee20a6ea11c47efd6ddcb2120cd105a67df',
    'EngineFactFields': 'f264cc9a50cfdf8a4bb415c24c3935b3c5cde71dd007f235279e286d1e4ab5fe',  # tab cleanup: no surcharge sums, no cleared cells; fund plan: early-loss marks; treasury tax: the state tax leaves out marked Treasury interest
    'EngineInputs': 'b3daf634ccaf2e8b7718b87e365ee7c9892ac6c0c11b37813cc2a5e0a8aca163',
    'EnginePlan': 'd1644b0dfbf644b6628d45a8bdd351b2c89f3e14755f5b2674e90b399efde26c',  # cp6-speed: storage read without a call; fund width: up to ten assets; fund plan: early-loss marks; treasury tax: the state tax leaves out marked Treasury interest
    'EngineFacts': '59af76e2001bf69dae41c1526862bcc8d40291539b2d32a24623623e26ea7f27',  # cp6-speed: storage read without a call; treasury tax: the state tax leaves out marked Treasury interest
    'EnginePolicy': 'a0448797858aeb34446190af64d63202814d794342206eba51957c22a21bb8a3',  # cp6-speed: storage read without a call; tab cleanup: no surcharge sums, no cleared cells
    'EngineStatePolicy': '10195a3d38b0c2ec14669eac2843383b963008ab98142226adfc063a518b5188',  # cp6-speed: storage read without a call
    'EngineKernel': '5ef9c8afdff9b7f98c4daaff3023b796c1f8e8d050ced7ec557dd5cd6c9ad436',  # cp6-speed: storage read without a call; fund width: up to ten assets; fund plan: early-loss marks; treasury tax: the state tax leaves out marked Treasury interest
    'EngineSchedule': '21e1a4773db383496f15a67672521bb01ce52c7f4ba70f3a2c20834064ce4600',  # cp6-speed: storage read without a call
    'EngineDecimal': '0e1cf1907578200d925cf92e1354706ee4745a33b42af3ab92c0a865c03d4c27',  # cp6-speed: two short exact routes to the percent; treasury tax: a third, for amounts of opposite signs
    'EngineState': '08e14b4be80d5d0df0e5ee8f2112fff9065dcdf337a9895aeadcbe599fc7dac2',  # cp6-speed: storage read without a call; treasury tax: the state tax leaves out marked Treasury interest
    'EngineQuote': 'e9e999073ec1eaa86f530c44489763d4152194c03353ff6e6c719e0fc63e7143',  # cp6-speed: storage read without a call; treasury tax: the state tax leaves out marked Treasury interest
    'EngineMath': '6e76e74e13fdf2dfb8ab4b477b6f2fa7c09b3638daffb3c166d1b4d84ff940a4',  # cp6-speed: the largest Double is worked out once; fund width: up to ten assets
    'EngineLegal': 'e3d231da82bfb32d715ca268e2529fc6568cb5b57785718b6961c992a9716c82',  # cp6-speed: storage read without a call
    'EngineWalk': '5ebfeeb7ffedf5a528ca4ee30fd2322e29b4235250361699a65688e040d13506',  # cp6-speed: storage read without a call
    'EngineFunding': '422c14eb45b14a9cd47da10b6788e98833aef7a34df7f1cebfb1af0dbd674dcc',  # cp6-speed: storage read without a call; treasury tax: the state tax leaves out marked Treasury interest
    'EngineYear': 'b70846ac8c799966d0d994c907c9a3f7fa386f732b4d09d9b8651914a5dd2f10',  # cp6-speed: storage read without a call; treasury tax: the state tax leaves out marked Treasury interest
    'EngineSettle': 'f71b0e7bf1885132b8cac434fcecacc6407a31c74fc82e74e8a16cac1666f2d9',  # cp6-speed: storage read without a call
    'EngineLedgerFields': 'dcd5275c96b7520a732cb5edadaec7869fb25f4babd7d9ed65ccabd7e02ea9f7',  # tab cleanup: ten columns of Cash_Flow are gone
    'EngineLedger': 'bfb32b0ea3305b7d825b35cd12203e035f931c04becbce6bf66624f76f75cf46',  # cp6-speed: storage read without a call; tab cleanup: the checks go to Checks alone
    'EngineRandom': 'b20d78e8a0767ace2c895f01a9f6deaaeae2858cad8ebdbe3af407e821754043',
    'EnginePaths': 'e9b14443d7ea7a23e3cf5a416fcefdd6362f0a02dd0c835f37aa6694ddc32198',  # fund width: up to ten assets
    'EngineMarket': '325ac31858328c49117e8e3afecca84dd898b89d7315e59e9909f6f94492fbea',  # cp7-r1: every argument is passed; fund width: up to ten assets; fund plan: early-loss marks; treasury tax: the state tax leaves out marked Treasury interest
    'EngineConversion': '28b12655849b6593e4a11e527d9ef203fec711f877fbb1e2cb27166ffb3a65f3',
    'EngineSocialSecurity': '3af8f67fc8ff9a4cabee9546939337008346a5e0fc9872569ad0ca7f10ffc63b',
    'EngineMarketRows': '548e90f4f871afdf85374673fdde0e4b82a7b19cb2db835fbc33c50b876575cb',  # tab cleanup: messages name no hidden sheet
    'EngineMarketNotice': '219d17dc02431bcdadddc714e93b3081a5072267d2dd356c59c3763501f30e15',  # use-case guides: message text
    'EngineFunds': '2ef46163aa7fa4b8888dbf3401307e52fdbaa70a76b388421fa53b2216a1f3ca',  # new: the plan of funds; treasury tax: the state tax leaves out marked Treasury interest; more funds: 35 listed funds
    'EngineSheetRead': 'e28086a6732cc59beed838fe8c750bfa664762c5a2a9216952a9f19ae8755f97',  # fund plan: the mix from the entries; cp6-u2: message text; cp6-speed: two sheets are calculated once more; tab cleanup: no surcharge sums, no cleared cells; tab cleanup: one visit less; tab cleanup: messages name no hidden sheet; treasury tax: the state tax leaves out marked Treasury interest; dialog: no scenario names the scenario entry; more funds: 35 listed funds
    'EngineCompare': '0a2c0e6a1f1a28380657bdd5732697fbcc5c2479b6c72aeb2f34617418cf6ebc',  # fund plan: a context of eight parts
    'EngineViewRead': '7c052697f99284dfc0ac4ab733d87ad79341d6525315874c11aba0cbbaa6c105',
    'EngineRunner': '01897267b319dd0d0fa49ed3d3fce1d254568b4ddc5384b17a7dbece279bfaea',  # cp6-u2, cp6-speed: message text; cp6-status-bar; product-name: title of the message box
    'EngineWriter': '16a5453239c9002ba39af34fdd0987f21b34a2bee515f3a7d93c20d20c7ba850',  # cp6-speed: message text; cp6-shown-sheet; tab cleanup: messages name no hidden sheet, and Cash_Flow ends at AM
    'ParityCodec': '759431207a25b52a5f1a6e944c5d0014baa4e114c586c7b5ae22deee490f458c',
    'ParityHarness': '148a7304842ebba60d35758ee7c713b3f55edaf82e9aab4fb5ea822f636316d9',  # tab cleanup: no surcharge sums, no cleared cells; treasury tax: the state tax leaves out marked Treasury interest
    'ParityLoader': '4dcadf62b92f521f759da35b34140990b2a8122eeb22484ba541d8153c68bda5',
    'ParityFacts': '6a83412e5d02a53d3a7231d34e19d75aef7a95ad3d835ad9ca23543be801c13c',
    'ParityQuote': '3d3483137d17510fc55b6b0939fc4eca4692acf7e1fd3d66968c6e5c51978823',
    'ParityFunding': 'cadf71674b673445e9e8875b4381f1ed233e27e1b6a853f07ee3a5740c4339c2',  # tab cleanup: the digest of the ledger fields
    'ParityMarket': '1ab55b00456000fba17800f1084dc48f84bb02ab40553c8c6b0277943d5b2f7c',  # fund width: up to ten assets
    'ParityFunds': '3d22b4adcf373f14a61e3ba65d33996c1bc2ca9bd1598c8cef00018eb5b931c9',  # new: the plan of funds
    'ParityConversion': 'fd308d6b3fa875a44ff8598b8eee7ac76cfadd33adf14306416f27b8614cb315',
}


def code_digest(source: str) -> str:
    """Hash a module's code with its texts, and leave out comments and blank lines.

    The lint's reader says what is comment, so a comment that ends in " _" takes the next line with it, as VBA does. Joined lines
    are hashed as one, so a comment or a blank line put between them changes the digest too.
    """
    lines = []
    for line, text in zip(vba_lint._lines(source), source.splitlines(), strict=True):
        # The reader empties the texts in its code, so the code is cut from the line itself.
        code = text if line.comment is None else text[:len(text) - len(line.comment) - 1] if line.code.strip() else ''
        lines.append(vba_lint._Line(line.number, code, line.comment))
    code_lines = [code.rstrip() for _, code in vba_lint._logical_lines(lines) if code.strip()]
    return sha256('\n'.join(code_lines).encode()).hexdigest()


def code_now() -> dict[str, str]:
    """Hash the code of the 33 engine modules and the nine harness modules of this tree."""
    return {name: code_digest(text) for name, text in {**gate.sources(), **sources(HARNESS)}.items()}


def allowed(part: str, sheet: str) -> set[str]:
    """Return what L07 may change in one part of the build of a sheet."""
    if part == 'looks':
        return {TAB, *LOOKS.get(sheet, ())}
    named = (*DISPLAY.get(sheet, ()), *tab_cleanup.REMOVED.get(sheet, ((), 0))[0])
    return set(named) if part == 'names' else set(gate.addresses(named))


def not_named(moved: Mapping[str, Mapping[str, Mapping[str, Any]]]) -> dict[str, dict[str, Any]]:
    """Return the moved cells of the build that no row names. A sheet the tab cleanup removed is not looked at: test_tab_cleanup is for it."""
    return {part: {sheet: {**entry, 'fields': {field: steps for field, steps in entry['fields'].items() if field not in allowed(part, sheet)}}
                   for sheet, entry in own.items() if sheet not in (*TEXT_SHEETS, *FUND_SHEETS, *tab_cleanup.REMOVED_SHEETS)} for part, own in moved.items()}


def read_notes() -> list[str]:
    """Return the named notes of ``Tax_Tables`` that a reading holds. It ends at row 265: the sources and their notes come after it."""
    return [cell for cell in gate.addresses(DISPLAY['Tax_Tables']) if int(cell.lstrip('ABCDEFGH')) <= 265]


FUND_FIELDS: dict[str, tuple[Any, Any]] = {
    **{f'inputs.allocation.asset_names[{place}].text': (name, ticker)
       for place, (name, ticker) in enumerate(zip(fund_overlay.CLASS_NAMES, fund_overlay.TICKERS, strict=True))},
    **{f'inputs.early_loss[{place}]': (None, flag == 'Y') for place, flag in enumerate(fund_overlay.SHOCKED)},
    **{f'inputs.state_exempt[{place}]': (None, False) for place in range(len(fund_overlay.TICKERS))}}

# use-case guides: the old and the new name of a scenario, by the reading that holds it.
NAME_FIELD = 'inputs.values.7.text'
NEW_NAMES = {**dict.fromkeys(('2', '2 on detailed healthcare'), ('Retire at 65', 'California couple, retire at 65')),
             '3': ('Spend 10% less', 'California couple, spend less')}


def beside_the_notes(moved: Mapping[str, Mapping[str, Mapping[str, Any]]], readings: Iterable[str]) -> list[str]:
    """Return what S1 finds: each move that is not a named note or a cleared cell of ``Tax_Tables``, and each of those that did not move."""
    cleared = [cell for cell in gate.addresses(tab_cleanup.REMOVED['Tax_Tables'][0]) if cell not in tab_cleanup.CLEARED_SUMS]
    gone = {(plan, field): cell for plan, entry in moved.get('readings', {}).items() for cell in cleared
            for field in (f'inputs.law.{cell}', f'inputs.law.{cell}.text')
            if (steps := entry['fields'].get(field)) and list(steps) == [''] and steps[''][0] is not None and steps[''][1] is None}
    kept = [f'readings {plan} inputs.law.{cell}: not gone' for plan in sorted(readings) for cell in cleared
            if (plan, cell) not in {(own, place) for (own, _), place in gone.items()}]
    due = {(plan, f'inputs.law.{cell}.text') for plan in readings for cell in read_notes()}
    noted = {(plan, field) for plan, entry in moved.get('readings', {}).items() for field, steps in entry['fields'].items()
             if (plan, field) in due and list(steps) == [''] and all(isinstance(text, str) and text.strip() for text in steps[''])}
    funds = {(plan, field) for plan, entry in moved.get('readings', {}).items() for field, pair in FUND_FIELDS.items()
             if entry['fields'].get(field) == {'': list(pair)}}
    named = {(plan, NAME_FIELD) for plan, pair in NEW_NAMES.items()
             if moved.get('readings', {}).get(plan, {'fields': {}})['fields'].get(NAME_FIELD) == {'': list(pair)}}
    rest = {population: {plan: {**entry, 'fields': {field: steps for field, steps in entry['fields'].items()
                                                    if population != 'readings' or (plan, field) not in {*noted, *gone, *funds, *named, (plan, 'inputs.digest.text')}}}
                         for plan, entry in own.items()} for population, own in moved.items()}
    classes = [f'readings {plan} {field}: not the fund' for plan in sorted(readings) for field in FUND_FIELDS if (plan, field) not in funds]
    return [*chain.findings(rest), *kept, *classes, *(f'readings {plan} {field}: no new text' for plan, field in sorted(due - noted))]


class Scope(TestCase):
    """What L07 may not move."""

    def test_no_figure_moved(self) -> None:
        """S1: the households, plans, price paths, tapes, readings, audit checks and refusals are those of the final record."""
        import test_audit_closure as closure    # the two other tests need nothing of it

        moved = chain.moves_between(closure.final(), closure.measured(), by_hex=chain.by_hex_here())
        self.assertEqual(beside_the_notes(moved, closure.final()['readings']), [])

    def test_only_the_named_notes_are_left_out(self) -> None:
        """S1 leaves out the new texts of the notes of ``Tax_Tables`` and the cleared cells in the four readings, and is red for anything beside them."""
        def moves(**changed: list[Any] | None) -> dict[str, dict[str, dict[str, Any]]]:
            """Give the note a new text and clear the cells in each reading, then change or take out fields of the last one."""
            readings = {plan: {'fields': {**{f'inputs.law.{note}.text': {'': ['old', 'new']} for note in read_notes()}, 'inputs.digest.text': {'': ['a', 'b']},
                                          **{field: {'': list(pair)} for field, pair in FUND_FIELDS.items()},
                                          **{f'inputs.law.{cell}': {'': [1, None]} for cell in cleared}}} for plan in plans}
            for name, pair in changed.items():
                field = 'inputs.law.' + name.replace('_', '.')
                readings[plans[-1]]['fields'].pop(field, None)
                if pair is not None:
                    readings[plans[-1]]['fields'][field] = {'': pair}
            return {'readings': readings}

        plans = ('1', '2', '2 on detailed healthcare', '3')
        cleared = [cell for cell in gate.addresses(tab_cleanup.REMOVED['Tax_Tables'][0]) if cell not in tab_cleanup.CLEARED_SUMS]
        self.assertEqual((read_notes(), len(cleared)), (['D76', 'A25', 'D25', 'A47'], 52))
        self.assertEqual(beside_the_notes(moves(), plans), [])
        self.assertEqual(len(beside_the_notes({}, plans)), 4 * (4 + 52 + 15))
        for case, wrong in (('a number beside the note', moves(B74=[0.038, 0.039])), ('a third text', moves(D74_text=['old', 'new'])),
                            ('a note that did not change', moves(D76_text=None)), ('a blank note', moves(D76_text=['old', ' '])),
                            ('a note that is gone', moves(D76_text=['old', None])),
                            ('a cleared cell that is still there', moves(B67=None)), ('a cleared cell with another value', moves(B67=[1, 2])),
                            ('a number in the place of a note', moves(D76_text=['old', None], D76=[None, 4]))):
            with self.subTest(case=case):
                self.assertNotEqual(beside_the_notes(wrong, plans), [])
        for name, left in (('California couple, spend less', False), ('Another name', True)):
            renamed = moves()
            renamed['readings']['3']['fields'][NAME_FIELD] = {'': ['Spend 10% less', name]}
            self.assertEqual(bool(beside_the_notes(renamed, plans)), left)
        # The same field of another population is no note.
        self.assertNotEqual(beside_the_notes({**moves(), 'refusals': moves()['readings']}, plans), [])

    def test_only_display_cells_changed(self) -> None:
        """S2: every formula, literal, look and name that differs from the end of L06 is a named one, and a page of text has no formula."""
        held = chain.chain()
        parts = [part for part in chain.BUILD if part != 'modules']
        found = {part: chain.now(part) for part in parts}
        self.assertEqual(chain.findings(not_named(chain.moves_between({part: held[part] for part in parts}, found))), [])
        self.assertEqual({sheet: found['looks'][sheet]['cols'][''] for sheet in COLUMN_LOOKS}, COLUMN_LOOKS)
        self.assertEqual({sheet: found['formulas'][sheet] for sheet in TEXT_SHEETS}, {sheet: {} for sheet in TEXT_SHEETS})

    def test_engine_code_is_the_code_of_the_close(self) -> None:
        """S3: no module's code changed, and no comment hides a line of it."""
        plain = code_digest('x = 1\ny = 2\n')
        self.assertEqual(code_digest("' why\nx = 1  ' one\n\ny = 2\n"), plain)
        # An underscore after a space or a tab continues a comment, also with blanks after it.
        for hidden in ("' why _\nx = 1\ny = 2\n", "x = 1 ' one _\ny = 2\n", 'Rem why _\nx = 1\ny = 2\n',
                       "' why\t_\nx = 1\ny = 2\n", "x = 1 ' one _ \t\ny = 2\n", 'Rem why\t_ \nx = 1\ny = 2\n'):
            self.assertNotEqual(code_digest(hidden), plain)
        self.assertNotEqual(code_digest('x = "a"'), code_digest('x = "b"'))
        self.assertNotEqual(code_digest("x = 1 + _\n' why\n2"), code_digest('x = 1 + _\n2'))
        found = code_now()
        self.assertEqual(sorted(name for name in CODE.keys() | found.keys() if CODE.get(name) != found.get(name)), [])


if __name__ == '__main__':
    if sys.argv[1:] == ['--code']:
        print('\n'.join(f'    {name!r}: {digest!r},' for name, digest in code_now().items()))
    else:
        main()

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
import policy_moves as chain
import vba_lint
from vba_modules import HARNESS, sources

# Two pages of text and links. Each of their cells and looks may change, and they hold no formula.
TEXT_SHEETS = ('Start Here', 'Appendix')
# The cells L07 may change on any other sheet: addresses and ranges by sheet, and defined names under 'names'.
DISPLAY: dict[str, tuple[str, ...]] = {
    # cp6-u2: the result line, how to read the results, the print area that takes them in, and two texts of state.
    'Summary': ('B4', 'B189:I192'),
    # AL4 is read whole here. The build keeps its middle, with the text about the plan's length, in BF57.
    'Engine_State': ('B3', 'AL4'),
    # cp6-u1: the units, three notes that say an entry is shared, six that name the guide, two ages and two limits. No entry, link or
    # rule is among them. On five other sheets, texts that name the page and the button a person sees.
    'Plan Inputs': ('C8', 'C11', 'C16:C17', 'C19', 'C22', 'C24', 'C36', 'C48:C49', 'C51:C52', 'C56:C61', 'C65:C67', 'C69:C70', 'C73',
                    'C75', 'C79:C88', 'C91:C93', 'C96:C97', 'C99:C118', 'C120', 'C122', 'C126', 'C129', 'G8', 'G60:G61',
                    'G100:G101', 'G106:G107', 'G114:G115',
                    'H12', 'H14', 'H32', 'H34'),
    'Planning Metrics': ('A2', 'C30'),
    'Income_Targeting': ('B7',),
    'Path_Ledger': ('A4',),
    'Annual Detail': ('B3',),
    # cp6-freshness: what the market pages say when the plan or the last run is out of date.
    # cp6-look-fixes: three links stand one column to the left, where they have room.
    'Risk Results': ('B3', 'J2:J4', 'K2:K4'),
    'Risk_Settings': ('A43:A44',),
    'Risk_Trials': ('A3',),
    'Funding_Path_Data': ('A3',),
    'Funding_Paths': ('A2',),
    'Tax_Tables': ('D68', 'D76'),
    'names': ('Summary!_xlnm.Print_Area',),
}
# The parts of a sheet's look that may change on every sheet (the tab colour), and those of one sheet by its name.
TAB = 'sheetPr'
LOOKS: dict[str, tuple[str, ...]] = {
    # cp6-u2: the new cells, their merges and row heights, and the last row. test_summary_assumptions holds the rest of the look.
    # cp6-look-fixes: the size of the chart's age title, which test_sheet_layers holds.
    'Summary': ('dimension', 'sheetData', 'mergeCells', 'drawing'),
    # cp6-freshness: a text of state above the stored rows, which turn grey when they are old, and no grey on a text of state.
    # test_public_freshness holds the rules.
    'Risk_Trials': ('sheetData', 'mergeCells', 'conditionalFormatting'),
    'Funding_Path_Data': ('sheetData', 'mergeCells', 'conditionalFormatting'),
    'Risk Results': ('conditionalFormatting', 'sheetData', 'hyperlinks'),
    # cp6-look-fixes: each row height is marked as set, and the longest note has a taller row. test_sheet_layers holds both.
    'Tax_Tables': ('sheetData',),
    'Risk_Settings': ('conditionalFormatting',),
}
# The digest of each module's code at the close of L06 (``--code``), but for a line that names the task of L07 that changed it.
CODE: dict[str, str] = {
    'EngineTypes': '5d080eb3cbaa6394cfec9a06ea5bea09dcd10f305fa6f04d0a11bcd443052f6b',
    'EngineFactFields': 'b756ce33a1b75292c8f1b5781bacbe1026ce6f143f8a37ef6bbf58bda9400340',
    'EngineInputs': 'b3daf634ccaf2e8b7718b87e365ee7c9892ac6c0c11b37813cc2a5e0a8aca163',
    'EnginePlan': 'd0a49810416ee8f600e29735af07bff16d8a0074f06138ec721d4c2c0d543b7f',
    'EngineFacts': '9a6b1dd4f63f81320f8df8e82d7c7717676deac49a3d7357c1a0b5f97529508c',
    'EnginePolicy': 'a20778946c219e7078d32ba9f24bead5db4f0272b040fc2e950284b8e3e5f78c',
    'EngineStatePolicy': 'a34d164d297259aafe93c19874189c1352dddaeb6235d758748fa1682003ce08',
    'EngineKernel': 'd6faa90960c675b0f1328f9fb44e7af828bdfc1566edbf844d32cde85d5da314',
    'EngineSchedule': '8a96f3a6bd1a22c36416e6a058684b7259a4fef4a8d682483f904e33cff6f43a',
    'EngineDecimal': '42c2105e165dac676a51fa006c1e91dde6ea766b00ae3b53ffaac750e26677d9',
    'EngineState': '4d8f1271341567ef822bf399827f60827bb81057e056b7bc69aab48a6511b518',
    'EngineQuote': '4b09ec0bec5889c308ffc09501820e5fd91c190de22b43a95e485652e5bcdfe2',
    'EngineMath': 'e5214d322918ca85b8d9002ef39baac68504a08d6239c05c77f2ef5dcb503647',
    'EngineLegal': 'f57565a84a2b89fc50a0591ad306375eaf610c14e9b7a53f1c756016948673c0',
    'EngineWalk': 'c0a7e84af49bd57cbec3e7d1d5305a70a48d7d12445849b1ee805164d3a5a821',
    'EngineFunding': '58933cec74d6c91e95439c523d18a88a0d4ae65d10399b0ba1ca80c1dedc1391',
    'EngineYear': '3779a84d3d05598e4ceb27f6fdac10c52f4da6bd93f9a998253fc1a1bf618753',
    'EngineSettle': '90755811684d1b60bb08c4e7c5a0b480c2a8cb5d09d6567f9942906b259e0bc1',
    'EngineLedgerFields': 'bf0bf822f117f99e3ca38dc2bbc92bb285611a1c2bb0e9989d7673e4ec14d5a8',
    'EngineLedger': '62c611843c82c3810e4a57fcd624231e6799b89c7835e0b995fce72c142e3371',
    'EngineRandom': 'b20d78e8a0767ace2c895f01a9f6deaaeae2858cad8ebdbe3af407e821754043',
    'EnginePaths': '20eed2e0f80178f7479fd00bb7cc510178a086bef3df2af6f52bd0ba80fa9f2c',
    'EngineMarket': 'c6f5802df322e95fc7032e672061ef4bbccc242eba22de30957216eac13eea44',
    'EngineConversion': '28b12655849b6593e4a11e527d9ef203fec711f877fbb1e2cb27166ffb3a65f3',
    'EngineSocialSecurity': '3af8f67fc8ff9a4cabee9546939337008346a5e0fc9872569ad0ca7f10ffc63b',
    'EngineMarketRows': '8ffd611009e76cf3ee4d3dc933d3ff4ea6de3e65c8f2411b18955e53833b10ed',
    'EngineMarketNotice': '1612f326624c18894f2725e5a2646dfcaa01d2b986419ac867ed6f38f099b2d4',
    'EngineSheetRead': '02f7a5218fafe823ea13004caa398631a1c5c57935dc679c36f2bb4d41c13237',  # cp6-u2: message text
    'EngineCompare': 'f5b7efc0d882da12ab96f31f43899c64d43aa361ada0575ee36c7da6be2443e8',
    'EngineViewRead': '7c052697f99284dfc0ac4ab733d87ad79341d6525315874c11aba0cbbaa6c105',
    'EngineRunner': '925c161d84c67e54ab5a6463e5de2370bf3893fdbeaccedbaf2f706aa6890b9e',  # cp6-u2: message text
    'EngineWriter': 'eda5a5539199e1a9db796d63fce2887dad0031adb1d31ab97735ac409278a908',
    'ParityCodec': '759431207a25b52a5f1a6e944c5d0014baa4e114c586c7b5ae22deee490f458c',
    'ParityHarness': '094f0bd25343a0707391a5b9b237f0234118fb81c981945770ca6b3b6e953453',
    'ParityLoader': '4dcadf62b92f521f759da35b34140990b2a8122eeb22484ba541d8153c68bda5',
    'ParityFacts': '6a83412e5d02a53d3a7231d34e19d75aef7a95ad3d835ad9ca23543be801c13c',
    'ParityQuote': '3d3483137d17510fc55b6b0939fc4eca4692acf7e1fd3d66968c6e5c51978823',
    'ParityFunding': '6877ce5e63d67fe6f0db82c2e4535af3e40296cc39b6c38792e8270270b1b538',
    'ParityMarket': '946bba12e2ccc13ce4047d92ef6352a7bb5095ad8aac3ee0599e05b677a5b5a4',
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
    """Hash the code of the 32 engine modules and the eight harness modules of this tree."""
    return {name: code_digest(text) for name, text in {**gate.sources(), **sources(HARNESS)}.items()}


def allowed(part: str, sheet: str) -> set[str]:
    """Return what L07 may change in one part of the build of a sheet."""
    if part == 'looks':
        return {TAB, *LOOKS.get(sheet, ())}
    named = DISPLAY.get(sheet, ())
    return set(named) if part == 'names' else set(gate.addresses(named))


def not_named(moved: Mapping[str, Mapping[str, Mapping[str, Any]]]) -> dict[str, dict[str, Any]]:
    """Return the moved cells of the build that no row names."""
    return {part: {sheet: {**entry, 'fields': {field: steps for field, steps in entry['fields'].items() if field not in allowed(part, sheet)}}
                   for sheet, entry in own.items() if sheet not in TEXT_SHEETS} for part, own in moved.items()}


def beside_the_notes(moved: Mapping[str, Mapping[str, Mapping[str, Any]]], readings: Iterable[str]) -> list[str]:
    """Return what S1 finds: each move that is not a named note of ``Tax_Tables``, and each named note that did not change its text."""
    due = {(plan, f'inputs.law.{cell}.text') for plan in readings for cell in gate.addresses(DISPLAY.get('Tax_Tables', ()))}
    noted = {(plan, field) for plan, entry in moved.get('readings', {}).items() for field, steps in entry['fields'].items()
             if (plan, field) in due and list(steps) == [''] and all(isinstance(text, str) and text.strip() for text in steps[''])}
    rest = {population: {plan: {**entry, 'fields': {field: steps for field, steps in entry['fields'].items()
                                                    if population != 'readings' or (plan, field) not in noted}}
                         for plan, entry in own.items()} for population, own in moved.items()}
    return [*chain.findings(rest), *(f'readings {plan} {field}: no new text' for plan, field in sorted(due - noted))]


class Scope(TestCase):
    """What L07 may not move."""

    def test_no_figure_moved(self) -> None:
        """S1: the households, plans, price paths, tapes, readings, audit checks and refusals are those of the final record."""
        import test_audit_closure as closure    # the two other tests need nothing of it

        moved = chain.moves_between(closure.final(), closure.measured(), by_hex=chain.by_hex_here())
        self.assertEqual(beside_the_notes(moved, closure.final()['readings']), [])

    def test_only_the_named_notes_are_left_out(self) -> None:
        """S1 leaves out the new texts of ``Tax_Tables!D68`` and ``D76`` in the four readings, and is red for anything beside them."""
        def moves(**changed: list[Any] | None) -> dict[str, dict[str, dict[str, Any]]]:
            """Give both notes a new text in each reading, then change or take out fields of the last one."""
            readings = {plan: {'fields': {f'inputs.law.{cell}.text': {'': ['old', 'new']} for cell in ('D68', 'D76')}} for plan in plans}
            for name, pair in changed.items():
                field = 'inputs.law.' + name.replace('_', '.')
                readings[plans[-1]]['fields'].pop(field, None)
                if pair is not None:
                    readings[plans[-1]]['fields'][field] = {'': pair}
            return {'readings': readings}

        plans = ('1', '2', '2 on detailed healthcare', '3')
        self.assertEqual(gate.addresses(DISPLAY['Tax_Tables']), ['D68', 'D76'])
        self.assertEqual(beside_the_notes(moves(), plans), [])
        self.assertEqual(len(beside_the_notes({}, plans)), 8)
        for case, wrong in (('a number beside the note', moves(B68=[62600, 62601])), ('a third text', moves(D74_text=['old', 'new'])),
                            ('a note that did not change', moves(D76_text=None)), ('a blank note', moves(D68_text=['old', ' '])),
                            ('a note that is gone', moves(D68_text=['old', None])),
                            ('a number in the place of a note', moves(D68_text=['old', None], D68=[None, 4]))):
            with self.subTest(case=case):
                self.assertNotEqual(beside_the_notes(wrong, plans), [])
        # The same field of another population is no note.
        self.assertNotEqual(beside_the_notes({**moves(), 'refusals': moves()['readings']}, plans), [])

    def test_only_display_cells_changed(self) -> None:
        """S2: every formula, literal, look and name that differs from the end of L06 is a named one, and a page of text has no formula."""
        held = chain.chain()
        parts = [part for part in chain.BUILD if part != 'modules']
        found = {part: chain.now(part) for part in parts}
        self.assertEqual(chain.findings(not_named(chain.moves_between({part: held[part] for part in parts}, found))), [])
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

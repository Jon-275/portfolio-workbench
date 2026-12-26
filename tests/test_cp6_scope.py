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

S2 compares the looks, the highlights and the protection of a sheet, but not those of ``Plan Inputs``, ``Inputs`` and ``Engine_State``,
which the chain does not hold. ``test_ordered_inputs`` and ``test_plan_inputs_layout`` hold the looks of the first. ``test_engine_cutover`` holds the highlights of the
entries, and ``test_cutover_phase_6`` the protection of every sheet.

A task changes its own rows of ``DISPLAY`` and ``LOOKS`` or its own line of ``CODE``, and gives the reason in its change note.

    PYTHONPATH=tools:tests python tests/test_cp6_scope.py --code      prints the lines of CODE for this tree
"""
from __future__ import annotations

import sys
from collections.abc import Mapping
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
    'Risk Results': ('B3',),
    'Risk_Settings': ('A43:A44',),
    'Tax_Tables': ('D68', 'D76'),
    'names': ('Summary!_xlnm.Print_Area',),
}
# The parts of a sheet's look that may change on every sheet (the tab colour), and those of one sheet by its name.
TAB = 'sheetPr'
LOOKS: dict[str, tuple[str, ...]] = {
    # cp6-u2: the new cells, their merges and row heights, and the last row. test_summary_assumptions holds the rest of the look.
    'Summary': ('dimension', 'sheetData', 'mergeCells'),
}
# The digest of each module's code at the close of L06. The merge of cp6-u3 records it (``--code``).
CODE: dict[str, str] = {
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


class Scope(TestCase):
    """What L07 may not move."""

    def test_no_figure_moved(self) -> None:
        """S1: the households, plans, price paths, tapes, readings, audit checks and refusals are those of the final record."""
        import test_audit_closure as closure    # the two other tests need nothing of it

        moved = chain.moves_between(closure.final(), closure.measured(), by_hex=chain.by_hex_here())
        self.assertEqual(chain.findings(moved), [])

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

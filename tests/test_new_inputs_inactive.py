"""Hold that the inputs no rule uses yet change nothing, and that the workbook says so beside each one.

- N1. A staged input that is placed reaches no reader: whatever its cell holds, ``PlanInputs`` and its digest are
  those of the same scenario with the cell as built, and no segment of the saved context is read from it.
- N2. The sheet says so: column H of ``Plan Inputs`` shows "Not used yet" on each of these rows and on no other.
- N3. The Social Security benefit a person already enters keeps its meaning: no basis converts it.
"""

from __future__ import annotations

from collections.abc import Mapping, Sequence
from pathlib import Path
from typing import Any
from unittest import TestCase, main, mock

import cp4_declared_inputs
import cp4_gate
import engine_context
import input_order
from risk_engine import plan_inputs
from risk_engine.plan_inputs import PlanInputs, load_plan_inputs

COLUMN = {1: 'D', 2: 'E', 3: 'F'}
NOT_USED = '"Not used yet"'


def read(book: Path, scenario: int, entered: Mapping[str, Any]) -> PlanInputs:
    """Read one scenario of a workbook with some cells of ``Plan Inputs`` replaced."""
    return load_plan_inputs(book, overrides={input_order.SHEET: {'B4': scenario, **entered}})


def reached(book: Path, scenario: int, entries: Sequence[cp4_gate.StagedInput]) -> list[str]:
    """Name each value of a staged input, entered alone, that changes what the reader gives or its digest."""
    plain = read(book, scenario, {})
    found: list[str] = []
    for entry in entries:
        cell = input_order.ENTRIES[f'{COLUMN[scenario]}{entry.row}']
        for value in entry.values:
            now = read(book, scenario, {cell: value})
            if now != plain or now.digest != plain.digest:
                found.append(f'{entry.key} = {value!r}')
    return found


class Placed(TestCase):
    """N1, N2 and N3 on the build of this tree."""

    def test_no_reader_sees_a_staged_value(self) -> None:
        """Each value of each input, alone in each scenario, leaves the inputs, digest and context cells equal."""
        entries = cp4_declared_inputs.STAGED_INPUTS
        self.assertEqual([entry.row for entry in entries], [staged.row for staged in input_order.STAGED])
        for scenario in COLUMN:
            with self.subTest(scenario=scenario):
                self.assertEqual(reached(cp4_gate.authored(), scenario, entries), [])
        staged = {f'{input_order.SHEET}!{input_order.ENTRIES[source]}' for source in input_order.CARRY}
        state = cp4_gate.found_build()['literals'][engine_context.STATE_SHEET]
        context = {text.strip('"') for cell, text in state.items() if cell.startswith(engine_context.SEGMENT_SOURCE_COLUMN)}
        self.assertIn(f'{input_order.SHEET}!{input_order.ENTRIES["D44"]}', context)
        self.assertEqual(staged & context, set())

    def test_each_staged_row_says_not_used_yet(self) -> None:
        """The status is a fixed text on the 11 rows, and no other row of the sheet has one."""
        cells = cp4_gate.found_build()['literals'][input_order.SHEET]
        said = {cell for cell, text in cells.items() if text == NOT_USED}
        self.assertEqual(said, {f'H{input_order.ROWS[staged.row]}' for staged in input_order.STAGED})
        self.assertEqual(len(said), 11)

    def test_an_existing_benefit_is_not_converted(self) -> None:
        """The household benefit is read as it is entered, whatever the basis rows and the spouse rows say."""
        rows = input_order.ROWS
        for basis in (None, 1, 2):
            with self.subTest(basis=basis):
                entered = {f'E{rows[44]}': 31000, f'E{rows[148]}': basis, f'E{rows[149]}': basis, f'E{rows[146]}': 9000}
                self.assertEqual(read(cp4_gate.authored(), 2, entered).values[44], 31000)


class Controls(TestCase):
    """The first check can fail."""

    def test_a_wired_row_is_seen(self) -> None:
        """A reader that takes one staged row is named by every value but the one the build holds."""
        entered = plan_inputs._entered

        def wired(book: Any, *, california_loss_applies: bool) -> dict[int, Any]:
            """Read the plan's rows and, planted, the health plan coverage of the second scenario."""
            return {**entered(book, california_loss_applies=california_loss_applies), 143: book['Inputs']['E143'].value or 0}

        with mock.patch.object(plan_inputs, '_entered', wired):
            self.assertEqual(reached(cp4_gate.authored(), 2, cp4_declared_inputs.STAGED_INPUTS),
                             ['hsa_coverage = 1', 'hsa_coverage = 2'])


if __name__ == '__main__':
    main()

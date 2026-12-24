"""What the ledger and law-table tasks of L05 (cp4-l2a, then cp4-l2b) declare to the CP4 gate. Empty at L-0.

``test_cp4_gate`` accepts exactly what is listed here and in ``cp4_declared_inputs``: a difference from the
CP3 record that no entry declares fails it, and so does an entry that is not what happened. The classes and
what each field means are in ``cp4_gate``; ``python tests/cp4_gate.py --declare TASK`` prints the entries
for what a tree differs by, each under its texts of before and after. Each entry names the task that last
wrote it. The README ("Check the CP4 no-movement gate") has an example of each.
"""

from __future__ import annotations

from cp4_gate import Cells, Look, Module, Name, ReaderField, Shift, StagedBlock

# Blocks of cells of Plan Inputs, Inputs or Engine_State that move by whole rows.
SHIFTS: tuple[Shift, ...] = ()
# Formula cells of those three sheets that are new, gone or changed once the shifts are applied.
FORMULAS: tuple[Cells, ...] = ()
# Literal cells of any sheet that are new, gone or changed; on Tax_Tables only new ones inside a block's cells.
LITERALS: tuple[Cells, ...] = ()
# How a sheet other than those three looks: the elements of its part that differ.
LOOKS: tuple[Look, ...] = ()
# Defined names that are new, gone or changed.
NAMES: tuple[Name, ...] = ()
# VBA engine modules that differ, each with the parts that do.
MODULES: tuple[Module, ...] = ()
# The names of the staged ledger fields: registered, written blank in every row, used by no rule.
STAGED_FIELDS: tuple[str, ...] = ()
# The staged law source blocks, each with its cells and one of its number cells.
STAGED_BLOCKS: tuple[StagedBlock, ...] = ()
# Parts the reader's PlanInputs gains beside the CP3 ones, each with the staged blocks it is read from.
READER_FIELDS: tuple[ReaderField, ...] = ()

"""What the input tasks of L05 (cp4-l1a1, cp4-l1a2, cp4-l1b) declare to the CP4 gate. Empty at L-0.

``test_cp4_gate`` accepts exactly what is listed here and in ``cp4_declared_fields``: a difference from the
CP3 record that no entry declares fails it, and so does an entry that is not what happened. The classes and
what each field means are in ``cp4_gate``; ``python tests/cp4_gate.py --declare TASK`` prints the entries
for what a tree differs by, each under its texts of before and after. Each entry names the task that last
wrote it. The README ("Check the CP4 no-movement gate") has an example of each.
"""

from __future__ import annotations

from cp4_gate import Cells, Look, Module, Name, ReaderField, Shift, StagedInput

# Blocks of cells of Plan Inputs, Inputs or Engine_State that move by whole rows.
SHIFTS: tuple[Shift, ...] = ()
# Formula cells of those three sheets that are new, gone or changed once the shifts are applied.
FORMULAS: tuple[Cells, ...] = ()
# Literal cells of any sheet that are new, gone or changed once the shifts are applied.
LITERALS: tuple[Cells, ...] = ()
# How a sheet other than those three looks: the elements of its part that differ.
LOOKS: tuple[Look, ...] = ()
# Defined names that are new, gone or changed.
NAMES: tuple[Name, ...] = ()
# VBA engine modules that differ, each with the parts that do.
MODULES: tuple[Module, ...] = ()
# The staged inputs, every one the layout map holds: placed from cp4-l1a1, staged from cp4-l1b.
STAGED_INPUTS: tuple[StagedInput, ...] = ()
# Parts the reader's PlanInputs gains beside the CP3 ones, each with the staged inputs it is read from.
READER_FIELDS: tuple[ReaderField, ...] = ()
# The digest schema of a new build: v6 at CP3, v7 once cp4-l1b lands, v8 once cp4-l2b does.
FINGERPRINT: str = 'risk-scenario-v6'

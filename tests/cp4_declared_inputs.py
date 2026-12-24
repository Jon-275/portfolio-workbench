"""What the input tasks of L05 (cp4-l1a1, cp4-l1a2, cp4-l1b) declare to the CP4 gate. Empty at L-0.

``test_cp4_gate`` accepts exactly what is listed here and in ``cp4_declared_fields``: a difference from the
CP3 record that no entry declares fails it, and so does an entry that is not what happened. The classes and
what each field means are in ``cp4_gate``; ``python tests/cp4_gate.py --declare TASK`` prints the entries
for what a tree differs by. Each entry names the task that last wrote it.
"""

from __future__ import annotations

from cp4_gate import Cells, Module, Name, Shift, StagedInput

# Blocks of cells of Plan Inputs, Inputs or Engine_State that move by whole rows.
SHIFTS: tuple[Shift, ...] = ()
# Formula cells of those three sheets that are new, gone or changed once the shifts are applied.
FORMULAS: tuple[Cells, ...] = ()
# Literal cells of Inputs rows 1 to 142 that are new, gone or changed.
LITERALS: tuple[Cells, ...] = ()
# Defined names that are new, gone or changed.
NAMES: tuple[Name, ...] = ()
# VBA engine modules that differ, each with the parts that do.
MODULES: tuple[Module, ...] = ()
# The staged inputs: placed from cp4-l1a1, staged from cp4-l1b.
STAGED_INPUTS: tuple[StagedInput, ...] = ()
# Fields the reader's PlanInputs gains beside the CP3 ones.
READER_FIELDS: tuple[str, ...] = ()
# The digest schema of a new build: v6 at CP3, v7 once cp4-l1b lands, v8 once cp4-l2b does.
FINGERPRINT: str = 'risk-scenario-v6'

"""What the tab cleanup of v1.8.0 took out of the workbook, named and counted.

``test_tab_cleanup`` holds the build to these lists, and ``test_cp6_scope`` lets exactly these cells go.
"""
from __future__ import annotations

import json
from functools import cache
from typing import Any

import cp4_gate as gate
import policy_moves

# The rows of Tax_Tables that were cleared: three poverty guideline amounts with their notes, and the two halves of the 2026 Medicare
# surcharge table that no plan year used.
CLEARED_ROWS = (*range(67, 70), *range(87, 96), *range(181, 188))
# The sheets nobody has to look at. They are hidden, not very hidden: Excel's Unhide shows them.
HIDDEN = ('Inputs', 'Report_Data', 'Risk_Data', 'Funding_Path_Data', 'Risk_Trials', 'Engine_State')
# The formulas among them: the yearly sums of the joint surcharge table. A reader of the inputs never held them.
CLEARED_SUMS = tuple(f'E{row}' for row in range(89, 95))
# The sheets that left the workbook, and how many cells of each held something: a formula or a value.
REMOVED_SHEETS = {'Funding_Paths': (15121, 44)}
# What was cleared on a sheet that stays: the cells, and how many held something.
REMOVED: dict[str, tuple[tuple[str, ...], int]] = {
    # Rows 67 to 69 held 8 cells, the joint surcharge table 37 and the single one 13.
    'Tax_Tables': (('A67:B69', 'D67:D68', 'A87', 'A88:E94', 'A95', 'A181', 'A182:B187'), 58),
    # The title, the two notes, the links and the hints of the hidden sheet: Plan Inputs has its own.
    'Inputs': (('A1:A3', 'G4', 'J4:J13', 'J15:J16', 'J25:J28'), 20),
    # The marks and guide lines of a chart that was replaced, and the position of a year: three columns of 127 and four of 3. Then the
    # two links of its guide.
    'Report_Data': (('C1:D127', 'J1:J127', 'AA1:AD3', 'AK7:AK8'), 395),
    # The market balances of the paths with spending cuts, in today's and in future dollars: six columns of 127. No page showed them.
    # With them go three links that led to hidden cells.
    'Risk_Data': (('G4:I130', 'BL4:BN130', 'D3', 'F3', 'H3'), 765),
    # The titles and headers that ten columns left behind when they moved to AD:AM, over the ten that repeated Checks. The engine
    # writes the rows under them, and test_tab_cleanup_ledger holds the columns.
    'Cash_Flow': (('AN1:AN4', 'AO4:AQ4', 'AR1:AR2', 'AR4:AW4'), 15),
}

# How many formulas each sheet gained or lost. On Engine_State a cleared figure of Tax_Tables had one segment and one check in a list: 39
# in the base list (78 formulas) and 45 in the market list (90), and the market list needs 3 chunks fewer. Risk Results gained three codes.
FORMULAS = {'Funding_Paths': -15121, 'Risk_Data': -756, 'Report_Data': -386, 'Engine_State': -(78 + 90 + 3), 'Tax_Tables': -6, 'Inputs': -1,
            'Risk Results': 3}


@cache
def cleared_values() -> dict[str, Any]:
    """Return what each cleared cell of Tax_Tables held at the close of L06, a formula as its text. Callers never change it."""
    held = policy_moves.chain()
    found = {address: f"={steps['']}" for address, steps in held['formulas']['Tax_Tables'].items()}
    found.update((address, json.loads(steps[''])) for address, steps in held['literals']['Tax_Tables'].items())
    return {address: found[address] for address in gate.addresses(REMOVED['Tax_Tables'][0])}

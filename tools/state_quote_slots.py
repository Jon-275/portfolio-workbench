"""The order of the states in the shared state tax table, and the index that selects one.

The table (``state_tax_table``) holds one column per state in ``DISPATCH_ORDER``. The index
turns the plan's state code into the position of its column. A code outside the list
gives #N/A through the index, never a zero tax.
"""

from __future__ import annotations


# Column order of the state tax table.
DISPATCH_ORDER: tuple[str, ...] = ('CA', 'FL', 'TX', 'KS', 'OR', 'MO')


def jurisdiction_index(jurisdiction: str) -> str:
    """Return the position of the jurisdiction in DISPATCH_ORDER, or #N/A.

    EXACT is case sensitive, so "ca" or a blank cell is refused rather than matched.
    """
    formula = 'NA()'
    for position, code in reversed(list(enumerate(DISPATCH_ORDER, 1))):
        formula = f'IF(EXACT({jurisdiction},"{code}"),{position},{formula})'
    return formula

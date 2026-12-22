"""Expose validated worksheet layout only to the candidate builder and report census."""

from functools import cache


@cache
def headers() -> dict[str, tuple[tuple[str, str], ...]]:
    """Read column letters and captions only. No calculation or ledger values cross this boundary."""
    import ledger_fields

    fields = ledger_fields.load()
    if (ledger_fields.HEADER_ROW, ledger_fields.FIRST_ROW, ledger_fields.LAST_ROW) != (4, FIRST_ROW, LAST_ROW):
        raise ValueError('The candidate ledger rows have changed.')
    if ledger_fields.SHEETS != SHEETS:
        raise ValueError('The candidate sheet order has changed.')
    return {sheet: tuple((f.column, f.header) for f in fields if f.sheet == sheet) for sheet in SHEETS}


RELEASE_SHEETS = ('Projection', 'Cash_Flow', 'Healthcare', 'Roth_Access', 'Checks')
ENGINE_SHEETS = ('Year_Policy', 'Funding_Detail')
SHEETS = RELEASE_SHEETS + ENGINE_SHEETS
FIRST_ROW, LAST_ROW = 5, 130


@cache
def column_range(name: str) -> str:
    """The full result column for a registered field, without its header."""
    import ledger_fields

    field, = (item for item in ledger_fields.load() if item.name == name)
    return f'{field.sheet}!${field.column}${FIRST_ROW}:${field.column}${LAST_ROW}'


@cache
def comparison_headers() -> tuple[tuple[str, str], ...]:
    """Return the comparison grid captions without adding them to the annual ledgers."""
    import ledger_fields

    return tuple((f.column, f.header) for f in ledger_fields.comparison_fields() if not f.row)

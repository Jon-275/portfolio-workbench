"""Expose validated worksheet layout only to the candidate builder, the report data and the report census."""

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


@cache
def staged() -> dict[str, tuple[str, ...]]:
    """The columns of each sheet whose field no rule writes yet."""
    import ledger_fields

    named = ledger_fields.staged()
    return {sheet: tuple(f.column for f in ledger_fields.load() if f.sheet == sheet and f.name in named) for sheet in SHEETS}


@cache
def added() -> dict[str, tuple[tuple[str, str, str], ...]]:
    """The columns the release draft does not have, because v1.7.0 did not: column, caption and a like column.

    The like column is the first of the sheet's own v1.7.0 columns with the same unit, whose cell format the
    added column takes.
    """
    import ledger_fields

    found: dict[str, tuple[tuple[str, str, str], ...]] = {}
    for sheet in RELEASE_SHEETS:
        own = [f for f in ledger_fields.load() if f.sheet == sheet]
        like = {f.unit: f.column for f in reversed(own) if f.v170_column}
        missing = [f.name for f in own if f.unit not in like]
        if missing:
            raise ValueError(f'No v1.7.0 column of the sheet has the unit of {missing}.')
        found[sheet] = tuple((f.column, f.header, like[f.unit]) for f in own if not f.v170_column)
    return found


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


def first_plan_year(name: str) -> str:
    """The cell of the first row of a registered field. On a sheet only the engine writes it is the first plan year."""
    return column_range(name).partition(':')[0]


@cache
def comparison_headers() -> tuple[tuple[str, str], ...]:
    """Return the comparison grid captions without adding them to the annual ledgers."""
    import ledger_fields

    return tuple((f.column, f.header) for f in ledger_fields.comparison_fields() if not f.row)

"""Bring a long formula within a length limit by moving whole arguments to helper cells.

Cutover unit K9-6. A formula over the limit gives up whole arguments of ``IF``, ``AND``, ``OR``, ``NOT``,
``IFERROR`` and ``CHOOSE``: the argument's text becomes the formula of a helper cell on the same sheet, and
a reference to that cell takes its place. Nothing is rewritten, so the proof is a comparison of texts:
``inline`` puts every helper's text back, and the result is the formula of before, character for character.
``split`` checks that itself before it returns.

An argument may move only where a reference to a cell that holds its value reads as the value itself
(``refusal`` names the rule that stops it):

- ``function``: it is an argument of one of the six functions, and for ``CHOOSE`` not the index.
- ``inside``: no function around it is ``SUMPRODUCT``, ``INDEX``, ``ISFORMULA``, ``MIN``, ``MAX`` or one
  whose name starts with ``COUNT`` or ``SUM``. Those read a range or a reference, not a value.
- ``reader``: what reads it is known. A value branch of ``IF``, ``IFERROR`` or ``CHOOSE`` hands its result
  to whatever reads that function, so the reader is found by going outward: a condition (the first argument
  of ``IF``, any argument of ``AND``, ``OR`` or ``NOT``), an operator, or the cell itself. Any other
  function as the reader is refused.
- ``logical``: under a condition it is logical by its root: a comparison, ``AND``, ``OR``, ``NOT``, an
  ``IS`` function, ``EXACT``, ``TRUE``, ``FALSE``, or ``IF``, ``IFERROR`` or ``CHOOSE`` over those. A text
  is an error as a direct argument of ``AND`` and is ignored through a reference.
- ``value``: read by an operator or shown by the cell, it is not a bare reference, and each result it can
  give is a literal, ``TEXT()``, a concatenation, a logical or a cell that holds a formula. An empty cell
  would pass through a helper as 0.
- ``volatile``: it calls no function that recalculates on every change, and no ``ROW()`` or ``COLUMN()``
  that reads the position of its own cell.
- ``range``: a range or a defined name in it is read whole wherever the formula sits: inside
  ``SUMPRODUCT``, or as a plain argument of ``COUNT``, ``COUNTA``, ``SUM``, ``MIN``, ``MAX``, ``INDEX`` or
  ``MATCH``. Anywhere else a range is read at the row or column of its own cell.

Where the helpers go: ``HELPER_CELLS`` names the first helper cell of each sheet that has a long formula,
and the helpers run down that column. ``whole`` reads a formula back with its helpers, for a reader that
holds a cell to the text its generator wrote.

One more rule is not about the value. ``IF``, ``IFERROR`` and ``CHOOSE`` calculate a branch only in the
states that choose it, and a helper cell is calculated in every state. An argument inside such a branch can
therefore hold an error as a helper in a state where its guard kept the formula away from it: the amount of
the first unpaid year looks a row up that is 0 when no year is unpaid. The cell that reads the helper still
shows what it showed, because it reads the helper only where it read the argument. ``guarded`` names these
arguments: inside a branch, and built from more than comparisons, joins, literals and ``IF``, ``AND``,
``OR``, ``NOT``, ``IFERROR``, ``EXACT``, ``LEN``, ``LEFT`` and the ``IS`` functions. They stay where they
are when the split needs no more helpers without them. A formula that cannot be brought within the limit
that way, or only with more helpers, gives them up too. The input checks are such formulas: one of their
helpers can hold an error while an entry is invalid.

Which arguments move: from the innermost argument outward, a part that is still too long gives up the
longest argument inside it that may move and fits a helper, until the part fits. Two lengths are given.
Every text must fit the limit, or the split is refused. Each text also fits the target (the length from
which the workbook budget counts a formula as long) where the arguments that may move allow it, so that a
split leaves fewer long formulas than it found; cuts that do not get a text there are not made. Helpers are
numbered in reading order: the formula reads the first, and a helper reads only later ones.
"""

from __future__ import annotations

from collections.abc import Callable, Mapping
from dataclasses import dataclass, field
import re

from openpyxl.formula.tokenizer import Token, Tokenizer, TokenizerError

CONDITIONS = ('AND', 'OR', 'NOT')
BRANCHES = ('IF', 'IFERROR', 'CHOOSE')
LOGICAL = ('AND', 'OR', 'NOT', 'EXACT', 'TRUE', 'FALSE', 'ISBLANK', 'ISERR', 'ISERROR', 'ISEVEN', 'ISFORMULA',
           'ISLOGICAL', 'ISNA', 'ISNONTEXT', 'ISNUMBER', 'ISODD', 'ISREF', 'ISTEXT')
READS_REFERENCES = ('SUMPRODUCT', 'INDEX', 'ISFORMULA', 'MIN', 'MAX')
READS_RANGES = ('COUNT', 'COUNTA', 'SUM', 'MIN', 'MAX', 'INDEX', 'MATCH')
# What an argument inside a branch may be built from and still give no error of its own as a helper.
STEADY = ('IF', 'AND', 'OR', 'NOT', 'IFERROR', 'EXACT', 'TRUE', 'FALSE', 'LEN', 'LEFT', 'ISBLANK', 'ISERR', 'ISERROR',
          'ISFORMULA', 'ISLOGICAL', 'ISNA', 'ISNONTEXT', 'ISNUMBER', 'ISTEXT')
VOLATILE = ('NOW', 'TODAY', 'RAND', 'RANDBETWEEN', 'RANDARRAY', 'OFFSET', 'INDIRECT', 'CELL', 'INFO')
COMPARISONS = ('=', '<>', '<', '>', '<=', '>=')
VALUE_OPERATORS = (*COMPARISONS, '&', '+', '-', '*', '/', '^', '%')
# The first helper cell of each sheet that has a formula over the limit: the helpers go down one hidden
# column from it, right of every cell the sheet holds, so no name, print area or formula of before reads
# them. The workbook has long formulas on the first five sheets. The last two have one each only in the build
# that does not tell an unrun market run from an incomplete one. On Inputs the helpers start below the rows
# the sheet uses and the rows 143 to 160 kept for later inputs: its retired rows above must stay empty.
HELPER_CELLS = {'Inputs': 'L161', 'Asset_Allocation': 'J1', 'Summary': 'O1', 'Risk Results': 'P1',
                'Engine_State': 'BF1', 'Risk_Data': 'BP1', 'Path_Ledger': 'P1'}
_CELL = re.compile(r"(?:'(?:[^']|'')+'!|[A-Za-z_][A-Za-z0-9_.]*!)?\$?[A-Z]{1,3}\$?[0-9]+")


class SplitError(ValueError):
    """A formula that cannot be read, or cannot be brought within the limit by the rules."""


@dataclass(eq=False)
class _Call:
    """One function call: its name, its tokens, the part that holds it and its arguments in order."""

    name: str
    open: int
    holder: _Part
    ranged: bool
    close: int = -1
    arguments: list[_Part] = field(default_factory=list)


@dataclass(eq=False)
class _Part:
    """One argument of a call, or the whole formula: where its text and tokens start and end.

    ``own`` lists its tokens outside any call inside it, ``calls`` those calls, ``brackets`` how many brackets
    are open in it while it is read, ``left`` how long it is once the arguments cut inside it are references,
    and ``cut`` whether it moves to a helper.
    """

    start: int
    first: int
    call: _Call | None
    index: int
    end: int = -1
    last: int = -1
    own: list[Token] = field(default_factory=list)
    calls: list[_Call] = field(default_factory=list)
    brackets: int = 0
    left: int = 0
    cut: bool = False


def _tokens(text: str) -> list[Token]:
    """The tokens of a formula text; one that cannot be read, or does not read back as it is, is refused."""
    try:
        tokens = Tokenizer('=' + text).items
    except TokenizerError as error:
        raise SplitError(f'Cannot read the formula {text[:60]!r}.') from error
    if ''.join(token.value for token in tokens) != text:
        raise SplitError(f'Cannot read the formula {text[:60]!r}.')
    return tokens


def _read(text: str) -> tuple[list[Token], _Part]:
    """Read a formula into its tokens and the tree of its calls and their arguments."""
    tokens = _tokens(text)
    root = _Part(0, 0, None, 0)
    part, offset = root, 0
    for number, token in enumerate(tokens):
        if token.type == Token.FUNC and token.subtype == Token.OPEN:
            name = token.value[:-1].upper()
            call = _Call(name.rsplit(':', 1)[-1].removeprefix('_XLFN.').removeprefix('_XLWS.'), number, part,
                         ':' in name)
            part.calls.append(call)
            part = _Part(offset + len(token.value), number + 1, call, 0)
            call.arguments.append(part)
        elif token.type == Token.FUNC and token.subtype == Token.CLOSE:
            if part.call is None or part.brackets:
                raise SplitError(f'Cannot read the formula {text[:60]!r}.')
            part.end, part.last = offset, number
            part.call.close = number
            part = part.call.holder
        elif token.type == Token.SEP and token.subtype == Token.ARG and not part.brackets and part.call is not None:
            part.end, part.last = offset, number
            part = _Part(offset + len(token.value), number + 1, part.call, part.index + 1)
            part.call.arguments.append(part)
        else:
            if token.type in (Token.PAREN, Token.ARRAY):
                part.brackets += 1 if token.subtype == Token.OPEN else -1
            part.own.append(token)
        offset += len(token.value)
    if part is not root or root.brackets:
        raise SplitError(f'Cannot read the formula {text[:60]!r}.')
    root.end, root.last = len(text), len(tokens)
    return tokens, root


def _operators(part: _Part) -> set[str]:
    """The operators a part applies outside the calls inside it."""
    return {token.value for token in part.own if token.type in (Token.OP_IN, Token.OP_PRE, Token.OP_POST)}


def _alone(part: _Part) -> _Call | Token | None:
    """The one call or operand that is all of a part, through any brackets; nothing when operators join several."""
    inner = [token for token in part.own if token.type not in (Token.PAREN, Token.WSPACE)]
    if not inner and len(part.calls) == 1:
        return part.calls[0]
    if len(inner) == 1 and not part.calls and inner[0].type == Token.OPERAND:
        return inner[0]
    return None


def _logical(part: _Part) -> bool:
    """Whether a part gives a logical value or an error by its root."""
    alone = _alone(part)
    if isinstance(alone, _Call):
        if alone.name in LOGICAL:
            return True
        results = alone.arguments if alone.name == 'IFERROR' else alone.arguments[1:]
        return alone.name in BRANCHES and len(results) >= 1 + (alone.name == 'IFERROR') and all(map(_logical, results))
    if alone is not None:
        return alone.subtype == Token.LOGICAL
    return bool(_operators(part) & set(COMPARISONS)) and _operators(part) <= set(VALUE_OPERATORS)


def _value(part: _Part, is_formula: Callable[[str], bool]) -> bool:
    """Whether each result a part can give is a literal, ``TEXT()``, a concatenation, a logical or a formula cell."""
    alone = _alone(part)
    if isinstance(alone, _Call):
        if alone.name in LOGICAL or alone.name == 'TEXT':
            return True
        results = alone.arguments if alone.name == 'IFERROR' else alone.arguments[1:]
        return (alone.name in BRANCHES and len(results) >= 1 + (alone.name == 'IFERROR')
                and all(_value(result, is_formula) for result in results))
    if alone is not None:
        if alone.subtype == Token.RANGE:
            return _CELL.fullmatch(alone.value) is not None and is_formula(alone.value)
        return alone.subtype in (Token.TEXT, Token.NUMBER, Token.LOGICAL)
    operators = _operators(part)
    return bool(operators & {*COMPARISONS, '&'}) and operators <= set(VALUE_OPERATORS)


def _reader(part: _Part) -> str:
    """What reads an argument: ``logical`` for a condition, ``value`` for an operator or the cell, or nothing."""
    while part.call is not None:
        name, index = part.call.name, part.index
        if name in CONDITIONS or (name == 'IF' and index == 0):
            return 'logical'
        if name not in BRANCHES or (index == 0 and name != 'IFERROR'):
            return ''
        holder = part.call.holder
        if _alone(holder) is not part.call:
            plain = all(token.type in (Token.OPERAND, Token.PAREN, Token.OP_IN, Token.OP_PRE, Token.OP_POST) for token in holder.own)
            return 'value' if plain and _operators(holder) and _operators(holder) <= set(VALUE_OPERATORS) else ''
        part = holder
    return 'value'


def _within(part: _Part) -> list[_Part]:
    """A part and every argument of every call inside it."""
    found = [part]
    for call in part.calls:
        for argument in call.arguments:
            found.extend(_within(argument))
    return found


def _reads_whole_ranges(part: _Part) -> bool:
    """Whether each range or name in a part is read whole wherever the formula sits."""
    for inner in _within(part):
        ranges = [token for token in inner.own
                  if (token.type == Token.OPERAND and token.subtype == Token.RANGE and not _CELL.fullmatch(token.value))
                  or token.type == Token.WSPACE or (token.type == Token.OP_IN and token.value in (':', ',', ' '))]
        if not ranges and not any(call.ranged for call in inner.calls):
            continue
        around, summed = inner, False
        while around.call is not None and not summed:
            summed, around = around.call.name == 'SUMPRODUCT', around.call.holder
        plain = inner.call is not None and inner.call.name in READS_RANGES and _operators(inner) <= {':'}
        if not summed and not plain:
            return False
    return True


def refusal(part: _Part, is_formula: Callable[[str], bool]) -> str:
    """The rule that stops an argument from moving to a helper cell, or an empty text when it may move."""
    if part.call is None or part.call.name not in (*CONDITIONS, *BRANCHES) or (part.call.name == 'CHOOSE' and part.index == 0):
        return 'function'
    around = part
    while around.call is not None:
        name = around.call.name
        if name in READS_REFERENCES or name.startswith(('COUNT', 'SUM')):
            return 'inside'
        around = around.call.holder
    for inner in _within(part):
        for call in inner.calls:
            if call.name in VOLATILE or (call.name in ('ROW', 'COLUMN') and call.arguments[0].start == call.arguments[0].end):
                return 'volatile'
    if not _reads_whole_ranges(part):
        return 'range'
    reader = _reader(part)
    if not reader:
        return 'reader'
    if reader == 'logical':
        return '' if _logical(part) else 'logical'
    alone = _alone(part)
    bare = isinstance(alone, Token) and alone.subtype == Token.RANGE
    return '' if not bare and _value(part, is_formula) else 'value'


def guarded(part: _Part) -> bool:
    """Whether an argument is calculated only in some states and could give an error of its own in the others."""
    around, inside = part, False
    while around.call is not None and not inside:
        name, index = around.call.name, around.index
        inside = (name in ('IF', 'CHOOSE') and index >= 1) or (name == 'IFERROR' and index == 1)
        around = around.call.holder
    if not inside:
        return False
    for inner in _within(part):
        if (any(call.name not in STEADY for call in inner.calls) or not _operators(inner) <= {*COMPARISONS, '&'}
                or any(token.type == Token.OPERAND and token.subtype == Token.ERROR for token in inner.own)):
            return True
    return False


def refusals(text: str, is_formula: Callable[[str], bool] = lambda reference: False) -> list[tuple[str, str]]:
    """Each argument of a formula in reading order with the rule that stops it moving.

    The rule is empty when the argument may move, and ``guarded`` when it moves only in a formula whose
    split needs such arguments.
    """
    _, root = _read(text)
    return [(text[part.start:part.end], refusal(part, is_formula) or ('guarded' if guarded(part) else ''))
            for part in _within(root)[1:] if part.end > part.start]


def _choose(part: _Part, limit: int, target: int, width: int, may_move: Callable[[_Part], bool], text: str) -> list[_Part]:
    """Cut inside a part until it fits the limit, and the target where it can, and return what may still move."""
    pool: list[_Part] = []
    part.left = part.end - part.start
    for call in part.calls:
        for argument in call.arguments:
            pool.extend(_choose(argument, limit, target, width, may_move, text))
            part.left -= argument.end - argument.start - argument.left
    picks: list[tuple[_Part, int, list[_Part]]] = []
    needed = 0
    while part.left > target:
        fits = [item for item in pool if width < item.left <= target]
        if part.left > limit:
            fits = fits or [item for item in pool if width < item.left <= limit]
            if not fits:
                raise SplitError(f'No argument that may move brings {text[part.start:part.start + 60]!r} within {limit} characters.')
            needed = len(picks) + 1
        elif not fits:
            break
        pick = max(fits, key=lambda item: (item.left, -item.start))
        inside = [item for item in pool if pick.start <= item.start and item.end <= pick.end]
        picks.append((pick, pick.left - width, inside))
        pick.cut = True
        _shorten(pick, part, width - pick.left)
        pool = [item for item in pool if item not in inside]
    if part.left > target:
        # The target is out of reach: the cuts made after the part fitted the limit gain nothing.
        for pick, saved, inside in reversed(picks[needed:]):
            pick.cut = False
            _shorten(pick, part, saved)
            pool.extend(inside)
    if part.end > part.start and may_move(part):
        pool.append(part)
    return pool


def _shorten(pick: _Part, part: _Part, change: int) -> None:
    """Change the length left of every part around a cut, out to the part being fitted."""
    around = pick
    while around is not part:
        around = around.call.holder
        around.left += change


def split(text: str, limit: int, column: str, row: int, *, target: int | None = None,
          is_formula: Callable[[str], bool] = lambda reference: False) -> tuple[str, dict[str, str]]:
    """Bring a formula within the limit, and return its new text and each helper's text by its reference.

    The helpers take the cells of ``column`` from ``row`` down, in reading order, and are named absolutely
    (``$L$1``). Every text that comes back is within ``limit``; each is also within ``target`` where the
    rules allow it, and ``target`` is the limit when it is not given. ``is_formula`` says whether a reference
    names one cell that holds a formula. A formula within the limit comes back as it is, with no helper.
    Arguments that are ``guarded`` stay where they are when the split needs no more helpers without them.
    """
    if len(text) <= limit:
        return text, {}
    _, root = _read(text)
    width = len(f'${column}${row + len(_within(root))}')
    parts = _within(root)

    def chosen(may_move: Callable[[_Part], bool]) -> list[_Part]:
        """The arguments one run of the choice cuts, in reading order."""
        for part in parts:
            part.cut = False
        _choose(root, limit, limit if target is None else target, width, may_move, text)
        return [part for part in parts if part.cut]

    cuts = chosen(lambda part: not refusal(part, is_formula))
    try:
        careful = chosen(lambda part: not refusal(part, is_formula) and not guarded(part))
    except SplitError:
        careful = cuts
    if len(careful) <= len(cuts):
        cuts = careful
    names = {id(part): f'${column}${row + number}' for number, part in enumerate(cuts)}
    texts: list[str] = []
    for piece in (root, *cuts):
        inside = [part for part in cuts if part is not piece and piece.start <= part.start and part.end <= piece.end]
        outer = [part for part in inside
                 if not any(other is not part and other.start <= part.start and part.end <= other.end for other in inside)]
        at, written = piece.start, []
        for part in outer:
            written += [text[at:part.start], names[id(part)]]
            at = part.end
        texts.append(''.join([*written, text[at:piece.end]]))
    helpers = dict(zip((names[id(part)] for part in cuts), texts[1:]))
    if max(map(len, texts)) > limit or inline(texts[0], helpers) != text:
        raise SplitError(f'The split of {text[:60]!r} does not hold.')
    return texts[0], helpers


def inline(text: str, helpers: Mapping[str, str]) -> str:
    """Put each helper's text back where a formula reads the helper, through helpers that read helpers."""
    def whole(text: str, active: frozenset[str]) -> str:
        """One text with its helpers put back; a helper that reads itself is refused."""
        written = []
        for token in _tokens(text):
            if token.type == Token.OPERAND and token.value in helpers:
                if token.value in active:
                    raise SplitError(f'The helper {token.value} reads itself.')
                written.append(whole(helpers[token.value], active | {token.value}))
            else:
                written.append(token.value)
        return ''.join(written)

    return whole(text, frozenset())


def whole(text: str, sheet: str, formula_at: Callable[[str], str | None]) -> str:
    """A formula of a sheet with the helper cells it reads put back, as its generator wrote it.

    ``formula_at`` gives the formula text of a cell of the sheet by its address, or nothing when the cell
    holds no formula. Only the sheet's helper column from its first helper cell down is asked for. A helper
    that holds no formula is left as the reference it is, so the text that comes back differs from the
    generator's and a reader that compares the two refuses it.
    """
    first = HELPER_CELLS.get(sheet)
    if first is None:
        return text
    column, start = first.rstrip('0123456789'), int(first[len(first.rstrip('0123456789')):])
    helpers: dict[str, str] = {}
    pending = [text]
    while pending:
        for row in re.findall(rf'\${column}\$([0-9]+)', pending.pop()):
            name = f'${column}${row}'
            if name not in helpers and int(row) >= start:
                found = formula_at(f'{column}{row}')
                if found is not None:
                    helpers[name] = found
                    pending.append(found)
    return inline(text, helpers) if helpers else text

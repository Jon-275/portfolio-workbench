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
  is an error as a direct argument of ``AND`` and is ignored through a reference. The root is the operator
  applied last, outside every bracket: ``(A1="x")&"y"`` is a text, not a comparison.
- ``value``: read by an operator or shown by the cell, it is not a bare reference, and each result it can
  give is a literal, ``TEXT()``, a concatenation, a logical or a cell that holds a formula. An empty cell
  would pass through a helper as 0. A number that is worked out does not move: ``(B1>0)*(C1-D1)`` is one,
  whatever it compares inside its brackets.
- ``volatile``: it calls no function that recalculates on every change, and no ``ROW()`` or ``COLUMN()``
  that reads the position of its own cell.
- ``range``: a range or a defined name in it is read whole wherever the formula sits: inside
  ``SUMPRODUCT``, or as a plain argument of ``COUNT``, ``COUNTA``, ``SUM``, ``MIN``, ``MAX``, ``INDEX`` or
  ``MATCH``. Anywhere else a range is read at the row or column of its own cell. What ``INDEX`` gives is
  such a range when a row or column number is 0 or left out and the block has more than one: ``INDEX(B1:C9,
  0,1)`` is a column, and it moves only where one of those functions reads it whole. A number that is 0
  only when the workbook is calculated is not seen by this rule.

Where the helpers go: ``HELPER_CELLS`` names the first helper cell of each sheet that has a long formula,
and the helpers run down that column. ``whole`` reads a formula back with its helpers, for a reader that
holds a cell to the text its generator wrote. A helper goes back only where ``split`` could have cut it:
its reference is all of an argument, the rules above let that argument move, the cell is in the sheet's
helper column, and it is read once. Text put back anywhere else could read differently from the cells: with
``B9+$L$7`` and ``1>=B105`` in the helper the text is ``B9+1>=B105`` and the cells work out
``B9+(1>=B105)``. ``inline`` and ``whole`` refuse such a text.

One more rule is not about the value, and it is a preference, not a refusal. ``IF``, ``IFERROR`` and
``CHOOSE`` calculate a branch only in the states that choose it, and a helper cell is calculated in every
state. An argument inside such a branch can therefore hold an error as a helper in a state where its guard
kept the formula away from it: the amount of the first unpaid year looks a row up that is 0 when no year is
unpaid. The cell that reads the helper still shows what it showed, because it reads the helper only where
it read the argument. ``guarded`` names these arguments: inside a branch, and built from more than
comparisons, joins, literals and ``IF``, ``AND``, ``OR``, ``NOT``, ``IFERROR``, ``EXACT``, ``LEN``,
``LEFT`` and the ``IS`` functions. ``split`` chooses twice, with and without them, and keeps the choice
without them only when it exists and needs no more helpers. It seldom does. Of the workbook's 17 long
formulas, nine cannot be brought within the limit without a guarded cut and two more only with more helpers
(26 for 18, and 50 for 3), and 70 of the 161 helpers are guarded cuts. So the rule keeps an error out of a
helper where that costs nothing, as for the amount above, and does not keep helpers free of errors: the
input and readiness checks have helpers that hold an error while an entry is invalid.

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
HELPER_CELLS = {'Inputs': 'L161', 'Asset_Allocation': 'BM1', 'Fund_List': 'CH1', 'Summary': 'O1', 'Risk Results': 'P1',
                'Engine_State': 'BF1', 'Risk_Data': 'BP1', 'Path_Ledger': 'P1'}
_SHEET = r"(?:'(?:[^']|'')+'!|[A-Za-z_][A-Za-z0-9_.]*!)?"
_CELL = re.compile(_SHEET + r'\$?[A-Z]{1,3}\$?[0-9]+')
# One cell or a range of cells, to tell a single row or column from a block.
_BLOCK = re.compile(_SHEET + r'\$?(?P<column>[A-Z]{1,3})\$?(?P<row>[0-9]+)'
                    r'(?::\$?(?P<last_column>[A-Z]{1,3})\$?(?P<last_row>[0-9]+))?')


class SplitError(ValueError):
    """A formula that cannot be read, or cannot be brought within the limit by the rules."""


@dataclass(eq=False)
class _Call:
    """One function call: its name, the part that holds it, whether a range operator joins it, its arguments."""

    name: str
    holder: _Part
    ranged: bool
    arguments: list[_Part] = field(default_factory=list)


@dataclass(eq=False)
class _Part:
    """One argument of a call, or the whole formula: where its text starts and ends.

    ``own`` lists its tokens outside any call inside it, ``calls`` those calls, ``brackets`` how many brackets
    are open in it while it is read, ``left`` how long it is once the arguments cut inside it are references,
    and ``cut`` whether it moves to a helper.
    """

    start: int
    call: _Call | None
    index: int
    end: int = -1
    own: list[Token] = field(default_factory=list)
    calls: list[_Call] = field(default_factory=list)
    brackets: int = 0
    left: int = 0
    cut: bool = False


def _tokens(text: str) -> list[Token]:
    """The tokens of a formula text; one that cannot be read, or does not read back as it is, is refused."""
    try:
        tokens = Tokenizer('=' + text).items
    except (TokenizerError, IndexError) as error:
        # The tokenizer closes a bracket that was never opened with an IndexError of its own.
        raise SplitError(f'Cannot read the formula {text[:60]!r}.') from error
    if ''.join(token.value for token in tokens) != text:
        raise SplitError(f'Cannot read the formula {text[:60]!r}.')
    return tokens


def _read(text: str) -> tuple[list[Token], _Part]:
    """Read a formula into its tokens and the tree of its calls and their arguments."""
    tokens = _tokens(text)
    root = _Part(0, None, 0)
    part, offset = root, 0
    for token in tokens:
        if token.type == Token.FUNC and token.subtype == Token.OPEN:
            name = token.value[:-1].upper()
            call = _Call(name.rsplit(':', 1)[-1].removeprefix('_XLFN.').removeprefix('_XLWS.'), part, ':' in name)
            part.calls.append(call)
            part = _Part(offset + len(token.value), call, 0)
            call.arguments.append(part)
        elif token.type == Token.FUNC and token.subtype == Token.CLOSE:
            if part.call is None or part.brackets:
                raise SplitError(f'Cannot read the formula {text[:60]!r}.')
            part.end = offset
            part = part.call.holder
        elif token.type == Token.SEP and token.subtype == Token.ARG and not part.brackets and part.call is not None:
            part.end = offset
            part = _Part(offset + len(token.value), part.call, part.index + 1)
            part.call.arguments.append(part)
        else:
            if token.type in (Token.PAREN, Token.ARRAY):
                part.brackets += 1 if token.subtype == Token.OPEN else -1
            part.own.append(token)
        offset += len(token.value)
    if part is not root or root.brackets:
        raise SplitError(f'Cannot read the formula {text[:60]!r}.')
    root.end = len(text)
    return tokens, root


def _operators(part: _Part) -> set[str]:
    """The operators a part applies outside the calls inside it."""
    return {token.value for token in part.own if token.type in (Token.OP_IN, Token.OP_PRE, Token.OP_POST)}


def _root_operators(part: _Part) -> set[str]:
    """The operators a part applies last: those outside every bracket, once brackets around all of it are off."""
    tokens = [token for token in part.own if token.type != Token.WSPACE]
    while True:
        depth, found, enclosed = 0, set(), len(tokens) >= 2 and tokens[0].type == Token.PAREN
        for number, token in enumerate(tokens):
            if token.type in (Token.PAREN, Token.ARRAY):
                depth += 1 if token.subtype == Token.OPEN else -1
                enclosed = enclosed and (depth > 0 or number == len(tokens) - 1)
            elif depth == 0 and token.type in (Token.OP_IN, Token.OP_PRE, Token.OP_POST):
                found.add(token.value)
        if not enclosed:
            return found
        tokens = tokens[1:-1]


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
    # A comparison binds last of all operators, so one outside every bracket is the root.
    return bool(_root_operators(part) & set(COMPARISONS)) and _operators(part) <= set(VALUE_OPERATORS)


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
    # A comparison at the root gives a logical, and a join at the root with no comparison there a text:
    # arithmetic binds before both. Arithmetic alone at the root is a number that is worked out.
    return bool(_root_operators(part) & {*COMPARISONS, '&'}) and _operators(part) <= set(VALUE_OPERATORS)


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


def _gives_range(call: _Call) -> bool:
    """Whether a call is an ``INDEX`` that gives more than one cell by its text: a whole row, column or block.

    A row or column number that is 0 or left out takes all rows or columns of the block. The block has one
    row or one column only when it is written as such a range; a name or anything else may have more.
    """
    if call.name != 'INDEX':
        return False
    block = _alone(call.arguments[0])
    rows = columns = 0
    if isinstance(block, Token) and (found := _BLOCK.fullmatch(block.value)):
        rows = abs(int(found['last_row'] or found['row']) - int(found['row'])) + 1
        columns = 1 if (found['last_column'] or found['column']) == found['column'] else 2
    positions = call.arguments[1:3]

    def all_of(position: int) -> bool:
        """Whether the row (0) or column (1) number is 0 or left out."""
        if position >= len(positions) or positions[position].start == positions[position].end:
            return True
        number = _alone(positions[position])
        return isinstance(number, Token) and number.subtype == Token.NUMBER and float(number.value) == 0

    if len(positions) == 1:
        # One number counts along a single row or column, and takes a whole row of anything else.
        return all_of(0) if 1 in (rows, columns) else True
    return (rows != 1 and all_of(0)) or (columns != 1 and all_of(1))


def _reads_whole_ranges(part: _Part) -> bool:
    """Whether each range or name in a part, and each range an ``INDEX`` gives, is read whole wherever the formula sits."""
    for inner in _within(part):
        ranges = [token for token in inner.own
                  if (token.type == Token.OPERAND and token.subtype == Token.RANGE and not _CELL.fullmatch(token.value))
                  or token.type == Token.WSPACE or (token.type == Token.OP_IN and token.value in (':', ',', ' '))]
        if not ranges and not any(call.ranged or _gives_range(call) for call in inner.calls):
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
    if max(map(len, texts)) > limit or inline(texts[0], helpers, is_formula=is_formula) != text:
        raise SplitError(f'The split of {text[:60]!r} does not hold.')
    return texts[0], helpers


def _put_back(text: str, helper_at: Callable[[str], str | None], is_formula: Callable[[str], bool]) -> str:
    """A formula with each helper's text where the formula reads the helper, or a refusal.

    ``helper_at`` gives a helper's text by the reference that reads it, or nothing for any other operand.
    A helper is put back only where a split could have cut it: its reference is all of an argument, no
    helper is read twice, and the rules let the argument it holds move.
    """
    places: list[tuple[int, int, str]] = []

    def written(text: str, active: frozenset[str], offset: int) -> str:
        """One text with its helpers put back, noting where each one's text lies in the whole formula."""
        tokens, root = _read(text)
        arguments = {id(part.own[0]) for part in _within(root)[1:] if len(part.own) == 1 and not part.calls}
        pieces: list[str] = []
        for token in tokens:
            helper = helper_at(token.value) if token.type == Token.OPERAND else None
            if helper is None:
                pieces.append(token.value)
            elif token.value in active:
                raise SplitError(f'The helper {token.value} reads itself.')
            elif id(token) not in arguments:
                raise SplitError(f'The helper {token.value} is not a whole argument where it is read.')
            elif any(name == token.value for _, _, name in places):
                raise SplitError(f'The helper {token.value} is read more than once.')
            else:
                at = offset + sum(map(len, pieces))
                places.append((at, at, token.value))
                number = len(places) - 1
                pieces.append(written(helper, active | {token.value}, at))
                places[number] = (at, at + len(pieces[-1]), token.value)
        return ''.join(pieces)

    whole = written(text, frozenset(), 0)
    if places:
        _, root = _read(whole)
        parts = {(part.start, part.end): part for part in _within(root)[1:]}
        for first, last, name in places:
            part = parts.get((first, last))
            if part is None:
                raise SplitError(f'The helper {name} does not hold one whole argument.')
            if rule := refusal(part, is_formula):
                raise SplitError(f'The helper {name} holds an argument that may not move: {rule}.')
    return whole


def inline(text: str, helpers: Mapping[str, str], *,
           is_formula: Callable[[str], bool] = lambda reference: False) -> str:
    """Put each helper's text back where a formula reads the helper, through helpers that read helpers.

    ``helpers`` holds each helper's text by the reference that reads it. A helper that is not all of an
    argument, that is read twice or reads itself, or that holds an argument the rules do not let move is
    refused: the text put back would not say what the cells work out.
    """
    return _put_back(text, lambda reference: helpers.get(reference), is_formula)


def whole(text: str, sheet: str, formula_at: Callable[[str], str | None], *,
          is_formula: Callable[[str], bool] = lambda reference: False) -> str:
    """A formula of a sheet with the helper cells it reads put back, as its generator wrote it.

    ``formula_at`` gives the formula text of a cell of the sheet by its address, or nothing when the cell
    holds no formula. Only the sheet's helper column from its first helper cell down is asked for, and only
    for a reference written as the build writes it (``$L$161``). A helper that holds no formula is left as
    the reference it is, so the text that comes back differs from the generator's and a reader that compares
    the two refuses it. A helper that stands where no split puts one is refused here (``inline``).
    """
    first = HELPER_CELLS.get(sheet)
    if first is None:
        return text
    column, start = first.rstrip('0123456789'), int(first[len(first.rstrip('0123456789')):])
    if f'${column}$' not in text:
        return text
    helper = re.compile(rf'\${column}\$([1-9][0-9]*)')

    def helper_at(reference: str) -> str | None:
        """The formula of a helper cell by the reference that reads it."""
        found = helper.fullmatch(reference)
        return formula_at(f'{column}{found[1]}') if found and int(found[1]) >= start else None

    return _put_back(text, helper_at, is_formula)

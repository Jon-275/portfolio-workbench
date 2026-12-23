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

Which arguments move: from the innermost argument outward, a part that is still too long gives up the
longest argument inside it that may move and fits a helper, until the part fits. Two lengths are given.
Every text must fit the limit, or the split is refused. Each text also fits the target (the length from
which the workbook budget counts a formula as long) where an argument that may move allows it, so that a
split leaves fewer long formulas than it found. Helpers are numbered in reading order: the formula reads
the first, and a helper reads only later ones.
"""

from __future__ import annotations

from collections.abc import Callable, Mapping
from dataclasses import dataclass, field
import re

from openpyxl.formula.tokenizer import Token, Tokenizer

CONDITIONS = ('AND', 'OR', 'NOT')
BRANCHES = ('IF', 'IFERROR', 'CHOOSE')
LOGICAL = ('AND', 'OR', 'NOT', 'EXACT', 'TRUE', 'FALSE', 'ISBLANK', 'ISERR', 'ISERROR', 'ISEVEN', 'ISFORMULA',
           'ISLOGICAL', 'ISNA', 'ISNONTEXT', 'ISNUMBER', 'ISODD', 'ISREF', 'ISTEXT')
READS_REFERENCES = ('SUMPRODUCT', 'INDEX', 'ISFORMULA', 'MIN', 'MAX')
READS_RANGES = ('COUNT', 'COUNTA', 'SUM', 'MIN', 'MAX', 'INDEX', 'MATCH')
VOLATILE = ('NOW', 'TODAY', 'RAND', 'RANDBETWEEN', 'RANDARRAY', 'OFFSET', 'INDIRECT', 'CELL', 'INFO')
COMPARISONS = ('=', '<>', '<', '>', '<=', '>=')
VALUE_OPERATORS = (*COMPARISONS, '&', '+', '-', '*', '/', '^', '%')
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


def _read(text: str) -> tuple[list[Token], _Part]:
    """Read a formula into its tokens and the tree of its calls and their arguments."""
    tokens = Tokenizer('=' + text).items
    if ''.join(token.value for token in tokens) != text:
        raise SplitError(f'Cannot read the formula {text[:60]!r}.')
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


def refusals(text: str, is_formula: Callable[[str], bool] = lambda reference: False) -> list[tuple[str, str]]:
    """Each argument of a formula in reading order with the rule that stops it moving, empty when it may move."""
    _, root = _read(text)
    return [(text[part.start:part.end], refusal(part, is_formula)) for part in _within(root)[1:] if part.end > part.start]


def _choose(part: _Part, limit: int, target: int, width: int, is_formula: Callable[[str], bool], text: str) -> list[_Part]:
    """Cut inside a part until it fits the target, or the limit where it cannot, and return what may still move."""
    pool: list[_Part] = []
    part.left = part.end - part.start
    for call in part.calls:
        for argument in call.arguments:
            pool.extend(_choose(argument, limit, target, width, is_formula, text))
            part.left -= argument.end - argument.start - argument.left
    while part.left > target:
        fits = [item for item in pool if width < item.left <= target]
        if not fits and part.left <= limit:
            break
        fits = fits or [item for item in pool if width < item.left <= limit]
        if not fits:
            raise SplitError(f'No argument that may move brings {text[part.start:part.start + 60]!r} within {limit} characters.')
        pick = max(fits, key=lambda item: (item.left, -item.start))
        pick.cut = True
        saved = pick.left - width
        around = pick
        while around is not part:
            around = around.call.holder
            around.left -= saved
        pool = [item for item in pool if not (pick.start <= item.start and item.end <= pick.end)]
    if part.end > part.start and not refusal(part, is_formula):
        pool.append(part)
    return pool


def split(text: str, limit: int, column: str, row: int, *, target: int | None = None,
          is_formula: Callable[[str], bool] = lambda reference: False) -> tuple[str, dict[str, str]]:
    """Bring a formula within the limit, and return its new text and each helper's text by its reference.

    The helpers take the cells of ``column`` from ``row`` down, in reading order, and are named absolutely
    (``$L$1``). Every text that comes back is within ``limit``; each is also within ``target`` where the
    rules allow it, and ``target`` is the limit when it is not given. ``is_formula`` says whether a reference
    names one cell that holds a formula. A formula within the limit comes back as it is, with no helper.
    """
    if len(text) <= limit:
        return text, {}
    _, root = _read(text)
    width = len(f'${column}${row + len(_within(root))}')
    _choose(root, limit, limit if target is None else target, width, is_formula, text)
    cuts = sorted((part for part in _within(root) if part.cut), key=lambda part: part.start)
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
        tokens = Tokenizer('=' + text).items
        if ''.join(token.value for token in tokens) != text:
            raise SplitError(f'Cannot read the formula {text[:60]!r}.')
        written = []
        for token in tokens:
            if token.type == Token.OPERAND and token.value in helpers:
                if token.value in active:
                    raise SplitError(f'The helper {token.value} reads itself.')
                written.append(whole(helpers[token.value], active | {token.value}))
            else:
                written.append(token.value)
        return ''.join(written)

    return whole(text, frozenset())

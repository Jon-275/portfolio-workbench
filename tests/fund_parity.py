"""Send raw fund and mix cells through ``EngineFunds`` in LibreOffice and compare with ``risk_engine.funds``."""

from __future__ import annotations

import random
from collections.abc import Mapping, Sequence
from pathlib import Path

from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import range_boundaries

import engine_parity as parity
import fund_layout as layout
from engine_fixture import encode_cell
from fund_cases import ASSETS, BASE, LIST, OWN_ROW, Case, Edits, listed_row, own, raw
from risk_engine import funds

ENTRY = 'Standard.ParityFunds.ParityFunds_Run'
# The five ranges EngineFunds_Resolve takes, in order, as EngineSheetRead reads them.
RANGES = (
    (ASSETS, f'A{layout.PLAN_ROWS[0]}:A{layout.PLAN_ROWS[-1]}'),
    (ASSETS, f'B{layout.MIX_ROWS[0]}:E{layout.MIX_ROWS[-1] + layout.PLAN_FUNDS - 1}'),
    (ASSETS, f'A{layout.STARTER_ROW}:F{layout.STARTER_ROW + len(layout.STARTERS) - 1}'),
    (LIST, f'A{layout.FUND_ROW}:Q{layout.LAST_FUND_ROW}'),
    (LIST, layout.CORRELATION_AREA),
)


def _places() -> dict[tuple[str, str], tuple[int, int, int]]:
    """Each cell's range, row and column in the arrays."""
    found = {}
    for number, (sheet, area) in enumerate(RANGES, 1):
        left, top, right, bottom = range_boundaries(area)
        for row in range(top, bottom + 1):
            for column in range(left, right + 1):
                found[sheet, f'{get_column_letter(column)}{row}'] = (number, row - top + 1, column - left + 1)
    return found


PLACES = _places()


def fixture(cases: Sequence[Case], broken: int) -> str:
    """The cells file: the base ranges, then each case as its edits. In the last ``broken`` cases an error stands for each ``True``."""
    lines = []
    ordered: dict[int, list[tuple[str, str]]] = {}
    for cell, (number, _, _) in PLACES.items():
        ordered.setdefault(number, []).append(cell)
    for number, (_, area) in enumerate(RANGES, 1):
        left, top, right, bottom = range_boundaries(area)
        lines.append(f'range {bottom - top + 1} {right - left + 1}')
        lines.extend(encode_cell(BASE.get(cell)) for cell in ordered[number])
    for index, case in enumerate(cases, 1):
        lines += [f'case {index} {len(case.edits)}', encode_cell(float(case.working or 0)), encode_cell(float(case.retirement or 0))]
        for cell, value in case.edits.items():
            lines += [' '.join(map(str, PLACES[cell])), 'e' if value is True and index > len(cases) - broken else encode_cell(value)]
    return ''.join(f'{line}\n' for line in lines)


def expected(cases: Sequence[Case]) -> list[str]:
    """The answers of the Python resolver, as the macro writes them."""
    lines = []
    for index, case in enumerate(cases, 1):
        try:
            found = funds.resolve(raw(case.edits), case.working, case.retirement)
        except funds.FundError as error:
            lines.append(f'case {index} refused {encode_cell(str(error))[2:]}')
            continue
        lines.append(f'case {index} assets {len(found.names)}')
        lines.extend(encode_cell(name) for name in found.names)
        for row in (found.means, found.volatilities, found.ordinary, found.qualified, [float(flag) for flag in found.early_loss],
                    [float(flag) for flag in found.state_exempt],
                    *found.correlation, *found.working, *found.retirement):
            lines.extend(encode_cell(value) for value in row)
    return lines


def grouped(lines: Sequence[str]) -> dict[int, list[str]]:
    """The answer of each case, by its number."""
    found: dict[int, list[str]] = {}
    for line in lines:
        if line.startswith('case '):
            number = int(line.split(' ')[1])
            if number in found:
                raise AssertionError(f'Case {number} is answered twice.')
            found[number] = []
        found[number].append(line)
    return found


def run(profile: Path, folder: Path, cases: Sequence[Case], sources: Mapping[str, str], broken: int = 0) -> dict[int, tuple[list[str], list[str]]]:
    """Answer the cases in LibreOffice; return each case whose answer is not Python's, bit for bit, with both answers.

    The Python reader gives an error as ``True``, so the last ``broken`` cases compare that with an error in the macro.
    """
    folder.mkdir(parents=True, exist_ok=True)
    parity.install_profile(profile, sources)
    (folder / 'cells.txt').write_text(fixture(cases, broken), encoding='ascii')
    outcome = parity.run_macro(profile, ENTRY, {parity.FOLDER_VARIABLE: str(folder)}, done=folder / 'done.txt', limit=120,
                               started=folder / 'started.txt')
    if outcome.status != 'done':
        raise AssertionError(f'{outcome.status}: {outcome.reason}')
    wanted, found = grouped(expected(cases)), grouped((folder / 'actual.txt').read_text(encoding='ascii').splitlines())
    if wanted.keys() != found.keys():
        raise AssertionError('The macro answered other cases than it was sent.')
    return {number: (wanted[number], found[number]) for number in wanted if wanted[number] != found[number]}


def errors() -> list[Case]:
    """An error in each cell of the five ranges that a plan with an own fund reads, one at a time."""
    plan = {(ASSETS, 'A11'): 'OWNX', **own()}
    cells = [(ASSETS, 'A7'), (ASSETS, 'A15'), (ASSETS, 'C25'), (ASSETS, 'B31'), (ASSETS, f'A{layout.STARTER_ROW}'), (ASSETS, f'D{layout.STARTER_ROW}'),
             *((LIST, f'{column}{layout.FUND_ROW}') for column in 'ACDEFGHIJKLMPQ'), *((LIST, f'{column}{OWN_ROW}') for column in 'ACDEFGHMNOP'),
             *((LIST, f'{get_column_letter(layout.CORRELATION_COLUMN + column)}{layout.CORRELATION_HEAD_ROW + row}') for column, row in ((1, 0), (0, 1), (2, 1)))]
    return [Case(f'error in {sheet} {cell}', {**plan, (sheet, cell): True}, '', working, 2) for sheet, cell in cells for working in (1, 6)]


def sampled(count: int, seed: int) -> list[Case]:
    """Random plans: funds in any order with gaps, an own fund now and then, new shares and sometimes a broken cell."""
    draw = random.Random(seed)
    listed = [str(BASE[LIST, f'A{row}']) for row in layout.LISTED_ROWS]
    cases = []
    for number in range(count):
        edits: dict[tuple[str, str], funds.Cell] = {}
        rows = [draw.random() < .7 for _ in layout.PLAN_ROWS]
        rows[draw.randrange(len(rows))] = True
        chosen = draw.sample(listed, len(rows))
        for row, used, ticker in zip(layout.PLAN_ROWS, rows, chosen):
            edits[ASSETS, f'A{row}'] = ticker if used else None
        if draw.random() < .5:
            place = draw.choice([index for index, used in enumerate(rows) if used])
            edits[ASSETS, f'A{layout.PLAN_ROW + place}'] = 'OWNX'
            edits.update(own(OWN_ROW + draw.randrange(layout.OWN), D=draw.uniform(-.1, .2), E=draw.choice([0.0, .001, .9]),
                             F=draw.uniform(0, .4), G=draw.uniform(0, .05), H=draw.choice([0.0, draw.uniform(0, .05)]), M=draw.choice('YN'), P=draw.choice('YNN'),
                             N=draw.choice(listed), O=draw.uniform(0, .99)))
        for start in layout.MIX_ROWS:
            for column in layout.ACCOUNT_COLUMNS:
                parts = [draw.random() if used and draw.random() < .7 else 0.0 for used in rows]
                if not sum(parts):
                    parts[rows.index(True)] = 1.0
                for offset, part in enumerate(parts):
                    edits[ASSETS, f'{column}{start + offset}'] = part / sum(parts) if part else draw.choice([0.0, None, ''])
        for _ in range(draw.randrange(4)):
            ticker = draw.choice(chosen)
            edits[LIST, f'{draw.choice(layout.YOUR_COLUMNS)}{listed_row(ticker)}'] = draw.choice([0.0, .01, .05, draw.random() / 10])
        for _ in range(draw.randrange(3)):
            edits[LIST, f'Q{listed_row(draw.choice(chosen))}'] = draw.choice(['Y', 'N', 'N', None])
        if draw.random() < .35:
            broken: Edits = {draw.choice(list(edits)): draw.choice([None, '', 'x', True, -.1, 2.0, 'VTI'])}
            edits.update(broken)
        working, retirement = (draw.randint(1, 3) if draw.random() < .9 else draw.randint(0, 9) for _ in range(2))
        cases.append(Case(f'random {number}', edits, '', working, retirement))
    return cases

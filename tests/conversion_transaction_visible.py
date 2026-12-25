"""Live K8 visible results before saving. Run one fresh Calc session per named household.

PYTHONPATH=tools:tests python tests/conversion_transaction_visible.py --case active-positive --out /tmp/comparisons
"""

from __future__ import annotations

import argparse
from dataclasses import dataclass
from hashlib import sha256
import json
from pathlib import Path

import base_population as population
import calc_binary
import conversion_transaction as cv
import engine_candidate_workbook as candidate
import engine_context
import engine_fixture as fixture
import engine_parity as parity
import input_order
import market_transaction as market
from risk_engine import conversion
from risk_engine.plan_inputs import load_plan_inputs
from xlsx_values import write_values

POSITIVE = 'active-positive'
PLACES = ('B5', 'B21', 'B36')
AREAS = ('?Engine_State!B2', '?Engine_State!B13:G13', 'Engine_State!B14:G14', '?Engine_State!B101:B102',
         '?Engine_State!B103:D103', '?Engine_State!B104:H104', 'Engine_State!B105:H105',
         *(f'{cv.TARGET}!{cell}' for cell in PLACES),
         *(f'?{cv.TARGET}!{area}' for area in ('A2', 'B6', 'B8:B11', 'B16:B17', 'F5', 'B24:D29', 'C31',
                                               'B34:B35', 'B37:B40')))


@dataclass(frozen=True)
class Answer:
    name: str
    request: cv.Request
    visible: cv.Block
    detail: cv.Block
    zeros: tuple


def cases(version: str = input_order.NATIVE_VERSION) -> dict:
    """Keep all thirteen entered plans. Separately construct an exact, nonzero active conversion."""
    return {**population.cases(version),
            POSITIVE: {input_order.SHEET: input_order.fixture_entries({'D14': 0, 'D47': 10000}, version)}}


def reference(name: str, request: cv.Request | None = None) -> Answer:
    """Use the recorded inputs independently of the candidate and of any cached formula results."""
    inputs = load_plan_inputs(population.baseline.WORKBOOK, overrides=cases(input_order.V1_VERSION)[name])
    model = cv.AnnualModel.from_facts(inputs, cv.plan_facts(inputs))
    view, _ = population.price(inputs)
    age = int(max(inputs.values[8] + 1, inputs.values[10]) if not request or not request[0] else request[0])
    row = 5 + age - int(inputs.values[8])
    opening = conversion.opening_of(model, age=age)
    active = opening.cash.requested_conversion
    if request is None:
        if active.hex() != (10000. if name == POSITIVE else 0.).hex():
            raise ValueError('The active request population changed.')
        request = (0., active, 250000.)
    # These K6 product inputs must round-trip through TEXT at 15 significant digits before pricing.
    if any(engine_context.segment(value) is None for value in request):
        raise ValueError('Comparison setting loses precision in the live context.')
    detail = cv.price(model, request)
    first = view.cells
    visible = {'B6': float(row - 4), 'B8': first['Projection', row, 'B'], 'B9': first['Projection', row, 'C'],
               'B10': first['Projection', row - 1, 'BE'], 'B11': first['Projection', row, 'T'],
               'B16': first['Projection', row, 'AA'], 'B17': first['Projection', row, 'AV'],
               'F5': first['Healthcare', row, 'T'], **cv.summary(detail)}
    if (detail['A58'], detail['B58'], detail['C58']) != (row, visible['B8'], visible['B9']):
        raise ValueError('Selector and annual projection disagree.')
    for i, value in enumerate(conversion.active_summary(opening), 24):
        if value.hex() != float(visible[f'B{i}']).hex():
            raise ValueError(f'{name}: wrong active summary at B{i}.')
    if name == POSITIVE:
        posted = opening.active
        if (not opening.cash.conversion_allowed or len(posted.walk) != 1 or detail['C57'] != 'Funded'
                or posted.conversion != 10000. or request[1] != active):
            raise ValueError('Expected a fully funded, comparable one-pass active conversion.')
        for letter, value in zip('ABHIJKQR', (active, posted.conversion, posted.taxable_draw, posted.traditional_draw,
                                                posted.roth_draw, posted.premium_credit, posted.total_tax,
                                                max(0., -posted.margin)), strict=True):
            if float(detail[f'{letter}57']).hex() != float(value).hex():
                raise ValueError(f'{name}: active comparison mismatch at {letter}57.')
    return Answer(name, request, visible, detail, tuple(view.negative_zeros))


def expected_cells(answer: Answer, chunks: list[str]) -> cv.Cells:
    if len(chunks) != 6 or not all(isinstance(value, str) and value for value in chunks):
        raise ValueError('Six live base chunks required.')
    expected = {(cv.STATE, col + row): value for col, value in zip('BCDEFG', chunks, strict=True)
                for row in ('13', '14', '104', '105')}
    expected[cv.STATE, 'B2'] = expected[cv.STATE, 'B101'] = 'current'
    parts = cv.segments(answer.request)
    for col, part, cell, value in zip('BCD', parts, PLACES, answer.request, strict=True):
        expected[cv.STATE, col + '103'] = part
        expected[cv.TARGET, cell] = value
    expected[cv.STATE, 'H104'] = expected[cv.STATE, 'H105'] = ''.join(parts)
    expected[cv.TARGET, 'A2'] = 'Choose an age and a conversion amount. Compare the result with your active plan.'
    expected.update({(cv.TARGET, cell): value for cell, value in answer.visible.items()})
    return expected


def check(answer: Answer, actual: cv.Cells, detail: list[str]) -> None:
    chunks = [actual[cv.STATE, col + '13'] for col in 'BCDEFG']
    market.identical(answer.name, expected_cells(answer, chunks), actual)
    cv.check_detail(answer.name, answer.detail, detail)


def questions(name: str) -> dict[str, Answer]:
    result = {'active': reference(name)}
    if name == population.baseline.EXAMPLE:
        result.update(text=reference(name, (0., '100', 250000.)),
                      above=reference(name, (0., 1000000000001., 250000.)),
                      last=reference(name, (95., 12345.67, '100')))
    return result


def commands(answers: dict[str, Answer]) -> list[str]:
    rows = []
    prior = cv.DEFAULT
    for tag, answer in answers.items():
        for place, value, old in zip(PLACES, answer.request, prior, strict=True):
            if fixture.encode_cell(value) != fixture.encode_cell(old):
                kind = 'text' if isinstance(value, str) else 'set'
                rows.append(cv.calc.command((kind, cv.TARGET, place, value)))
        rows.extend([cv.PUBLIC, ' '.join(('capture', tag, *AREAS)),
                     f'reports Conversion_Detail 5 59 1 22 {tag}-detail.txt'])
        prior = answer.request
    return rows


def run(book: Path, root: Path, name: str) -> dict:
    """No precomputed snapshots, macro replacements or manually supplied output values."""
    source = sha256(book.read_bytes()).hexdigest()
    root = fixture.fixture_folder(root)
    work = root / name
    work.mkdir()
    plan, profile, captured = work / 'plan.xlsm', work / 'profile', work / 'captured'
    answers = questions(name)
    write_values(book, plan, cases()[name])
    population.verify_engine_candidate(plan)
    created = parity.create_profile(profile)
    if created.status != 'done':
        raise RuntimeError(created)
    calc_binary.install(profile, market=True)
    result = cv.calc.run_commands(profile, plan, captured, commands(answers), limit=420 * len(answers))
    if result.outcome.status != 'done' or result.outcome.detail:
        raise RuntimeError(result.outcome)
    if sha256(book.read_bytes()).hexdigest() != source or plan.read_bytes() != (captured / plan.name).read_bytes():
        raise ValueError('The built candidate or the disposable input file changed.')
    protection = 'protected ' + ''.join('1' if flags else '0' for flags in
                                          population.saved.read_protection(plan).values())
    if ((captured / 'error.txt').exists() or (captured / 'started.txt').read_text('ascii').strip() != 'started'
            or (captured / 'done.txt').read_text('ascii').strip() != 'done'):
        raise ValueError('Missing live comparison receipt.')
    for (tag, answer), line in zip(answers.items(), result.results, strict=True):
        if not line.startswith(f'{cv.PUBLIC} -> done|') or any(token in line for token in (
                'Could not refresh', 'could not be marked', 'settings could not be restored',
                'sheets could not be restored')):
            raise ValueError(f'{name} {tag}: {line}')
        population.check_zero_notice(line, answer.zeros if tag == 'active' else [])
        flags, cells = market.parse((captured / f'{tag}.txt').read_text('ascii').splitlines(), AREAS)
        if flags != protection:
            raise ValueError('Protection changed during comparison.')
        check(answer, cells, (captured / f'{tag}-detail.txt').read_text('ascii').splitlines())
    report = dict(name=name, source=source, selectors={tag: a.request for tag, a in answers.items()},
                  detail_slots=len(answers) * len(cv.PLACES), elapsed=result.outcome.seconds)
    (work / 'verified.json').write_text(json.dumps(report, indent=2) + '\n', encoding='ascii')
    return report


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--case', choices=list(cases()), action='append')
    parser.add_argument('--out', type=Path, required=True)
    args = parser.parse_args()
    book = candidate.candidate()
    for name in args.case or cases():
        print(json.dumps(run(book, args.out, name)), flush=True)

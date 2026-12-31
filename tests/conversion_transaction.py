"""Drive the two-phase product action on a disposable copy and verify every publication."""
from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from hashlib import sha256
from pathlib import Path
from typing import Sequence
from unittest.mock import patch

from openpyxl.utils.datetime import to_excel

import calc_binary
from conversion_reference import Block, DEFAULT, DETAIL, PLACES, Request, price
import engine_fixture as fixture
import engine_parity as parity
import engine_state_calc as calc
import ledger_fields
from risk_engine.annual import AnnualModel
from risk_engine.facts import plan_facts
from risk_engine.plan_inputs import PlanInputs

Cells = dict[tuple[str, str], str | float]
STATE = 'Engine_State'
TARGET = 'Income_Targeting'
PUBLIC = 'call CalculatePlan'
DONE = 'base=skipped;compare=done'
FAILED = 'base=skipped;compare=failed'
CANCELLED = 'base=skipped;compare=cancelled'
HIGH = (0., 12345.67, 250000.)
SMALL = (0., 12345.67, .49)
MIXED = (0., 1235., .49)
EXPLICIT = (125., 1235., .49)
TEXT = (125., '100', .49)
ABOVE = (125., 1000000000001., .49)
BAD_LIMIT = (125., 1235., '100')
ZERO = (125., 1999., .49)
ZERO_PLACE = ledger_fields.ref('conversion_detail.requested', 5).replace("'", '').replace('$', '')
WRITE = 'the write stopped after 1 sheets.'
CONTEXT = 'the context was written.'
RESTORED = 'the prior results were restored'


@dataclass(frozen=True)
class Step:
    """Distinguish live assumptions, stored key and physical ledger after each action."""
    tag: str
    action: str
    live: Request | None
    stored: Request | None
    physical: Request | None
    outcome: str = ''
    phases: str = ''
    required: tuple[str, ...] = ()
    rows: int | None = None
    before: tuple[str, ...] = ()
    invalid: str = 'B21'


STEPS = (
    Step('refused', PUBLIC, None, None, None, 'failed', 'base=done;compare=refused',
         ('Check Income_Targeting!B21',), before=(calc.command(('formula', TARGET, 'B21', '=NA()')),)),
    Step('initial', PUBLIC, DEFAULT, DEFAULT, DEFAULT, 'done', DONE,
         before=(calc.command(('set', TARGET, 'B21', 0)),)),
    Step('market', 'call CalculateMarket', DEFAULT, DEFAULT, DEFAULT, 'done'),
    Step('edit', calc.command(('set', TARGET, 'B21', HIGH[1])), HIGH, DEFAULT, DEFAULT),
    Step('changed', PUBLIC, HIGH, HIGH, HIGH, 'done', DONE),
    Step('read', 'run 301 0', HIGH, HIGH, HIGH, 'failed', FAILED, ('Injected fault while reading comparison inputs.',)),
    Step('pricing', 'run 302 0', HIGH, HIGH, HIGH, 'failed', FAILED, ('Injected fault during comparison pricing.',)),
    Step('grid', 'run 303 1', HIGH, HIGH, HIGH, 'cancelled', CANCELLED, ('Comparison cancelled.',), 1),
    Step('commit', 'run 303 0', HIGH, HIGH, HIGH, 'cancelled', CANCELLED, ('Comparison cancelled.',), 51),
    Step('limit', calc.command(('set', TARGET, 'B36', .49)), SMALL, HIGH, HIGH),
    Step('write', 'run 305 1', SMALL, HIGH, HIGH, 'failed', FAILED, (RESTORED, WRITE)),
    Step('rollback', 'run 305 2', SMALL, HIGH, HIGH, 'failed', FAILED, (RESTORED, CONTEXT)),
    Step('lost', 'run 306 1', SMALL, None, SMALL, 'failed', FAILED, ('results are marked as not current.', WRITE)),
    Step('retry', PUBLIC, SMALL, SMALL, SMALL, 'done', DONE),
    Step('mixed', PUBLIC, MIXED, SMALL, SMALL, 'failed', FAILED, ('The plan or comparison changed.',),
         before=(calc.command(('set', TARGET, 'B21', 1234)),)),
    Step('abandon', 'run 308 2', MIXED, None, MIXED, 'failed', FAILED, ('nothing was put back.', CONTEXT)),
    Step('recover', PUBLIC, MIXED, MIXED, MIXED, 'done', DONE),
    Step('again', PUBLIC, None, MIXED, MIXED, 'failed', 'base=skipped;compare=refused',
         ('Check Income_Targeting!B21',), before=(calc.command(('formula', TARGET, 'B21', '=NA()')),)),
    Step('undo', calc.command(('set', TARGET, 'B21', 1235)), MIXED, MIXED, MIXED),
    Step('explicit', calc.command(('set', TARGET, 'B5', 125)), EXPLICIT, MIXED, MIXED),
    Step('text', PUBLIC, TEXT, TEXT, TEXT, 'done', DONE,
         before=(calc.command(('text', TARGET, 'B21', '100')),)),
    Step('error-age', PUBLIC, None, TEXT, TEXT, 'failed', 'base=skipped;compare=refused',
         ('Check Income_Targeting!B5',), before=(calc.command(('formula', TARGET, 'B5', '=NA()')),), invalid='B5'),
    Step('error-limit', PUBLIC, None, TEXT, TEXT, 'failed', 'base=skipped;compare=refused',
         ('Check Income_Targeting!B36',), before=(calc.command(('set', TARGET, 'B5', 125)),
                                                 calc.command(('formula', TARGET, 'B36', '=NA()'))), invalid='B36'),
    Step('above', PUBLIC, ABOVE, ABOVE, ABOVE, 'done', DONE,
         before=(calc.command(('set', TARGET, 'B36', .49)), calc.command(('set', TARGET, 'B21', ABOVE[1])))),
    Step('bad-limit', PUBLIC, BAD_LIMIT, BAD_LIMIT, BAD_LIMIT, 'done', DONE,
         before=(calc.command(('set', TARGET, 'B21', 1235)), calc.command(('text', TARGET, 'B36', '100')))),
    Step('zero', PUBLIC, ZERO, ZERO, ZERO, 'done', DONE,
         (f'1 negative zeros written as zero at {ZERO_PLACE}.',),
         before=(calc.command(('set', TARGET, 'B36', .49)), calc.command(('set', TARGET, 'B21', ZERO[1])))),
)


def summary(block: Block) -> Block:
    """Expected current Income_Targeting formulas, including each withheld result."""
    sources = {f'{col}{r}': letter + '59' for col, letters in zip('BCD', ('ABCDEF', 'GHIJKL', 'MNOPQR'), strict=True)
               for r, letter in enumerate(letters, 24)}
    sources.update({'B34': 'D58', 'B35': 'E58', 'B37': 'F58'})
    result = {place: block[source] for place, source in sources.items() if source in block}
    if block['H58'] != 1:
        if block['H58'] == 4:
            result['C31'] = block['C57']
        else:
            result['C31'] = {2.: 'Enter a nonnegative amount', 3.: 'B21 exceeds $1 trillion'}[block['H58']]
    if 'E58' in block:
        rows = [block[f'C{r}'] for r in range(5, 56) if f'A{r}' in block]
        result['B38'] = float(rows.count('Funded'))
        result['B39'] = float(len(rows) - rows.count('Funded'))
        result['B40'] = block['S5'] if rows[0] == 'Funded' else 'Unavailable'
    return result


def check_detail(tag: str, block: Block, observed: Sequence[str]) -> None:
    """A real blank is distinct from zero, formula, and a literal empty string."""
    for place, token in zip(PLACES, observed, strict=True):
        expected = fixture.encode_cell(block.get(place))
        if token != expected:
            raise ValueError(f'{tag}: {DETAIL}!{place} expected {expected}, got {token!r}.')


def segments(settings: Request) -> list[str]:
    return [f'vt{len(x)}:{x}|' if isinstance(x, str) else f'vn{x:.14E}|' for x in settings]


def comparison(step: Step, base: Cells, block: Block) -> Cells:
    """Live and stored context each include eight locked base chunks plus three typed settings."""
    if step.live is None:
        status, banner = 'invalid', f'Check Income_Targeting!{step.invalid}.'
    elif step.stored is None:
        status, banner = 'none', 'Calculate the plan.'
    elif step.stored != step.live:
        status, banner = 'stale', 'Comparison out of date. Calculate.'
    else:
        status, banner = 'current', ''
    result: Cells = {(STATE, 'B101'): status}
    if banner:
        result.update({(STATE, 'B102'): banner, (TARGET, 'A2'): banner, (DETAIL, 'A2'): banner})
    else:
        result[TARGET, 'A2'] = 'Choose an age and a conversion amount. Compare the result with your active plan.'
        result[DETAIL, 'A2'] = 'Costs and withdrawals for each request in the selected retirement year.'
        result.update({(TARGET, place): x for place, x in summary(block).items()})
    for col in 'BCDEFGHI':
        result[STATE, col + '104'] = base[STATE, col + '13']
        if step.stored is not None:
            result[STATE, col + '105'] = base[STATE, col + '13']
    if step.stored is not None:
        result[STATE, 'J105'] = ''.join(segments(step.stored))
    if step.live is not None:
        parts = segments(step.live)
        result[STATE, 'J104'] = ''.join(parts)
        for col, value, place, entry in zip('BCD', parts, ('B5', 'B21', 'B36'), step.live, strict=True):
            result[STATE, col + '103'] = value
            result[TARGET, place] = entry
    return result


def areas(step: Step, shared: Sequence[str]) -> tuple[str, ...]:
    extra = ('?Engine_State!B103:D103', '?Engine_State!J104', *(f'{TARGET}!{c}' for c in ('B5', 'B21', 'B36')))
    return (*shared, '?Engine_State!B101:B102', '?Engine_State!B104:I104', 'Engine_State!B105:J105',
            '?Conversion Detail!A2', '?Income_Targeting!A2', '?Income_Targeting!B24:D29',
            '?Income_Targeting!C31', '?Income_Targeting!B34:B35', '?Income_Targeting!B37:B40',
            *(extra if step.live is not None else ()))


def commands(shared: Sequence[str]) -> list[str]:
    rows = []
    for step in STEPS:
        rows.extend((*step.before, step.action))
        if step.phases:
            rows.append(f'phases {step.tag}')
        if step.rows is not None:
            rows.append(f'gridrows {step.tag}')
        names = [a.replace('Conversion Detail!', 'Conversion_Detail!') for a in areas(step, shared)]
        rows.extend((' '.join(('capture', step.tag, *names)), f'detail ignored 5 59 1 22 {step.tag}-detail.txt'))
    return rows


def outcomes(lines: Sequence[str]) -> None:
    iterator = iter(lines)
    for step in STEPS:
        if step.outcome:
            line = next(iterator, '')
            if (not line.startswith(f'{step.action} -> {step.outcome}|') or any(x not in line for x in step.required)
                    or any(x in line for x in ('Could not refresh', 'could not be marked',
                                               'Excel settings could not be restored', 'sheets could not be restored'))):
                raise ValueError(f'{step.tag}: unexpected outcome {line!r}.')
            if step.tag == 'zero':
                from base_population import check_zero_notice
                check_zero_notice(line, [(DETAIL, 5, 'A')])
        if step.phases and next(iterator, '') != f'phases {step.tag} {step.phases}':
            raise ValueError(f'{step.tag}: wrong phase receipt.')
        if step.rows is not None and next(iterator, '') != f'gridrows {step.tag} {step.rows}':
            raise ValueError(f'{step.tag}: wrong cancellation boundary.')
    if next(iterator, None) is not None:
        raise ValueError('Unexpected extra receipt.')


def instrument(driver: str) -> str:
    """Use existing capture reads and plant one setting edit only in the loaded throwaway copy."""
    anchor = '    mProvider = mDocument.getScriptProvider()'
    capture = '        Case "capture"'
    if driver.count(anchor) != 1 or driver.count(capture) != 1:
        raise ValueError('Expected the product market capture driver.')
    driver = driver.replace(capture, '''        Case "phases"
            LogLine textLine & " " & CallEngine("EngineRunner", "EngineRunner_LastPhases", none)
        Case "gridrows"
            LogLine textLine & " " & CStr(CallEngine("EngineRunner", "EngineRunner_ComparisonRows", none))
        Case "detail"
            words(1) = "Conversion Detail"
            ReportRead words
        Case "capture"
            Dim settingIndex As Long
            For settingIndex = 2 To UBound(words)
                words(settingIndex) = Replace(words(settingIndex), "Conversion_Detail!", "Conversion Detail!")
            Next settingIndex''')
    return driver.replace(anchor, '''    writer = library.getByName("EngineRunner")
    nativeBody = "note = EngineCompare_Block(kinds, values, ledgers)"
    If UBound(Split(writer, nativeBody)) <> 1 Then Err.Raise 20820, "Calc", "Unexpected comparison pricing."
    calcBody = nativeBody & Chr$(10) & "    If values(2) = 1234# Then ThisWorkbook.Worksheets(""Income_Targeting"").Range(""B21"").Value2 = 1235#"
    library.replaceByName("EngineRunner", Replace(writer, nativeBody, calcBody))
    writer = library.getByName("EngineCompare")
    nativeBody = "EngineConversion_Finish requests, active, cvRows, flags"
    If UBound(Split(writer, nativeBody)) <> 1 Then Err.Raise 20820, "Calc", "Unexpected comparison result."
    calcBody = nativeBody & Chr$(10) & "    If values(2) = 1999# Then cvRows(1, 1) = -cvRows(1, 1)"
    library.replaceByName("EngineCompare", Replace(writer, nativeBody, calcBody))
''' + anchor)


def install(profile: Path) -> None:
    original = parity.install_profile

    def extended(path: Path, sources: dict[str, str]) -> None:
        original(path, {**sources, 'EngineStateDriver': instrument(sources['EngineStateDriver'])})

    with patch.object(parity, 'install_profile', extended):
        calc_binary.install(profile, market=True)


def verify_live(inputs: PlanInputs, folder: Path, earliest: float, latest: float) -> None:
    """Compare every receipt to one immutable base, one market batch, and a priced conversion."""
    import market_transaction as market

    model = AnnualModel.from_facts(inputs, plan_facts(inputs))
    blocks = {s: price(model, s) for s in {step.physical for step in STEPS} if s is not None}
    if 'V55' not in blocks[HIGH] or blocks[HIGH]['C57'] != 'Request not fully funded' or 'A7' in blocks[SMALL]:
        raise ValueError('Expected a full grid, a reduced custom amount, and a two-row replacement.')
    prior: Cells = {}
    for step in STEPS:
        tag = step.tag
        flags, observed = market.parse((folder / f'{tag}.txt').read_text('ascii').splitlines(), areas(step, market.AREAS))
        if tag == 'refused':
            protection = flags
            base = market.base_cells(inputs, observed)
            key = observed[market.LIVE]
            if not isinstance(key, str) or not key.startswith('native-risk-v6|') or len(key) > 32767:
                raise ValueError('Missing market assumption key.')
        if flags != protection:
            raise ValueError(f'{tag}: sheet protection changed.')
        if tag == 'market':
            stamp = observed[market.STAMP]
            if not isinstance(stamp, float) or not earliest <= stamp <= latest:
                raise ValueError(f'{tag}: invalid market stamp.')
            prior = market.reference(inputs, market.ORIGINAL, key, stamp)
        controls = {market.LIVE: key, ('Risk_Settings', 'B30'): float(market.ORIGINAL),
                    ('Risk_Data', 'Z1'): 'current' if prior else 'missing',
                    ('Risk_Data', 'Z5'): 'current' if prior else 'incomplete'}
        block = blocks[step.physical] if step.physical is not None else {}
        check_detail(tag, block, (folder / f'{tag}-detail.txt').read_text('ascii').splitlines())
        market.identical(tag, base | prior | controls | comparison(step, base, block), observed)


def run(candidate: Path, root: Path) -> str:
    """Only the joined product lane supplies the shared K7 live-capture kit."""
    import market_transaction as market

    before = sha256(candidate.read_bytes()).digest()
    profile, plan, folder = root / 'profile', root / 'plan.xlsm', root / 'captured'
    inputs = market.plan_copy(candidate, plan)
    created = parity.create_profile(profile)
    if created.status != 'done':
        raise ValueError(created)
    install(profile)
    start = to_excel(datetime.now()) - 2 / 86400
    result = calc.run_commands(profile, plan, folder, commands(market.AREAS), limit=1800)
    stop = to_excel(datetime.now()) + 2 / 86400
    if before != sha256(candidate.read_bytes()).digest():
        raise ValueError('Source candidate changed.')
    if result.outcome.status != 'done':
        raise ValueError(result)
    outcomes(result.results)
    verify_live(inputs, folder, start, stop)
    return (f'{len(STEPS)} live comparison checks, {len(PLACES) * len(STEPS)} detail slots, '
            f'one base and one market batch in {result.outcome.seconds:.1f}s.')

"""Seeded mutants of the VBA quote: each changes one rule of the port, and the quote parity must catch it.

Each mutant replaces one exact text, found once, in one module; ``run_mutant`` installs the
modules with that change into a LibreOffice profile, runs the quote mode on a fixture and
says how it ended: ``caught`` (by the fields it names), ``stopped`` (the run raised an error,
whose text it keeps), ``survived``, or ``timeout``/``missing``. ``EXPECTED`` holds the
outcome the design expects of every seeded mutant and why; ``EXCLUDED`` names each mutant of
the design (section 5) not seeded here, with the reason.

    PYTHONPATH=tools:tests python tests/engine_quote_mutants.py OUT [LABEL ...]

runs the mutants (all, or those labelled) on the standing fixtures written into OUT, prints
each outcome and writes OUT/receipt.json (the ``tools`` tree and each outcome), which the
end-state test reads (ENGINE_QUOTE_MUTANT_RECEIPTS); ``test_engine_quote_parity`` runs the
same with ENGINE_QUOTE_MUTANTS=1.
"""

from __future__ import annotations

import json
import sys
from collections import Counter
from collections.abc import Mapping, Sequence
from dataclasses import dataclass, field
from pathlib import Path

import engine_parity as parity
import engine_quote_fixture as quote_fixture

ALL_MUTANTS = 'ENGINE_QUOTE_MUTANTS'
# The receipts of mutant runs the end-state test reads (paths joined by the path separator).
RECEIPTS = 'ENGINE_QUOTE_MUTANT_RECEIPTS'


@dataclass(frozen=True)
class Mutant:
    """One seeded change: its label, the module, the text it replaces and the text put in its place."""

    label: str
    module: str
    old: str
    new: str


# The standing of a difference where Extreme takes it in place; Standing holds the same first line.
EXTREME_AT = ('    at = v + s * t + (q * t) * t\n    If at = 0 Then at = CDbl(mSide) * (s + (2 * q) * t)\n'
              '    If at = 0 Then at = q\n    If at = 0 Then\n')
# The two other copies of the standing: the procedure, and where a schedule finds its piece.
STANDING_AT = ('    at = v + s * t + (q * t) * t\n    If at = 0 Then at = CDbl(mSide) * (s + (2 * q) * t)\n'
               '    If at = 0 Then at = q\n    If at > 0 Then\n        Standing = 1')
PIECE_AT = '        at = mV(num) - knot * mV(den) + s * t + (q * t) * t'
SEEDED: tuple[Mutant, ...] = (
    Mutant('cliff exclusive at 4 x FPL', 'EngineQuote', 'If magi < fpl Or magi > 4 * fpl Then Exit Function',
           'If magi < fpl Or magi >= 4 * fpl Then Exit Function'),
    Mutant('root at the offset counted', 'EngineSchedule', '        If root > after Then',
           '        If root >= after Then'),
    Mutant('knot owned by the band below', 'EngineSchedule', '        mKnotOwner(mSchKnotFirst(sch) + k - 1) = OWNER_RIGHT',
           '        mKnotOwner(mSchKnotFirst(sch) + k - 1) = OWNER_LEFT'),
    Mutant('interpolation reordered', 'EngineQuote',
           '+ ((ratio - start) * _\n                    (mF(QF_ACA_1_HIGH + 4 * (band - 1)) - mF(QF_ACA_1_LOW + 4 * (band - 1)))) '
           '/ (finish - start)',
           '+ (ratio - start) * _\n                    ((mF(QF_ACA_1_HIGH + 4 * (band - 1)) - mF(QF_ACA_1_LOW + 4 * (band - 1))) '
           '/ (finish - start))'),
    Mutant('Social Security plateau dropped', 'EngineQuote',
           '        lower = Extreme(RULE_SOCIAL_SECURITY_PLATEAU, LScale(mF(QF_SS_LOW_RATE), band), _\n'
           '                     LConst(mF(QF_SS_LOW_RATE) * social), WANT_SMALLER)',
           '        lower = LScale(mF(QF_SS_LOW_RATE), band)'),
    Mutant('California half dollar dropped', 'EngineState', 'excess = Int(federalAgi + 0.5) - ',
           'excess = Int(federalAgi) - '),
    Mutant('gain computed as sale less basis', 'EngineQuote', '    gain = sale * (1 - basisRatio)',
           '    gain = sale - sale * basisRatio'),
    Mutant('curvature term regrouped', 'EngineSchedule', EXTREME_AT, EXTREME_AT.replace('(q * t) * t', 'q * (t * t)', 1)),
    Mutant('tie at standing zero takes the second', 'EngineSchedule',
           '    If at = 0 Then\n        Extreme = a', '    If at = 0 Then\n        Extreme = b'),
    Mutant('T0 doubled', 'EngineSchedule', '    mT0 = t0', '    mT0 = t0 * 2'),
    Mutant('retained share slope sign flipped', 'EngineQuote',
           '        slope = -EngineSchedule.mS(taxable) / mF(QF_TAXABLE_AVAILABLE)', '        slope = EngineSchedule.mS(taxable) / mF(QF_TAXABLE_AVAILABLE)'),
    Mutant('Missouri account owner swapped', 'EngineState', 'If EngineQuote.mF(QF_HH_ACCOUNT_OWNER) = 1 Then',
           'If EngineQuote.mF(QF_HH_ACCOUNT_OWNER) = 2 Then'),
    Mutant('Missouri percent rounded in binary', 'EngineState',
           'percent = LConst(CDbl(EngineDecimal_OwnerPercent(EngineSchedule.mV(owner1), EngineSchedule.mV(owner2))))',
           'percent = LConst(Int((100 * EngineSchedule.mV(owner1)) / (EngineSchedule.mV(owner1) + EngineSchedule.mV(owner2)) + 0.5))'),
    Mutant('ceiling written as Fix', 'EngineState', 'steps = -Int(-(excess / EngineQuote.mF(QF_CA_CREDIT_STEP)))',
           'steps = Fix(excess / EngineQuote.mF(QF_CA_CREDIT_STEP))'),
    Mutant('plain max takes the second on a tie', 'EngineQuote', '    If b > a Then\n        PyMax = b',
           '    If b >= a Then\n        PyMax = b'),
    Mutant('Oregon credit read on taxable income', 'EngineState', '    credit = Lookup(3, mSlotAgi)',
           '    credit = Lookup(3, taxable)'),
    Mutant('Kansas AGI keeps the benefits', 'EngineState', '    agi = LSub(mSlotAgi, mSlotTaxableSs)\n    mNoteAgi = EngineSchedule.mV(agi)\n    PriceKansas',
           '    agi = mSlotAgi\n    mNoteAgi = EngineSchedule.mV(agi)\n    PriceKansas'),
    Mutant('knot ahead ignored', 'EngineQuote', '    If Not ahead Then\n        LocalQuote = LocalAt(pos, convert, side)',
           '    If True Then\n        LocalQuote = LocalAt(pos, convert, side)'),
    Mutant('the sign of a zero slope guessed', 'EngineSchedule', '    If s = 0 And r <> 0 Then',
           '    If False Then'),
    Mutant('Missouri percent rounded in binary, guarded', 'EngineState',
           'percent = LConst(CDbl(EngineDecimal_OwnerPercent(EngineSchedule.mV(owner1), EngineSchedule.mV(owner2))))',
           'If EngineSchedule.mV(owner1) + EngineSchedule.mV(owner2) = 0 Then\n            percent = LConst(0)\n        Else\n'
           '            percent = LConst(PyMin(100, PyMax(0, Int((100 * EngineSchedule.mV(owner1)) / (EngineSchedule.mV(owner1) + EngineSchedule.mV(owner2)) + 0.5))))'
           '\n        End If'),
    Mutant('NEAR doubled', 'EngineSchedule', '    mNear = near', '    mNear = near * 2'),
    Mutant('BIG halved', 'EngineSchedule', '    mBig = big', '    mBig = big / 2'),
    Mutant('JUMP times 1000', 'EngineSchedule', '    mJump = jump', '    mJump = jump * 1000'),
    Mutant('half dollar rounded to even', 'EngineState', 'excess = Int(federalAgi + 0.5) - ',
           'excess = Round(federalAgi) - '),
    Mutant('copysign written as s <= 0', 'EngineSchedule', '    If s < 0 Then r = -r', '    If s <= 0 Then r = -r'),
    Mutant('SDI dropped for the shared states', 'EngineState',
           '    ElseIf IsShared() Then\n        EngineState_PayrollCharge = EngineQuote.mF(QF_SDI)',
           '    ElseIf IsShared() Then\n        EngineState_PayrollCharge = 0'),
    Mutant('Oregon credit floor dropped', 'EngineState',
           '    PriceOregon = Max2(RULE_OREGON_CREDIT_FLOOR, SLOT_ZERO, LSub(charted, credit))',
           '    PriceOregon = LSub(charted, credit)'),
    Mutant('Missouri aged at 65', 'EngineState',
           'primaryExempt = (EngineQuote.mF(QF_STATE_PRIMARY_AGE) >= 62)',
           'primaryExempt = (EngineQuote.mF(QF_STATE_PRIMARY_AGE) >= 65)'),
    Mutant('Oregon subtraction read on AGI less benefits', 'EngineState', '    tier = Lookup(1, mSlotAgi)',
           '    tier = Lookup(1, LSub(mSlotAgi, mSlotTaxableSs))'),
    Mutant('California steps taken as floor plus one', 'EngineState',
           'steps = -Int(-(excess / EngineQuote.mF(QF_CA_CREDIT_STEP)))',
           'steps = Int(excess / EngineQuote.mF(QF_CA_CREDIT_STEP)) + 1'),
    Mutant('premium credit not capped at the premium', 'EngineQuote',
           'PremiumCredit = PyMin(actual, PyMax(0, benchmark - magi * rate))',
           'PremiumCredit = PyMax(0, benchmark - magi * rate)'),
    Mutant('floor at 100% of FPL exclusive', 'EngineQuote', 'If magi < fpl Or magi > 4 * fpl Then Exit Function',
           'If magi <= fpl Or magi > 4 * fpl Then Exit Function'),
    Mutant('NIIT from the threshold inclusive', 'EngineQuote', '    If agi > mF(QF_NIIT_THRESHOLD) Then',
           '    If agi >= mF(QF_NIIT_THRESHOLD) Then'),
    Mutant('chart band found by bisect left', 'EngineQuote', '        If bandFloors(band + 1) > amount Then Exit Do',
           '        If bandFloors(band + 1) >= amount Then Exit Do'),
    Mutant('the last refusal wins', 'EngineSchedule', '    If mStatus = QS_PRICED Then mStatus = code',
           '    mStatus = code'),
    Mutant('interest regrouped', 'EngineQuote', '    interest = unsoldInterest * share',
           '    interest = unsoldInterest - unsoldInterest * (1 - share)'),
    Mutant('an unguarded division', 'EngineQuote', '    If mF(QF_TAXABLE_AVAILABLE) > 0 Then\n        slope = -EngineSchedule.mS(taxable)',
           '    If True Then\n        slope = -EngineSchedule.mS(taxable)'),
    Mutant('owner percent estimate stops at 98', 'EngineDecimal',
           '    Do While p < 99 And Not TimesAbove(p + 1, R_D, R_U)', '    Do While p < 98 And Not TimesAbove(p + 1, R_D, R_U)'),
    Mutant('last digit tie always rounds up', 'EngineDecimal',
           '            If c > 0 Or (c = 0 And Int(digit / 2) * 2 <> digit) Then digit = digit + 1',
           '            If c >= 0 Then digit = digit + 1'),
    Mutant('low bound never inclusive', 'EngineDecimal', '        low = (c < 0 Or (even And c = 0))',
           '        low = (c < 0)'),
    Mutant('shortest decimal one digit late', 'EngineDecimal', '        If low Or high Then Exit Do',
           '        If (low Or high) And n > 1 Then Exit Do'),
    Mutant('Oregon AGI keeps the benefits', 'EngineState',
           '    agi = LSub(mSlotAgi, mSlotTaxableSs)\n    mNoteAgi = EngineSchedule.mV(agi)\n    taxable = Max2(RULE_OREGON_TAXABLE_FLOOR',
           '    agi = mSlotAgi\n    mNoteAgi = EngineSchedule.mV(agi)\n    taxable = Max2(RULE_OREGON_TAXABLE_FLOOR'),
    Mutant('Missouri spouse aged from 63', 'EngineState',
           'If primaryExempt <> (EngineQuote.mF(QF_STATE_SPOUSE_AGE) >= 62) Then',
           'If primaryExempt <> (EngineQuote.mF(QF_STATE_SPOUSE_AGE) > 62) Then'),
    Mutant('curvature term regrouped in Standing', 'EngineSchedule', STANDING_AT, STANDING_AT.replace('(q * t) * t', 'q * (t * t)', 1)),
    Mutant('curvature term regrouped where a schedule finds its piece', 'EngineSchedule', PIECE_AT,
           PIECE_AT.replace('(q * t) * t', 'q * (t * t)')),
    Mutant('tie in Standing counts as above', 'EngineSchedule', STANDING_AT, STANDING_AT.replace('at > 0', 'at >= 0')),
    Mutant('in-place max takes the second on a tie', 'EngineQuote', '    If x > fedCap Then fedCap = x',
           '    If x >= fedCap Then fedCap = x'),
    Mutant('in-place max takes the smaller', 'EngineQuote', '    If x > fedCap Then fedCap = x',
           '    If x < fedCap Then fedCap = x'),
    Mutant('in-place min takes the larger', 'EngineQuote', '        If mRequested < conversion Then conversion = mRequested',
           '        If mRequested > conversion Then conversion = mRequested'),
    Mutant('a schedule filled with its amounts as slopes', 'EngineSchedule', '        mPieceB(first + k) = values(slopeAt + k)',
           '        mPieceB(first + k) = values(pieceAt + k)'),
    Mutant('a run of constants gives its last slot', 'EngineSchedule', '    LConstRun = mUsed + 1', '    LConstRun = mUsed + count'),
    Mutant('a slot plus a number loses its slope', 'EngineSchedule', '        mS(mUsed) = mS(a) + 0#', '        mS(mUsed) = 0#'),
    Mutant('a slot less a number loses its slope', 'EngineSchedule', '        mS(mUsed) = mS(a) - 0#', '        mS(mUsed) = 0#'),
    Mutant('a number less a slot keeps the slope', 'EngineSchedule', '        mS(mUsed) = 0# - mS(a)', '        mS(mUsed) = mS(a)'),
    Mutant('a local quote writes a fact', 'EngineQuote', '    mLocChanges = 0\n    If mF(QF_MISSOURI_AT_PAR)',
           '    mLocChanges = 0\n    mF(QF_JUMP) = mF(QF_JUMP) * 2\n    If mF(QF_MISSOURI_AT_PAR)'),
)
BY_LABEL: Mapping[str, Mutant] = {mutant.label: mutant for mutant in SEEDED}
# The outcome each seeded mutant has on the standing fixtures (``run_all``), and why when it is not ``caught``.
# ``stopped`` is a run that raised an error; ``equivalent`` and ``survived`` both survive the comparison.
# Measured with ``python tests/engine_quote_mutants.py OUT``: 34 caught, 2 stopped, 4 equivalent and 4 survived (gaps).
# Task cp6-speed added 11 and ran those alone: 6 caught, 1 stopped, 2 equivalent and 2 survived.
EXPECTED: Mapping[str, tuple[str, str]] = {
    'Missouri percent rounded in binary': ('stopped', "the division by the owners' total stops (error 11) on a "
                                                      'year whose total is zero; its guarded form is caught'),
    'a run of constants gives its last slot': ('stopped', 'the figures of a wrong slot overflow (error 6)'),
    'an unguarded division': ('stopped', 'error 11 on a year with no taxable account: an internal fault stops the run '
                                         '(I5), never an answer'),
    'tie at standing zero takes the second': ('equivalent', 'both arguments are zero there, apart from the sign of '
                                                            'a zero, and no year of the fixtures has +0 and -0 meet'),
    'plain max takes the second on a tie': ('equivalent', 'equal arguments, apart from the sign of a zero, and no '
                                                          'year of the fixtures has +0 and -0 meet'),
    'copysign written as s <= 0': ('equivalent', 'a zero slope with a root is refused first (status 18), and a zero '
                                                 'slope with no root negates zero'),
    'NIIT from the threshold inclusive': ('equivalent', 'at AGI equal to the threshold the tax is the rate times '
                                                        'min(nii, 0), +0 either way'),
    'interpolation reordered': ('survived', 'a gap: the two orders round apart only in the last bit, and no premium '
                                            'credit of the fixtures falls where they do'),
    'curvature term regrouped in Standing': ('survived', 'as the mutant of Extreme: the two groupings round apart only in the '
                                                         'last bit'),
    'curvature term regrouped where a schedule finds its piece': ('survived', 'as the mutant of Extreme'),
    'tie in Standing counts as above': ('equivalent', 'its one caller asks whether the standing is at or above zero'),
    'in-place max takes the second on a tie': ('equivalent', 'equal amounts, apart from the sign of a zero'),
    'curvature term regrouped': ('survived', 'a gap: the two groupings round apart only in the last bit, and no '
                                             'standing of the fixtures falls where they do'),
    'the sign of a zero slope guessed': ('survived', 'a gap: no request reaches a root with a zero slope and a '
                                                     'curvature that is not; VBA refuses that case (status 18)'),
    'the last refusal wins': ('survived', 'a gap: a second refusal comes only after a federal NeedsReview and then a '
                                          'state refusal in one request, which no year reaches'),
}
# The mutants of the design (section 5) not seeded here, with the reason.
EXCLUDED: Mapping[str, str] = {
    'the tax_floor bounds swapped': 'tax_floor is not ported in K-4 (lead ruling 2); the mutant comes with its port',
    'Long*Long': 'caught by the port-rule lint, not by parity: tools/vba_lint.py refuses a product of two Longs',
    'an On Error trap added': 'caught by the port-rule lint, not by parity: tools/vba_lint.py refuses On Error in '
                              'engine code',
    'a plain (non-schedule) state formula used in the plain quote': 'VBA has one state form, the schedules '
                                                                    '(design section 4.1); there is no plain form '
                                                                    'to swap in',
    'the cap check dropped at one site, or >= at the cap': 'the cap is checked where the plan is loaded, so its '
                                                           'mutants are refusal mutants of the facts '
                                                           '(engine_facts_mutants.REFUSAL_MUTANTS: the cap dropped for '
                                                           'the survivor row, a NaN let through); >= at the cap needs '
                                                           'the value 1e12, which the refusal transport cannot carry',
    'the SDI year off by one': 'a state policy rule (K-4a); seeded in test_engine_state_policy',
    'the Kansas factor not 1': 'a state policy rule (K-4a); seeded in test_engine_state_policy',
    'a Kansas unpublished year using the published table': 'a state policy rule (K-4a); seeded in '
                                                           'test_engine_state_policy',
    'the Oregon 50 floor set to 5': 'a state policy rule (K-4a); seeded in test_engine_state_policy',
}
# Design mutants that one seeded mutant above stands for, by the seeded label.
SAME_AS: Mapping[str, str] = {
    'basis computed product first': 'gain computed as sale less basis',
    'Int in place of Fix': 'ceiling written as Fix',
    'the California .50 dropped': 'California half dollar dropped',
    'the shared-state owner swapped': 'Missouri account owner swapped',
}


def mutated_sources(mutant: Mutant) -> dict[str, str]:
    """Return the installed module set with the mutant's one change; refuse a text not found exactly once."""
    sources = parity.loader_sources()
    text = sources[mutant.module]
    if text.count(mutant.old) != 1:
        raise ValueError(f'{mutant.label}: the text to replace occurs {text.count(mutant.old)} times in {mutant.module}.')
    sources[mutant.module] = text.replace(mutant.old, mutant.new)
    return sources


@dataclass
class MutantRun:
    """How one mutant ended on one fixture: ``caught`` (with the fields that moved), ``stopped`` (with the error
    text), ``survived``, or ``timeout``/``missing``."""

    status: str
    seconds: float
    detail: str = ''
    fields: Counter[str] = field(default_factory=Counter)


def moved_fields(report: quote_fixture.QuoteReport, vba_only: Mapping[int, int]) -> Counter[str]:
    """The fields a report shows moved, counted: values, owner percents, shortest decimals, repeated answers,
    purity, and VBA-only refusals whose count differs from the clean run's ``vba_only``."""
    moved: Counter[str] = Counter()
    for line in (*report.differing, *report.missing, *report.extra):
        moved[line.split(':', 1)[0].rsplit(' ', 1)[-1]] += 1
    for name, items in (('owner percent', report.percents_differing), ('shortest decimal', report.digits_differing),
                        ('repeated answer', report.again_differing), ('purity', report.impure)):
        if items:
            moved[name] += len(items)
    counts = {code: len(names) for code, names in report.vba_only.items()}
    if counts != dict(vba_only):
        moved['vba_only'] += 1
    return moved


def run_mutant(profile: Path, folder: Path, mutant: Mutant, vba_only: Mapping[int, int] | None = None) -> MutantRun:
    """Install the mutated modules, run the quote mode on the fixture and say how the mutant ended.

    ``vba_only`` is the clean run's count of VBA-only refusals by status; a mutant that changes
    it is caught by that field. A run that raises an error is ``stopped``, kept apart from caught.
    """
    parity.install_profile(profile, mutated_sources(mutant))
    outcome, report = quote_fixture.run_quote(profile, folder)
    if outcome.status == 'failed':
        return MutantRun('stopped', outcome.seconds, outcome.detail)
    if outcome.status != 'done' or report is None:
        return MutantRun(outcome.status, outcome.seconds, outcome.detail)
    moved = moved_fields(report, vba_only or {})
    return MutantRun('caught' if moved else 'survived', outcome.seconds, '', moved)


@dataclass
class Fixtures:
    """The fixture folders the mutants run on, in order, with each clean run's VBA-only refusal counts."""

    decimal: Path
    stages: list[Path]
    vba_only: dict[Path, dict[int, int]] = field(default_factory=dict)


def write_fixtures(out: Path) -> Fixtures:
    """Write the mutant fixtures into ``out``: the decimal one (owner percents and shortest decimals), then the
    thin standing years, the thorough standing years and the review years (``select``), each with the
    constructed years."""
    pairs: list[tuple[float, float]] = []
    cases = quote_fixture.capture(pairs=pairs)
    made = quote_fixture.constructed
    quote_fixture.write_fixture(out / 'decimal', [], pairs, quote_fixture.digit_values())
    quote_fixture.write_fixture(out / 'thin', quote_fixture.build([*quote_fixture.standing(cases), *made(cases)]))
    quote_fixture.write_fixture(out / 'standing', quote_fixture.build([*quote_fixture.standing(cases), *made(cases)],
                                                                      thorough=True))
    quote_fixture.write_fixture(out / 'review', quote_fixture.build([*quote_fixture.select(cases), *made(cases)]))
    return Fixtures(out / 'decimal', [out / 'thin', out / 'standing', out / 'review'])


def run_all(profile: Path, fixtures: Fixtures, labels: Sequence[str] = ()) -> dict[str, tuple[MutantRun, Path]]:
    """Run each mutant (all, or those labelled) and return how it ended and on which fixture.

    A mutant of EngineDecimal runs on the decimal fixture; every other runs on the stages in
    order and stops at the first that does not let it survive. The clean modules run first on
    each fixture for their VBA-only counts, and are installed again at the end.
    """
    for folder in (fixtures.decimal, *fixtures.stages):
        parity.install_profile(profile, parity.loader_sources())
        outcome, report = quote_fixture.run_quote(profile, folder)
        if outcome.status != 'done' or report is None:
            raise RuntimeError(f'The clean run on {folder.name} ended {outcome.status}: {outcome.detail}')
        fixtures.vba_only[folder] = {code: len(names) for code, names in report.vba_only.items()}
    ended: dict[str, tuple[MutantRun, Path]] = {}
    try:
        for mutant in SEEDED:
            if labels and mutant.label not in labels:
                continue
            folders = [fixtures.decimal] if mutant.module == 'EngineDecimal' else fixtures.stages
            for folder in folders:
                run = run_mutant(profile, folder, mutant, fixtures.vba_only[folder])
                ended[mutant.label] = (run, folder)
                if run.status != 'survived':
                    break
    finally:
        parity.install_profile(profile, parity.loader_sources())
    return ended


def outcome_of(run: MutantRun, label: str) -> str:
    """The outcome to compare with ``EXPECTED``: a survivor the design calls equivalent is ``equivalent``."""
    if run.status == 'survived' and EXPECTED.get(label, ('', ''))[0] == 'equivalent':
        return 'equivalent'
    return run.status


def describe(label: str, run: MutantRun, folder: Path) -> str:
    """One line for a mutant's outcome: label, outcome, fixture, seconds, and the fields or the error text."""
    shown = ', '.join(f'{name} {count}' for name, count in run.fields.most_common(4)) or run.detail.strip()[:200]
    return f'{label}: {outcome_of(run, label)} on {folder.name} in {run.seconds:.0f} s; {shown}'


def write_receipt(path: Path, ended: Mapping[str, tuple[MutantRun, Path]]) -> None:
    """Write a run's receipt: the ``tools`` tree it ran on and each mutant's outcome, fixture and moved fields."""
    path.write_text(json.dumps({'tools_tree': quote_fixture.tools_tree(), 'mutants': {
        label: {'outcome': outcome_of(run, label), 'fixture': folder.name, 'seconds': round(run.seconds),
                'fields': dict(run.fields), 'detail': run.detail.strip()[:200]}
        for label, (run, folder) in ended.items()}}, indent=1, sort_keys=True) + '\n', encoding='utf-8')


def read_receipts(paths: Sequence[Path]) -> dict[str, str]:
    """The outcome of each mutant the receipts name; a receipt from another ``tools`` tree is refused (I9)."""
    outcomes: dict[str, str] = {}
    here = quote_fixture.tools_tree()
    for path in paths:
        receipt = json.loads(path.read_text(encoding='utf-8'))
        if receipt['tools_tree'] != here:
            raise ValueError(f'The mutant receipt {path} is for tools tree {receipt["tools_tree"]}, not {here}: run '
                             'the mutants again.')
        for label, ran in receipt['mutants'].items():
            if label in outcomes:
                raise ValueError(f'Two receipts name the mutant {label}.')
            outcomes[label] = ran['outcome']
    return outcomes


def main(arguments: Sequence[str]) -> int:
    """Write the mutant fixtures into the folder given, run the mutants named (or all) and print each outcome."""
    out = Path(arguments[0]).resolve()
    fixtures = write_fixtures(out)
    profile = out / 'profile'
    created = parity.create_profile(profile)
    if created.status != 'done':
        print(f'No LibreOffice profile: {created.status} {created.detail}')
        return 2
    ended = run_all(profile, fixtures, arguments[1:])
    for label, (run, folder) in ended.items():
        print(describe(label, run, folder), flush=True)
    write_receipt(out / 'receipt.json', ended)
    print(f'receipt: {out / "receipt.json"}')
    unexpected = [label for label, (run, _) in ended.items()
                  if outcome_of(run, label) != EXPECTED.get(label, ('caught', ''))[0]]
    print(f'{len(ended)} mutants run; {len(unexpected)} not as expected: {unexpected}')
    print(f'{len(EXCLUDED)} design mutants not seeded: ' + '; '.join(f'{name} ({why})' for name, why in EXCLUDED.items()))
    return 1 if unexpected else 0


if __name__ == '__main__':
    raise SystemExit(main(sys.argv[1:]))

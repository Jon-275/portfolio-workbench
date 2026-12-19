"""Seeded mutants of the VBA quote: each changes one rule of the port, and the quote parity must catch it.

Each mutant replaces one exact text, found once, in one module; ``run_mutant`` installs the
modules with that change into a LibreOffice profile, runs the quote mode on a fixture and
says whether the comparison caught it and by which fields. A mutant the fixture does not
catch is counted and named, never dropped (``SURVIVING`` holds those the design expects, with
the reason).
"""

from __future__ import annotations

from collections import Counter
from collections.abc import Mapping
from dataclasses import dataclass, field
from pathlib import Path

import engine_parity as parity
import engine_quote_fixture as quote_fixture

ALL_MUTANTS = 'ENGINE_QUOTE_MUTANTS'


@dataclass(frozen=True)
class Mutant:
    """One seeded change: its label, the module, the text it replaces and the text put in its place."""

    label: str
    module: str
    old: str
    new: str


SEEDED: tuple[Mutant, ...] = (
    Mutant('cliff exclusive at 4 x FPL', 'EngineQuote', 'If magi < fpl Or magi > 4 * fpl Then Exit Function',
           'If magi < fpl Or magi >= 4 * fpl Then Exit Function'),
    Mutant('root at the offset counted', 'EngineSchedule', '        If root > after Then',
           '        If root >= after Then'),
    Mutant('knot owned by the band below', 'EngineQuote', '        SchKnot sch, k, bandFloors(k + 1), OWNER_RIGHT',
           '        SchKnot sch, k, bandFloors(k + 1), OWNER_LEFT'),
    Mutant('interpolation reordered', 'EngineQuote',
           '+ ((ratio - start) * _\n                    (mF(QF_ACA_1_HIGH + 4 * (band - 1)) - mF(QF_ACA_1_LOW + 4 * (band - 1)))) '
           '/ (finish - start)',
           '+ (ratio - start) * _\n                    ((mF(QF_ACA_1_HIGH + 4 * (band - 1)) - mF(QF_ACA_1_LOW + 4 * (band - 1))) '
           '/ (finish - start))'),
    Mutant('Social Security plateau dropped', 'EngineQuote',
           '        lower = Min2(RULE_SOCIAL_SECURITY_PLATEAU, LScale(mF(QF_SS_LOW_RATE), band), _\n'
           '                     LConst(mF(QF_SS_LOW_RATE) * social))',
           '        lower = LScale(mF(QF_SS_LOW_RATE), band)'),
    Mutant('California half dollar dropped', 'EngineState', 'excess = PyMax(0, Int(federalAgi + 0.5) - ',
           'excess = PyMax(0, Int(federalAgi) - '),
    Mutant('gain computed as sale less basis', 'EngineQuote', '    gain = sale * (1 - basisRatio)',
           '    gain = sale - sale * basisRatio'),
    Mutant('curvature term regrouped', 'EngineSchedule', '    found = SignOf(v + s * t + (q * t) * t)',
           '    found = SignOf(v + s * t + q * (t * t))'),
    Mutant('tie at standing zero takes the second', 'EngineSchedule',
           '    If stand = 0 Then\n        Extreme = a', '    If stand = 0 Then\n        Extreme = b'),
    Mutant('T0 doubled', 'EngineSchedule', '    mT0 = t0', '    mT0 = t0 * 2'),
    Mutant('retained share slope sign flipped', 'EngineQuote',
           '        slope = -LS(taxable) / mF(QF_TAXABLE_AVAILABLE)', '        slope = LS(taxable) / mF(QF_TAXABLE_AVAILABLE)'),
    Mutant('Missouri account owner swapped', 'EngineState', 'If EngineQuote_Fact(QF_HH_ACCOUNT_OWNER) = 1 Then',
           'If EngineQuote_Fact(QF_HH_ACCOUNT_OWNER) = 2 Then'),
    Mutant('Missouri percent rounded in binary', 'EngineState',
           'percent = LConst(CDbl(EngineDecimal_OwnerPercent(LV(owner1), LV(owner2))))',
           'percent = LConst(Int((100 * LV(owner1)) / (LV(owner1) + LV(owner2)) + 0.5))'),
    Mutant('ceiling written as Fix', 'EngineState', 'steps = -Int(-(excess / EngineQuote_Fact(QF_CA_CREDIT_STEP)))',
           'steps = Fix(excess / EngineQuote_Fact(QF_CA_CREDIT_STEP))'),
    Mutant('plain max takes the second on a tie', 'EngineQuote', '    If b > a Then\n        PyMax = b',
           '    If b >= a Then\n        PyMax = b'),
    Mutant('Oregon credit read on taxable income', 'EngineState', '    credit = Lookup(3, mSlotAgi)',
           '    credit = Lookup(3, taxable)'),
    Mutant('Kansas AGI keeps the benefits', 'EngineState', '    agi = LSub(mSlotAgi, mSlotTaxableSs)\n    NoteLine "state_agi", agi\n    PriceKansas',
           '    agi = mSlotAgi\n    NoteLine "state_agi", agi\n    PriceKansas'),
    Mutant('knot ahead ignored', 'EngineQuote', '    If Not ahead Then\n        LocalQuote = LocalAt(pos, convert, side)',
           '    If True Then\n        LocalQuote = LocalAt(pos, convert, side)'),
    Mutant('the sign of a zero slope guessed', 'EngineSchedule', '    If s = 0 And r <> 0 Then',
           '    If False Then'),
)
BY_LABEL: Mapping[str, Mutant] = {mutant.label: mutant for mutant in SEEDED}
# Mutants the standing fixture cannot catch, with the reason; each is still run and counted.
SURVIVING: Mapping[str, str] = {
    'the sign of a zero slope guessed': 'no request of any population reaches a root with a slope of zero and a '
                                        'curvature that is not (0 of 136,274 calls); VBA refuses that case (status 18)',
    'tie at standing zero takes the second': 'equivalent but for the sign of a zero: both are zero, and no year of the '
                                             'review fixture has +0 and -0 meet there (a gap)',
    'plain max takes the second on a tie': 'equivalent but for the sign of a zero: both are equal, and no year of the '
                                           'review fixture has +0 and -0 meet there (a gap)',
    'root at the offset counted': 'a gap: no request of the review fixture has a root exactly at the offset',
    'Social Security plateau dropped': 'a gap: in no year of the review fixture is the plateau the least of the '
                                       'three bounds on taxable benefits',
    'interpolation reordered': 'a gap: the two orders round apart only in the last bit, and no premium credit of the '
                               'review fixture falls where they do',
    'curvature term regrouped': 'a gap: the two groupings round apart only in the last bit, and no standing of the '
                                'review fixture falls where they do',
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
    """How one mutant ended: ``caught``, ``survived``, ``failed`` (the run stopped) or ``timeout``/``missing``."""

    status: str
    seconds: float
    detail: str = ''
    fields: Counter[str] = field(default_factory=Counter)


def run_mutant(profile: Path, folder: Path, mutant: Mutant) -> MutantRun:
    """Install the mutated modules, run the quote mode on the fixture and say whether parity caught it."""
    parity.install_profile(profile, mutated_sources(mutant))
    outcome, report = quote_fixture.run_quote(profile, folder)
    if outcome.status == 'failed':
        # A run that stops is caught too: the comparison never passes.
        return MutantRun('caught', outcome.seconds, f'the run stopped: {outcome.detail}')
    if outcome.status != 'done' or report is None:
        return MutantRun(outcome.status, outcome.seconds, outcome.detail)
    moved: Counter[str] = Counter()
    for line in (*report.differing, *report.missing, *report.extra):
        moved[line.split(':', 1)[0].rsplit(' ', 1)[-1]] += 1
    if report.percents_differing:
        moved['owner percent'] += len(report.percents_differing)
    return MutantRun('caught' if not report.exact else 'survived', outcome.seconds, '', moved)

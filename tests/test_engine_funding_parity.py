"""The VBA funding walk (unit K-5) against Python: the host probes, EngineMath, EngineLegal, the walk core, and the red
end states.

Design ``r3/design-k5.md``. Unit K-5a1 builds the ``legal`` mode of ``ParityFunding`` with the direct host probes of
section 4.7 and ``EngineMath`` (``Ulp``, the compensated ``Sum`` and the plain ``Accumulate``); unit K-5a2 adds
``EngineLegal`` (the exact cents, ``RefuseLarge``, the legal set, its lookups and the exhaustion points) and its probes
of section 4.7, on constructed cases and on every case the Python walk meets on the populations; unit K-5b adds the walk
core (``EngineWalk``'s pass) with its ``table`` mode (a replay of the synthetic margins and constructed walks) and its
``funding`` mode (K-4's quote on every no-tax pass of the populations); unit K-5c adds the rest of the pass (a declared
jump judged lazily, its edge cents, the capacity rules and best failed), so every table and funding walk is compared
whole, the planted vertex margin among them (design 5, test 3); all are compared with Python by hex in headless
LibreOffice. Every other end-state test of design section 5 is here already, as an expected
failure: each holds the assertions it must pass, and fails today only because its part is not built. The unit named
in each test's name removes its marker; a red test that starts to pass fails the run (an unexpected success).

Only a part not built yet (named by its unit) or an end state not met is a red test's expected failure (``red``):
a host run that does not finish is failed by ``tearDown`` with ``ENGINE_PARITY_REQUIRE_CALC=1`` (skipped otherwise),
and any other error is failed there too (``RedTests``). The module prints each Calc test's time and its skip count.

    PYTHONPATH=tools:tests python -m unittest test_engine_funding_parity
"""

from __future__ import annotations

import importlib
import json
import math
import os
import re
import sys
import time
from collections import Counter
from collections.abc import Callable
from functools import wraps
from fractions import Fraction
from itertools import accumulate
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase, TestResult, TestSuite, defaultTestLoader, expectedFailure, main
from unittest.mock import patch

import engine_funding_export as export
import engine_parity as parity
from engine_fixture import Manifest, bits, read_ledger, write_ledger, write_manifest
import vba_lint
import vba_modules
from parity_fields import FIELDS, PROBE_FIELDS, WALK_FIELDS, fields_digest, mode_fields

ROOT = Path(__file__).resolve().parents[1]
HARNESS = ROOT / 'tools' / 'vba' / 'harness' / 'ParityFunding.bas'
LEGAL = ROOT / 'tools' / 'vba' / 'engine' / 'EngineLegal.bas'
WALK = ROOT / 'tools' / 'vba' / 'engine' / 'EngineWalk.bas'
QUOTE = ROOT / 'tools' / 'vba' / 'engine' / 'EngineQuote.bas'
ENTRY = 'Standard.ParityFunding.ParityFunding_Run'
CONTROLS = ROOT / 'tests' / 'reference' / 'k5_controls.json'
SEEDS = ROOT / 'tests' / 'reference' / 'walk_seeds.json'
# The K-5a1 probe set: its size, the values it compares (each probe's status and values) and the subnormal values
# counted on both sides (7 a side: three "subnormals kept" answers, the sum and the three running sums of the list of
# smallest doubles; format edges on purpose, like the transport's stub).
PROBES = 3220
COMPARED = 6564
SUBNORMAL = 14
# Wall-clock limit of the probe run: 7.8 s of LibreOffice on the Mac (26.8.3, three runs 7.7 to 7.8 s), times the
# 1.7 hosted-runner factor K-4 measured, plus 50%, rounded up to 10 s. Every limit here is made the same way from
# its measurement (test_each_time_limit_is_its_measurement_times_the_hosted_factor_plus_half), measured with no
# other LibreOffice job running.
PROBE_MEASURED = 7.8
PROBE_LIMIT = 20.0
# The K-5a2 probe sets (EngineLegal), each led by the constants probe; pinned by ProbeSet, timed by the Calc tests.
# Exact cents: 1,227 constructed probes and 5,271 the populations give, 6,499 in all, 18,019 values; 11 constructed
# probes end in the LegalDomain fault Python's mirror of the domain expects. Limit: 3.2 s of LibreOffice on the Mac
# (26.8.3, the run of the K-5a2 description), times 1.7 hosted, plus 50%, rounded up.
CENT_PROBES = 6499
CENT_COMPARED = 18019
CENT_FAULTS = {export.LEGAL_FAULT: 11}
CENT_MEASURED = 3.2
CENT_LIMIT = 10.0
# The legal set and the exhaustion points: 32 constructed probes and 4,423 the populations give, 4,456 in all, 555,683
# values; 13 constructed probes end in a fault (2 LegalDomain, 11 refused allocation facts). Limit: 98.3 s of
# LibreOffice on the Mac (26.8.3, the run of the K-5a2 description), times 1.7 hosted, plus 50%, rounded up; the time
# is the writing of the 555,683 values (half a million ledger lines). With three other LibreOffice runs going on the
# Mac it took 177.9 s, inside the limit.
SET_PROBES = 4456
SET_COMPARED = 555683
SET_FAULTS = {export.LEGAL_FAULT: 2, export.LEGAL_REFUSED: 11}
SET_MEASURED = 98.3
SET_LIMIT = 260.0
# K-5b1's probes (EngineWalk and two of K-4's additions for the walk, design section 0): the walk's constants, the year
# scale, the reprice threshold, the public root of the schedules (with the quote's status after it) and the exception
# class of each quote status, on constructed cases and on every root, scale and threshold the Python walk takes on the
# populations. WALK_CONSTRUCTED constructed probes and the populations' (4,423 roots, 1,809 scales, 1,722 thresholds,
# 7,954, each once by its bits); test_the_walk_probes_reach_every_population prints and pins every count. Four
# constructed probes end in the fault Python's mirror expects: two status codes the kernel does not have
# (EngineSchedule's fault) and two walk constants EngineWalk does not number (its WalkDomain fault). An infinite scale
# is not probed: the exact transport carries finite doubles only (VBA ends it with UlpDomain where Python answers
# infinity; the walk refuses such a capacity first). Five constructed roots are VBA's SignedZero refusal (a zero
# slope, a curvature and two roots apart), named and counted: Python answers there; no root the populations give is
# one.
WALK_CONSTRUCTED = 94
WALK_PROBES = 8048
WALK_COMPARED = 29453
WALK_FAULTS = {export.SCHEDULE_FAULT: 2, export.WALK_FAULT: 2}
WALK_REFUSED_ROOTS = {'root: signed zero slope': 3, 'root: status kept': 2}
# Subnormal values counted on both sides, one a side: the root 5e-324 of the constructed 'root: tiny', on purpose.
WALK_SUBNORMAL = 2
# Limit: 4.5 s of LibreOffice on the Mac (26.8.3, three runs 4.4 to 4.5 s), times 1.7 hosted, plus 50%, rounded up.
WALK_MEASURED = 4.5
WALK_LIMIT = 20.0
# The years the population probes walk, by population (design 4.7): every recorded year, the constructed years, the
# kept seeds and the regression seeds that build (33 of 34: seed 5914 builds no case, with no aim point).
WALKED = {'recorded': 2169, 'constructed': 6, 'kept seed': 8, 'regression seed': 33}
# The 10,000 seeds of generator v4 (design 5, test 1), checked by test_risk_seeded_cases with RISK_SEEDED_CASES=10000
# (about 650 s, run by no CI job). The design's figures (fb903739) moved with OR-1 and OR-2's Oregon basis: 1,206 Oregon
# seeds differ, every other seed is identical by hex; the allowance's move from 357 is not traced seed by seed.
SEEDED = {'seeds': 10000, 'built': 9662, 'unbuilt': 338, 'funded': 7296, 'unfunded': 2366, 'between_dollars': 0,
          'review': 0, 'allowance': 361}
# The synthetic margins test_risk_funding_direct checks, counted by running its three classes (ProbeSet, about 7 s).
SYNTHETIC = 288
# K-5b and K-5c, the walk. The table mode walks every distinct walk of the synthetic margins (120: 48 that reach no part
# K-5c built, 59 with a declared jump and 13 reaching best failed) and the constructed walks (each built for one state
# or end of the pass); the funding mode walks every distinct no-tax pass of the population years through K-4's quote.
# Every walk is compared whole; the walk VBA refuses at a root of its own (SignedZero, the planted vertex margin) is
# counted in the receipt. The receipts and the counts of compared values are pinned.
TABLE_RECEIPT = {'walks': 155, 'selected': 141, 'review': 11, 'refused': 2, 'fault': 1, 'not_built': 0,
                 'lookup_misses': 0, 'walk_signed_zero': 1}
TABLE_COMPARED = 7886
SYNTHETIC_WALKS = {'': 48, 'a declared jump': 59, 'best failed': 13}
FUNDING_RECEIPT = {'walks': 1108, 'selected': 1108, 'review': 0, 'refused': 0, 'fault': 0, 'not_built': 0,
                   'lookup_misses': 0, 'walk_signed_zero': 0}
FUNDING_COMPARED = 37654
FUNDING_WALKS = {'': 1070, 'a declared jump': 27, 'best failed': 11}
# The funding walks that reach no part K-5c built stop at zero in 747 of 1,070 (a trace of one step); 323 walk further.
FUNDING_PAST_ZERO = {'at zero': 747, 'further': 323}
# What the walks that reach a part K-5c built move (design I11, I13, I2): the counters of a declared jump, summed, and the
# trace kinds edge and best, counted.
K5C_MOVED = {'table': {'edges': 56, 'edges_on_a_cent': 34, 'declared_jumps': 62, 'flat_jumps': 2, 'edge': 5, 'best': 42},
             'funding': {'edges': 42, 'edges_on_a_cent': 2, 'declared_jumps': 43, 'flat_jumps': 1, 'edge': 1,
                         'best': 38}}
# Constructed funding walks with convert on, in the core, on which convert decides a plain answer (the review of
# K-5b: no population pass does): each walk's name and how many of its plain draws pay one way and not the other.
CONVERT_RECEIPT = {'walks': 3, 'selected': 3, 'review': 0, 'refused': 0, 'fault': 0, 'not_built': 0,
                   'lookup_misses': 0, 'walk_signed_zero': 0}
CONVERT_COMPARED = 211
CONVERT_DECIDED = {'convert: recorded x-tx-single-aca 2035': 1, 'convert: recorded x-tx-single-aca 2036': 1,
                   'convert: recorded x-tx-single-aca 2037': 1}
# How each constructed walk ends in Python: (end, code) and, for a selection, (draw, lower); for a review its detail.
CONSTRUCTED = {
    'move down once': ('selected', 10.0, 9.0), 'a second move down': ('review', 'MissedKnot', 3),
    'the request below pays by more': ('review', 'MissedKnot', 2),
    'a candidate reprices off its piece': ('review', 'MissedKnot', 1),
    'a window closed between dollars': ('selected', 25.0, 24.0), 'a window open at the piece end': ('selected', 30.0, 29.0),
    'a near tie on a paying prediction': ('selected', 12.0, 11.0), 'a margin inside the allowance': ('selected', 11.0, 10.0),
    'a margin on the paying line': ('selected', 11.0, 10.0),
    'a local value that is not the plain margin': ('selected', 1.0, 0.0),
    'a candidate on the piece end': ('selected', 12.0, 11.0),
    'a listed point the walk passed pays': ('review', 'MissedKnot', 4), 'the step budget': ('review', 'StepBudget', 7),
    'the plain quote cannot price a candidate': ('review', 'UnknownShape', 8),
    'the schedules cannot describe the start': ('review', 'UnknownShape', 9), 'a quote fault': ('fault', 7, None),
    'a piece that does not advance': ('review', 'NoProgress', 5), 'a forced distribution of -0.0': ('selected', 11.0, 10.0),
    'a capacity past 2^53 cents': ('refused', 19, None),
    'a move down at the scale of required spending': ('selected', 1000.0, 999.0),
    'a move down at the scale of a negative cash income': ('selected', 1000.0, 999.0),
    'a window open, the next piece pays at its start': ('selected', 11.0, 10.0),
    'a candidate within near of the piece start': ('selected', 10.0, 9.0),
    'a candidate exactly near past the piece start': ('selected', 10.0, 9.0),
    'a request below paying by exactly the threshold': ('selected', 10.0, 9.0),
    'a window open, the next piece starts on PAYING': ('selected', 11.0, 10.0),
    'the first listed point pays and is not M': ('review', 'MissedKnot', 4),
    'a candidate within the scaled near of the piece start': ('selected', 10.0, 9.0),
    'a quadratic piece that starts at its vertex': ('refused', 18, None),
    'a best-failed candidate off its piece': ('review', 'MissedKnot', 1),
    'best failed past a drop at a knot': ('selected', 100.0, 0.0),
    'best failed at the last request of a piece': ('selected', 50.0, 0.0),
    'a cent owned at exactly the threshold': ('selected', 60.0, 59.0),
    'a cent owned by one rounding of the prediction': ('selected', 60.0, 59.0),
    'a jump just past a dollar that pays first': ('selected', 50.0, 49.0),
}
# Limits: the table run took 2.7 to 2.9 s of LibreOffice on the Mac (26.8.3, K-5c, four runs), the funding run 20.5 s;
# each times 1.7 hosted, plus 50%, rounded up to 10 s. The funding mutants run on the table's limit (59 walks).
TABLE_MEASURED = 2.9
TABLE_LIMIT = 10.0
FUNDING_MEASURED = 20.5
FUNDING_LIMIT = 60.0
# The seeded mutants of K-5b (design section 9's walk mutants of that part, and thirteen beyond it, five of them from the
# review of K-5b) and of K-5c (design section 9's of this part, and eleven beyond it, three of them from the review of
# K-5c), on the table walks: module, text replaced (once), its replacement, and what each must move: constructed walks
# by name, 'synthetic' for a synthetic walk that reaches no part K-5c built, 'synthetic, a declared jump' or 'synthetic,
# best failed' for one that does, and 'the receipt' when the receipt differs from Python's. An empty set is an
# equivalent mutant, with the reason in WALK_EQUIVALENT.
RECEIPT = 'the receipt'
TABLE_MUTANTS: dict[str, tuple[str, str, str, frozenset[str]]] = {
    'two moves down': ('EngineWalk', '    ToReview WALK_RULE_MISSED_KNOT, WALK_DETAIL_SECOND_MOVE\nEnd Sub',
                       '    Selected below, lower, True\nEnd Sub', frozenset({'a second move down', RECEIPT})),
    'no move down': ('EngineWalk', '    mCounters(WALK_COUNTER_MOVES_DOWN) = mCounters(WALK_COUNTER_MOVES_DOWN) + 1\n',
                     '    ToReview WALK_RULE_MISSED_KNOT, WALK_DETAIL_BELOW_PAYS\n    Exit Sub\n',
                     frozenset({'move down once', 'a second move down', 'a move down at the scale of required spending',
                                'a move down at the scale of a negative cash income',
                                'a request below paying by exactly the threshold', RECEIPT})),
    'rising income assumed': ('EngineWalk', '    Rising = (s + (2 * q) * (r - pos) > 0)', '    Rising = True',
                              frozenset({'a window closed between dollars', 'synthetic, best failed', RECEIPT})),
    'the rising test dropped (W1)': ('EngineWalk', '                If Not Rising(r, pos, s, q) Then',
                                     '                If True Then', frozenset({'synthetic', RECEIPT})),
    'paying at a margin of 0 or more': ('EngineWalk', '    Pays = (margin >= mPaying)', '    Pays = (margin >= 0)',
                                        frozenset({'a margin inside the allowance', 'a margin on the paying line',
                                                   'a window open, the next piece starts on PAYING', RECEIPT})),
    'paying above PAYING only': ('EngineWalk', '    Pays = (margin >= mPaying)', '    Pays = (margin > mPaying)',
                                 frozenset({'a margin on the paying line',
                                            'a window open, the next piece starts on PAYING', RECEIPT})),
    'the local value overwriting a plain price (setdefault)': (
        'EngineWalk', '    If k = 0 Then Keep draw, mHereValue\n',
        '    If k = 0 Then\n        Keep draw, mHereValue\n    Else\n        mPricedMargin(k) = mHereValue\n    End If\n',
        frozenset({'a local value that is not the plain margin'})),
    'the budget counted after its check': (
        'EngineWalk', '    mCounters(WALK_COUNTER_LOCAL_QUOTES) = mCounters(WALK_COUNTER_LOCAL_QUOTES) + 1\n'
                      '    If mCounters(WALK_COUNTER_LOCAL_QUOTES) > STEP_BUDGET Then\n'
                      '        ToReview WALK_RULE_STEP_BUDGET, WALK_DETAIL_BUDGET\n        Exit Sub\n    End If\n',
        '    If mCounters(WALK_COUNTER_LOCAL_QUOTES) > STEP_BUDGET Then\n'
        '        ToReview WALK_RULE_STEP_BUDGET, WALK_DETAIL_BUDGET\n        Exit Sub\n    End If\n'
        '    mCounters(WALK_COUNTER_LOCAL_QUOTES) = mCounters(WALK_COUNTER_LOCAL_QUOTES) + 1\n',
        frozenset({'the step budget', RECEIPT})),
    'the NoProgress guard removed': ('EngineWalk', '        If Not (pieceEnd > pos) Then\n', '        If False Then\n',
                                     frozenset({'a piece that does not advance'})),
    'Min for PyMin at end (capacity kept on a tie)': (
        'EngineWalk', 'PyMin(pos + mHereDistance, mCapacity)', 'PyMin(mCapacity, pos + mHereDistance)', frozenset()),
    'a chained comparison in the walk (PredictAt)': (
        'EngineWalk', '    If pos + mNear < r And r < pieceEnd - mNear Then', '    If pos + mNear < r < pieceEnd - mNear Then',
        frozenset({'a candidate on the piece end', 'a candidate within near of the piece start',
                   'a candidate exactly near past the piece start',
                   'a candidate within the scaled near of the piece start', 'synthetic, a declared jump', RECEIPT})),
    'a non-short-circuit Or in ConfirmPaying (the request below priced before its test)': (
        'EngineWalk', '    below = EngineLegal_Below(r, belowFound)\n    If Not belowFound Then\n'
                      '        Selected r, mMandatory, True\n        Exit Sub\n    End If\n'
                      '    margin = MarginAt(below, WALK_KIND_BELOW)\n',
        '    below = EngineLegal_Below(r, belowFound)\n    margin = MarginAt(below, WALK_KIND_BELOW)\n'
        '    If Not belowFound Then\n        Selected r, mMandatory, True\n        Exit Sub\n    End If\n', frozenset()),
    # The walk's own use of the year's scale (K-5b1 probes the two functions; these hold the call): the threshold
    # fixed at REPRICE (design: "fixed at 1e-6"), and the year scale without each of its two arguments besides C.
    'the threshold fixed at 1e-6': (
        'EngineWalk', 'EngineWalk_RepriceThreshold(EngineWalk_YearScale(mCapacity, YearFact(8), YearFact(9)), YearFact(11))',
        'YearFact(11)', frozenset({'a move down at the scale of required spending',
                                   'a move down at the scale of a negative cash income',
                                   'a candidate within the scaled near of the piece start', 'synthetic, a declared jump',
                                   RECEIPT})),
    'the year scale without required spending': (
        'EngineWalk', 'EngineWalk_YearScale(mCapacity, YearFact(8), YearFact(9))',
        'EngineWalk_YearScale(mCapacity, YearFact(8), 0)',
        frozenset({'a move down at the scale of required spending',
                   'a candidate within the scaled near of the piece start', 'synthetic, a declared jump', RECEIPT})),
    'the year scale without cash income': (
        'EngineWalk', 'EngineWalk_YearScale(mCapacity, YearFact(8), YearFact(9))',
        'EngineWalk_YearScale(mCapacity, 0, YearFact(9))',
        frozenset({'a move down at the scale of a negative cash income', RECEIPT})),
    'a window counted on a piece that pays at its start': (
        'EngineWalk', '            If mHereV < mPaying Then\n', '            If True Then\n',
        frozenset({'a window open, the next piece pays at its start', 'a window open, the next piece starts on PAYING',
                   'synthetic, a declared jump'})),
    'the prediction window without near at its start': (
        'EngineWalk', '    If pos + mNear < r And r < pieceEnd - mNear Then', '    If pos < r And r < pieceEnd - mNear Then',
        frozenset({'a candidate within near of the piece start', 'a candidate exactly near past the piece start',
                   'a candidate within the scaled near of the piece start', RECEIPT})),
    # The review of K-5b: five boundaries of the pass the walks above did not hold, each with its constructed walk.
    'the prediction window closed at its start': (
        'EngineWalk', '    If pos + mNear < r And r < pieceEnd - mNear Then', '    If pos + mNear <= r And r < pieceEnd - mNear Then',
        frozenset({'a candidate exactly near past the piece start', RECEIPT})),
    'a move down only below the threshold': ('EngineWalk', '    If margin > mThreshold Then\n',
                                              '    If margin >= mThreshold Then\n',
                                              frozenset({'a request below paying by exactly the threshold', RECEIPT})),
    'a window counted on a piece that starts on PAYING': (
        'EngineWalk', '            If mHereV < mPaying Then\n', '            If mHereV <= mPaying Then\n',
        frozenset({'a window open, the next piece starts on PAYING'})),
    'the listed points from the second': ('EngineWalk', '    For k = 1 To EngineLegal_PointCount()\n',
                                          '    For k = 2 To EngineLegal_PointCount()\n',
                                          frozenset({'the first listed point pays and is not M',
                                                     'a best-failed candidate off its piece', RECEIPT})),
    'near not scaled with the threshold': ('EngineWalk', '    mNear = mThreshold\n', '    mNear = YearFact(11)\n',
                                           frozenset({'a candidate within the scaled near of the piece start',
                                                      RECEIPT})),
    'a local quote traced only when it is priced': (
        'EngineWalk', '    Traced draw, 1, WALK_KIND_LOCAL\n    status = WalkLocal(draw)\n    If status <> QS_PRICED Then\n'
                      '        Unpriced status, WALK_DETAIL_LOCAL_CANNOT_DESCRIBE\n        Exit Sub\n    End If\n',
        '    status = WalkLocal(draw)\n    If status <> QS_PRICED Then\n'
        '        Unpriced status, WALK_DETAIL_LOCAL_CANNOT_DESCRIBE\n        Exit Sub\n    End If\n'
        '    Traced draw, 1, WALK_KIND_LOCAL\n', frozenset({'the schedules cannot describe the start'})),
    'a draw priced twice (no priced map)': (
        'EngineWalk', '    k = PricedAt(draw)\n    If k > 0 Then\n        MarginAt = mPricedMargin(k)\n'
                      '        Exit Function\n    End If\n', '',
        frozenset({'synthetic', 'a near tie on a paying prediction', 'a listed point the walk passed pays',
                   'a candidate on the piece end', 'a local value that is not the plain margin',
                   'synthetic, a declared jump', 'synthetic, best failed', 'a best-failed candidate off its piece',
                   'best failed past a drop at a knot', 'best failed at the last request of a piece',
                   'a cent owned at exactly the threshold', 'a cent owned by one rounding of the prediction',
                   'a jump just past a dollar that pays first', RECEIPT})),
    # Unit K-5c: the judgement of a declared jump (I11), its edge cents (I13), the capacity rules and best failed (I2),
    # design section 9's mutants of this part and eight beyond it.
    'a flat jump given cents': ('EngineWalk', '    If jumped Then\n        Edges mPendingEnd',
                                '    If True Then\n        Edges mPendingEnd',
                                frozenset({'synthetic, a declared jump', RECEIPT})),
    'every declared jump judged eagerly': ('EngineWalk', '    If r >= lowest Then\n        Settle',
                                           '    If True Then\n        Settle',
                                           frozenset({'synthetic, a declared jump', RECEIPT})),
    'the capacity rule as end < C': (
        'EngineWalk', '        If pos + mHereDistance <= mCapacity Then\n            If mHereJump Then',
        '        If pieceEnd < mCapacity Then\n            If mHereJump Then',
        frozenset({'synthetic, a declared jump', RECEIPT})),
    'jump_at_capacity off': ('EngineWalk', '    If pieceEnd >= mCapacity Then mJumpAtCapacity = True\n', '',
                             frozenset({'synthetic, a declared jump', RECEIPT})),
    'jump_at_capacity on without the jump condition': (
        'EngineWalk', '                If mJumpAtCapacity Then\n', '                If True Then\n',
        frozenset({'a listed point the walk passed pays', 'synthetic', RECEIPT})),
    'best failed ranked by prediction': (
        'EngineWalk', '        margin = MarginAt(mCandidate(index), WALK_KIND_BEST)\n        If mEnded Then Exit Sub\n'
                      '        If margin > bestMargin Then',
        '        margin = MarginAt(mCandidate(index), WALK_KIND_BEST)\n        If mEnded Then Exit Sub\n'
        '        For j = 1 To mPieceCount\n'
        '            If mPiecePos(j) < mCandidate(index) And mCandidate(index) <= mPieceEnd(j) Then '
        'margin = AtEnd(mCandidate(index), mPiecePos(j), mPieceV(j), mPieceS(j), mPieceQ(j))\n'
        '        Next j\n        If margin > bestMargin Then', frozenset({'best failed past a drop at a knot'})),
    'a tie to the larger request': ('EngineWalk', '        If margin > bestMargin Then\n            bestDraw',
                                    '        If margin >= bestMargin Then\n            bestDraw',
                                    frozenset({'synthetic, best failed'})),
    'a SignedZero refusal removed from the walk count': ('EngineWalk', '            mSignedZero = mSignedZero + 1\n', '',
                                                         frozenset({RECEIPT})),
    "the knot's double priced in place of the cent": ('EngineWalk', '        at = cent / 100\n',
                                                      '        at = pieceEnd\n',
                                                      frozenset({'synthetic, a declared jump', RECEIPT})),
    'an edge as M + cents': (
        'EngineWalk', '    EngineLegal_EdgePair pieceEnd, leftOwns, cent, hasCent, below, above\n',
        '    below = mMandatory + EngineLegal_FloorHundredths(pieceEnd - mMandatory) / 100\n    above = below + 0.01\n',
        frozenset({'synthetic, a declared jump', RECEIPT})),
    'a chained comparison in best failed (CandidateOn)': (
        'EngineWalk', '        If pos < point And point <= limit Then AddCandidate point',
        '        If pos < point <= limit Then AddCandidate point', frozenset()),
    'the local quote at a judged end taken again': ('EngineWalk', '        If Not mFollowing Then\n            LocalAt pos',
                                                    '        If True Then\n            LocalAt pos',
                                                    frozenset({'synthetic, a declared jump',
                                                               'a cent owned at exactly the threshold',
                                                               'a cent owned by one rounding of the prediction'})),
    'best failed without its check inside a piece': (
        'EngineWalk', '            RepriceCheck margin, inside, prediction\n            If mEnded Then Exit Sub\n'
                      '            index = index + 1', '            index = index + 1',
        frozenset({'a best-failed candidate off its piece', RECEIPT})),
    'the turn of a piece that bends down not weighed': ('EngineWalk', '        If mPieceQ(j) < 0 Then',
                                                        '        If False Then',
                                                        frozenset({'synthetic, a declared jump', 'synthetic, best failed'})),
    'the owner of a cent always the left side': (
        'EngineWalk', '        leftOwns = (Abs(margin - AtEnd(at, pos, v, s, q)) <= mThreshold)\n', '        leftOwns = True\n',
        frozenset({'synthetic, a declared jump', 'a jump just past a dollar that pays first', RECEIPT})),
    'the last legal request of a piece not weighed': (
        'EngineWalk', '        point = EngineLegal_AtOrBelow(limit, found)\n        CandidateOn point, found, pos, limit\n', '',
        frozenset({'best failed at the last request of a piece'})),
    'the first legal request of a piece not weighed': (
        'EngineWalk', '        point = EngineLegal_NextAbove(pos, found)\n        CandidateOn point, found, pos, limit\n', '',
        frozenset({'a best-failed candidate off its piece', 'best failed at the last request of a piece',
                   'best failed past a drop at a knot', 'synthetic, a declared jump', 'synthetic, best failed'})),
    'the listed points of a piece not weighed': ('EngineWalk', '            AddCandidate EngineLegal_Point(index + 1)\n', '',
                                                 frozenset({'a best-failed candidate off its piece', RECEIPT})),
    # The review of K-5c: three boundaries of the edge cents the walks above did not hold, each with its constructed
    # walk (the owner test at exactly the threshold, the order of the prediction's sums, the jump's lowest cent).
    'the owner of a cent strict at the threshold': (
        'EngineWalk', '        leftOwns = (Abs(margin - AtEnd(at, pos, v, s, q)) <= mThreshold)\n',
        '        leftOwns = (Abs(margin - AtEnd(at, pos, v, s, q)) < mThreshold)\n',
        frozenset({'a cent owned at exactly the threshold'})),
    "the prediction at a piece's end summed in another order": (
        'EngineWalk', '    AtEnd = (v + s * t) + (q * t) * t', '    AtEnd = v + (s * t + (q * t) * t)',
        frozenset({'a cent owned by one rounding of the prediction'})),
    "a jump's lowest cent read with the left side owning it": (
        'EngineWalk', 'EngineLegal_EdgePair mPendingEnd, False, cent, hasCent, lowest, other',
        'EngineLegal_EdgePair mPendingEnd, True, cent, hasCent, lowest, other',
        frozenset({'a jump just past a dollar that pays first', 'synthetic, a declared jump', RECEIPT})),
}
# The K-5c mutants beyond design section 9's list (eleven: three from the review of K-5c), named.
K5C_BEYOND_DESIGN = frozenset({'a chained comparison in best failed (CandidateOn)',
                               'the local quote at a judged end taken again', 'best failed without its check inside a piece',
                               'the turn of a piece that bends down not weighed', 'the owner of a cent always the left side',
                               'the last legal request of a piece not weighed',
                               'the first legal request of a piece not weighed',
                               'the listed points of a piece not weighed', 'the owner of a cent strict at the threshold',
                               "the prediction at a piece's end summed in another order",
                               "a jump's lowest cent read with the left side owning it"})
# The mutants of the quote seam's K-4 side, on a sentinel subset of the funding walks (every 20th): the allocation
# readers (design section 0, item 2) and the Roth access layers of the walk's transport (item 5).
FUNDING_MUTANTS: dict[str, tuple[str, str, str, frozenset[str]]] = {
    'the allocation facts read out of place': ('EngineWalk', '        YearFact = EngineQuote_Allocation(which)',
                                               '        YearFact = EngineQuote_Allocation(QA_ROTH + 1 - which)',
                                               frozenset({'funding', 'convert', RECEIPT})),
    'the Roth access layers dropped': ('EngineWalk', 'YearFact(QA_ROTH), limits, layers, points)',
                                       'YearFact(QA_ROTH), limits, 0, points)', frozenset({'funding'})),
    'broker low read as broker high': ('EngineQuote', '        EngineQuote_Allocation = mBrokerLow\n',
                                       '        EngineQuote_Allocation = mBrokerHigh\n', frozenset({'funding'})),
    # The review of K-5b: the convert flag the walk gives K-4's plain quote, held by the convert walks.
    'the plain quote priced without convert': ('EngineWalk', '    WalkPlain = EngineQuote_Plain(draw, mConvert)',
                                               '    WalkPlain = EngineQuote_Plain(draw, False)',
                                               frozenset({'convert', RECEIPT})),
}
# The receipt counts a mutant must give besides the walks it moves: a draw Python never priced is a replay miss
# (TABLE_MISS, 20727), counted, and the walk ends with that fault.
TABLE_MUTANT_RECEIPTS = {'the listed points from the second': {'lookup_misses': 1, 'fault': 2},
                         'a SignedZero refusal removed from the walk count': {'walk_signed_zero': 0, 'refused': 2}}
FUNDING_SENTINEL_EVERY = 20
# Design section 9's walk mutants not seeded on the walks, each with its reason.
WALK_EXCLUDED = {
    'one root only': 'seeded by K-5b1 on the root probes (WALK_MUTANTS)',
}
# Why each equivalent walk mutant cannot be told apart, and the test that holds it where one can.
WALK_EQUIVALENT = {
    'Min for PyMin at end (capacity kept on a tie)': 'the end of a piece is formed only after WalkPass has found capacity '
                                                     'above M >= -0.0, so a tie is between two equal positive doubles, '
                                                     'whose bits are the same whichever is kept',
    'a non-short-circuit Or in ConfirmPaying (the request below priced before its test)': (
        'ConfirmPaying is never asked without a legal request below (test_found_is_never_asked_without_a_request_below): '
        'M is in the legal set and a request at M never pays, since zero failed'),
    'a chained comparison in best failed (CandidateOn)': (
        'VBA reads pos < point <= limit as (pos < point) <= limit, a Boolean (-1 or 0) against limit >= 0, so the mutant '
        'adds every request found; each one outside (pos, end + near] is M (best failed starts there) or the first or '
        'last request of the piece it lies on, a candidate already, so the set of candidates is the same; vba_lint rule '
        '24 finds the form (test_each_chained_comparison_mutant_is_a_lint_finding)'),
}
# The regression cases of design 5, test 2, by name: the kept seeds of walk_seeds.json, the seeds of the first and
# second batch that each walk fix was found on, and the five controls.
REGRESSION_SEEDS = export.REGRESSION_SEEDS
# Each red test, the mode it runs first and the unit that removes its marker, which the harness names in its refusal
# ("is not built yet (unit K-5d)"): the table and funding modes run walks from K-5b; a run that counts no walks (the
# seeds, the margins, the recorded years, the controls) is refused naming its unit.
RED = {
    'test_red_until_k5d_the_vba_walk_equals_python_on_the_seeded_cases': ('funding', 'K-5d'),
    'test_red_until_k5d_every_walk_regression_case_equals_python_by_hex': ('funding', 'K-5d'),
    'test_red_until_k5d_the_vba_walk_on_every_recorded_year': ('funding', 'K-5d'),
    'test_red_until_k5f_the_chained_leg_equals_python_on_every_population': ('base', 'K-5f'),
    'test_red_until_k5f_a_planted_identity_fault_ends_the_run_failed': ('base', 'K-5f'),
    'test_red_until_k5d_the_hand_priced_controls_equal_python': ('funding', 'K-5d'),
}
# The seeded mutants of K-5a1 (85 to 103 s of Calc on the Mac, so they run every time): module, text replaced (once),
# its replacement, and the probe checks whose answers must differ; an empty set is an equivalent mutant, with the
# reason. Of design section 9's list three apply here; the rest are owned by K-5a2 to K-5f (and test_vba_lint).
MUTANTS: dict[str, tuple[str, str, str, frozenset[str]]] = {
    'Ulp capped at 2^60': ('EngineMath', 'Do While p <= x * 0.5', 'Do While p <= x * 0.5 And p < 1E+18',
                           frozenset({'Ulp'})),
    'Ulp doubles before its test (overflow)': ('EngineMath', 'Do While p <= x * 0.5', 'Do While p * 2 <= x',
                                               frozenset({'Ulp'})),
    'Ulp without its domain check': ('EngineMath', 'If Not (x >= 1) Then Fault', "If False Then Fault",
                                     frozenset({'Ulp domain'})),
    'a plain sum for the compensated one': ('EngineMath', 'If carried <> 0 Then total = total + carried', "",
                                            frozenset({'compensated sum'})),
    'the sum starts from its first term': ('EngineMath', '    total = 0\n    carried = 0\n    For k = first To last',
                                           '    total = values(first)\n    carried = 0\n    For k = first + 1 To last',
                                           frozenset({'compensated sum'})),
    'the correction added even when zero': ('EngineMath', 'If carried <> 0 Then total = total + carried',
                                            'total = total + carried', frozenset()),
    'Abs(total) > Abs(x) for >=': ('EngineMath', 'If Abs(total) >= Abs(x) Then', 'If Abs(total) > Abs(x) Then',
                                   frozenset()),
    'a compensated accumulate': ('EngineMath', 'totals(k) = totals(k - 1) + values(k)',
                                 'totals(k) = EngineMath_Sum(values, first, k)', frozenset({'plain accumulate'})),
    'the first running sum from 0.0': ('EngineMath', 'totals(first) = values(first)', 'totals(first) = 0 + values(first)',
                                       frozenset({'plain accumulate'})),
    'Fix for Int in the host probe': ('ParityFunding', 'Emit Int(operands(1))', 'Emit Fix(operands(1))',
                                      frozenset({'Int is floor near 2^52'})),
    'the product error left to the host': ('EngineLegal', 'e = x2 * y2 - (((p - x1 * y1) - x2 * y1) - x1 * y2)',
                                           'e = x * y - p', frozenset({'product error term'})),
}
# Why each equivalent mutant cannot be told apart, so it is not a gap.
EQUIVALENT = {
    'the correction added even when zero': 'the total is never -0.0 (it starts at +0 and a sum of doubles is -0 only '
                                           'when both are -0), and t + 0 = t, t + -0 = t for every other t',
    'Abs(total) > Abs(x) for >=': 'when |total| = |x| the sum is exact and both branches add (+0)',
}
# The seeded mutants of K-5a2 (design section 9: exact cents, the legal set, port hazards, host and domain; about
# 1.6 s of Calc each), run on the constructed probes of their part, with the probe checks each must move; an empty set
# is an equivalent mutant, with the reason. Five are beyond the design's list, named in BEYOND_DESIGN.
CENT = 'EngineLegal'
CENT_MUTANTS: dict[str, tuple[str, str, str, frozenset[str]]] = {
    'the plain distance test (design 4.6)': (
        CENT, '    If sign <= 0 Then\n        found = True', '    If Abs(at - c) <= near Then\n        found = True',
        frozenset({'CentOf branch and bound', 'CentOf plain test wrong', 'CentOf rounding tie'})),
    'round half up for half even': (CENT, 'ElseIf n - 2 * Int(n / 2) = 0 Then', 'ElseIf False Then',
                                    frozenset({'CentOf rounding tie', 'CentOf ulps off a cent'})),
    'Int(at * 100) without the two-product': (
        CENT, '    EngineLegal_TwoProduct at, 100, p, e\n    If p > mCentLimit Then Fault',
        '    p = at * 100\n    e = 0\n    If p > mCentLimit Then Fault',
        frozenset({'CentOf branch and bound', 'CentOf plain test wrong', 'CentOf rounding tie', 'EdgePair',
                   'EdgePair between cents'})),
    'a cent outside [M, C] priced': (CENT, '    If Not (low <= c And c <= high) Then Exit Function\n', '',
                                     frozenset({'CentOf outside the range'})),
    "on a cent only when exact (W3's old rule)": (
        CENT, '    If sign <= 0 Then\n        found = True', '    If g + e = 0 Then\n        found = True',
        frozenset({'CentOf branch and bound', 'CentOf distance boundary', 'CentOf rounding tie',
                   'CentOf ulps off a cent'})),
    'a floor without the exact error': (CENT, '    If n = p Then\n        If e < 0 Then n = n - 1\n    End If\n', '',
                                        frozenset({'EdgePair', 'EdgePair between cents'})),
    'RefuseLarge with >=': (CENT, '    If p > mCentLimit Then\n        EngineLegal_RefuseLarge = True',
                            '    If p >= mCentLimit Then\n        EngineLegal_RefuseLarge = True', frozenset()),
    'RefuseLarge without the 2^40 shortcut': (CENT, '    If capacity < mShortcut Then Exit Function\n',
                                              '    If capacity < 0 Then Exit Function\n', frozenset()),
    'RefuseLarge without the 2^47 shortcut': (
        CENT, '    If capacity >= mLarge Then\n        EngineLegal_RefuseLarge = True\n        Exit Function\n    End If\n',
        '', frozenset({'RefuseLarge'})),
}
SET_MUTANTS: dict[str, tuple[str, str, str, frozenset[str]]] = {
    'duplicate points kept': (CENT, '            If mPoints(index + 1) = point Then Exit Sub\n', '',
                              frozenset({'legal set: out of order', 'legal set: signed zero, -0.0 listed first',
                                         'legal set: signed zero, C = -0.0', 'legal set: signed zero, C > 0'})),
    'a chained comparison in EngineLegal_Add': (
        CENT, '    If mMandatory <= point And point <= mCapacity Then', '    If mMandatory <= point <= mCapacity Then',
        frozenset({'legal set: C below M', 'legal set: out of order', 'legal set: signed zero, C > 0'})),
    'a dollar as M + n': (CENT, '    dollar = -Int(-x)', '    dollar = mMandatory - Int(mMandatory - x)',
                          frozenset({'legal set: a forced distribution off the dollar'})),
    'NextAbove written as Next(x + 1e-9)': (
        CENT, 'Public Function EngineLegal_NextAbove(ByVal x As Double, ByRef found As Boolean) As Double\n',
        'Public Function EngineLegal_NextAbove(ByVal x As Double, ByRef found As Boolean) As Double\n'
        '    EngineLegal_NextAbove = EngineLegal_Next(x + mClose, found)\n    Exit Function\n',
        frozenset({'legal set: C below M', 'legal set: a forced distribution off the dollar', 'legal set: a large scale',
                   'legal set: out of order', 'legal set: past 16 points', 'legal set: signed zero, -0.0 listed first',
                   'legal set: signed zero, C = -0.0', 'legal set: signed zero, C > 0'})),
    'max for PyMax in Below (the first of equal requests not kept)': (
        CENT, '    index = CountBelow(r)\n    If index >= 1 Then best = PyMax(best, mPoints(index))',
        '    index = CountBelow(r)\n    If index >= 1 Then best = PyMax(mPoints(index), best)',
        frozenset({'legal set: signed zero, -0.0 listed first', 'legal set: signed zero, C = -0.0',
                   'legal set: signed zero, C > 0'})),
    'a Roth layer dropped': (CENT, '        points(2 + k) = PyMin(capacity, traditionalHigh + through(k))',
                             '        points(2 + k) = capacity',
                             frozenset({'exhaustion: amounts off the dollar', 'exhaustion: closeness and capacity hold',
                                        'exhaustion: layers'})),
    'no capacity hold on a layer end': (CENT, '        points(2 + k) = PyMin(capacity, traditionalHigh + through(k))',
                                        '        points(2 + k) = traditionalHigh + through(k)',
                                        frozenset({'exhaustion: closeness and capacity hold'})),
    'an exhaustion point rounded to the dollar': (CENT, '    points(1) = brokerHigh', '    points(1) = Int(brokerHigh)',
                                                  frozenset({'exhaustion: amounts off the dollar'})),
    'the closeness fixed at 1e-9': (CENT, '        closeness = PyMax(mClose, 8 * EngineMath_Ulp(capacity))',
                                    '        closeness = mClose', frozenset({'exhaustion: closeness and capacity hold'})),
}
EQUIVALENT.update({
    'RefuseLarge with >=': 'no double C has 100 C in [2^53 - 1/2, 2^53], where p = 2^53 and the error is not positive '
                           '(test_refuse_large_with_at_least_is_equivalent_on_every_double_near_the_limit)',
    'RefuseLarge without the 2^40 shortcut': 'equivalent on every compared output: below 2^40, 100 C stays below 2^53 '
                                              'either way, so the answer cannot move, and the error term the shortcut '
                                              'keeps from going subnormal is never compared or exported; its place is '
                                              'held by test_refuse_large_forms_no_product_below_the_shortcut',
})
BEYOND_DESIGN = frozenset({'a floor without the exact error', 'RefuseLarge without the 2^47 shortcut',
                           'max for PyMax in Below (the first of equal requests not kept)',
                           'no capacity hold on a layer end', 'the closeness fixed at 1e-9'})
# Design section 9's mutants of this part not seeded here, each with its reason.
CENT_EXCLUDED = {
    'the cent index in a Long': 'Mac only: LibreOffice returns a Double past 2^31 (port rule 5); for the Mac driver',
    "the knot's double priced in place of the cent": 'the walk prices the cents (Edges): seeded on the walks by K-5c '
                                                     '(TABLE_MUTANTS)',
    'Min in place of PyMin at end': 'the piece end is the walk\'s (Walk_Run): unit K-5b',
    'an edge as M + cents': 'the edges are the walk\'s (Edges, from EdgePair): seeded on the walks by K-5c '
                            '(TABLE_MUTANTS)',
}
# The seeded mutants of K-5b1, on the constructed walk probes, with the checks each must move.
WALK_MUTANTS: dict[str, tuple[str, str, str, frozenset[str]]] = {
    'the SignedZero refusal not reported to the walk': (
        'EngineSchedule', '    signedZero = (mStatus = QS_SIGNED_ZERO)\n', '    signedZero = False\n',
        frozenset({'root: signed zero slope', 'root: status kept'})),
    'one root of the piece (the second dropped)': (
        'EngineSchedule', '    If second > after Then\n        If Not found Or second < FirstRootAfter',
        '    If False Then\n        If Not found Or second < FirstRootAfter',
        frozenset({'root: two roots', 'root: cancellation', 'root: large scale', 'root: status kept'})),
    'the threshold branch at 2^30 taken with <=': (
        'EngineWalk', '    If size < THRESHOLD_BRANCH Then', '    If size <= THRESHOLD_BRANCH Then',
        frozenset({'reprice threshold', 'reprice threshold: negative scale'})),
    'the threshold fixed at REPRICE': (
        'EngineWalk', 'PyMax(reprice, REPRICE_ULPS * EngineMath_Ulp(size))', 'reprice',
        frozenset({'reprice threshold', 'reprice threshold: negative scale'})),
    'max for PyMax in the year scale (the first of equal sizes not kept)': (
        'EngineWalk', 'PyMax(PyMax(capacity, Abs(cashIncome)), Abs(requiredSpending))',
        'PyMax(Abs(requiredSpending), PyMax(Abs(cashIncome), capacity))', frozenset({'year scale'})),
    'the size of cash income taken as its value': (
        'EngineWalk', 'PyMax(capacity, Abs(cashIncome))', 'PyMax(capacity, cashIncome)', frozenset({'year scale'})),
    'a status class off by one': (
        'EngineSchedule', 'status >= QS_SALE_RANGE And status <= QS_TAKEOVER_ORDER',
        'status >= QS_SALE_RANGE And status < QS_TAKEOVER_ORDER', frozenset({'status class'})),
    'a step budget of 601': ('EngineWalk', 'STEP_BUDGET As Long = 600', 'STEP_BUDGET As Long = 601',
                             frozenset({'walk constants', 'walk constant'})),
    'the quote\'s status not restored after the walk\'s root': (
        'EngineSchedule', '    signedZero = (mStatus = QS_SIGNED_ZERO)\n    mStatus = held\n',
        '    signedZero = (mStatus = QS_SIGNED_ZERO)\n', frozenset({'root: signed zero slope', 'root: status kept'})),
    'the quote\'s status not cleared before the walk\'s root': (
        'EngineSchedule', '    held = mStatus\n    mStatus = QS_PRICED\n', '    held = mStatus\n',
        frozenset({'root: status kept'})),
    'the threshold of a negative scale taken from its value, not its size': (
        'EngineWalk', '    size = Abs(scale)\n', '    size = scale\n', frozenset({'reprice threshold: negative scale'})),
    'an unnumbered walk constant answered with the step budget': (
        'EngineWalk', '        WalkFault "no such constant."\n', '        EngineWalk_Constant = CDbl(STEP_BUDGET)\n',
        frozenset({'walk constant'})),
}
# The counts each red test's manifest carries, for the refusal check.
RED_COUNTS: dict[str, dict[str, int]] = {
    'test_red_until_k5d_the_vba_walk_equals_python_on_the_seeded_cases': {'seeds': 10000, 'first': 0},
    'test_red_until_k5d_every_walk_regression_case_equals_python_by_hex': {'regression': 46},
    'test_red_until_k5d_the_vba_walk_on_every_recorded_year': {'recorded': 2169, 'constructed': 303},
    'test_red_until_k5f_the_chained_leg_equals_python_on_every_population': {'households': 130},
    'test_red_until_k5f_a_planted_identity_fault_ends_the_run_failed': {'plant_identity': 6},
    'test_red_until_k5d_the_hand_priced_controls_equal_python': {'controls': 1},
}
TIMES: dict[str, float] = {}
SKIPPED: list[str] = []


class HostDidNotFinish(Exception):
    """A red test's host run timed out or had no ``soffice``. ``tearDown`` fails or skips the test."""


class NotBuiltYet(Exception):
    """The harness refused a mode or an op by name: "is not built yet (unit K-5x)", the unit that builds it."""


def red(test: Callable[[RedCase], None]) -> Callable[[RedCase], None]:
    """Hold an end-state test red. Its expected failure is a part not built yet (named by its unit), an end-state
    assertion not met yet, or a file a later unit writes (a run's output, the hand-priced controls, the Python
    identities module); any other error is kept for ``tearDown``, which fails it."""
    @wraps(test)
    def marked(self: RedCase) -> None:
        try:
            test(self)
        except Exception as error:
            if not (isinstance(error, (AssertionError, NotBuiltYet, HostDidNotFinish))
                    or (isinstance(error, ModuleNotFoundError) and error.name == 'engine_identities')
                    or (isinstance(error, FileNotFoundError)
                        and ((path := Path(str(error.filename))).parent == self.folder or path == CONTROLS))):
                self.not_red = f'{type(error).__name__}: {error}'
            raise
    return expectedFailure(marked)


class RedCase(TestCase):
    """A case holding red tests: ``tearDown`` fails a red test that failed for a reason other than its own."""

    folder: Path = Path()
    not_red: str | None = None

    def tearDown(self) -> None:
        """Fail a red test whose failure was not its own."""
        if self.not_red is not None:
            self.fail(f'A red test failed for a reason other than its own: {self.not_red}')


def counts_in(path: Path) -> dict[str, int]:
    """A file of ``name count`` lines; a name written twice is refused."""
    rows = [row.split(' ') for row in path.read_text(encoding='ascii').splitlines()]
    if any(len(row) != 2 for row in rows) or len({row[0] for row in rows}) != len(rows):
        raise ValueError(f'{path.name} is not one "name count" line per name.')
    return {name: int(count) for name, count in rows}


def held_constants(pattern: str, path: Path = HARNESS) -> dict[str, str]:
    """The private constants of a module (ParityFunding.bas unless named) whose names match ``pattern``, by name."""
    text = path.read_text(encoding='ascii')
    return dict(re.findall(rf'^Private Const ({pattern}) As \w+ = (\S+)$', text, re.MULTILINE))


def shortcut_before_product(source: str) -> bool:
    """Whether ``EngineLegal_RefuseLarge`` returns below 2^40 before it forms the product by 100 (no subnormal error
    term for a subnormal capacity)."""
    body = source.split('Public Function EngineLegal_RefuseLarge(', 1)[1].split('End Function', 1)[0]
    shortcut = body.find('    If capacity < mShortcut Then Exit Function\n')
    return 0 <= shortcut < body.find('EngineLegal_TwoProduct')


def table_setters(sources: dict[str, str]) -> list[str]:
    """The packaged modules that call the table seam's entries, and the lines of EngineWalk that set its flag other
    than EngineWalk_UseTable's one (design 6.1, ruling Q4: only the harness sets the table)."""
    found = [name for name, text in sources.items()
             if name != 'EngineWalk' and re.search(r'\bEngineWalk_(UseTable|TableFact|TableEntry)\b', text)]
    return found + [f'EngineWalk: {line.strip()}' for line in sources['EngineWalk'].splitlines()
                    if re.match(r'\s*mTable\s*=', line) and line.strip() != 'mTable = useTable']


def walk_end(found: export.Walk) -> tuple[object, ...]:
    """How a walk ended in Python, as CONSTRUCTED holds it: a selection's draw and lower request, a review's rule and
    site, a refusal's or a fault's code."""
    field = {name.split('!', 1)[1]: number for number, name in enumerate(WALK_FIELDS, 1)}
    rows = dict(found.rows)
    end = {code: name for name, code in export.WALK_END.items()}[int(rows[(0, field['end'])])]
    code = int(rows[(0, field['code'])])
    if end == 'selected':
        return end, rows[(0, field['draw'])], rows[(0, field['lower'])]
    if end == 'review':
        return end, {number: name for name, number in export.WALK_RULES.items()}[code], int(rows[(0, field['detail'])])
    return end, code, None


def walk_label(mode: str, found: export.Walk) -> str:
    """The name a walk mutant's expectation uses for a walk: the mode for a funding walk, 'synthetic' (with the part
    K-5c built that it reaches, if any) for a synthetic margin, else the constructed walk's name."""
    if mode == 'funding':
        return 'convert' if found.name.startswith('convert: ') else mode
    if found.name.startswith('synthetic'):
        return f'synthetic, {found.part}' if found.part else 'synthetic'
    return found.name.removeprefix('constructed: ')


def walk_moves(walks: tuple[export.Walk, ...]) -> tuple[Counter[str], Counter[int]]:
    """The 15 counters summed over the walks, and their trace kinds counted."""
    field = {name.split('!', 1)[1]: number for number, name in enumerate(WALK_FIELDS, 1)}
    moved: Counter[str] = Counter()
    kinds: Counter[int] = Counter()
    for found in walks:
        rows = dict(found.rows)
        moved.update({name: int(rows.get((0, field[name]), 0.0)) for name in export.WALK_COUNTERS})
        kinds.update(int(value) for (_, number), value in found.rows if number == field['trace_kind'])
    return moved, kinds


def k5c_moved(walks: tuple[export.Walk, ...]) -> dict[str, int]:
    """What the walks move of the parts K-5c built: the four counters of a declared jump and the edge and best kinds."""
    moved, kinds = walk_moves(walks)
    return {**{name: moved[name] for name in ('edges', 'edges_on_a_cent', 'declared_jumps', 'flat_jumps')},
            'edge': kinds[export.WALK_KINDS['edge']], 'best': kinds[export.WALK_KINDS['best']]}


def tearDownModule() -> None:
    """Print each Calc test's wall-clock time and the skips, so a figure in a description comes from a run."""
    for name, seconds in sorted(TIMES.items()):
        print(f'\n{name}: {seconds:.1f} s', end='')
    print(f'\ntest_engine_funding_parity: {len(SKIPPED)} skipped' + ''.join(f'\n  {reason}' for reason in SKIPPED))


class ProbeSet(TestCase):
    """The probe set and the harness's codes, without LibreOffice."""

    def test_the_harness_holds_the_export_codes_and_the_probe_digest(self) -> None:
        ops = {name[3:].lower(): int(value) for name, value in held_constants(r'OP_\w+').items()}
        self.assertEqual(ops, export.OPS)
        self.assertEqual(held_constants('PROBE_FIELDS_DIGEST'), {'PROBE_FIELDS_DIGEST': f'"{fields_digest(PROBE_FIELDS)}"'})
        self.assertEqual(mode_fields('legal'), PROBE_FIELDS)
        self.assertEqual({name[6:].lower(): int(value) for name, value in held_constants(r'QUERY_\w+').items()},
                         export.QUERIES)
        self.assertEqual(int(held_constants('LEGAL_CONSTANTS')['LEGAL_CONSTANTS']), len(export.CONSTANTS))
        self.assertEqual(held_constants(r'LEGAL_\w+', LEGAL), {'LEGAL_FAULT': str(export.LEGAL_FAULT),
                                                              'LEGAL_REFUSED': str(export.LEGAL_REFUSED)})
        self.assertEqual(int(held_constants('SPLIT_FACTOR', LEGAL)['SPLIT_FACTOR']), 2 ** 27 + 1)
        # The transported closeness is the literal of allocation._layer_knots.
        literal = re.findall(r'close = max\(([^,]+), 8 \* ulp\(a\.capacity\)\)',
                             (ROOT / 'tools' / 'risk_engine' / 'allocation.py').read_text(encoding='utf-8'))
        self.assertEqual([float(text) for text in literal], [export.CLOSENESS])

    def test_every_host_property_has_its_probes(self) -> None:
        checks = Counter(probe.check for probe in export.k5a1_probes())
        self.assertEqual(checks, Counter({
            'product error term': 5, 'no fused multiply-add': 3, 'double rounding (add)': 6, 'double rounding (mul)': 6,
            'Int is floor near 2^52': 8, 'plain subtraction': 2, 'plain comparison': 3, 'Sqr correctly rounded': 7,
            'subnormals kept': 4, 'Ulp': 3072, 'Ulp domain': 7, 'compensated sum': 73, 'plain accumulate': 24}))
        self.assertEqual(sum(checks.values()), PROBES)
        self.assertEqual(len(export.expected_ledger(export.k5a1_probes())), COMPARED)

    def test_the_double_rounding_and_product_probes_show_what_they_claim(self) -> None:
        for probe in export.host_probes():
            if not (probe.check.startswith('double rounding') or probe.check == 'product error term'):
                continue
            with self.subTest(check=probe.check, operands=probe.operands):
                a, b = (Fraction(value) for value in probe.operands)
                if probe.check.startswith('double rounding'):
                    exact = a + b if probe.op == 'add' else a * b
                    self.assertTrue(export.double_rounded(exact))
                    self.assertEqual(Fraction(probe.expected[0]), export.round_bits(exact, 53))
                if probe.check == 'product error term':
                    self.assertEqual(Fraction(probe.operands[0] * probe.operands[1]) + Fraction(probe.expected[0]), a * b)
        self.assertEqual(export.round_bits(Fraction(1) + Fraction(2) ** -53 + Fraction(2) ** -64, 53),
                         1 + Fraction(2) ** -52)

    def test_the_ulp_probes_reach_every_power_and_the_domain(self) -> None:
        probes = export.ulp_probes()
        powers = {math.frexp(probe.operands[0])[1] - 1 for probe in probes
                  if probe.check == 'Ulp' and math.frexp(probe.operands[0])[0] == 0.5}
        self.assertEqual(powers, set(range(1024)))
        self.assertIn(math.ldexp(1.0, 60), [probe.operands[0] for probe in probes])
        self.assertIn(sys.float_info.max, [probe.operands[0] for probe in probes])
        self.assertEqual({probe.status for probe in probes if probe.check == 'Ulp domain'}, {export.MATH_FAULT})

    def test_the_sum_and_accumulate_probes_tell_compensated_from_plain(self) -> None:
        # A plain sum differs from Python's sum() on 22 lists, so a port without compensation is red; a compensated
        # accumulate differs from the plain one on 15 lists, so a port that compensates it is red too.
        sums = export.sum_probes()
        self.assertEqual(sum(bits(export.plain_sum(probe.operands)) != bits(probe.expected[0]) for probe in sums), 22)
        self.assertEqual(min(len(probe.operands) for probe in sums if probe.operands not in ((), (5.0,), (-0.0,))), 3)

        def compensated(terms: tuple[float, ...]) -> tuple[float, ...]:
            return tuple(float(sum(terms[:k])) if k > 1 else terms[0] for k in range(1, len(terms) + 1))

        self.assertEqual(sum(tuple(map(bits, compensated(probe.operands))) != tuple(map(bits, probe.expected))
                             for probe in export.accumulate_probes()), 15)
        self.assertEqual(bits(export.accumulate_probes()[0].expected[0]), bits(-0.0))
        self.assertEqual(bits(next(probe for probe in sums if probe.operands == (-0.0, -0.0, -0.0)).expected[0]),
                         bits(0.0))

    def test_cpython_adds_a_whole_number_int_term_without_compensation(self) -> None:
        # The named limit of EngineMath_Sum: its terms are floats. An int term after the first float is added plainly.
        terms = [1e16, 1.0, -1e16]
        self.assertEqual(sum(terms), 1.0)
        self.assertEqual(sum([1e16, 1, -1e16]), 0.0)

    def test_the_synthetic_margin_pin_is_the_count_test_risk_funding_direct_checks(self) -> None:
        direct = importlib.import_module('test_risk_funding_direct')
        suite = TestSuite(defaultTestLoader.loadTestsFromTestCase(getattr(direct, name))
                          for name in ('LegalSetTests', 'HandPricedTests', 'SmallDomainTests'))
        with patch.object(direct, 'SEEN', Counter()):
            self.assertTrue(suite.run(TestResult()).wasSuccessful())
            self.assertEqual(direct.SEEN['synthetic'], SYNTHETIC)

    def test_the_cent_probes_reach_every_branch_and_population(self) -> None:
        every, population = export.cent_probes(), export.cent_population()
        branches = export.cent_branches(every)
        self.pinned('exact cents', every, population, (CENT_PROBES, CENT_COMPARED, CENT_FAULTS))
        print(f'CentOf branches {dict(sorted(branches.items()))}')
        # Design 4.7: a run where a branch of Lemmas B to E is reached 0 times is refused.
        self.assertEqual({name for name, count in branches.items() if count}, {'small', 'tie', 'outside', 'g = 0',
                                                                              'boundary'})

    def test_the_set_probes_reach_every_population(self) -> None:
        self.pinned('legal set', export.set_probes(), export.set_population(), (SET_PROBES, SET_COMPARED, SET_FAULTS))

    def test_the_walk_probes_reach_every_population(self) -> None:
        every, population = export.walk_probes(), export.walk_population()
        self.pinned('walk', every, population, (WALK_PROBES, WALK_COMPARED, WALK_FAULTS))
        self.assertEqual(len(export.walk_constructed()), WALK_CONSTRUCTED)
        self.assertEqual(Counter(probe.check for probe in population),
                         Counter({'population: root': 4423, 'population: year scale': 1809,
                                  'population: reprice threshold': 1722}))
        # VBA's SignedZero refusals of the root, counted and named: constructed only, none on a population.
        refused = Counter(probe.check for probe in every if probe.op == 'firstroot' and probe.expected[2])
        self.assertEqual(refused, Counter(WALK_REFUSED_ROOTS))
        # The status kept probes ask with a status that is not priced, refused and not (design section 0, item 1).
        kept = [probe for probe in every if probe.check == 'root: status kept']
        self.assertEqual({(probe.operands[4] != 0, probe.expected[2]) for probe in kept},
                         {(True, 0.0), (True, 1.0)})
        # The threshold probes reach both sides of the 2^30 branch, and scales where 8 ulp passes 1e-6.
        scales = [probe.operands[0] for probe in every if probe.op == 'threshold' and not probe.status]
        self.assertTrue(any(scale < export.THRESHOLD_BRANCH for scale in scales))
        self.assertTrue(any(export.reprice_threshold(scale) > export.REPRICE for scale in scales))

    def test_each_quote_status_has_the_class_of_the_exception_python_raises(self) -> None:
        classes = export.status_classes()
        self.assertEqual(sorted(classes), list(range(19)))
        # Priced; nine ValueErrors (1 to 9); seven NeedsReview (10 to 16); NotPorted and SignedZero, VBA's own.
        self.assertEqual([classes[code] for code in range(19)], [0, *[1] * 9, *[2] * 7, 3, 3])
        # NeedsReviewOwned (15) is mixed: Python raises it as a NeedsReview and as a ValueError, by two messages.
        import engine_quote_fixture

        messages = {code: [text for text, number in engine_quote_fixture.STATUS.items() if number == code]
                    for code in export.MIXED_STATUSES}
        self.assertEqual(messages, {15: ['Owned brokerage is priced in exact decimals',
                                         'An owned brokerage sale requires an exact decimal request.']})
        self.assertEqual(classes[15], export.STATUS_CLASS[export.MIXED_STATUSES[15][0]])

    def test_each_walk_mutant_is_named_with_the_checks_it_moves(self) -> None:
        checks = {probe.check for probe in export.walk_constructed()}
        for name, (_, _, _, moved) in WALK_MUTANTS.items():
            self.assertTrue(moved and moved <= checks, name)

    def pinned(self, part: str, every: list[export.Probe], population: list[export.Probe],
               pins: tuple[int, int, dict[int, int]]) -> None:
        """Hold a K-5a2 or K-5b1 probe set to its pins: the years walked, the probes, the values and the faults expected."""
        walked = export.population_calls()[2]
        print(f'\n{part} probes: {len(every)} ({len(every) - len(population)} constructed with the constants), '
              f'{len(export.expected_ledger(every))} values; years walked {dict(walked)}; checks '
              f'{dict(sorted(Counter(probe.check for probe in every).items()))}')
        self.assertEqual(dict(walked), WALKED)
        self.assertEqual((len(every), len(export.expected_ledger(every))), pins[:2])
        self.assertEqual(Counter(probe.status for probe in every if probe.status), Counter(pins[2]))
        # The walk never reaches EngineLegal's faults: no probe the populations give ends in one.
        self.assertEqual([probe.check for probe in population if probe.status], [])

    def test_the_harness_and_the_walk_hold_the_export_codes(self) -> None:
        self.assertEqual(held_constants('WALK_FIELDS_DIGEST'), {'WALK_FIELDS_DIGEST': f'"{fields_digest(WALK_FIELDS)}"'})
        self.assertEqual((mode_fields('table'), mode_fields('funding')), (WALK_FIELDS, WALK_FIELDS))
        names = [field.split('!', 1)[1] for field in WALK_FIELDS]
        places = {f'WF_{name.upper()}': number for number, name in enumerate(names, 1) if name not in export.WALK_COUNTERS}
        places['WF_COUNTER'] = names.index(export.WALK_COUNTERS[0]) + 1
        self.assertEqual({name: int(value) for name, value in held_constants(r'WF_\w+').items()}, places)
        self.assertEqual({name[4:].lower(): int(value) for name, value in held_constants(r'END_\w+').items()},
                         export.WALK_END)
        self.assertEqual({name: int(value) for name, value in held_constants(r'WALK_(?!FIELDS_DIGEST)\w+').items()},
                         {'WALK_NOT_BUILT': export.WALK_NOT_BUILT, 'WALK_COUNTER_TOTAL': len(export.WALK_COUNTERS),
                          'WALK_CONSTANTS': len(export.WALK_CONSTANTS)})
        # Since K-5c no part of the walk is left unbuilt: EngineWalk holds no not-built fault (the harness still counts
        # one apart, expected 0).
        self.assertNotIn('WALK_NOT_BUILT', held_constants(r'\w+', WALK))
        self.assertEqual(int(held_constants('TABLE_FACTS')['TABLE_FACTS']), len(export.WALK_CONSTANTS) + 8)
        walk = {name: int(value) for name, value in held_constants(r'WALK_\w+|TABLE_MISS|YEAR_FACTS', WALK).items()}

        def part(prefix: str) -> dict[str, int]:
            return {name[len(prefix):]: value for name, value in walk.items() if name.startswith(prefix)}

        def upper(name: str) -> str:
            return re.sub(r'(?<!^)(?=[A-Z])', '_', name).upper()

        self.assertEqual(part('WALK_END_'), {name.upper(): code for name, code in export.WALK_END.items()})
        self.assertEqual(part('WALK_RULE_'), {upper(name): code for name, code in export.WALK_RULES.items()})
        self.assertEqual(sorted(part('WALK_DETAIL_').values()), sorted(code for _, code in export.WALK_DETAILS))
        self.assertEqual(sorted(part('WALK_REFUSED_').values()), sorted(export.WALK_REFUSALS.values()))
        kinds = part('WALK_KIND_')
        self.assertEqual(kinds, {name.upper(): export.WALK_KINDS[name.lower()] for name in kinds})
        counters = part('WALK_COUNTER_')
        self.assertEqual(counters, {name: export.WALK_COUNTERS.index(name.lower()) + 1 for name in counters})
        self.assertEqual((walk['WALK_COUNTERS'], walk['TABLE_MISS'], walk['YEAR_FACTS']),
                         (len(export.WALK_COUNTERS), export.TABLE_MISS, 11))
        # The allocation facts EngineQuote_Allocation numbers, in the order of the table header and of Exhaustion.
        allocation = re.findall(r'^Public Const QA_(\w+) As Long = (\d+)$', QUOTE.read_text(encoding='ascii'),
                                re.MULTILINE)
        self.assertEqual(allocation, [(name.upper(), str(number)) for number, name in enumerate(
            ('mandatory', 'broker_low', 'broker_high', 'traditional', 'traditional_high', 'capacity', 'roth'), 1)])

    def test_no_packaged_module_sets_the_table_flag(self) -> None:
        sources = vba_modules.sources(vba_modules.ENGINE)
        self.assertEqual(table_setters(sources), [])
        self.assertRegex(HARNESS.read_text(encoding='ascii'), r'\bEngineWalk_UseTable True\b')
        # The mutants: a packaged module that sets the table, and the walk setting its own flag.
        planted = sources['EngineQuote'].replace('    mLoaded = False\n', '    mLoaded = False\n    EngineWalk_UseTable True\n', 1)
        self.assertEqual(table_setters({**sources, 'EngineQuote': planted}), ['EngineQuote'])
        walk = sources['EngineWalk'].replace('    mConvert = convert\n', '    mConvert = convert\n    mTable = True\n', 1)
        self.assertEqual(table_setters({**sources, 'EngineWalk': walk}), ['EngineWalk: mTable = True'])

    def test_the_table_walks_reach_every_state_of_the_pass(self) -> None:
        walks = export.table_walks()
        synthetic = [found for found in walks if found.name.startswith('synthetic')]
        self.assertEqual(Counter(found.part for found in synthetic), Counter(SYNTHETIC_WALKS))
        self.assertEqual(export.walk_receipt(walks), TABLE_RECEIPT)
        self.assertEqual(len(export.walk_ledger(walks)), TABLE_COMPARED)
        constructed = {found.name.removeprefix('constructed: '): walk_end(found) for found in walks
                       if found.name.startswith('constructed: ')}
        self.assertEqual(constructed, CONSTRUCTED)
        # Every review site but one is reached; the legal request after r not above r (6) is unreachable from a sorted
        # legal set, named here. Each counter the walk moves is moved, and every trace kind is met (K-5c: edge, best).
        sites = {end[2] for end in map(walk_end, walks) if end[0] == 'review'}
        self.assertEqual(set(range(1, 10)) - sites, {6})
        moved, kinds = walk_moves(walks)
        self.assertEqual({name for name in export.WALK_COUNTERS if moved[name]},
                         {'local_quotes', 'plain_quotes', 'pieces', 'near_ties', 'moves_down', 'between_dollars',
                          'edges', 'edges_on_a_cent', 'declared_jumps', 'flat_jumps'})
        self.assertEqual(set(kinds), set(export.WALK_KINDS.values()))
        self.assertEqual(k5c_moved(walks), K5C_MOVED['table'])
        print(f'\ntable walks: {len(walks)} ({len(synthetic)} synthetic, {len(constructed)} constructed), '
              f'{TABLE_COMPARED} values; counters moved {dict(moved)}; trace kinds {dict(sorted(kinds.items()))}')

    def test_the_funding_walks_are_every_no_tax_pass_of_the_populations(self) -> None:
        walks = export.no_tax_walks()
        self.assertEqual(Counter(found.part for found in walks), Counter(FUNDING_WALKS))
        self.assertEqual(k5c_moved(walks), K5C_MOVED['funding'])
        self.assertEqual(export.walk_receipt(walks), FUNDING_RECEIPT)
        self.assertEqual(len(export.walk_ledger(walks)), FUNDING_COMPARED)
        # Roth access reaches the walk on its transport line (design section 0, item 5): four layers on all but two.
        self.assertEqual(Counter(len(found.header) - 1 for found in walks), Counter({4: 1106, 1: 1, 0: 1}))
        # Most walks that reach no part K-5c built stop at zero (a trace of one step), so they say little past it.
        trace = WALK_FIELDS.index('Walk!trace') + 1
        past = Counter('at zero' if dict(found.rows)[(0, trace)] == 1.0 else 'further' for found in export.core(walks))
        self.assertEqual(past, Counter(FUNDING_PAST_ZERO))
        print(f'\nfunding walks: {len(walks)} no-tax passes ({Counter(found.name.split(" ")[0] for found in walks)}), '
              f'{FUNDING_COMPARED} values')

    def test_the_convert_walks_are_in_the_core_and_convert_decides_a_plain_answer(self) -> None:
        walks = export.convert_walks()
        self.assertEqual(export.walk_receipt(walks), CONVERT_RECEIPT)
        self.assertEqual(len(export.walk_ledger(walks)), CONVERT_COMPARED)
        self.assertEqual([(found.part, found.signed_zero) for found in walks], [('', False)] * len(walks))
        field = {name.split('!', 1)[1]: number for number, name in enumerate(WALK_FIELDS, 1)}
        self.assertEqual({dict(found.rows)[(0, field['convert'])] for found in walks}, {1.0})
        self.assertEqual(export.convert_decided(), CONVERT_DECIDED)

    def test_found_is_never_asked_without_a_request_below(self) -> None:
        # Holds the equivalent mutant of ConfirmPaying's nested test (Python's found) on every walk the table and
        # funding runs give. The export counts each pass's asks as it records the pass, so the count does not depend on
        # which walks earlier tests left cached (a recorder around a second build saw fewer passes).
        table, funding_walks = export.table_walks(), export.no_tax_walks()
        asked = (sum(found.found_asked for found in table), sum(found.found_asked for found in funding_walks))
        self.assertEqual(asked, (128, 350))
        self.assertEqual(sum(found.found_without_below for found in (*table, *funding_walks)), 0)
        print(f'\nfound asked {asked[0]} times on the table walks and {asked[1]} on the funding walks, never without a '
              f'legal request below')

    def test_each_walk_mutant_is_named_with_the_walks_it_moves(self) -> None:
        sources = vba_modules.sources(vba_modules.ENGINE)
        labels = {walk_label('table', found) for found in export.table_walks()} | {RECEIPT}
        for table, allowed in ((TABLE_MUTANTS, labels), (FUNDING_MUTANTS, {'funding', 'convert', RECEIPT})):
            for name, (module, old, _, moved) in table.items():
                with self.subTest(mutant=name):
                    self.assertEqual(sources[module].count(old), 1)
                    self.assertLessEqual(moved, allowed)
                    self.assertEqual(not moved, name in WALK_EQUIVALENT)
        self.assertEqual(set(WALK_EQUIVALENT) - set(TABLE_MUTANTS) - set(FUNDING_MUTANTS), set())
        # Section 9's walk mutants: K-5b's (24 on the table walks, thirteen beyond the design) and K-5c's (21: ten of
        # the design, the two of CENT_EXCLUDED it owns among them, and eleven beyond it) seeded here; one named with its
        # owner.
        self.assertEqual((len(TABLE_MUTANTS), len(FUNDING_MUTANTS), len(WALK_EXCLUDED)), (45, 4, 1))
        self.assertEqual(len(K5C_BEYOND_DESIGN), 11)
        self.assertLessEqual(K5C_BEYOND_DESIGN, set(TABLE_MUTANTS))
        self.assertLessEqual({name for name, reason in CENT_EXCLUDED.items() if 'TABLE_MUTANTS' in reason},
                             set(TABLE_MUTANTS))
        self.assertLessEqual(set(TABLE_MUTANT_RECEIPTS), set(TABLE_MUTANTS))
        self.assertEqual(set(TABLE_MUTANTS) & set(WALK_EXCLUDED), set())

    def test_the_plain_distance_probes_are_where_the_plain_test_is_wrong(self) -> None:
        wrong = [probe for probe in export.cent_constructed() if probe.check == 'CentOf plain test wrong']
        self.assertEqual(len(wrong), 6)
        for probe in wrong:
            at, near, low, high = probe.operands
            cent = export.cent_of(at, near, low, high)
            plain = abs(at - round(Fraction(at) * 100) / 100) <= near
            self.assertNotEqual(plain, cent is not None, probe.operands)

    def test_refuse_large_with_at_least_is_equivalent_on_every_double_near_the_limit(self) -> None:
        # p = fl(100 C) = 2^53 with a nonpositive error needs 100 C in [2^53 - 1/2, 2^53]: no double C is there.
        at = export.ulps_off(export.LARGEST_ADMITTED, -4096)
        reached = 0
        for _ in range(8193):
            if at * 100 == export.CENT_LIMIT:
                reached += 1
                self.assertGreater(Fraction(at) * 100, export.CENT_LIMIT)
            at = math.nextafter(at, math.inf)
        self.assertGreater(reached, 0)

    def test_refuse_large_forms_no_product_below_the_shortcut(self) -> None:
        # The 2^40 shortcut changes no compared output (EQUIVALENT), so its place is held here: the test comes
        # before the two-product, and the mutant that drops it fails this check.
        _, old, new, _ = CENT_MUTANTS['RefuseLarge without the 2^40 shortcut']
        source = LEGAL.read_text(encoding='ascii')
        self.assertTrue(shortcut_before_product(source))
        self.assertFalse(shortcut_before_product(source.replace(old, new)))

    def test_each_time_limit_is_its_measurement_times_the_hosted_factor_plus_half(self) -> None:
        # Each limit is the measured LibreOffice time on the Mac, times 1.7 hosted, plus 50%, rounded up to 10 s.
        for measured, limit in ((PROBE_MEASURED, PROBE_LIMIT), (CENT_MEASURED, CENT_LIMIT),
                                (SET_MEASURED, SET_LIMIT), (WALK_MEASURED, WALK_LIMIT), (TABLE_MEASURED, TABLE_LIMIT),
                                (FUNDING_MEASURED, FUNDING_LIMIT)):
            self.assertEqual(limit, math.ceil(Fraction(str(measured)) * Fraction('2.55') / 10) * 10, measured)

    def test_each_equivalent_mutant_of_k5a2_names_the_test_that_holds_it(self) -> None:
        tests = {name for name in dir(ProbeSet) if name.startswith('test_')}
        for name in set(EQUIVALENT) - set(MUTANTS):
            self.assertTrue(set(re.findall(r'test_\w+', EQUIVALENT[name])) & tests, name)

    def test_each_chained_comparison_mutant_is_a_lint_finding(self) -> None:
        for name, (module, old, new, _) in (('a chained comparison in EngineLegal_Add',
                                              SET_MUTANTS['a chained comparison in EngineLegal_Add']),
                                             ('a chained comparison in best failed (CandidateOn)',
                                              TABLE_MUTANTS['a chained comparison in best failed (CandidateOn)'])):
            with self.subTest(mutant=name):
                listed = next(found for found in vba_modules.ENGINE if found.name == module)
                source = listed.path.read_text(encoding='ascii')
                self.assertEqual([finding.rule for finding in vba_lint.lint_module(listed, source)], [])
                self.assertEqual([finding.rule for finding in vba_lint.lint_module(listed, source.replace(old, new))],
                                 ['24'])

    def test_every_mutant_of_the_design_is_seeded_or_excluded_by_name(self) -> None:
        seeded = {**CENT_MUTANTS, **SET_MUTANTS}
        self.assertEqual((len(CENT_MUTANTS), len(SET_MUTANTS), len(CENT_EXCLUDED), len(BEYOND_DESIGN)), (9, 9, 4, 5))
        self.assertEqual(len(set(seeded) | set(CENT_EXCLUDED)), 22)
        # Section 9 names 17 mutants for K-5a2's part: 13 seeded, 4 excluded by name; 5 more are seeded beyond it.
        self.assertEqual(len(set(seeded) - BEYOND_DESIGN), 13)
        self.assertLessEqual(BEYOND_DESIGN, set(seeded))
        self.assertEqual({name for name, (*_, moved) in seeded.items() if not moved}, set(EQUIVALENT) - set(MUTANTS))

    def test_the_checker_names_a_one_ulp_change(self) -> None:
        with TemporaryDirectory() as directory:
            folder = Path(directory)
            export.write_probes(folder, export.k5a1_probes())
            rows, _ = read_ledger(folder / 'expected.txt', PROBE_FIELDS)
            key = next(key for key, value in rows.items() if key[3] == 2 and value != 0.0)
            write_ledger(folder / 'actual.txt', {**rows, key: math.nextafter(rows[key], math.inf)})
            report = parity.compare(folder / 'expected.txt', folder / 'actual.txt', PROBE_FIELDS, subnormal_allowed=True)
            self.assertEqual((report.differing, report.first[0].year), (1, key[2]))


class FundingInLibreOffice(RedCase):
    """The funding harness beside the kernel modules in headless LibreOffice, one process at a time."""

    created: parity.Outcome
    profile: Path
    folder: Path
    did_not_finish: parity.Outcome | None = None
    started: float = 0.0

    @classmethod
    def setUpClass(cls) -> None:
        scratch = TemporaryDirectory(prefix='engine-funding-')
        cls.addClassCleanup(scratch.cleanup)
        cls.profile = Path(scratch.name).resolve() / 'profile'
        cls.folder = Path(scratch.name).resolve() / 'fixture'
        started = time.monotonic()
        cls.created = parity.create_profile(cls.profile)
        if cls.created.status == 'done':
            parity.install_profile(cls.profile, parity.loader_sources())
        TIMES['profile (created and installed)'] = time.monotonic() - started

    def setUp(self) -> None:
        self.did_not_finish = None
        self.started = time.monotonic()
        self.settled(self.created)

    def tearDown(self) -> None:
        TIMES[self.id().rpartition('.')[2]] = time.monotonic() - self.started
        # Outside the expected-failure marker: a red test whose host run did not finish is failed or skipped here.
        if self.did_not_finish is not None:
            self.settled(self.did_not_finish)
        super().tearDown()

    def settled(self, outcome: parity.Outcome) -> None:
        """Apply the fail-not-skip rule to an outcome that should have been ``done``."""
        verdict, reason = parity.settle(outcome, required=parity.calc_required())
        if verdict == 'fail':
            self.fail(reason)
        if verdict == 'skip':
            SKIPPED.append(f'{self.id()}: {reason}')
            self.skipTest(reason)

    def run_mode(self, mode: str, counts: dict[str, int] | None = None, *, limit: float = 60.0) -> parity.Outcome:
        """Run ParityFunding on the fixture folder; a manifest is written first unless the caller wrote one."""
        self.folder.mkdir(parents=True, exist_ok=True)
        if mode != 'legal' or counts is not None:
            write_manifest(self.folder, Manifest(mode, fields_digest(mode_fields(mode)), counts or {}))
        return parity.run_macro(self.profile, ENTRY, {parity.FOLDER_VARIABLE: str(self.folder)},
                                done=self.folder / 'done.txt', limit=limit, started=self.folder / 'started.txt')

    def built(self, mode: str, counts: dict[str, int] | None = None, *, limit: float = 60.0,
              failing: str = '$^') -> parity.Outcome:
        """Run one mode to ``done`` (or ``failed`` as ``failing`` matches). A run that did not finish goes to
        ``tearDown``, a refusal by name is NotBuiltYet, and any other end fails the test outside its red marker."""
        outcome = self.run_mode(mode, counts, limit=limit)
        if outcome.status in ('timeout', 'missing'):
            self.did_not_finish = outcome
            raise HostDidNotFinish(f'{outcome.status}: {outcome.detail}')
        unit = RED.get(self._testMethodName, ('', None))[1]
        if outcome.status == 'failed' and unit and f'is not built yet (unit {unit})' in outcome.detail:
            raise NotBuiltYet(outcome.detail)
        if (outcome.status, outcome.detail) != ('done', '') and not re.match(failing, outcome.detail):
            self.not_red = f'{mode} ended {outcome.status}: {outcome.detail}'
            raise RuntimeError(self.not_red)
        return outcome

    def test_host_probes_ulp_sum_and_accumulate_equal_python(self) -> None:
        probes = export.k5a1_probes()
        export.write_probes(self.folder, probes)
        outcome = self.built('legal', limit=PROBE_LIMIT)
        self.assertEqual((self.folder / 'answered.txt').read_text(encoding='ascii').strip(), str(PROBES))
        report = parity.compare(self.folder / 'expected.txt', self.folder / 'actual.txt', PROBE_FIELDS,
                                subnormal_allowed=True)
        names = {number: probe.check for number, probe in enumerate(probes, 1)}
        self.assertTrue(report.exact, report.summary() + ''.join(
            f'\n  {names[d.year]} (probe {d.year}, output {d.policy}): {d.expected} != {d.actual}' for d in report.first))
        self.assertEqual((report.compared, report.differing, report.subnormal), (COMPARED, 0, SUBNORMAL))
        print(f'\nlegal probes: {PROBES} probes in {outcome.seconds:.1f} s of LibreOffice, {report.compared} values equal by hex '
              f'({report.subnormal} subnormal, named: {", ".join(report.first_subnormal)}); by check: '
              + ', '.join(f'{name} {count}' for name, count in sorted(Counter(names.values()).items())))

    def test_each_red_run_fails_only_because_it_is_not_built(self) -> None:
        # Each red test's run is refused naming the unit that removes its marker; audit and paths name K-5f.
        runs = [(mode, unit, RED_COUNTS[test]) for test, (mode, unit) in sorted(RED.items())]
        runs += [('audit', 'K-5f', {}), ('paths', 'K-5f', {})]
        for mode, unit, counts in runs:
            with self.subTest(mode=mode, counts=counts):
                outcome = self.run_mode(mode, counts)
                if outcome.status in ('timeout', 'missing'):
                    self.settled(outcome)
                what = f'{mode} without walks' if mode in ('table', 'funding') else mode
                self.assertEqual((outcome.status, outcome.detail), (
                    'failed', f'Error 20708: Parity mode {what} is not built yet (unit {unit}). (probe 0)'))
        self.assertEqual(set(RED_COUNTS), set(RED))

    def test_each_seeded_mutant_ends_as_the_table_says(self) -> None:
        self.mutants(export.k5a1_probes(), MUTANTS)

    def test_each_exact_cent_mutant_ends_as_the_table_says(self) -> None:
        self.mutants([export.constants_probe(), *export.cent_constructed()], CENT_MUTANTS)

    def test_each_legal_set_mutant_ends_as_the_table_says(self) -> None:
        self.mutants([export.constants_probe(), *export.set_constructed()], SET_MUTANTS)

    def mutants(self, probes: list[export.Probe], table: dict[str, tuple[str, str, str, frozenset[str]]]) -> None:
        """Run each mutant of the table on the probes; each moves exactly the checks the table names."""
        names = {number: probe.check for number, probe in enumerate(probes, 1)}
        export.write_probes(self.folder, probes)
        self.addCleanup(parity.install_profile, self.profile, parity.loader_sources())
        for name, (module, old, new, expected) in table.items():
            with self.subTest(mutant=name):
                sources = parity.loader_sources()
                self.assertEqual(sources[module].count(old), 1, old)
                parity.install_profile(self.profile, {**sources, module: sources[module].replace(old, new)})
                outcome = self.built('legal', limit=PROBE_LIMIT)
                report = parity.compare(self.folder / 'expected.txt', self.folder / 'actual.txt', PROBE_FIELDS,
                                        subnormal_allowed=True)
                rows, _ = read_ledger(self.folder / 'expected.txt', PROBE_FIELDS)
                got, _ = read_ledger(self.folder / 'actual.txt', PROBE_FIELDS)
                caught = {names[key[2]] for key in set(rows) | set(got) if key not in got or key not in rows
                          or bits(rows[key]) != bits(got[key])}
                self.assertEqual(caught, set(expected), report.summary())
                self.assertEqual(bool(expected), name not in EQUIVALENT)
                print(f'\nmutant {name!r}: ' + (f'caught by {", ".join(sorted(caught))} ({report.differing} differ, '
                                                 f'{report.missing} missing, {report.extra} extra)' if caught else
                                                 f'equivalent: {EQUIVALENT[name]}') + f' in {outcome.seconds:.1f} s')

    @red
    def test_red_until_k5d_the_vba_walk_equals_python_on_the_seeded_cases(self) -> None:
        self.built('funding', {'seeds': SEEDED['seeds'], 'first': 0}, limit=3600.0)
        receipt = counts_in(self.folder / 'receipt.txt')
        self.assertEqual({name: receipt[name] for name in SEEDED}, SEEDED)
        self.assertEqual(receipt, counts_in(self.folder / 'receipt_expected.txt'))
        self.assertEqual((receipt['skips'], receipt['not_ported'], receipt['signed_zero']), (0, 0, 0))
        report = parity.compare(self.folder / 'expected.txt', self.folder / 'actual.txt', mode_fields('funding'))
        self.assertTrue(report.exact, report.summary())

    @red
    def test_red_until_k5d_every_walk_regression_case_equals_python_by_hex(self) -> None:
        kept = json.loads(SEEDS.read_text(encoding='utf-8'))
        names = [*(seed['name'] for seed in kept['seeds']), *(f'v4-{seed}' for seed in REGRESSION_SEEDS),
                 *kept['controls']]
        self.built('funding', {'regression': len(names)})
        self.assertEqual((self.folder / 'cases.txt').read_text(encoding='ascii').split(), names)
        report = parity.compare(self.folder / 'expected.txt', self.folder / 'actual.txt', mode_fields('funding'))
        self.assertTrue(report.exact, report.summary())

    def test_the_vba_walk_on_the_synthetic_margins(self) -> None:
        # Design section 5, test 3 (unit K-5c): every distinct walk of the synthetic margins test_risk_funding_direct
        # checks, as many as its own run counts, and the constructed walks, the planted vertex margin among them (VBA
        # refuses it SignedZero where Python walks it: counted 1, named). Every value is equal by hex, whole.
        self.assertEqual(export.synthetic_margins(), SYNTHETIC)
        self.walks_equal('table', export.table_walks(), TABLE_RECEIPT, TABLE_COMPARED, TABLE_LIMIT)
        receipt = counts_in(self.folder / 'receipt.txt')
        self.assertEqual((receipt['not_built'], receipt['lookup_misses'], receipt['walk_signed_zero']), (0, 0, 1))
        print(f'\nsynthetic margins: {SYNTHETIC} checked, {len(export.synthetic_walks())} distinct walks')

    @red
    def test_red_until_k5d_the_vba_walk_on_every_recorded_year(self) -> None:
        self.built('funding', {'recorded': 2169, 'constructed': 303}, limit=3600.0)
        receipt = counts_in(self.folder / 'receipt.txt')
        self.assertEqual(receipt, counts_in(self.folder / 'receipt_expected.txt'))
        report = parity.compare(self.folder / 'expected.txt', self.folder / 'actual.txt', mode_fields('funding'),
                                subnormal_allowed=True)
        self.assertTrue(report.exact, report.summary())
        self.assertTrue(all(name.startswith('constructed-signed-zero') for name in report.first_subnormal),
                        report.first_subnormal)

    def test_the_cent_probes_equal_python(self) -> None:
        # Design section 5, test 5 (W3) in Calc, the exact cents: every constructed probe and the populations'.
        self.probes_equal('exact cents', export.cent_probes(), (CENT_PROBES, CENT_COMPARED, CENT_FAULTS), CENT_LIMIT)

    def test_the_legal_set_probes_equal_python(self) -> None:
        # Design section 5, test 5 in Calc, the legal set and the exhaustion points: constructed and the populations'.
        self.probes_equal('legal set', export.set_probes(), (SET_PROBES, SET_COMPARED, SET_FAULTS), SET_LIMIT)

    def test_the_walk_probes_equal_python(self) -> None:
        # K-5b1: the walk's constants, scale and threshold, and K-4's root and status classes for the walk, in Calc.
        self.probes_equal('walk', export.walk_probes(), (WALK_PROBES, WALK_COMPARED, WALK_FAULTS), WALK_LIMIT,
                          subnormal=WALK_SUBNORMAL)

    def test_each_walk_probe_mutant_ends_as_the_table_says(self) -> None:
        self.mutants(export.walk_constructed(), WALK_MUTANTS)

    def test_the_funding_walks_equal_python(self) -> None:
        # K-5b and K-5c: the walk through K-4's quote on every no-tax pass of the populations, whole (W1, W2, W5).
        self.walks_equal('funding', export.no_tax_walks(), FUNDING_RECEIPT, FUNDING_COMPARED, FUNDING_LIMIT)

    def test_each_table_walk_mutant_ends_as_the_table_says(self) -> None:
        self.walk_mutants('table', export.table_walks(), TABLE_MUTANTS, TABLE_LIMIT)

    def test_each_funding_walk_mutant_ends_as_the_table_says(self) -> None:
        self.walk_mutants('funding', (*export.no_tax_walks()[::FUNDING_SENTINEL_EVERY], *export.convert_walks()),
                          FUNDING_MUTANTS, TABLE_LIMIT)

    def test_the_convert_walks_equal_python(self) -> None:
        # The review of K-5b: the walk core with convert on, where convert decides a plain answer, through K-4's quote.
        self.walks_equal('funding', export.convert_walks(), CONVERT_RECEIPT, CONVERT_COMPARED, TABLE_LIMIT)

    def walks_equal(self, mode: str, walks: tuple[export.Walk, ...], receipt: dict[str, int], compared: int,
                    limit: float) -> None:
        """Run walks in Calc; every value equals Python's by hex and the receipt is Python's."""
        export.write_walks(self.folder, mode, walks)
        outcome = self.built(mode, {'walks': len(walks)}, limit=limit)
        self.assertEqual((self.folder / 'answered.txt').read_text(encoding='ascii').strip(), str(len(walks)))
        report = parity.compare(self.folder / 'expected.txt', self.folder / 'actual.txt', WALK_FIELDS)
        names = {0: 'constants', **{number: found.name for number, found in enumerate(walks, 1)}}
        self.assertTrue(report.exact, report.summary() + ''.join(
            f'\n  {names[d.year]} (walk {d.year}, item {d.policy}): {d.expected} != {d.actual}' for d in report.first))
        self.assertEqual((report.compared, report.differing, report.subnormal), (compared, 0, 0))
        got = counts_in(self.folder / 'receipt.txt')
        self.assertEqual(got, counts_in(self.folder / 'receipt_expected.txt'))
        self.assertEqual(got, receipt)
        print(f'\n{mode} walks: {len(walks)} walks in {outcome.seconds:.1f} s of LibreOffice, {report.compared} values '
              f'equal by hex; receipt {got}')

    def walk_mutants(self, mode: str, walks: tuple[export.Walk, ...],
                     table: dict[str, tuple[str, str, str, frozenset[str]]], limit: float) -> None:
        """Run each walk mutant on the walks; each moves exactly the walks the table names (a run that fails names
        itself)."""
        labels = {0: 'constants', **{number: walk_label(mode, found) for number, found in enumerate(walks, 1)}}
        export.write_walks(self.folder, mode, walks)
        self.addCleanup(parity.install_profile, self.profile, parity.loader_sources())
        for name, (module, old, new, expected) in table.items():
            with self.subTest(mutant=name):
                sources = parity.loader_sources()
                self.assertEqual(sources[module].count(old), 1, old)
                parity.install_profile(self.profile, {**sources, module: sources[module].replace(old, new)})
                (self.folder / 'actual.txt').unlink(missing_ok=True)
                outcome = self.built(mode, {'walks': len(walks)}, limit=limit, failing='')
                if outcome.status != 'done':
                    caught = {f'the run: {outcome.detail}'}
                else:
                    rows, _ = read_ledger(self.folder / 'expected.txt', WALK_FIELDS)
                    got, _ = read_ledger(self.folder / 'actual.txt', WALK_FIELDS)
                    caught = {labels[key[2]] for key in set(rows) | set(got) if key not in got or key not in rows
                              or bits(rows[key]) != bits(got[key])}
                    if counts_in(self.folder / 'receipt.txt') != counts_in(self.folder / 'receipt_expected.txt'):
                        caught.add(RECEIPT)
                self.assertEqual(caught, set(expected))
                if name in TABLE_MUTANT_RECEIPTS:
                    receipt = counts_in(self.folder / 'receipt.txt')
                    self.assertEqual({key: receipt[key] for key in TABLE_MUTANT_RECEIPTS[name]},
                                     TABLE_MUTANT_RECEIPTS[name])
                print(f'\nmutant {name!r}: ' + (f'caught by {", ".join(sorted(caught))}' if caught else
                                                 f'equivalent: {WALK_EQUIVALENT[name]}') + f' in {outcome.seconds:.1f} s')

    def probes_equal(self, part: str, probes: list[export.Probe], pins: tuple[int, int, dict[int, int]],
                     limit: float, *, subnormal: int = 0) -> None:
        """Run a K-5a2 or K-5b1 probe set in Calc; every value equals Python's by hex, with the subnormal values
        counted on both sides as given."""
        export.write_probes(self.folder, probes)
        outcome = self.built('legal', limit=limit)
        self.assertEqual((self.folder / 'answered.txt').read_text(encoding='ascii').strip(), str(pins[0]))
        report = parity.compare(self.folder / 'expected.txt', self.folder / 'actual.txt', PROBE_FIELDS,
                                subnormal_allowed=True)
        names = {number: probe.check for number, probe in enumerate(probes, 1)}
        self.assertTrue(report.exact, report.summary() + ''.join(
            f'\n  {names[d.year]} (probe {d.year}, output {d.policy}): {d.expected} != {d.actual}' for d in report.first))
        self.assertEqual((report.compared, report.differing, report.subnormal), (pins[1], 0, subnormal))
        print(f'\n{part} probes: {len(probes)} probes in {outcome.seconds:.1f} s of LibreOffice, '
              f'{report.compared} values equal by hex, {sum(pins[2].values())} of them faults Python\'s mirror of the '
              f'domain expects')

    @red
    def test_red_until_k5f_the_chained_leg_equals_python_on_every_population(self) -> None:
        self.built('base', {'households': 71 + 21 + 13 + 3 + 22}, limit=3600.0)
        report = parity.compare(self.folder / 'expected_base.txt', self.folder / 'actual_base.txt', FIELDS,
                                subnormal_allowed=True)
        self.assertTrue(report.exact, report.summary())
        self.assertTrue(all('constructed-signed-zero' in name for name in report.first_subnormal))

    @red
    def test_red_until_k5f_a_planted_identity_fault_ends_the_run_failed(self) -> None:
        outcome = self.built('base', {'plant_identity': 6}, failing=r'Error 2\d{4}: identity S6 fails in year \d{4} by ')
        self.assertEqual(outcome.status, 'failed')
        self.assertFalse((self.folder / 'actual_base.txt').exists())
        self.assertEqual(parity.holders(self.profile), [])

    @red
    def test_red_until_k5d_the_hand_priced_controls_equal_python(self) -> None:
        self.built('funding', {'controls': 1})
        controls = json.loads(CONTROLS.read_text(encoding='utf-8'))
        self.assertEqual(counts_in(self.folder / 'receipt.txt')['controls'], len(controls['controls']))
        report = parity.compare(self.folder / 'expected.txt', self.folder / 'actual.txt', mode_fields('funding'))
        self.assertTrue(report.exact, report.summary())


class PythonSideRed(RedCase):
    """The one end-state test with no host run: Python's own identities (design 5, test 8; owner K-5d)."""

    @red
    def test_red_until_k5d_python_identities_hold_on_every_population(self) -> None:
        identities = importlib.import_module('engine_identities')
        report = identities.check_all()
        self.assertEqual(report.failures, 0, report.summary())


class RedTests(TestCase):
    """The red tests against a stand-in for the host: what counts as their expected failure."""

    def result_of(self, test: str, answer: Callable[[Path, str], parity.Outcome], *, required: bool) -> TestResult:
        """Run one red test with ``run_mode`` replaced, and return what the runner recorded."""
        scratch = TemporaryDirectory(prefix='engine-funding-red-')
        self.addCleanup(scratch.cleanup)
        folder = Path(scratch.name).resolve() / 'fixture'

        class StandIn(FundingInLibreOffice):
            """The red tests with no LibreOffice behind them."""

            created = parity.Outcome('done', 0.0)

            def run_mode(self, mode: str, counts: dict[str, int] | None = None, *,
                         limit: float = 60.0) -> parity.Outcome:
                """Answer as the stand-in host does."""
                self.folder.mkdir(parents=True, exist_ok=True)
                return answer(self.folder, mode)

        StandIn.folder = folder
        StandIn.profile = folder.parent / 'profile'
        result = TestResult()
        with patch.dict(os.environ, {parity.REQUIRE_CALC: '1' if required else '0'}), patch.object(
                sys.modules[__name__], 'SKIPPED', []), patch.object(sys.modules[__name__], 'TIMES', {}):
            StandIn(test).run(result)
        self.assertEqual(result.testsRun, 1)
        return result

    @staticmethod
    def tally(result: TestResult) -> tuple[int, int, int, int, int]:
        """Failures, errors, skips, expected failures and unexpected successes."""
        return (len(result.failures), len(result.errors), len(result.skipped), len(result.expectedFailures),
                len(result.unexpectedSuccesses))

    def test_every_end_state_test_of_the_design_is_here_and_red(self) -> None:
        held = sorted(name for name in dir(FundingInLibreOffice) if name.startswith('test_red_until'))
        self.assertEqual(held, sorted(RED))
        # The six host tests left (K-5c's turned green) and Python's identities (PythonSideRed).
        self.assertEqual(len(RED) + 1, 7)

    def test_a_run_that_does_not_finish_is_never_the_expected_failure(self) -> None:
        for status in ('timeout', 'missing'):
            def unfinished(folder: Path, mode: str, status: str = status) -> parity.Outcome:
                return parity.Outcome(status, 60.0, 'no done-file')

            for test in RED:
                with self.subTest(status=status, test=test):
                    self.assertEqual(self.tally(self.result_of(test, unfinished, required=True)), (1, 0, 0, 0, 0))
                    self.assertEqual(self.tally(self.result_of(test, unfinished, required=False)), (0, 0, 1, 0, 0))

    def test_only_a_part_not_built_or_an_end_state_not_met_is_the_expected_failure(self) -> None:
        # The harness today and one that only answers done stay red; a refusal naming no unit, a host error or a typo
        # in the test fails outside the marker.
        red, failed = (0, 0, 0, 1, 0), (1, 0, 0, 0, 0)
        for status, detail, tally in (('failed', 'Error 20708: Parity mode {mode} is not built yet (unit {unit}).', red),
                                      ('done', '', red), ('failed', 'Error 20708: Parity mode {mode} is not built yet.',
                                                          failed), ('failed', 'Error 13: Type mismatch (probe 4)', failed)):
            for test, (_, unit) in RED.items():
                def answer(folder: Path, mode: str, status: str = status, detail: str = detail,
                           unit: str = unit) -> parity.Outcome:
                    return parity.Outcome(status, 1.0, detail.format(mode=mode, unit=unit))

                with self.subTest(detail=detail, test=test):
                    self.assertEqual(self.tally(self.result_of(test, answer, required=True)), tally)
        for error, tally in ((None, red), (NameError('identites'), failed)):
            result = TestResult()
            with patch.object(importlib, 'import_module', side_effect=error or importlib.import_module):
                PythonSideRed('test_red_until_k5d_python_identities_hold_on_every_population').run(result)
            self.assertEqual(self.tally(result), tally)

if __name__ == '__main__':
    main()

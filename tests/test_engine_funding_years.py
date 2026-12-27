"""The VBA funding year (EngineFunding, unit K-5d) against Python's funding.solve_funding, by hex, in LibreOffice.

Design K-5 section 5, end-state tests 1, 2, 4, 8 and 9. Each year Python's engine asks is exported with each pass's
walk traced (``engine_funding_years``); VBA checks the facts, walks the passes by the pass rule, settles the last
pass and posts the year, and every value it writes is compared with Python's by hex: each pass whole (selection,
listed points, counters, trace) and the posted quote's 40 fields. Refusals only VBA makes (owned brokerage, a root
with a zero slope, a capacity past 2^53 cents) are counted and named in the receipt, never compared as answers.

The seeded cases run in shards (``ENGINE_FUNDING_SEED_SHARD=k/n``, slots numbered k - 1 modulo n); with no
shard set the whole batch runs. ``ENGINE_FUNDING_SEEDS=first:count`` changes the batch (the nightly second batch is
``10000:10000``). The other populations run whole.

    PYTHONPATH=tools:tests python -m unittest test_engine_funding_years
"""

from __future__ import annotations

import json
import os
import re
import time
import unittest
from collections import Counter
from collections.abc import Sequence
from functools import cache
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any
from unittest import TestCase, main

import engine_funding_export as export
import engine_funding_years as years
import engine_identities
import engine_parity as parity
import vba_seed_cases as stream
from engine_fixture import Manifest, bits, read_ledger, write_manifest
from parity_fields import WALK_FIELDS, YEAR_FIELDS, fields_digest

ROOT = Path(__file__).resolve().parents[1]
ENTRY = 'Standard.ParityFunding.ParityFunding_Run'
SEEDS_VARIABLE = 'ENGINE_FUNDING_SEEDS'
SHARD_VARIABLE = 'ENGINE_FUNDING_SEED_SHARD'
# The 10,000 seeds of generator v4 (design 5, test 1): built and unbuilt by seed (all 338 unbuilt for no aim point,
# as test_risk_seeded_cases counts them with RISK_SEEDED_CASES=10000), then the year run's posted funded and unfunded
# years, the years VBA refuses and review. test_risk_seeded_cases counts 7,296 funded and 2,366 unfunded: VBA refuses
# 1,895 of those years (1,431 funded and 464 unfunded in Python) as NotPorted, since their state quote is one K-4 does
# not port (the Kansas candidate or the dated California credit); each is counted, never compared as an answer. The
# original pins remain for reproduction. Only the separate VBA stream selects from the 72 eligible strata.
# Both original batches supply negative controls. Neither is used as the new positive receipt.
# The allowance count of test_risk_seeded_cases (361) is of the points its cent sweeps find paying inside the -1e-9
# allowance, not of postings, so it is not compared here; the receipt's allowance counts the posted requests that pay
# inside it.
SEEDED = {'seeds': 10000, 'built': 9662, 'unbuilt': 338, 'funded': 5865, 'unfunded': 1902, 'refused': 1895,
          'review': 0}
# The year run's own counts of those seeds (Python, the same on any host: the seeded years draw no host pow): the
# second passes, the posted requests that pay inside the allowance, and the values compared, whole and by shard of 4.
SEEDED_RUN = {'second_passes': 250, 'allowance': 99, 'compared': 1620745}
SEEDED_SHARDS = {'1/4': (2399, 407028), '2/4': (2424, 416213), '3/4': (2419, 383773), '4/4': (2420, 413761)}
# Python's own status of the seeded years VBA refuses (it walks them), and the design's whole-batch figures they make
# with the posted years (test_risk_seeded_cases with RISK_SEEDED_CASES=10000).
REFUSED_PYTHON = {'Funded': 1431, 'Unfunded': 464}
SEEDED_PYTHON = {'Funded': 7296, 'Unfunded': 2366}
# The strata (state quote, target, yielding) of the seeded years VBA refuses, with their counts: 18 of the 90 strata,
# each refused whole (no year of them is compared), 1,047 years of 'California dated' and 848 of 'Kansas'.
REFUSED_STRATA = {
    ('California dated', 'exhaustion', False): 98, ('California dated', 'exhaustion', True): 99,
    ('California dated', 'interior', False): 111, ('California dated', 'interior', True): 111,
    ('California dated', 'jump', False): 95, ('California dated', 'knot', False): 96,
    ('California dated', 'knot', True): 111, ('California dated', 'mandatory', False): 111,
    ('California dated', 'mandatory', True): 111, ('California dated', 'staircase', False): 104,
    ('Kansas', 'exhaustion', False): 98, ('Kansas', 'exhaustion', True): 101, ('Kansas', 'interior', False): 111,
    ('Kansas', 'interior', True): 111, ('Kansas', 'knot', False): 97, ('Kansas', 'knot', True): 108,
    ('Kansas', 'mandatory', False): 111, ('Kansas', 'mandatory', True): 111,
}
# The seeded batch's walk totals over every pass Python walks for VBA (design 5, test 1's receipt): near ties, moves
# down, the largest trace and the largest priced map (a pass prices each draw once, so its map holds plain_quotes).
SEEDED_WALKS = {'near_ties': 1, 'moves_down': 0, 'largest_trace': 429, 'largest_priced_map': 286}
# The regression cases of design 5, test 2, by name, with Python's posted status and request (VBA must equal Python
# by hex in every field): the kept seeds, the seeds each walk fix was found on that build a case (33 of 34: seed 5914
# builds none), then every year of the five end-state households of walk_seeds.json. The design's figures for v2-54
# ($77,625 funded) and v3-61 ($8,008,722) are the walk's selection; the posted year is given here.
REGRESSION = {
    'v1-463': ('Funded', 9135230.0), 'v1-821': ('Funded', 356331.59), 'v2-54': ('Unfunded', 77625.61026833364),
    'v3-61': ('Funded', 8008723.0), 'v3-6104': ('Funded', 57.84), 'v4-6916': ('Funded', 27441.99),
    'v4-8425': ('Funded', 234.62), 'v4-10405': ('Funded', 3200001.0), 'v4-3927': ('Funded', 4822396.0),
    'v4-64': ('Unfunded', 1622424.205596305), 'v4-320': ('Funded', 1558014.0), 'v4-501': ('Funded', 2729276.0),
    'v4-1671': ('Funded', 5718.0), 'v4-2031': ('Funded', 3256308.0), 'v4-2210': ('Funded', 3627837.0),
    'v4-2661': ('Funded', 708106.0), 'v4-2840': ('Funded', 13624.0), 'v4-3110': ('Funded', 72975.0),
    'v4-3470': ('Funded', 72975.0), 'v4-3561': ('Funded', 74.0), 'v4-3921': ('Funded', 1515199.0),
    'v4-4731': ('Funded', 733106.0), 'v4-5180': ('Funded', 156.0), 'v4-5450': ('Funded', 39.0),
    'v4-5451': ('Funded', 1476046.0), 'v4-5540': ('Funded', 1839140.0), 'v4-5810': ('Funded', 2811370.0),
    'v4-7341': ('Funded', 103.0), 'v4-8420': ('Funded', 60755.0), 'v4-8515': ('Funded', 1362848.0),
    'v4-8705': ('Unfunded', 51628.34485656391), 'v4-8961': ('Funded', 3708.0), 'v4-9320': ('Funded', 25.0),
    'v4-9681': ('Funded', 1804711.0), 'v4-9860': ('Funded', 249217.0), 'v4-9950': ('Funded', 16676.0),
    'v4-6711': ('Funded', 3190579.52), 'v4-7790': ('Funded', 1510188.51), 'v4-7791': ('Funded', 1674606.81),
    'v4-14271': ('Funded', 2647681.0), 'v4-16705': ('Funded', 2599999.0),
}
REGRESSION_HOUSEHOLDS = {'tx-single': 60, 'ca-joint': 60, 'or-joint': 36, 'mo-joint': 60, 'ks-joint': 4}
# Python's receipts of the populations whole (design 5, test 4): the 2,169 recorded years; the constructed years
# (the facts fixture's 12 constructed households on the entered price path, 652 years, then schedule_cases'
# 6); the Example's 33 stress codes (2,005 years) and the base path they are planned from (60 years); the regression
# cases. The design's "303 constructed" was a placeholder: the constructed population is these 658 years.
RECEIPTS = {
    'recorded': {'years': 2169, 'posted': 2169, 'funded': 1726, 'unfunded': 443, 'review': 0, 'refused': 0,
                 'fault': 0, 'second_passes': 1, 'allowance': 0, 'not_ported': 0, 'signed_zero': 0, 'cent_limit': 0},
    'constructed': {'years': 658, 'posted': 658, 'funded': 625, 'unfunded': 33, 'review': 0, 'refused': 0,
                    'fault': 0, 'second_passes': 0, 'allowance': 0, 'not_ported': 0, 'signed_zero': 0,
                    'cent_limit': 0},
    'stress': {'years': 2065, 'posted': 2065, 'funded': 1993, 'unfunded': 72, 'review': 0, 'refused': 0, 'fault': 0,
               'second_passes': 0, 'allowance': 0, 'not_ported': 0, 'signed_zero': 0, 'cent_limit': 0},
    'regression': {'years': 261, 'posted': 261, 'funded': 258, 'unfunded': 3, 'review': 0, 'refused': 0, 'fault': 0,
                   'second_passes': 1, 'allowance': 1, 'not_ported': 0, 'signed_zero': 0, 'cent_limit': 0},
}
# The price paths' years: 312 paths of the recorded households. Their receipt is printed, not pinned: the paths are
# drawn with the host's pow, so their figures hold on the recording machine only (test_risk_funding_direct's
# MarketPathTests); the comparison with VBA is by hex on whatever this host draws.
PATH_YEARS = 13014
# The one household whose compared values may be subnormal (lead ruling 2026-12-18), and its count on each side.
SIGNED_ZERO_SUBNORMAL = {(years.SIGNED_ZERO, 'Solve!basis_sold'): 1}
# Python's identities on its own ledgers (design 5, test 8): the years checked by population.
IDENTITY_YEARS = {'recorded': 2169, 'constructed': 652, 'paths': 13014, 'stress': 2005}
# Each test's limit in seconds of LibreOffice: the time measured on a Mac with three other LibreOffice runs going,
# times 1.7 for the hosted runner, plus half (2.55 times measured), and never under 60 s (a run that short is mostly
# LibreOffice starting). Measured: controls 1.5 s, regression 51 s, the longest of recorded, constructed and stress
# 163 s, paths 1,293 s, a seed shard of 4 at most 1,795 s (the whole batch runs as four shards' worth), one mutant
# run 50 s.
LIMITS = {'controls': 60.0, 'regression': 130.0, 'recorded': 420.0, 'paths': 3300.0, 'seeded': 4600.0,
          'mutants': 130.0}
# The constructed year whose forced distribution M is -0.0: the walk selects -0.0, and Python posts it as -0.0 (the
# quote's own draw; it quotes again only a draw that changed).
SIGNED_ZERO_YEAR = 'constructed-signed-zero 2027'
# The year control whose conversion pass is refused (a capacity past 2^53 cents): no retry follows a refusal, and no
# year of any population reviews, so this is the one year that tells a retry after a pass that did not select.
REFUSED_CONVERTING = 'a capacity past 2^53 cents with a conversion asked is refused, not retried'
# Seeded mutants of the pass rule, the settlement and the posting (module, old text, new text). Each runs on the
# controls, the pinned regression cases and three years that post M as 0 (mutant_years), and must move what the table
# names: control years by name, 'regression' for any other year, or the run itself.
MUTANTS: dict[str, tuple[str, str, str]] = {
    'retry without the conversion asked': (
        'EngineFunding', 'If Not EngineWalk_Funded() And mConvert And Not mExact Then',
        'If Not EngineWalk_Funded() And Not mExact Then'),
    'retry an exact year': (
        'EngineFunding', 'If Not EngineWalk_Funded() And mConvert And Not mExact Then',
        'If Not EngineWalk_Funded() And mConvert Then'),
    'retry a funded year': (
        'EngineFunding', 'If Not EngineWalk_Funded() And mConvert And Not mExact Then',
        'If mConvert And Not mExact Then'),
    'the first pass without the conversion': (
        'EngineFunding', 'mConvert = EngineQuote_Conversion()', 'mConvert = False'),
    'R6 on five cash fields': (
        'EngineFunding', 'Private Const CASH_FIELDS As Long = 6', 'Private Const CASH_FIELDS As Long = 5'),
    'the status by the margin below 0': (
        'EngineFunding', 'mFunded = (EngineQuote.mOut(QO_MARGIN) >= EngineQuote.mF(QF_PAYING))',
        'mFunded = (EngineQuote.mOut(QO_MARGIN) >= 0)'),
    'no allowance counted': (
        'EngineFunding', 'If mFunded And EngineQuote.mOut(QO_MARGIN) < 0 Then EngineWalk_CountAllowance',
        'If mFunded And EngineQuote.mOut(QO_MARGIN) < -1 Then EngineWalk_CountAllowance'),
    'M posted as M': (
        'EngineFunding', '            mRequested = 0\n', ''),
    'the lower request posted as M': (
        'EngineFunding', '    If mLower = mandatory Then mLower = 0\n', ''),
    'M posted as 0 without a second quote': (
        'EngineFunding', '            QuoteAt mRequested\n', ''),
    'an M of -0.0 posted as +0.0': (
        'EngineFunding', '        If request <> 0 Then\n', '        If True Then\n'),
    'an input check that passes a negative basis ratio': (
        'EngineFunding', 'And NonNegative(values(QF_BASIS_RATIO))', 'And Finite(values(QF_BASIS_RATIO))'),
    'an input check that passes an unknown draw order': (
        'EngineFunding', 'And (values(QF_ORDER) = 1 Or values(QF_ORDER) = 2)', 'And values(QF_ORDER) >= 1'),
    'retry after a review or refusal': (
        'EngineFunding', '    If mEnd <> FUNDING_END_POSTED Then Exit Function\n', ''),
    'an exhaustion point not listed passes': (
        'EngineFunding', 'If Not listed Then Fault FUNDING_NOT_LISTED', 'If False Then Fault FUNDING_NOT_LISTED'),
    'a capacity that is not finite passes': (
        'EngineFunding', 'If Not Finite(EngineQuote_Allocation(QA_CAPACITY)) Then', 'If False Then'),
    'M quoted again with the first pass\'s conversion': (
        'EngineFunding', '            QuoteAt mRequested\n',
        '            If EngineQuote_Plain(mRequested, EngineQuote_Conversion()) <> QS_PRICED Then QuoteAt 0\n'),
}
# What each mutant must move: the names of the control years it changes, and 'regression' when any regression case
# changes; an equivalent mutant moves nothing and is named with its reason.
MUTANT_CAUGHT: dict[str, frozenset[str]] = {
    'retry without the conversion asked': frozenset({'regression', 'the $1,000,000 sale at cost, short by $0.50',
                                                     'an Oregon cap tier at capacity: nothing pays, the cent is best',
                                                     SIGNED_ZERO_YEAR}),
    'retry an exact year': frozenset({'an exact year is never retried'}),
    'retry a funded year': frozenset({'regression'}),
    'the first pass without the conversion': frozenset({'a conversion that pays nothing is retried without it',
                                                         'an exact year is never retried', REFUSED_CONVERTING,
                                                         'regression'}),
    'R6 on five cash fields': frozenset(),
    'the status by the margin below 0': frozenset({'regression'}),
    'no allowance counted': frozenset({'regression'}),
    'M posted as M': frozenset({'regression'}),
    'the lower request posted as M': frozenset({'regression', SIGNED_ZERO_YEAR}),
    'M posted as 0 without a second quote': frozenset(),
    'an M of -0.0 posted as +0.0': frozenset({SIGNED_ZERO_YEAR}),
    'an input check that passes a negative basis ratio': frozenset({'a negative basis ratio'}),
    'an input check that passes an unknown draw order': frozenset({'an unknown draw order'}),
    'retry after a review or refusal': frozenset({REFUSED_CONVERTING}),
    'an exhaustion point not listed passes': frozenset(),
    'a capacity that is not finite passes': frozenset(),
    'M quoted again with the first pass\'s conversion': frozenset(),
}
EQUIVALENT = {
    'M posted as 0 without a second quote': 'every draw from 0 to M is the same transaction (funding._posted, '
                                            'allocation.plain_draws), so the quote at M equals the quote at 0 field '
                                            'by field; Python quotes again, and VBA does as Python does',
    'R6 on five cash fields': 'both quotes at the request are K-4\'s one plain quote, so the sixth cash field (AGI) is '
                              'equal whenever the first five are; R6 holds VBA to the design, and only a quote that '
                              'is not pure could move it',
}
# Mutants surviving these isolated year populations. K-5e also exercises the public selector.
SURVIVING = {
    'an exhaustion point not listed passes': 'every pass lists every exhaustion point (EngineLegal_Exhaustion feeds '
                                             'the pass its own points), so NotListed (20731) runs on no case',
    'a capacity that is not finite passes': 'the money-input cap ($1e12) refuses every input before the check, so '
                                            'no loaded year has a capacity that is not finite',
    'M quoted again with the first pass\'s conversion': 'no isolated control retries and posts a positive M as 0. '
                                                       'Caught separately by test_engine_opening at M = 10.',
}
TIMES: dict[str, float] = {}
SKIPPED: list[str] = []


def tearDownModule() -> None:
    """Print each Calc test's wall-clock time and the skips, so a figure in a description comes from a run."""
    for name, seconds in sorted(TIMES.items()):
        print(f'\n{name}: {seconds:.1f} s', end='')
    print(f'\ntest_engine_funding_years: {len(SKIPPED)} skipped' + ''.join(f'\n  {reason}' for reason in SKIPPED))


def counts_in(path: Path) -> dict[str, int]:
    """A file of ``name count`` lines; a name written twice is refused."""
    rows = [row.split(' ') for row in path.read_text(encoding='ascii').splitlines()]
    found = {name: int(value) for name, value in rows}
    if len(found) != len(rows):
        raise ValueError(f'{path.name} names a count twice.')
    return found


def seed_batch() -> tuple[int, int]:
    """The first seed and the count of the batch: ``ENGINE_FUNDING_SEEDS=first:count``, or the 10,000 from 0."""
    text = os.environ.get(SEEDS_VARIABLE, '0:10000')
    first, count = (int(part) for part in text.split(':'))
    return first, count


def shard_seeds(first: int, count: int, text: str | None) -> tuple[int, ...]:
    """The seeds of shard ``k/n`` (each seed whose number is k - 1 modulo n), or the whole batch for None."""
    seeds = range(first, first + count)
    if not text:
        return tuple(seeds)
    k, n = (int(part) for part in text.split('/'))
    if not 1 <= k <= n:
        raise ValueError(f'A shard is k/n with 1 <= k <= n, not {text!r}.')
    return tuple(seed for seed in seeds if seed % n == k - 1)


@cache
def first_batch() -> tuple[tuple[years.Year, ...], Counter[str]]:
    """The years of seeds 0 to 9,999 and the unbuilt by reason, built once for the tests that read them."""
    found, unbuilt = years.seeded(0, 10000)
    return tuple(found), unbuilt


def mutant_years() -> list[years.Year]:
    """The years the mutants run on: the controls, the 41 pinned regression cases, the first three years of the
    end-state households that post a request equal to M as 0 (no pinned case does), and the constructed year whose M
    is -0.0 (SIGNED_ZERO_YEAR)."""
    draw = YEAR_FIELDS.index('Walk!draw') + 1
    regression = years.regression()
    posted_as_zero = [year for year in regression if year.name not in REGRESSION
                      and year.draw != dict(year.rows)[(year.passes, 0, draw)]][:3]
    signed = [year for year in years.constructed() if year.name == SIGNED_ZERO_YEAR]
    return [*years.controls(), *(year for year in regression if year.name in REGRESSION), *posted_as_zero, *signed]


class YearExport(TestCase):
    """The years Python exports and the controls, without LibreOffice."""

    def test_the_year_field_list_keeps_the_walk_fields_and_the_harness_holds_its_digest(self) -> None:
        self.assertTrue(years.walk_fields_kept())
        self.assertEqual(len(YEAR_FIELDS), len(WALK_FIELDS) + 7 + 40)
        source = (ROOT / 'tools' / 'vba' / 'harness' / 'ParityFunding.bas').read_text(encoding='ascii')
        self.assertIn(f'Private Const YEAR_FIELDS_DIGEST As String = "{fields_digest(YEAR_FIELDS)}"', source)
        for name, place in (('YF_END', 'Solve!end'), ('YF_CODE', 'Solve!code'), ('YF_PASSES', 'Solve!passes'),
                            ('YF_STATUS', 'Solve!status'), ('YF_REQUESTED', 'Solve!requested'),
                            ('YF_LOWER', 'Solve!lower'), ('YF_CONVERT', 'Solve!convert'),
                            ('YF_QUOTE', 'Solve!margin')):
            self.assertIn(f'Private Const {name} As Long = {YEAR_FIELDS.index(place) + 1}\n', source)

    def test_the_fault_codes_are_the_modules_own(self) -> None:
        source = (ROOT / 'tools' / 'vba' / 'engine' / 'EngineFunding.bas').read_text(encoding='ascii')
        for name, code in (('FUNDING_INPUTS', 20729), ('FUNDING_SETTLEMENT', 20730), ('FUNDING_NOT_LISTED', 20731),
                           ('FUNDING_NOT_LEGAL', 20732)):
            self.assertIn(f'Private Const {name} As Long = {code}\n', source)
        self.assertEqual(years.FUNDING_FAULTS, {'inputs': 20729, 'settlement': 20730, 'not listed': 20731,
                                                'not legal': 20732})

    def test_a_fault_sets_the_end_record_before_it_raises(self) -> None:
        # EngineFunding_End and EngineFunding_Code read 'fault' and the code after a raised fault, not 'posted', 0.
        source = (ROOT / 'tools' / 'vba' / 'engine' / 'EngineFunding.bas').read_text(encoding='ascii')
        body = source.split('Private Sub Fault(', 1)[1].split('End Sub', 1)[0]
        self.assertLess(body.index('mEnd = FUNDING_END_FAULT'), body.index('Err.Raise'))
        self.assertLess(body.index('mCode = code'), body.index('Err.Raise'))

    def test_the_named_edits_of_other_modules_carry_full_headers(self) -> None:
        # Design 6.3: each new procedure has Rule: and Source: lines. A step has a Python: line as module:qualname.
        # EngineQuote_Conversion reads a field, so it is no step (rule 21) and names the field in words.
        from vba_declarations import QUALNAME
        for module, procedure, python in (
                ('EngineQuote', 'EngineQuote_Conversion', 'In Python: risk_engine.quote:QuoteFacts.conversion'),
                ('EngineWalk', 'EngineWalk_CountAllowance', 'Python: risk_engine.funding:_settle')):
            with self.subTest(procedure=procedure):
                source = (ROOT / 'tools' / 'vba' / 'engine' / f'{module}.bas').read_text(encoding='ascii')
                lines = source.splitlines()
                at = next(n for n, line in enumerate(lines) if f' {procedure}(' in line and 'Public' in line)
                header: list[str] = []
                for line in reversed(lines[:at]):
                    if not line.startswith("'"):
                        break
                    header.insert(0, line[1:].strip())
                self.assertTrue(any(line.startswith('Rule: ') for line in header), header)
                self.assertTrue(any(line.startswith('Source: ') for line in header), header)
                self.assertIn(python, header)
                self.assertRegex(python.rpartition(' ')[2], QUALNAME)

    def test_the_hand_priced_controls_are_python_s_answers(self) -> None:
        # Design 5, test 9: each hand-written answer of k5_controls.json is what Python gives.
        controls = json.loads(years.CONTROLS.read_text(encoding='utf-8'))
        for entry, walk in zip(controls['walks'], years.control_walks(), strict=True):
            with self.subTest(walk=entry['name']):
                rows = dict(walk.rows)
                field = {name.split('!', 1)[1]: number for number, name in enumerate(WALK_FIELDS, 1)}
                self.assertEqual((rows[(0, field['draw'])], rows[(0, field['funded'])]),
                                 (years.number(entry['draw']), 1.0 if entry['funded'] else 0.0))
        for entry, found in zip(controls['years'], years.controls(), strict=True):
            with self.subTest(year=entry['name']):
                self.assertEqual(found.end, entry.get('end', 'posted'))
                if found.end != 'posted':
                    self.assertEqual(found.code, entry['code'])
                    continue
                self.assertEqual(found.status, entry['status'])
                if 'requested' in entry:
                    self.assertEqual(found.draw, years.number(entry['requested']))
                if 'lower' in entry:
                    self.assertEqual(found.lower, years.number(entry['lower']))
                if 'passes' in entry:
                    self.assertEqual(found.passes, entry['passes'])
        self.assertEqual((len(controls['walks']), len(controls['years'])), (10, 19))

    def test_the_regression_cases_are_named_and_pinned(self) -> None:
        found = years.regression()
        self.assertEqual(years.regression_names(), (*REGRESSION, *REGRESSION_HOUSEHOLDS))
        by_household = Counter(year.name.rsplit(' ', 1)[0] for year in found if year.name not in REGRESSION)
        self.assertEqual(dict(by_household), REGRESSION_HOUSEHOLDS)
        self.assertEqual({year.name: (year.status, year.draw) for year in found if year.name in REGRESSION},
                         REGRESSION)
        self.assertEqual(years.year_receipt(found), RECEIPTS['regression'])

    def test_python_s_receipts_of_the_populations(self) -> None:
        for name in ('recorded', 'constructed', 'stress'):
            with self.subTest(population=name):
                found = list(years.by_population(name))
                self.assertEqual(years.year_receipt(found), RECEIPTS[name])
                expected = SIGNED_ZERO_SUBNORMAL if name == 'constructed' else {}
                self.assertEqual(dict(years.subnormal_values(found)), expected)

    def test_python_identities_hold_on_every_population(self) -> None:
        # Design 5, test 8: S1 to S9, S11 and S12 on Python's own ledgers, before the VBA kernel checks them (K-5f).
        report = engine_identities.check_all()
        print('\n' + report.summary())
        self.assertEqual(dict(report.years), IDENTITY_YEARS)
        self.assertEqual(report.failures, 0, report.summary())
        self.assertEqual({name for name in engine_identities.IDENTITIES if report.checks[name] == 0}, set())

    def test_an_identity_that_fails_is_counted_and_named(self) -> None:
        # A planted ledger fault: a year's tax paid moved by a dollar fails S4 and S6, named.
        report = engine_identities.Report()
        original = engine_identities.check_year

        def planted(report_: engine_identities.Report, name: str, asked: engine_identities.Asked, row: Any,
                    opening: Sequence[float] | None) -> None:
            """Move tax paid by a dollar in the first year, then check."""
            if not report_.first:
                flow = row.audit['Cash_Flow']
                flow['N'] = flow['N'] + 1.0
            original(report_, name, asked, row, opening)

        import unittest.mock as mock
        with mock.patch.object(engine_identities, 'check_year', planted):
            for name, run in list(engine_identities.plans('recorded'))[:1]:
                engine_identities.check_path(report, 'recorded', name, run)
        self.assertGreater(report.failed['S4'], 0)
        self.assertTrue(any(line.startswith('S4 ') for line in report.first), report.first)

    def test_a_shard_takes_every_nth_seed(self) -> None:
        self.assertEqual(shard_seeds(0, 10, '2/4'), (1, 5, 9))
        self.assertEqual(len(shard_seeds(0, 10000, None)), 10000)
        self.assertEqual(sum(len(shard_seeds(0, 10000, f'{k}/4')) for k in range(1, 5)), 10000)
        with self.assertRaises(ValueError):
            shard_seeds(0, 10, '5/4')


class SeededYears(TestCase):
    """The historical first batch and the VBA selection, without LibreOffice: whole, by shard and by stratum.

    The Calc runs compare VBA with this receipt shard by shard; these tests hold the whole batch's pins, which no
    sharded run asserts."""

    def test_the_seeded_receipt_whole_by_shard_and_by_stratum(self) -> None:
        found, unbuilt = first_batch()
        receipt = years.year_receipt(found)
        self.assertEqual({'seeds': 10000, 'built': len(found), 'unbuilt': sum(unbuilt.values()),
                          'funded': receipt['funded'], 'unfunded': receipt['unfunded'], 'refused': receipt['refused'],
                          'review': receipt['review']}, SEEDED)
        self.assertEqual(dict(unbuilt), {'no aim point': SEEDED['unbuilt']})
        self.assertEqual((receipt['refused'], receipt['fault'], receipt['signed_zero'], receipt['cent_limit']),
                         (receipt['not_ported'], 0, 0, 0))
        self.assertEqual({'second_passes': receipt['second_passes'], 'allowance': receipt['allowance'],
                          'compared': len(years.year_ledger(found))}, SEEDED_RUN)
        constants = len(years.year_ledger(()))
        for text, (built, compared) in SEEDED_SHARDS.items():
            with self.subTest(shard=text):
                seeds = set(shard_seeds(0, 10000, text))
                chosen = [year for year in found if int(year.name.split('-')[1]) in seeds]
                self.assertEqual((len(chosen), len(years.year_ledger(chosen))), (built, compared))
        self.assertEqual(sum(built for built, _ in SEEDED_SHARDS.values()), SEEDED['built'])
        self.assertEqual(sum(compared - constants for _, compared in SEEDED_SHARDS.values()),
                         SEEDED_RUN['compared'] - constants)
        summary = years.seeded_summary(found)
        print('\n' + summary.text())
        self.assertEqual(summary.refused_strata(), REFUSED_STRATA)
        self.assertEqual(len(summary.strata()), 90)
        self.assertEqual(summary.walks(), SEEDED_WALKS)
        self.assertEqual(dict(years.python_status_of_refused(found)), REFUSED_PYTHON)
        for status, total in SEEDED_PYTHON.items():
            self.assertEqual(receipt[status.lower()] + REFUSED_PYTHON[status], total)

    def test_a_refused_stratum_is_refused_whole(self) -> None:
        # Each stratum VBA refuses loses every year it holds: no year of it is compared as an answer.
        summary = years.seeded_summary(first_batch()[0])
        for stratum in REFUSED_STRATA:
            with self.subTest(stratum=stratum):
                self.assertEqual(summary.posted_in(stratum), 0)

    def test_positive_slots_do_not_select_a_refused_stratum(self) -> None:
        """Check the actual source seeds, independent of whether the recipe builds."""
        import seeded_cases as seeds
        selected = {seeds.STRATA[stream.source(i) % len(seeds.STRATA)] for i in range(20000)}
        self.assertEqual(selected, set(seeds.STRATA) - set(REFUSED_STRATA))
        self.assertEqual(len(selected), 72)


class YearsInLibreOffice(TestCase):
    """The funding year in headless LibreOffice, one process at a time."""

    created: parity.Outcome
    profile: Path
    folder: Path
    started: float = 0.0

    @classmethod
    def setUpClass(cls) -> None:
        scratch = TemporaryDirectory(prefix='engine-funding-years-')
        cls.addClassCleanup(scratch.cleanup)
        cls.profile = Path(scratch.name).resolve() / 'profile'
        cls.folder = Path(scratch.name).resolve() / 'fixture'
        started = time.monotonic()
        cls.created = parity.create_profile(cls.profile)
        if cls.created.status == 'done':
            parity.install_profile(cls.profile, parity.loader_sources())
        TIMES['profile (created and installed)'] = time.monotonic() - started

    def setUp(self) -> None:
        self.started = time.monotonic()
        self.settled(self.created)

    def tearDown(self) -> None:
        TIMES[self.id().rpartition('.')[2]] = time.monotonic() - self.started

    def settled(self, outcome: parity.Outcome) -> None:
        """Apply the fail-not-skip rule to an outcome that should have been ``done``."""
        verdict, reason = parity.settle(outcome, required=parity.calc_required())
        if verdict == 'fail':
            self.fail(reason)
        if verdict == 'skip':
            SKIPPED.append(f'{self.id()}: {reason}')
            self.skipTest(reason)

    def run_years(self, found: Sequence[years.Year], limit: float) -> parity.Outcome:
        """Write the years and solve them in Calc; a run that does not end done fails (or skips) the test."""
        years.write_years(self.folder, found)
        (self.folder / 'actual.txt').unlink(missing_ok=True)
        outcome = parity.run_macro(self.profile, ENTRY, {parity.FOLDER_VARIABLE: str(self.folder)},
                                   done=self.folder / 'done.txt', limit=limit, started=self.folder / 'started.txt')
        if outcome.status in ('timeout', 'missing'):
            self.settled(outcome)
        self.assertEqual((outcome.status, outcome.detail), ('done', ''))
        return outcome

    def years_equal(self, part: str, found: Sequence[years.Year], limit: float, *,
                    subnormal: dict[tuple[str, str], int] | None = None) -> dict[str, int]:
        """Solve the years in Calc; every value equals Python's by hex, the receipt is Python's, and subnormal values
        are only those named (by household and field, on each side). Returns the receipt."""
        outcome = self.run_years(found, limit)
        self.assertEqual((self.folder / 'answered.txt').read_text(encoding='ascii').strip(), str(len(found)))
        report = parity.compare(self.folder / 'expected.txt', self.folder / 'actual.txt', YEAR_FIELDS,
                                subnormal_allowed=bool(subnormal))
        names = {0: 'constants', **{number: year.name for number, year in enumerate(found, 1)}}
        self.assertTrue(report.exact, report.summary() + ''.join(
            f'\n  {names[d.year]} (pass {d.trial}, item {d.policy}, {d.field}): {d.expected} != {d.actual}'
            for d in report.first))
        self.assertEqual((report.differing, report.missing, report.extra), (0, 0, 0))
        got, _ = read_ledger(self.folder / 'actual.txt', YEAR_FIELDS)
        seen: Counter[tuple[str, str]] = Counter()
        for key, value in got.items():
            if value != 0 and abs(value) < 2.2250738585072014e-308:
                seen[(names[key[2]].rsplit(' ', 1)[0], YEAR_FIELDS[key[3] - 1])] += 1
        self.assertEqual(dict(seen), subnormal or {})
        receipt = counts_in(self.folder / 'receipt.txt')
        self.assertEqual(receipt, counts_in(self.folder / 'receipt_expected.txt'))
        print(f'\n{part}: {len(found)} years in {outcome.seconds:.1f} s of LibreOffice, {report.compared} values equal '
              f'by hex ({report.subnormal} subnormal, named: {dict(seen)}); receipt {receipt}')
        return receipt

    def test_the_vba_years_equal_python_on_the_seeded_cases(self) -> None:
        # Logical slots are sharded before mapping to v4. A case that does not build keeps its slot.
        first, count = seed_batch()
        shard = os.environ.get(SHARD_VARIABLE)
        chosen = shard_seeds(first, count, shard)
        found: list[years.Year] = []
        unbuilt: Counter[str] = Counter()
        for slot in chosen:
            built, missed = years.seeded(stream.source(slot), 1)
            found += built
            unbuilt += missed
        limit = LIMITS['seeded'] * (1 if shard else 4)
        receipt = self.years_equal(f'seeded {first}:{count} shard {shard or "whole"}', found, limit)
        print(f'unbuilt by reason: {dict(unbuilt)}')
        print(years.seeded_summary(found).text())
        self.assertEqual(len(found) + sum(unbuilt.values()), len(chosen))
        self.assertEqual((receipt['review'], receipt['fault'], receipt['refused']), (0, 0, 0))
        self.assertEqual(receipt['posted'], len(found))
        if first in (0, 10000) and count == 10000 and (not shard or shard.endswith('/4')):
            part = int(shard.split('/')[0]) if shard else None
            self.assertEqual(stream.receipt_error(first, chosen, found, dict(unbuilt), part), '')
        if (first, count) == (0, 10000) and (not shard or shard == '1/4'):
            self.negative_controls()

    def negative_controls(self) -> None:
        """Run the two original batches' excluded strata through VBA as separate refusal controls."""
        import seeded_cases as seeds
        blocked = []
        missed: Counter[str] = Counter()
        for seed in range(20000):
            if seeds.STRATA[seed % len(seeds.STRATA)] in REFUSED_STRATA:
                built, skipped = years.seeded(seed, 1)
                blocked.extend(built)
                missed.update(skipped)
            if seed in (9999, 19999):
                first = seed - 9999
                expected = 1895 if first == 0 else 1916
                self.assertEqual(len(blocked), expected)
                self.assertEqual({years.stratum_of(y) for y in blocked}, set(REFUSED_STRATA))
                self.assertEqual({y.code for y in blocked}, {export.WALK_REFUSALS['NotPorted']})
                counts = self.years_equal(f'exclusion controls from {first}', blocked, LIMITS['seeded'])
                self.assertEqual((counts['posted'], counts['refused'], counts['not_ported']), (0, expected, expected))
                print(f'Excluded unbuilt by reason: {dict(missed)}')
                blocked.clear()
                missed.clear()

    def test_every_walk_regression_case_equals_python_by_hex(self) -> None:
        # Design 5, test 2: each named case, its pinned Python outcome, every field by hex.
        found = years.regression()
        self.assertEqual({year.name: (year.status, year.draw) for year in found if year.name in REGRESSION},
                         REGRESSION)
        self.assertEqual(self.years_equal('regression', found, LIMITS['regression']), RECEIPTS['regression'])

    def test_the_vba_years_on_every_recorded_and_constructed_year_and_stress_code(self) -> None:
        # Design 5, test 4: the 2,169 recorded years, the constructed years and the 33 stress codes (with their base
        # path); subnormal values only in constructed-signed-zero.
        for name in ('recorded', 'constructed', 'stress'):
            with self.subTest(population=name):
                found = list(years.by_population(name))
                expected = SIGNED_ZERO_SUBNORMAL if name == 'constructed' else None
                self.assertEqual(self.years_equal(name, found, LIMITS['recorded'], subnormal=expected),
                                 RECEIPTS[name])

    def test_the_vba_years_on_every_price_path(self) -> None:
        # Design 5, test 4: the 312 price paths' years, compared by hex; the receipt is printed (host pow).
        found = list(years.by_population('paths'))
        self.assertEqual(len(found), PATH_YEARS)
        receipt = self.years_equal('price paths', found, LIMITS['paths'])
        self.assertEqual((receipt['review'], receipt['refused'], receipt['fault']), (0, 0, 0))

    def test_the_hand_priced_controls_classify_the_selected_draw(self) -> None:
        """An edge is still an edge when nothing pays. Whole dollars win ties at exhaustion."""
        controls = years.controls()
        selected = [next(case for case in controls if case.name == label) for label in (
            'an Oregon cap tier at capacity: the cent below pays by $0.003',
            'an Oregon cap tier at capacity: nothing pays, the cent is best',
            'the $1,000,000 sale at cost, exactly paid')]
        sources = parity.loader_sources()
        anchor = '                code = YearSettle()'
        self.assertEqual(sources['ParityFunding'].count(anchor), 1)
        probe = sources['ParityFunding'].replace(anchor, anchor + """
                If code <> 0 Then Refuse "Control failed to settle."
                If n < 3 Then
                    If EngineFunding_LegalKind() <> 4 Then Refuse "Expected a listed edge cent."
                    If EngineFunding_Selected() <> EngineWalk_Selection(1) Then Refuse "Wrong selected request."
                Else
                    If EngineFunding_LegalKind() <> 2 Then Refuse "Whole capacity classified as exhaustion."
                End If""")
        parity.install_profile(self.profile, {**sources, 'ParityFunding': probe})
        try:
            self.years_equal('funding detail kinds', selected, LIMITS['controls'])
        finally:
            parity.install_profile(self.profile, sources)

    def test_the_hand_priced_controls_equal_python(self) -> None:
        # Design 5, test 9: the year controls in the funding mode, the walk controls in the table mode.
        found = years.controls()
        receipt = self.years_equal('year controls', found, LIMITS['controls'])
        self.assertEqual((receipt['fault'], receipt['cent_limit'], receipt['second_passes']), (5, 2, 1))
        walks = years.control_walks()
        export.write_walks(self.folder, 'table', walks)
        outcome = parity.run_macro(self.profile, ENTRY, {parity.FOLDER_VARIABLE: str(self.folder)},
                                   done=self.folder / 'done.txt', limit=LIMITS['controls'],
                                   started=self.folder / 'started.txt')
        self.assertEqual((outcome.status, outcome.detail), ('done', ''))
        report = parity.compare(self.folder / 'expected.txt', self.folder / 'actual.txt', WALK_FIELDS)
        self.assertTrue(report.exact, report.summary())
        print(f'\nwalk controls: {len(walks)} walks in {outcome.seconds:.1f} s, {report.compared} values equal by hex')

    def test_each_year_mutant_ends_as_the_table_says(self) -> None:
        found = mutant_years()
        names = {number: year.name for number, year in enumerate(found, 1)}
        controls = {year.name for year in years.controls()} | {SIGNED_ZERO_YEAR}
        self.addCleanup(parity.install_profile, self.profile, parity.loader_sources())
        self.assertEqual(set(MUTANT_CAUGHT), set(MUTANTS))
        self.assertEqual(set(EQUIVALENT) & set(SURVIVING), set())
        for name, (module, old, new) in MUTANTS.items():
            with self.subTest(mutant=name):
                sources = parity.loader_sources()
                self.assertEqual(sources[module].count(old), 1, old)
                parity.install_profile(self.profile, {**sources, module: sources[module].replace(old, new)})
                years.write_years(self.folder, found)
                (self.folder / 'actual.txt').unlink(missing_ok=True)
                outcome = parity.run_macro(self.profile, ENTRY, {parity.FOLDER_VARIABLE: str(self.folder)},
                                           done=self.folder / 'done.txt', limit=LIMITS['mutants'],
                                           started=self.folder / 'started.txt')
                if outcome.status in ('timeout', 'missing'):
                    self.settled(outcome)
                if outcome.status != 'done':
                    caught = {f'the run: {outcome.detail}'}
                else:
                    rows, _ = read_ledger(self.folder / 'expected.txt', YEAR_FIELDS)
                    got, _ = read_ledger(self.folder / 'actual.txt', YEAR_FIELDS)
                    moved = {names.get(key[2], 'constants') for key in set(rows) | set(got)
                             if key not in got or key not in rows or bits(rows[key]) != bits(got[key])}
                    caught = {year for year in moved if year in controls}
                    if moved - controls:
                        caught.add('regression')
                self.assertEqual(caught, set(MUTANT_CAUGHT[name]))
                self.assertEqual(bool(caught), name not in EQUIVALENT and name not in SURVIVING)
                print(f'\nmutant {name!r}: ' + (f'caught by {", ".join(sorted(caught))}' if caught else
                                                 f'equivalent: {EQUIVALENT[name]}' if name in EQUIVALENT else
                                                 f'survived: {SURVIVING[name]}') + f' in {outcome.seconds:.1f} s')

    def test_a_manifest_that_counts_neither_walks_nor_years_is_refused(self) -> None:
        self.folder.mkdir(parents=True, exist_ok=True)
        write_manifest(self.folder, Manifest('funding', fields_digest(YEAR_FIELDS), {}))
        outcome = parity.run_macro(self.profile, ENTRY, {parity.FOLDER_VARIABLE: str(self.folder)},
                                   done=self.folder / 'done.txt', limit=60.0, started=self.folder / 'started.txt')
        if outcome.status in ('timeout', 'missing'):
            self.settled(outcome)
        self.assertEqual(outcome.status, 'failed')
        self.assertRegex(outcome.detail, re.escape('counts its walks (count_walks) or its years (count_years)'))


if __name__ == '__main__':
    main()

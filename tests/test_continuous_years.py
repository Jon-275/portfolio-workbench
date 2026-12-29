"""Run the opening and settlement loop without injecting Python balances into the host."""

from collections import Counter
from dataclasses import replace
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import engine_parity as parity
import engine_year_opening as opening
from engine_fixture import changed_plan, read_ledger
from parity_fields import ANNUAL_FIELDS, OPENING_FIELDS, STATE_PLACES, fields_digest
from risk_engine.ledger import STAGED

ENTRY = 'Standard.ParityFunding.ParityFunding_Run'
FIELDS = (*OPENING_FIELDS, *(f'Close!{place}' for place in STATE_PLACES), 'Close!conversion')


class ContinuousContract(unittest.TestCase):
    """The host must calculate all subsequent state itself."""

    def test_savings_avoids_an_overflow_before_the_minimum(self) -> None:
        """Calc may return infinity where Excel raises error 6, so verify the guard itself."""
        import math
        from pyopenvba.interpreter import Interpreter

        modules = parity.loader_sources()
        source = modules['EngineSettle']
        self.assertIn('room = LimitByShare(room, mAnnual(95), share)', source)
        self.assertIn('room = LimitByShare(room, mAnnual(96), otherShare)', source)
        vm = Interpreter()
        vm.add_module(modules['EngineQuote'], name='EngineQuote')
        vm.add_module(source, name='EngineSettle')
        self.assertEqual(vm.run('LimitByShare', (93200., 7500., 1e-306)), 93200.)
        self.assertEqual(vm.run('LimitByShare', (93200., 0., 1e-306)), 0.)

        # The rounded product is exactly 525, but dividing it reduces room by one ULP.
        room, fraction = 7500., .07
        self.assertEqual(room * fraction, 525.)
        self.assertLess(525. / fraction, room)
        for cap in (math.nextafter(525., 0.), 525., math.nextafter(525., math.inf)):
            self.assertEqual(vm.run('LimitByShare', (room, cap, fraction)), min(room, cap / fraction))

    def test_membership_cannot_drop_or_repeat_a_plan(self) -> None:
        """The named cohorts overlap. Membership is checked before comparing any values."""
        households = opening.opening_households()
        plans = tuple(households)
        for name, plan in households.items():
            self.assertTrue(0 <= plan.values[8] <= plan.values[53] <= 125, name)
        groups = opening.cohorts(plans)
        self.assertEqual({name: len(group) for name, group in groups.items()},
                         {'facts': 71, 'taxed': 21, 'matrix': 13, 'older': 3, 'audit': 22})
        self.assertEqual(set().union(*groups.values()), set(plans))
        for name in ('ca-joint', 'texas-example', 'audit-edge-oregon', 'older-single-profile', 'constructed-signed-zero'):
            omitted = tuple(n for n in plans if n != name)
            for invalid in (omitted, (*omitted, omitted[0]), (*omitted, 'unlisted')):
                with self.subTest(name=name), self.assertRaises(ValueError):
                    opening.cohorts(invalid)

    def test_input_contains_no_python_state(self) -> None:
        """Only the year identity is needed for a baseline run."""
        name = 'ks-single'
        plan = opening.run_household(name, opening.opening_households()[name])
        with TemporaryDirectory() as scratch:
            folder = Path(scratch) / 'fixture'
            opening.write_opening(folder, [plan], continuous=True)
            lines = (folder / name / 'years.txt').read_text('ascii').splitlines()
            self.assertEqual(len(lines), len(plan.opened) + 1)
            self.assertTrue(all(row.startswith('year ') for row in lines[1:]))
            self.assertEqual(plan.opened[0].top, plan.start)
            for prior, current in zip(plan.opened, plan.opened[1:]):
                self.assertEqual(prior.close, current.top)
            self.assertEqual(len(plan.opened[-1].close), 30 + 2 * len(plan.opened))

    def test_duplicate_folder_names_refused(self) -> None:
        """The second occurrence must never overwrite the first plan's year rows."""
        name = 'ks-single'
        plan = opening.run_household(name, opening.opening_households()[name])
        with TemporaryDirectory() as scratch:
            with self.assertRaisesRegex(ValueError, 'duplicate household'):
                opening.write_opening(Path(scratch), [plan, plan], continuous=True)

    def test_only_the_opening(self) -> None:
        """An end age equal to the opening age has no year to fund."""
        seed = opening.opening_households()['ks-single']
        plan = opening.run_household('only-start', changed_plan(seed, 'only-start', {53: seed.values[8]}))
        self.assertEqual(plan.opened, ())
        with TemporaryDirectory() as scratch:
            folder = Path(scratch)
            opening.write_opening(folder, [plan], continuous=True)
            self.assertEqual((folder / plan.name / 'years.txt').read_text(), 'count 0\n')

    def test_annual_keys_and_values(self) -> None:
        """Unconditional fields are mandatory. An omitted optional value is different from a present zero."""
        from parity_fields import FIELDS, fields_digest
        self.assertEqual(ANNUAL_FIELDS[:98], FIELDS)
        self.assertEqual(len(ANNUAL_FIELDS), 105)
        self.assertIn(fields_digest(ANNUAL_FIELDS), parity.loader_sources()['ParityFunding'])
        plan = opening.run_household('ks-single', opening.opening_households()['ks-single'])
        rows = opening.annual_ledger((plan,))
        self.assertEqual(len(rows), 4 * 102)
        self.assertFalse(any(k[3] in (99, 100, 101) for k in rows))
        key = next(k for k, v in rows.items() if k[3] > 98 and v == 0)
        changed = dict(rows)
        del changed[key]
        report = parity.compare_values(rows, changed, ANNUAL_FIELDS)
        self.assertFalse(report.exact)
        self.assertEqual(report.missing, 1)
        first = plan.opened[0]
        with self.assertRaisesRegex(ValueError, 'incomplete annual'):
            opening.annual_ledger((replace(plan, opened=(replace(first, audit=first.audit[1:]),)),))

    def test_controls_before_commit(self) -> None:
        """Validate rates, HSA and the cash operand and require the harness purity gate."""
        src = parity.loader_sources()
        year = src['EngineYear']
        settle = src['EngineSettle']
        harness = src['ParityFunding']
        with self.subTest('returns'):
            self.assertIn('If rate < -1 Or Not EngineMath_Finite(rate)', year)
        with self.subTest('cash'):
            self.assertIn('sizes(7) = EngineYear.mVector(QF_CASH_INCOME) + EngineQuote.mOut(QO_PREMIUM_CREDIT)', settle)
            self.assertIn('If Abs(sizes(j)) > biggest Then biggest = Abs(sizes(j))', settle)
        with self.subTest('HSA'):
            start = settle.index('retained = closing(YS_HSA)')
            self.assertIn('"S8"', settle[start:settle.index('closing(YS_HSA) = PyMax', start)])
        with self.subTest('purity'):
            self.assertIn('EngineQuote_Pure()', harness)
            self.assertIn('If EngineFunding_RepriceAnnual() <> QS_PRICED Then', harness)
            self.assertIn('EngineFunding_RepriceAnnual = EngineQuote_Plain(mRequested, mConvert)', src['EngineFunding'])
            cleanup = harness.split('Public Sub ParityFunding_RunIn(', 1)[1].split('Cleanup:', 1)[1]
            self.assertIn('EngineFunding_RevokeAnnual', cleanup.split('    Reset', 1)[0])

    def test_packaged_settlement(self) -> None:
        """A callable module must survive packaging and be used on the chained route."""
        sources = parity.loader_sources()
        self.assertIn('EngineSettle', sources)
        self.assertIn('EngineSettle_Post', sources['ParityFunding'])

    def test_posting_checks_are_reached(self) -> None:
        """The settlement must include every numerical check before committing the close."""
        source = parity.loader_sources()['EngineSettle']
        for identity in ('S2', 'S3', 'S4', 'S5', 'S6', 'S7', 'S8', 'S9', 'S11'):
            with self.subTest(identity=identity):
                self.assertIn(f'"{identity}"', source)
        self.assertLess(source.index('CheckBalance k,'), source.index('EngineYear_Commit k,'))

    def test_policy_positions_and_source_years(self) -> None:
        """The policy uses numeric zero for no state, and missing California years outside California."""
        inputs = opening.opening_households()
        texas = opening.run_household('tx-single', inputs['tx-single'], detail=True)
        california = opening.run_household('ca-joint', inputs['ca-joint'], detail=True)
        self.assertEqual(len(opening.POLICY_FIELDS), 179)
        self.assertEqual(opening.POLICY_FIELDS[75], 'year_policy.state_kind')
        for plan, state in ((texas, 0), (california, 1)):
            row = plan.opened[0]
            cells = dict(row.policy)
            published = plan.inputs.law['B219'] == 1
            self.assertEqual(cells[1], row.calendar_year)
            self.assertEqual(cells[76], state)
            self.assertEqual({cells[i] for i in range(135, 142)}, {2027 if published else 2026})
            self.assertEqual({cells.get(i) for i in range(142, 146)},
                             {None} if not state else {2026 if published else 2025})
        rows = opening.policy_ledger((texas, california))
        blank = [name for name in opening.POLICY_FIELDS if name in STAGED]
        for path, plan, missing in ((1, texas, len(blank) + 4), (2, california, len(blank))):
            self.assertEqual(sum(key[0] == path for key in rows), len(plan.opened) * (len(opening.POLICY_FIELDS) - missing))
        self.assertEqual(max(key[3] for key in rows), len(opening.POLICY_FIELDS))
        for plan in (texas, california):
            first = plan.opened[0]
            for changed in (first.policy[:-1], first.policy[1:], (*first.policy, first.policy[-1])):
                with self.assertRaisesRegex(ValueError, 'Wrong conditional policy columns'):
                    opening.policy_ledger((replace(plan, opened=(replace(first, policy=changed),)),))
        sources = parity.loader_sources()
        self.assertIn('EngineLedger_PolicyRow', sources['EngineKernel'])
        self.assertIn('EngineKernel_Policy(', sources['ParityFunding'])
        for name, listed in (('POLICY', opening.POLICY_FIELDS), ('DETAIL', opening.DETAIL_FIELDS)):
            self.assertIn(f'Private Const {name}_DIGEST As String = "{fields_digest(listed)}"', sources['ParityFunding'])
            # The harness asks for every column of the list, up to the last one.
            last = listed[-1].replace('.', '_').upper()
            self.assertIn(f'Public Const {last} As Long = {len(listed)}\n', sources['EngineLedgerFields'].replace('\r\n', '\n'))
            self.assertRegex(sources['ParityFunding'], rf'For j = 1 To {last}\r?\n +If EngineKernel_{name.title()}\(k, j, value\)')

    def test_selected_draw_and_pass_evidence(self) -> None:
        """Mandatory posting can erase the request. A retry must not erase the first pass's counters."""
        name = 'tx-single'
        inputs = opening.opening_households()
        plan = opening.run_household(name, inputs[name], detail=True)
        retry = opening.run_household('x-tx-single-retry', inputs['x-tx-single-retry'], detail=True)
        rows = opening.detail_ledger((plan, retry))
        def fields(path: int, year: int, *indices: int) -> tuple[float, ...]:
            return tuple(rows[path, 0, year, index] for index in indices)
        self.assertEqual(fields(1, 2027, 4, 7, 8, 9, 10), (0., 2., 0., 0., 0.))
        self.assertEqual(fields(1, 2066, 4, 5, 6, 7, 8), (57151.71600540916, 0., 0., 1., 1.))
        self.assertEqual(fields(2, 2029, 3, 4, 7, 10, 11, 12, 13), (2., 40611.0577656813, 3., 1., 2., 0., 1.))
        self.assertEqual(fields(2, 2029, 15, 16, 30, 31), (8., 12., 5., 7.))
        self.assertNotIn((2, 0, 2029, 14), rows)
        self.assertFalse(any(key[3] > 44 for key in rows))
        sources = parity.loader_sources()
        self.assertIn('EngineFunding_LegalKind()', sources['EngineFunding'])
        self.assertIn('EngineKernel_Detail(', sources['ParityFunding'])
        self.assertIn('mDetail(k, 2) = EngineFacts.mFact(k, FACT_AGE)', sources['EngineKernel'])
        self.assertIn('Already settled', sources['EngineFunding'])
        self.assertIn('Another pass is due', sources['EngineFunding'])
        source = sources['EngineFunding']
        revoke = source.split('Public Sub EngineFunding_ClearDetail()', 1)[1].split('End Sub', 1)[0]
        self.assertIn('mCanSettle = False', revoke)
        settle = source.split('Public Sub EngineFunding_Settle()', 1)[1].split('End Sub', 1)[0]
        self.assertLess(settle.index('If Not mCanSettle'), settle.index('EngineFunding_ClearDetail'))
        self.assertLess(settle.index('EngineFunding_ClearDetail'), settle.index('QuoteAt request'))

    def test_invalidate_before_any_failing_open(self) -> None:
        """Do not leave a selection, rate row or annual result available after a bad request."""
        source = parity.loader_sources()['EngineYear']
        for name in ('Open', 'OpenRates'):
            body = source.split(f'Public Sub EngineYear_{name}(', 1)[1].split('End Sub', 1)[0]
            self.assertLess(body.index('    InvalidateOpening'), body.index('    If k < 1'))
        reset = source.split('Private Sub InvalidateOpening()', 1)[1].split('End Sub', 1)[0]
        for action in ('mYear = 0', 'mSelected = 0', 'mPosting = 0', 'mRateYear = 0', 'EngineSettle_Reset'):
            self.assertIn(action, reset)

    def test_return_tape_contract(self) -> None:
        """All four accounts use the supplied row, even when a rate is zero."""
        sources = parity.loader_sources()
        self.assertIn('EngineKernel_Project(', sources['EngineKernel'])
        self.assertNotIn('FACT_BASELINE_', sources['EngineSettle'])
        self.assertEqual(sources['EngineSettle'].count('EngineYear_Rate(k,'), 4)
        self.assertIn('EngineKernel_Project(', sources['ParityFunding'])

    def test_rates_change_the_close_before_the_next_quote(self) -> None:
        """A first-year shock changes taxable growth and the next question, never the opening question."""
        name = 'payroll-ks-joint'
        inputs = opening.opening_households()[name]
        zero = ((0.,) * 4,) * 43
        normal = opening.run_household(name, inputs, returns=zero)
        changed = opening.run_household(name, inputs, returns=((.125, -.25, .5, -.5), *zero[1:]))
        self.assertEqual(normal.opened[0].year.vector, changed.opened[0].year.vector)
        self.assertEqual(normal.opened[0].close[0], 392722.2855)
        self.assertEqual(changed.opened[0].close[0], 441812.5711875)
        self.assertNotEqual(normal.opened[1].year.vector, changed.opened[1].year.vector)
        with self.assertRaisesRegex(ValueError, 'Market path'):
            opening.run_household(name, inputs, returns=zero[:-1])


class ChainedInCalc(unittest.TestCase):
    """The same actual VBA route carries the final state and the full two-owner history."""

    @classmethod
    def setUpClass(cls) -> None:
        """Use a private profile and load the candidate once."""
        scratch = TemporaryDirectory(prefix='continuous-years-')
        cls.addClassCleanup(scratch.cleanup)
        cls.profile = Path(scratch.name).resolve() / 'profile'
        cls.folder = Path(scratch.name).resolve() / 'fixture'
        result = parity.create_profile(cls.profile)
        verdict, reason = parity.settle(result, required=parity.calc_required())
        if verdict == 'skip':
            raise unittest.SkipTest(reason)
        if verdict != 'run':
            raise AssertionError(reason)
        parity.install_profile(cls.profile, parity.loader_sources())

    def test_tiny_positive_savings_share_keeps_the_other_owners_limit(self) -> None:
        """A finite savings limit must not depend on an overflowing intermediate quotient."""
        import python_baseline
        import saved_ledger

        source = saved_ledger.plan_inputs(python_baseline.read('tx-joint'))
        cases = (('primary', 1., 4100.), ('tiny', 1e-306, 7500.), ('split', .5, 15000.), ('spouse', 0., 4100.))
        plans = []
        for name, share, limit in cases:
            inputs = changed_plan(source, name, {91: share, 53: 36})
            plan = opening.run_household(name, inputs)
            first = dict(plan.opened[0].audit)
            self.assertEqual((first[95], first[96], first[55]), (7500., 7500., limit))
            plans.append(plan)
        self.compare(tuple(plans))

    def run_host(self) -> parity.Outcome:
        """Never reuse an earlier answer."""
        return parity.run_macro(self.profile, ENTRY, {parity.FOLDER_VARIABLE: str(self.folder)},
                                done=self.folder / 'done.txt', started=self.folder / 'started.txt', limit=2700)

    def compare(self, population: tuple[opening.Household, ...]) -> None:
        """Hold every close, opening, vector and funding answer to Python, by bits."""
        opening.write_opening(self.folder, population, continuous=True)
        outcome = self.run_host()
        self.assertEqual(outcome.status, 'done', outcome)
        years = sum(len(plan.opened) for plan in population)
        self.assertEqual((self.folder / 'answered.txt').read_text().strip(), str(years))
        self.assertEqual((self.folder / 'receipt.txt').read_text(), (self.folder / 'receipt_expected.txt').read_text())
        expected, actual = self.folder / 'expected.txt', self.folder / 'actual.txt'
        report = parity.compare(expected, actual, FIELDS, subnormal_allowed=True)
        self.assertTrue(report.exact, report.summary() + str(report.first))
        self.assertEqual(report.compared, sum(1 for _ in expected.read_text().splitlines()))
        rows, repeated = read_ledger(actual, FIELDS)
        self.assertFalse(repeated)
        for (step, item, ordinal, field), value in rows.items():
            if value != 0 and abs(value) < 2 ** -1022:
                names = [plan.name for plan in population for _ in plan.opened]
                name = names[ordinal - 1] if ordinal else population[item - 1].name
                self.assertEqual(name, 'constructed-signed-zero', (name, FIELDS[field - 1]))
        accruals = opening.annual_ledger(population)
        annual, repeated = read_ledger(self.folder / 'actual_annual.txt', ANNUAL_FIELDS)
        self.assertFalse(repeated)
        self.assertEqual(accruals.keys(), annual.keys())
        for key, value in annual.items():
            if value != 0 and abs(value) < 2 ** -1022:
                self.assertEqual(population[key[0] - 1].name, opening.SIGNED_ZERO)
        if years:
            ledger = parity.compare_values(accruals, annual, ANNUAL_FIELDS, subnormal_allowed=True)
            self.assertTrue(ledger.exact, ledger.summary() + str(ledger.first))
        print(f'{len(annual)} audited annual values matched.')
        print(f'Continuous: {len(population)} plans, {years} years, {report.compared} equal values')


    def test_policy_year_sources_and_reload(self) -> None:
        """Toggle published assumptions on a joint plan. Repricing must retire the old projection."""
        name = 'ca-joint'
        inputs = opening.opening_households()[name]
        for published in (0, 1):
            facts = changed_plan(inputs, name, {53: inputs.values[8] + 2}, law={'B219': published})
            plan = opening.run_household(name, facts, detail=True)
            opening.write_supplied(self.folder, plan, (None,))
            result = self.run_host()
            self.assertEqual(result.status, 'done', result)
            rows, repeated = read_ledger(self.folder / 'actual_policy.txt', opening.POLICY_FIELDS)
            self.assertFalse(repeated)
            self.assertEqual(len(rows), 2 * sum(name not in STAGED for name in opening.POLICY_FIELDS))
            self.assertTrue({(1, 0, year, opening.RMD_DIVISOR) for year in (2027, 2028)} <= set(rows))
            for year in (2027, 2028):
                self.assertEqual({rows[1, 0, year, j] for j in range(135, 142)}, {2026 + published})
                self.assertEqual({rows[1, 0, year, j] for j in range(142, 146)}, {2025 + published})
            report = parity.compare_values(opening.policy_ledger((plan,)), rows, opening.POLICY_FIELDS)
            self.assertTrue(report.exact, report.summary() + str(report.first))
        clean = parity.loader_sources()
        anchor = '        If EngineKernel_Posted() <> years Then'
        self.assertEqual(clean['ParityFunding'].count(anchor), 1)
        changes = ('EnginePolicy_Build', 'EnginePlan_SetLaw 219, 2, 0',
                   'EngineStatePolicy_Select SP_NONE', 'SetupProjection folderName',
                   'EnginePolicy_SelectKansas 1', 'EngineFacts_Build False')
        try:
            for change in changes:
                with self.subTest(change=change):
                    changed = clean['ParityFunding'].replace(anchor, '        ' + change + '\n' + anchor)
                    parity.install_profile(self.profile, {**clean, 'ParityFunding': changed})
                    failed = self.run_host()
                    self.assertEqual(failed.status, 'failed', failed)
                    self.assertIn('No completed projection', failed.detail)
                    self.assert_no_result()
            for change in ('EngineFacts_Build False', 'EnginePolicy_Build', 'EnginePlan_SetLaw 219, 2, 0'):
                with self.subTest(restart=change):
                    call = '        ended = EngineKernel_Project(years, supplied, rates)'
                    self.assertEqual(clean['ParityFunding'].count(call), 1)
                    changed = clean['ParityFunding'].replace(call, '        ' + change + '\n' + call)
                    parity.install_profile(self.profile, {**clean, 'ParityFunding': changed})
                    failed = self.run_host()
                    self.assertEqual(failed.status, 'failed', failed)
                    self.assertIn('Rebuild projection inputs', failed.detail)
                    self.assert_no_result()
        finally:
            parity.install_profile(self.profile, clean)
        (self.folder / 'policy_schema.txt').write_text('wrong\n')
        failed = self.run_host()
        self.assertEqual(failed.status, 'failed', failed)
        self.assertIn('Wrong policy schema', failed.detail)
        self.assert_no_result()

    def test_rejected_constant_reload(self) -> None:
        """Catch a truncated replacement. Rebuilding without a successful reload must refuse stale data."""
        name = 'ca-joint'
        plan = opening.opening_households()[name]
        plan = changed_plan(plan, name, {53: plan.values[8] + 1})
        opening.write_supplied(self.folder, opening.run_household(name, plan), (None,))
        sources = parity.loader_sources()
        anchor = '        If EngineKernel_Posted() <> years Then'
        cases = (
            ('EngineLegal_SetConstants 1', 'No completed projection'),
            ('ReDim partial(1 To 7)\n    EngineYear_SetConstants partial, 1', 'No completed projection'),
            ('ReDim partial(1 To 89)\n    On Error Resume Next\n    EngineStatePolicy_SetLaw partial, 90\n'
             '    On Error GoTo 0\n    EngineStatePolicy_Build', 'state law constants are not set'),
            ('ReDim partial(1 To 1)\n    On Error Resume Next\n    EngineYear_SetConstants partial, 1\n'
             '    On Error GoTo 0\n    EngineYear_Start', 'year constants are not set'),
        )
        try:
            for body, reason in cases:
                with self.subTest(body=body):
                    changed = sources['ParityFunding'].replace(anchor, '        BadReload\n' + anchor)
                    changed += ("\n' Exercise rejected loads.\nPrivate Sub BadReload()\n"
                                "    Dim partial() As Double\n    " + body + "\nEnd Sub\n")
                    parity.install_profile(self.profile, {**sources, 'ParityFunding': changed})
                    failed = self.run_host()
                    self.assertEqual(failed.status, 'failed', failed)
                    self.assertIn(reason, failed.detail)
                    self.assert_no_result()
        finally:
            parity.install_profile(self.profile, sources)
        self.assertEqual(self.run_host().status, 'done')

    def test_supplied_returns_and_restart(self) -> None:
        """Use a single VBA invocation per household. Each scenario starts from its own opening."""
        inputs = opening.opening_households()
        for name in ('payroll-ks-joint', 'payroll-fl-joint-fixed', 'x-tx-single-aca',
                     'tx-single', 'x-tx-single-retry', 'tx-joint', 'ca-joint', 'or-joint', 'mo-joint', 'ks-single'):
            with self.subTest(name=name):
                plan = inputs[name]
                if name == 'x-tx-single-aca':
                    plan = changed_plan(plan, name, {8: 50, 10: 50, 53: 57})
                if name == 'tx-joint':
                    plan = changed_plan(plan, name, {8: 60, 9: 55, 10: 61, 53: 63, 97: 2})
                if name == 'ks-single':
                    plan = changed_plan(plan, 'empty', {53: plan.values[8]})
                base = opening.run_household(name, plan, detail=True)
                n = len(base.opened)
                zero = ((0.,) * 4,) * n
                shock = ((.125, -.25, .5, -.5), (-.5, .125, -.25, .5), *zero)[:n]
                loss = (((-1.,) * 4,) + zero)[:n]
                late = (*shock[:3], *shock[1:2], *zero)[:n]
                tapes = (None, zero, shock, loss, late, None)
                runs = tuple(base if tape is None else opening.run_household(name, plan, returns=tape, detail=True)
                             for tape in tapes)
                if name == 'tx-joint':
                    self.assertEqual([dict(row.detail)[2] for row in base.opened], [61., 62., 63.])
                if name == 'payroll-fl-joint-fixed':
                    self.assertEqual(runs[3].opened[0].close[:4], (0., 0., 12720.50, 0.))
                if name == 'x-tx-single-aca':
                    self.assertEqual([row.seasoned[0] for row in runs[2].opened],
                                     [0., 0., 0., 0., 0., 10250., 10506.25])
                opening.write_supplied(self.folder, base, tapes)
                result = self.run_host()
                self.assertEqual(result.status, 'done', result)
                self.assertEqual((self.folder / 'answered.txt').read_text().strip(), str(n * len(tapes)))
                policy = opening.policy_ledger(runs)
                observed, repeated = read_ledger(self.folder / 'actual_policy.txt', opening.POLICY_FIELDS)
                self.assertFalse(repeated)
                self.assertEqual(len(observed), len(policy))
                if n:
                    checked = parity.compare_values(policy, observed, opening.POLICY_FIELDS)
                    self.assertTrue(checked.exact, checked.summary() + str(checked.first))
                    print(f'{name}: {checked.compared} policy values matched.')
                detail = opening.detail_ledger(runs)
                posted, repeated = read_ledger(self.folder / 'actual_detail.txt', opening.DETAIL_FIELDS)
                self.assertFalse(repeated)
                self.assertEqual(len(posted), len(detail))
                if n:
                    checked = parity.compare_values(detail, posted, opening.DETAIL_FIELDS)
                    self.assertTrue(checked.exact, checked.summary() + str(checked.first))
                    print(f'{name}: {checked.compared} funding detail values matched.')
                expected = opening.annual_ledger(runs)
                for path, run in enumerate(runs, 1):
                    for row in run.opened:
                        for place, value in enumerate(row.close, 1):
                            if place <= len(STATE_PLACES):
                                key = path, 0, row.calendar_year, len(ANNUAL_FIELDS) + place
                            else:
                                key = path, place - len(STATE_PLACES), row.calendar_year, len(opening.PATH_FIELDS)
                            expected[key] = value
                actual, repeats = read_ledger(self.folder / 'actual_annual.txt', opening.PATH_FIELDS)
                self.assertFalse(repeats)
                self.assertEqual(len(actual), len(expected))
                if n:
                    report = parity.compare_values(expected, actual, opening.PATH_FIELDS)
                    self.assertTrue(report.exact, report.summary() + str(report.first))
                    print(f'{name}: {report.compared} path values matched.')

    def test_reject_invalid_tape(self) -> None:
        """Fail closed even after a successful first path and recover on the next run."""
        name = 'ks-single'
        base = opening.run_household(name, opening.opening_households()[name])
        tape = ((0.,) * 4,) * len(base.opened)
        opening.write_supplied(self.folder, base, (None, tape))
        path = self.folder / 'returns.txt'
        original = path.read_text()
        row = opening._line('rates', tape[0])
        year = opening._line('year', (float(base.opened[0].calendar_year), 1.))
        wrong = opening._line('year', (float(base.opened[0].calendar_year), 2.))
        below = opening._line('rates', (-1.0000000000000002, 0., 0., 0.))
        for change, detail in ((original.replace(year, wrong, 1), 'Wrong rate year'),
                               (original.replace(row, below, 1), 'Invalid market return'),
                               (original.replace(row, opening._line('rates', (0.,) * 3), 1), 'four rates'),
                               (original.replace(row, '', 1), 'rates'),
                               (original + row, 'trailing')):
            with self.subTest(detail=detail):
                self.assertNotEqual(change, original)
                path.write_text(change)
                outcome = self.run_host()
                self.assertEqual(outcome.status, 'failed', outcome)
                self.assertIn(detail, outcome.detail)
                self.assert_no_result()
        path.write_text(original)
        self.assertEqual(self.run_host().status, 'done')

    def test_restart_and_injected_state(self) -> None:
        """Reject a top supplied by Python, then run A/B/A on the same host profile."""
        names = ('ks-single', 'x-tx-single-retry')
        inputs = opening.opening_households()
        first, second = (opening.run_household(n, inputs[n]) for n in names)
        opening.write_opening(self.folder, [first], continuous=True)
        with (self.folder / first.name / 'years.txt').open('a') as file:
            file.write('state 0\n')
        outcome = self.run_host()
        self.assertEqual(outcome.status, 'failed', outcome)
        self.assertIn('does not hold the years', outcome.detail)
        self.assertFalse((self.folder / 'receipt.txt').exists())
        self.assertFalse((self.folder / 'answered.txt').exists())
        self.compare((first, second, replace(first, name="repeat-ks-single")))

    def test_opening_only_then_bad_manifest(self) -> None:
        """Do not leave evidence from an earlier run when the next manifest fails to load."""
        seed = opening.opening_households()['ks-single']
        plan = opening.run_household('only-start', changed_plan(seed, 'only-start', {53: seed.values[8]}))
        self.compare((plan,))
        manifest = self.folder / 'manifest.txt'
        manifest.write_text(manifest.read_text().replace('fields_digest ', 'fields_digest wrong'))
        outcome = self.run_host()
        self.assertEqual(outcome.status, 'failed', outcome)
        self.assertIn('Wrong continuous field list', outcome.detail)
        self.assert_no_result()

    def assert_no_result(self) -> None:
        """Even a fault in a later year invalidates the whole run."""
        for name in ('actual.txt', 'answered.txt', 'receipt.txt', 'actual_annual.txt', 'actual_base.txt', 'actual_detail.txt', 'actual_policy.txt', 'actual_ledger.txt', 'path_audit.txt', 'audit.txt'):
            self.assertFalse((self.folder / name).exists(), name)
        self.assertFalse(parity.holders(self.profile))

    def test_settlement_cannot_repeat_or_skip_the_retry(self) -> None:
        """Exercise the API misuse against real funding questions, outside the production loop."""
        name = 'x-tx-single-retry'
        plan = opening.run_household(name, opening.opening_households()[name])
        opening.write_supplied(self.folder, plan, (None,))
        clean = parity.loader_sources()
        anchor = '        Do While EngineFunding_NextPass()\n        Loop\n        EngineFunding_Settle'
        self.assertEqual(clean['EngineFunding'].count(anchor), 1)
        for change, reason in ((anchor + '\n        EngineFunding_Settle', 'Already settled'),
                               (anchor.replace('        Loop', '            EngineFunding_Settle\n        Loop')
                                .removesuffix('\n        EngineFunding_Settle'), 'Another pass is due')):
            with self.subTest(reason=reason):
                mutant = clean['EngineFunding'].replace(anchor, change)
                parity.install_profile(self.profile, {**clean, 'EngineFunding': mutant})
                try:
                    result = self.run_host()
                    self.assertEqual(result.status, 'failed', result)
                    self.assertIn(reason, result.detail)
                    self.assert_no_result()
                finally:
                    parity.install_profile(self.profile, clean)

    def test_subcent_reason_uses_only_the_settled_pass(self) -> None:
        """Inject a gap and opposite counter values into the display step after successful settlement."""
        name = 'ks-single'
        plan = opening.run_household(name, opening.opening_households()[name])
        opening.write_supplied(self.folder, plan, (None,))
        clean = parity.loader_sources()
        anchor = '    cent = cent / 100'
        self.assertEqual(clean['EngineKernel'].count(anchor), 1)
        kernel = clean['EngineKernel'].replace(anchor, anchor + """
    funded = False
    gap = cent / 2
    If k = 3 Then gap = 0
    If k = 4 Then gap = cent""")
        counter = '    If allPasses Then EngineFunding_Counter = mLast(j) + mEarlier(j)'
        self.assertEqual(clean['EngineFunding'].count(counter), 1)
        funding = clean['EngineFunding'].replace(counter, counter + """
    If j = 6 Then
        EngineFunding_Counter = 0
        If allPasses Or EngineYear_State(YS_HISTORY) = 1 Then EngineFunding_Counter = 1
    End If""")
        parity.install_profile(self.profile, {**clean, 'EngineFunding': funding, 'EngineKernel': kernel})
        try:
            result = self.run_host()
            self.assertEqual(result.status, 'done', result)
            rows, repeated = read_ledger(self.folder / 'actual_detail.txt', opening.DETAIL_FIELDS)
            self.assertFalse(repeated)
            for year, flag, reason in ((2027, 1, 1), (2028, 1, 2), (2029, 0, None), (2030, 1, None)):
                self.assertEqual(rows[1, 0, year, 13], flag)
                self.assertEqual(rows.get((1, 0, year, 14)), reason)
        finally:
            parity.install_profile(self.profile, clean)

    def test_invalid_open_revokes_the_previous_year(self) -> None:
        """A caller can catch a bad year. It must not be able to post or read the preceding selection."""
        first = opening.run_household('ks-single', opening.opening_households()['ks-single'])
        opening.write_opening(self.folder, [first], continuous=True)
        clean = parity.loader_sources()
        harness = clean['ParityFunding']
        helper = """
Private Sub InvalidOpen(ByVal useRates As Boolean)
    On Error GoTo Caught
    If useRates Then
        EngineYear_OpenRates 1, 0, 0, 0, 0
    Else
        EngineYear_Open 0
    End If
    Exit Sub
Caught:
    If Err.Number = 20733 Then Exit Sub
    Err.Raise 20700, "Test", "Unexpected opening fault."
End Sub
"""
        for anchor, action, reason in (
                ('            EngineSettle_Post planYear', 'InvalidOpen False', 'No matching year to post'),
                ('            EngineSettle_Post planYear', 'InvalidOpen False\n            EngineFunding_Settle',
                 'No pending settlement'),
                ('            WriteAnnual h, planYear, ordinal', 'InvalidOpen True', 'Missing balance checks'),
                ('            WriteAnnual h, planYear, ordinal', 'InvalidOpen True\n            code = EngineYear_Rate(1, 1)',
                 'No matching rate row')):
            with self.subTest(reason=reason):
                self.assertEqual(harness.count(anchor), 1)
                changed = harness.replace(anchor, '            ' + action + '\n' + anchor) + helper
                parity.install_profile(self.profile, {**clean, 'ParityFunding': changed})
                try:
                    result = self.run_host()
                    self.assertEqual(result.status, 'failed', result)
                    self.assertIn(reason, result.detail)
                    self.assert_no_result()
                finally:
                    parity.install_profile(self.profile, clean)

    def test_failed_post_discards_partial_output(self) -> None:
        """A one-dollar imbalance in year two must fail S6 and leave the host ready for a clean replay."""
        first = opening.run_household('ks-single', opening.opening_households()['ks-single'])
        opening.write_opening(self.folder, [first], continuous=True)
        clean = parity.loader_sources()
        for module, anchor, injected, reason in (
            ('EngineSettle', '    CheckBalance k,', 'deposit = deposit + 1', 'S6'),
            ('EngineSettle', '    If retained < 0 Then CheckGap k, "S8", retained\n    closing(YS_HSA)',
             'retained = -1', 'S8'),
            ('EngineYear', '    EngineYear_Vector = mVector(place)', '', 'S10'),
            ('EngineYear', '        If rate < -1 Or Not EngineMath_Finite(rate)', 'rate = -2', 'Invalid market return'),
        ):
            with self.subTest(reason=reason):
                self.assertEqual(clean[module].count(anchor), 1)
                if reason == 'S10':
                    change = anchor + '\n    If mSelected = 2 And place = QF_CASH_INCOME Then EngineYear_Vector = EngineYear_Vector + 1'
                else:
                    change = f'    If k = 2 Then {injected}\n' + anchor
                mutant = clean[module].replace(anchor, change)
                parity.install_profile(self.profile, {**clean, module: mutant})
                try:
                    outcome = self.run_host()
                    self.assertEqual(outcome.status, 'failed', outcome)
                    self.assertIn(reason, outcome.detail)
                    if reason in ('S6', 'S8'):
                        self.assertIn(f'year {first.opened[1].calendar_year} by -1 ', outcome.detail)
                    self.assert_no_result()
                finally:
                    parity.install_profile(self.profile, clean)
        self.compare((first,))

    def test_all_continuous_years(self) -> None:
        """Account for all 71 households and every one of their 3,070 years."""
        plans = opening.population()
        self.assertEqual((len(plans), len({p.name for p in plans}), sum(len(p.opened) for p in plans)), (71, 71, 3070))
        groups = opening.cohorts(tuple(p.name for p in plans))
        self.assertEqual(sum(map(len, groups.values())), 130)
        self.assertEqual(Counter(len(y.audit) for p in plans for y in p.opened),
                         {98: 2342, 101: 28, 102: 695, 105: 5})
        self.assertEqual(len(opening.annual_ledger(plans)), 303759)
        self.compare(plans)

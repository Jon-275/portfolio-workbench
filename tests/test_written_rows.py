"""Compare the pre-cell values of the VBA report to the independent Python ledger."""

from __future__ import annotations

from dataclasses import replace
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any
import unittest

from risk_engine import market_batch
from risk_engine.market_layout import funding_paths
import engine_fixture as fixture
import engine_parity as parity
import review_seam
import engine_year_opening as opening
from cell_numbers import SubnormalValue, is_subnormal
from parity_fields import LEDGER_FIELDS, fields_digest
from risk_engine import ledger, ledger_view
from risk_engine.annual import AnnualModel, YearNeedsReview
from risk_engine.fact_fields import CODES
from risk_engine.facts import plan_facts
from state_policy import KANSAS_CANDIDATE_POLICY

FIELDS = tuple(item for group in ledger.COLUMNS.values() for item in group)
NAMES = tuple(item.name for item in FIELDS)
AUDIT = tuple(label for label, _, _ in funding_paths.FIELDS) + ('short', 'real_shortfall')
STATUS = {'Opening balances': 3, 'Funded': 1, 'Unfunded': 2}
CHECK = {'OK': 1, 'Review': 2}
COVER = {**CODES['coverage'], 'Opening balances': 9}
HEALTH = {label: number for number, label in enumerate((
    'OK', 'Legacy budget', 'Missing ACA quote', 'Missing IRMAA MAGI',
    'Missing Medicare cost', "HSA treated as the surviving spouse's", 'Opening balances'), 1)}
BASIS = {'Law': 1, 'Provisional': 2, 'Hypothetical': 3}
SAVING = {'Not saving': 1, 'Within limits': 2, 'Above the limit': 3, 'Catch-up must be Roth': 4, 'Within limits (wages estimated)': 5,
          'Above the limit (wages estimated)': 6, 'Catch-up must be Roth (wages estimated)': 7}
HSA_SAVING = {'Not saving': 1, 'Within limit': 2, 'Above the limit': 3, 'Within limit (coverage assumed)': 4,
              'Above the limit (coverage assumed)': 5, 'Stopped at Medicare age': 6, "Stopped at the owner's death": 7}
TESTED = {'Entered return': 1, 'Plan year': 2, 'Not covered': 3, 'Opening balances': 4}
TIMING = {'Not claimed': 1, 'Paid': 2, 'Reduced by earnings': 3, 'Withheld in full': 4, 'Ended': 5, 'No benefit': 6, 'Opening balances': 7}
LABELS = {
    ('Projection', 'E'): CODES['phase'], ('Projection', 'F'): CODES['filing_status'],
    ('Projection', 'CH'): CODES['household'], ('Projection', 'DE'): BASIS, ('Projection', 'DG'): TESTED,
    ('Projection', 'CN'): SAVING, ('Projection', 'CO'): SAVING, ('Projection', 'CP'): HSA_SAVING,
    ('Projection', 'DA'): TIMING, ('Projection', 'DB'): TIMING,
    ('Healthcare', 'Z'): CODES['filing_status'],
    ('Healthcare', 'D'): COVER, ('Healthcare', 'E'): COVER, ('Healthcare', 'T'): HEALTH,
    ('Cash_Flow', 'L'): STATUS, ('Cash_Flow', 'AM'): CHECK, ('Checks', 'I'): STATUS, ('Checks', 'J'): CHECK,
}


Review = tuple[int, str, int, bool, int]


def expected(name: str, inputs: Any, tapes: tuple[Any, ...], reviews: dict[int, Review] | None = None) -> dict[fixture.Key, float]:
    """Index path, kind, workbook row and field. Any emitted value at a blank position is unexpected."""
    model = AnnualModel.from_facts(inputs, plan_facts(inputs),
                                   confirmed_payroll=fixture.confirmed_payroll(name, inputs))
    rows = {}
    for trial, rates in enumerate(tapes, 1):
        tape = model.baseline_returns if rates is None else rates
        if reviews and trial in reviews:
            with review_seam.forced_review(model, *reviews[trial]):
                try:
                    model.run(tape, audit=True)
                except YearNeedsReview as review:
                    values = ledger_view.kernel_values(model, review.written, review)
                else:
                    raise AssertionError('The requested review was not reached.')
        else:
            values = ledger_view.kernel_values(model, model.run(tape, audit=True).years)
        rows.update(encode_trial(trial, values))
    return rows


def encode_trial(trial: int, values: dict[tuple[str, int, str], Any]) -> dict[fixture.Key, float]:
    """Encode the nonblank numbers and labels of a single completed or stopped path."""
    rows = {}
    for j, field in enumerate(FIELDS, 1):
        for r in range(ledger_view.FIRST_ROW, ledger_view.LAST_ROW + 1):
            value = values[field.sheet, r, field.column]
            if value is None:
                continue
            kind = 1
            if isinstance(value, str):
                kind = 2
                if field.name in ledger.CODES:
                    value = ledger.CODES[field.name].index(value) + ledger.CODE_BASES[field.name]
                else:
                    value = LABELS[field.sheet, field.column][value]
            rows[trial, kind, r, j] = float(value)
    return rows


def path_rows(name: str, plan: Any, tapes: tuple[Any, ...], sample: int) -> dict[fixture.Key, float]:
    """Reprice the selected path independently and extract each year from the native funding layout."""
    rows = {}
    for h, tape in enumerate(tapes, 1):
        price = fixture.price_path(name, plan) if h == sample else None
        model = AnnualModel.from_facts(plan, plan_facts(plan, price),
                                       confirmed_payroll=fixture.confirmed_payroll(name, plan))
        result = model.run(model.baseline_returns if tape is None else tape, audit=True)
        native = market_batch._funding_row(h, model, result, 'comparison')
        for k, year in enumerate(result.years, 1):
            start = 3 + k * funding_paths.FIELD_COUNT
            amounts = (*native[start:start + funding_paths.FIELD_COUNT], year.short, year.real_shortfall)
            for j, value in enumerate(amounts, 1):
                rows[h, 0, k, j] = float(value)
    return rows


class ReportContract(unittest.TestCase):
    """Verify the pre-display rows, including absent and numeric zero positions."""

    def test_subnormal_is_available_to_kernel_only(self) -> None:
        """An exact comparison cannot authorize Excel to store a subnormal balance."""
        inputs = opening.opening_households()[opening.SIGNED_ZERO]
        model = AnnualModel.from_facts(inputs, plan_facts(inputs))
        years = model.run(model.baseline_returns, audit=True).years
        values = ledger_view.kernel_values(model, years)
        basis = ledger.BY_NAME['projection.taxable_cost_basis']
        self.assertEqual(values[basis.sheet, ledger.FIRST_ROW, basis.column], 5e-324)
        with self.assertRaisesRegex(SubnormalValue, f'{basis.sheet}!{basis.column}{ledger.FIRST_ROW}'):
            ledger_view.written_view(model, years)

    def test_audit_prices_are_path_specific(self) -> None:
        """A rate-only shock cannot detect reuse of the base price path. Use distinct inflation too."""
        name = 'texas-example'
        plan = opening.opening_households()[name]
        n = int(plan.values[53] - plan.values[8])
        tape = ((.125, -.25, .5, -.5), (-.5, .125, -.25, .5), *((0.,) * 4,) * (n - 2))
        rows = path_rows(name, plan, (None, tape, tape, None), 3)
        self.assertEqual(len(rows), n * 4 * 40)
        self.assertEqual(rows[1, 0, 1, 3], rows[2, 0, 1, 3])
        self.assertNotEqual(rows[2, 0, 1, 3], rows[3, 0, 1, 3])
        self.assertNotEqual(rows[1, 0, 1, 24], rows[2, 0, 1, 24])
        self.assertEqual(rows[1, 0, 1, 24], rows[4, 0, 1, 24])
        source = parity.loader_sources()['EngineLedger']
        audit = source.split('Public Sub EngineLedger_AuditPath(', 1)[1].split('End Sub', 1)[0]
        for forbidden in ('EngineKernel_', 'EngineYear_', 'EnginePlan_', 'EngineFacts_', 'EngineFunding_'):
            self.assertNotIn(forbidden, audit)
        self.assertIn('PostedAmounts ', audit)

    def test_review_prefix_identity(self) -> None:
        """A mismatched calendar, dropped year or altered prefix cannot be attached to a review."""
        name = 'x-tx-single-retry'
        inputs = opening.opening_households()[name]
        model = AnnualModel.from_facts(inputs, plan_facts(inputs))
        with review_seam.forced_review(model, 2029, 'StepBudget', 13, True, 7):
            with self.assertRaises(YearNeedsReview) as caught:
                model.run(model.baseline_returns, audit=True)
        review = caught.exception
        from dataclasses import replace
        first, second = review.written
        altered = replace(first, walk=(), ledger={**first.ledger, 'status': 'altered'})
        self.assertEqual(first, altered)
        for invalid in ((altered, second), review.written[1:], tuple(reversed(review.written))):
            with self.assertRaisesRegex(ValueError, 'prefix'):
                ledger_view.kernel_values(model, invalid, review)
        review.year += 1
        with self.assertRaisesRegex(ValueError, 'prefix'):
            ledger_view.kernel_values(model, review.written, review)

    def test_no_test_setter_in_product(self) -> None:
        """A setter, flag or reference in a packaged module must invalidate the source inventory."""
        from vba_modules import ENGINE, sources as module_sources
        sources = {**parity.loader_sources(), **module_sources(ENGINE)}
        self.assertTrue({module.name for module in ENGINE} <= set(sources))
        review_seam.assert_unarmed(sources)
        for module, code in (('EngineWalk', 'If True Then EngineWalk_TestReview 1, 2, 3, False, 4'),
                             ('EngineKernel', 'EngineWalk.EngineWalk_TestReview 1, 2, 3, False, 4'),
                             ('EngineRunner', 'Call EngineWalk_TestReview(2029, 1, 0, False, 1)'),
                             ('EngineWalk', 'mTestReviewYear = 2029')):
            with self.subTest(module=module), self.assertRaises(ValueError):
                review_seam.assert_unarmed({**sources, module: sources[module] + '\n' + code})

    def test_base_block_contract(self) -> None:
        """Use six genuine blocks, including an opening-only plan without a sample tape."""
        inputs = opening.opening_households()
        for name in ('texas-example', 'ks-single', 'older-joint-both-living', 'payroll-fl-joint-fixed'):
            plan = inputs[name]
            if name == 'ks-single':
                plan = fixture.changed_plan(plan, name, {53: plan.values[8]})
            blocks = fixture.base_blocks(plan)
            self.assertEqual(tuple(blocks), ('Plan', 'Law', 'Mix', 'OneOffs', 'Rules', 'Sources'))
            full = fixture.plan_blocks(plan, (0.,))
            self.assertEqual(blocks, {key: full[key] for key in blocks})
            self.assertTrue(all(type(row[0]) is bool for row in blocks['Rules']))
        source = parity.loader_sources()['EnginePlan']
        self.assertIn('Public Sub EnginePlan_LoadBase()', source)
        self.assertIn('Erase mSample', source)
        self.assertIn('Erase mPayrollNumber', source)

    def test_market_block_contract(self) -> None:
        """Six raw blocks plus 26 typed settings are a third mode. No View or Samples are implied."""
        plan = opening.opening_households()['ks-single']
        market = fixture.plan_blocks(plan, (0.,))['Market']
        self.assertEqual(len(market), 26)
        self.assertEqual([len(row) for row in market], [1] * 26)
        self.assertEqual([i for i, row in enumerate(market, 1) if type(row[0]) is bool], [9])
        source = parity.loader_sources()['EnginePlan']
        self.assertIn('Public Sub EnginePlan_LoadMarket()', source)
        self.assertIn('ReadPlanBlocks True, True', source)
        self.assertIn('total <> BLOCK_MARKET', source)
        self.assertIn('EngineInputs_ColumnTotal(b) <> 1', source)
        self.assertIn('EngineInputs_RowTotal(b) <> MARKET_FIXED_ROWS + PATH_RETURN_STRESSES', source)
        self.assertIn('EngineInputs_Kind(b, k, 1)', source)
        body = source.split('Private Sub ReadPlanBlocks(', 1)[1].split('End Sub', 1)[0]
        self.assertLess(body.index('EnginePlan_Reset'), body.index('EngineInputs_BlockTotal()'))
        self.assertGreater(body.index('mLoaded = True'), body.index('LoadSources'))

    def test_eager_price_refusal(self) -> None:
        """The candidate fixture prices its first year. A second year fails before any solver runs."""
        name = 'ks-single'
        raw = opening.opening_households()[name]
        for n in (1, 2):
            ordinary = fixture.changed_plan(raw, name, {53: raw.values[8] + n}, law={'B219': 1})
            plan = replace(ordinary, state_policy=KANSAS_CANDIDATE_POLICY)
            if n == 1:
                model = AnnualModel.from_facts(plan, plan_facts(plan))
                self.assertEqual(model.periods[0].sheet.year, 2027)
            else:
                with self.assertRaisesRegex(ValueError, 'only tax year 2027'):
                    AnnualModel.from_facts(plan, plan_facts(plan))
        source = parity.loader_sources()['EngineKernel']
        body = source.split('Private Function ProjectRows(', 1)[1].split('End Function', 1)[0]
        self.assertIn('EngineStatePolicy_Status(k)', body)
        self.assertLess(body.index('EngineStatePolicy_Status(k)'), body.index('EngineYear_Select()'))

    def test_outdated_facts_cannot_be_read(self) -> None:
        """A plan load invalidates all direct fact readers, including payroll and current horizon."""
        source = parity.loader_sources()['EngineFacts']
        for getter in ('YearTotal', 'Year', 'Opening', 'Assume', 'PayConfirmed', 'Saved'):
            with self.subTest(getter=getter):
                body = source.split(f'Public Function EngineFacts_{getter}(', 1)[1].split('End Function', 1)[0]
                self.assertIn('If Not mPrepared', body)

    def test_product_code_tables(self) -> None:
        """Every text column has exactly its Python labels, base and position in the report."""
        from vba_modules import ENGINE
        from report_tables import render

        writer = next(item.path for item in ENGINE if item.name == 'EngineWriter').read_text(encoding='ascii')
        self.assertIn(render(), writer)
        self.assertEqual(writer.count('Private Function ReportText('), 1)
        self.assertIn('EngineLedger_Base grid(), kinds()', writer)
        self.assertIn('If exponentBits = 2047 Then Refuse', writer)
        self.assertIn('If exponentBits = 0 Then', writer)
        self.assertIn('If words.lowPart <> 0 Or fractionBits <> 0 Then Refuse', writer)
        self.assertIn('If words.highPart < 0 Then', writer)
        self.assertEqual(len(LABELS) + len(ledger.CODES), 24)

    def test_numeric_and_code_keys(self) -> None:
        """All 252 opening values: no field of the release sheets is staged. Opening search width is zero, later width is absent."""
        name = 'tx-single'
        rows = expected(name, opening.opening_households()[name], (None,))
        self.assertEqual(len(FIELDS), 478)
        self.assertEqual(sum(r == 5 and j <= 252 for _, _, r, j in rows), 252)
        self.assertFalse([key for key in rows if FIELDS[key[3] - 1].name in ledger.STAGED])
        self.assertEqual(rows[1, 1, 5, 140], 0.)
        self.assertNotIn((1, 1, 6, 140), rows)
        self.assertEqual(rows[1, 2, 5, 328], 0.)
        self.assertEqual(rows[1, 2, 5, 5], 1.)
        self.assertNotIn((1, 1, 6, 68), rows)
        self.assertIn('EngineLedger_Base', parity.loader_sources()['EngineLedger'])


class LedgerInCalc(unittest.TestCase):
    """Send only a plan and its tapes to the VBA engine. Compare the entire returned key set before inspecting bits."""

    profile: Path
    folder: Path

    @classmethod
    def setUpClass(cls) -> None:
        """Use a disposable host profile."""
        scratch = TemporaryDirectory(prefix='written-rows-')
        cls.addClassCleanup(scratch.cleanup)
        cls.profile = Path(scratch.name).resolve() / 'profile'
        cls.folder = Path(scratch.name).resolve() / 'fixture'
        verdict, reason = parity.settle(parity.create_profile(cls.profile), required=parity.calc_required())
        if verdict == 'skip':
            raise unittest.SkipTest(reason)
        if verdict != 'run':
            raise AssertionError(reason)
        parity.install_profile(cls.profile, parity.loader_sources())

    def compare(self, name: str, plan: Any, tapes: tuple[Any, ...], reviews: dict[int, Review] | None = None) -> dict[fixture.Key, float]:
        """Exercise the written ledger without sending expected cells to the host."""
        base = opening.run_household(name, plan)
        opening.write_supplied(self.folder, base, tapes)
        fixture.write_manifest(self.folder, fixture.Manifest(
            'ledger', fields_digest(LEDGER_FIELDS), {'households': 1, 'years': len(base.opened)}))
        wanted = expected(name, plan, tapes, reviews)
        target = self.folder / 'actual_ledger.txt'
        target.unlink(missing_ok=True)
        (self.folder / 'answered.txt').unlink(missing_ok=True)
        result = parity.run_macro(self.profile, 'Standard.ParityFunding.ParityFunding_Run',
                                  {parity.FOLDER_VARIABLE: str(self.folder)}, done=self.folder / 'done.txt',
                                  started=self.folder / 'started.txt', limit=2700)
        self.assertEqual(result.status, 'done', result)
        posted = len(base.opened) * len(tapes)
        for trial, (year, *_) in (reviews or {}).items():
            before = year - base.opened[0].calendar_year
            posted -= len(base.opened) - before
            decision = ledger.FIRST_ROW + before
            self.assertEqual({FIELDS[j - 1].column for h, _, r, j in wanted
                              if h == trial and r == decision and FIELDS[j - 1].sheet == 'Funding_Detail'},
                             {'A', 'C', 'L', 'AS', 'AT', 'AU'})
        self.assertEqual(int((self.folder / 'answered.txt').read_text()), posted)
        actual, repeats = fixture.read_ledger(target, NAMES)
        self.assertFalse(repeats)
        self.assertEqual(len(wanted.keys() ^ actual.keys()), 0,
                         sorted(wanted.keys() ^ actual.keys())[:10])
        report = parity.compare_values(wanted, actual, NAMES, subnormal_allowed=name == opening.SIGNED_ZERO)
        tiny = [(key, NAMES[key[3] - 1], x.hex()) for key, x in actual.items() if is_subnormal(x)]
        if tiny:
            self.assertEqual(name, opening.SIGNED_ZERO)
            print(f'{name}: {len(tiny)} subnormal fields {tiny}')
        if not report.exact:
            differences = [(key, NAMES[key[3] - 1], amount.hex(), actual[key].hex())
                           for key, amount in wanted.items() if amount.hex() != actual[key].hex()]
            self.fail(f'{report.summary()} {differences[:10]}')
        print(f'{name}: {report.compared} written values matched.', flush=True)
        return actual

    def exercise_reader(self, entry: str, reader: str, probe: str) -> None:
        """Run the selected production array procedures in a disposable host profile."""
        name = 'ks-single'
        raw_plan = opening.opening_households()[name]
        plan = fixture.changed_plan(raw_plan, name, {53: raw_plan.values[8] + 1})
        base = opening.run_household(name, plan)
        opening.write_supplied(self.folder, base, (None,))
        sources = parity.loader_sources()
        marker = '    LoadProjection folderName, householdName, baseOnly'
        self.assertEqual(sources['ParityFunding'].count(marker), 1)
        instrumented = sources['ParityFunding'].replace(marker, f'    {entry}\n' + marker) + '\n' + reader + probe
        parity.install_profile(self.profile, {**sources, 'ParityFunding': instrumented})
        try:
            result = parity.run_macro(self.profile, 'Standard.ParityFunding.ParityFunding_Run',
                                      {parity.FOLDER_VARIABLE: str(self.folder)}, done=self.folder / 'done.txt',
                                      started=self.folder / 'started.txt', limit=180)
            self.assertEqual(result.status, 'done', result)
            self.assertEqual(int((self.folder / 'answered.txt').read_text()), 1)
        finally:
            parity.install_profile(self.profile, sources)


class WrittenInCalc(LedgerInCalc):
    """The written ledger of every household, the audited paths, the reviews and the readers, in LibreOffice."""

    def test_audit_path_inputs(self) -> None:
        """Baseline on every household, plus supplied rates, variable prices and a repeat on three."""
        plans = opening.opening_households()
        groups = opening.cohorts(tuple(plans))
        supplied = {'texas-example', 'x-tx-single-retry', 'x-or-joint-retry'}
        self.assertTrue(supplied <= plans.keys())
        baseline: dict[str, int] = {}
        for name, plan in plans.items():
            with self.subTest(name=name):
                base = opening.run_household(name, plan)
                n = len(base.opened)
                tapes: tuple[Any, ...] = (None,)
                if name in supplied:
                    tape = ((.125, -.25, .5, -.5), (-.5, .125, -.25, .5), *((0.,) * 4,) * (n - 2))
                    tapes = (None, tape, tape, None)
                sample = 3 if name in supplied else 0
                opening.write_supplied(self.folder, base, tapes)
                fixture.write_manifest(self.folder, fixture.Manifest(
                    'path-audit', fields_digest(AUDIT), {'households': 1, 'years': n}))
                (self.folder / 'sample.txt').write_text('3\n' if sample else 'baseline\n', encoding='ascii')
                target = self.folder / 'path_audit.txt'
                target.unlink(missing_ok=True)
                (self.folder / 'answered.txt').unlink(missing_ok=True)
                result = parity.run_macro(self.profile, 'Standard.ParityFunding.ParityFunding_Run',
                                          {parity.FOLDER_VARIABLE: str(self.folder)}, done=self.folder / 'done.txt',
                                          started=self.folder / 'started.txt', limit=2700)
                self.assertEqual(result.status, 'done', result)
                self.assertEqual(int((self.folder / 'answered.txt').read_text()), n * len(tapes))
                expected_rows = path_rows(name, plan, tapes, sample)
                actual, repeats = fixture.read_ledger(target, AUDIT)
                self.assertFalse(repeats)
                report = parity.compare_values(expected_rows, actual, AUDIT, subnormal_allowed=name == opening.SIGNED_ZERO)
                self.assertTrue(report.exact, report.summary() + str(report.first))
                self.assertEqual(report.compared, n * len(tapes) * len(AUDIT))
                baseline[name] = n
                print(f'{name}: {report.compared} audit values matched on {len(tapes)} paths.', flush=True)
        self.assertEqual((len(baseline), sum(baseline.values()), len(AUDIT)), (71, 3070, 40))
        for group, names in groups.items():
            print(f'{group}: {len(names)} plans, {sum(baseline[name] for name in names)} baseline years', flush=True)

    def test_review_prefix_and_restart(self) -> None:
        """Stop at first, middle and final years. Repeat an unforced path after the three reviews."""
        name = 'x-tx-single-retry'
        plan = fixture.changed_plan(opening.opening_households()[name], name, {53: 65, 8: 60})
        reviews = {2: (2027, 'NoProgress', 0, False, 5), 3: (2029, 'StepBudget', 13, True, 7),
                   4: (2031, 'MissedKnot', 4, False, 1)}
        sources = parity.loader_sources()
        try:
            parity.install_profile(self.profile, review_seam.host_sources(sources, reviews))
            self.compare(name, plan, (None,) * 5, reviews)
        finally:
            parity.install_profile(self.profile, sources)

    def test_product_projection_constants(self) -> None:
        """Compare all 98 compiled values to the binary transport before projecting a year."""
        from vba_modules import ENGINE

        source = next(item.path for item in ENGINE if item.name == 'EngineSheetRead').read_text(encoding='ascii')
        ratio = source[source.index('Private Function PolicyRatio'):source.index("' Generated by tests/base_policy_source")]
        setup = source[source.index('Private Sub ProjectionConstants'):source.index("' End of generated product setup.")]
        probe = """
Private Sub CheckConstants()
    Dim law(1 To 90) As Double
    Dim settings(1 To 8) As Double
    Dim values() As Double
    Dim lines() As String
    Dim folderName As String
    Dim k As Long
    folderName = Environ("ENGINE_PARITY_DIR")
    ProjectionConstants law(), settings()
    If ParityCodec_ReadValues(folderName & "/state_law.txt", values) <> 90 Then Refuse "Missing policy values."
    For k = 1 To 90
        If ParityCodec_LedgerLine(1, 0, 1, k, law(k)) <> ParityCodec_LedgerLine(1, 0, 1, k, values(k)) Then
            Refuse "State law value " & CStr(k)
        End If
    Next k
    If ParityCodec_ReadLines(folderName & "/constants.txt", lines) <> 1 Then Refuse "Missing projection constants."
    If WalkLine(lines(1), "constants", values) <> 8 Then Refuse "Expected eight values."
    For k = 1 To 8
        If ParityCodec_LedgerLine(1, 0, 1, k, settings(k)) <> ParityCodec_LedgerLine(1, 0, 1, k, values(k)) Then
            Refuse "Projection constant " & CStr(k)
        End If
    Next k
    EngineStatePolicy_SetLaw law, 90
    EngineLegal_SetConstants settings(1)
    EngineYear_SetConstants settings, 2
End Sub
"""
        self.exercise_reader('CheckConstants', ratio + setup, probe)

    def test_context_vectors(self) -> None:
        """Reject missing, shifted, truncated and stale text without joining or case folding chunks."""
        from vba_modules import ENGINE
        source = next(item.path for item in ENGINE if item.name == 'EngineSheetRead').read_text(encoding='ascii')
        reader = source[source.index('Public Sub EngineSheetRead_RequireChunks'):source.index("' The status the workbook")]
        probe = """
Private Sub RejectChunks(ByVal held As Variant)
    Dim reason As String
    On Error Resume Next
    EngineSheetRead_RequireChunks held
    reason = Err.Description
    Err.Clear
    On Error GoTo 0
    If Len(reason) = 0 Then Refuse "Accepted invalid chunks."
End Sub

Private Sub ExerciseContext()
    Dim first As Variant
    Dim other As Variant
    Dim i As Long
    ReDim first(1 To 1, 1 To 6)
    ReDim other(1 To 1, 1 To 6)
    If Not EngineSheetRead_Matches(first, other) Then Refuse "Lost prior blanks."
    first(1, 1) = "engine-context-v2|vt4:Test|"
    For i = 2 To 6
        first(1, i) = "vt1:" & CStr(i) & "|"
    Next i
    EngineSheetRead_RequireChunks first
    RejectChunks other
    For i = 1 To 6
        other(1, i) = first(1, i)
    Next i
    If Not EngineSheetRead_Matches(first, other) Then Refuse "Changed valid chunks."
    For i = 1 To 6
        other(1, i) = UCase$(first(1, i))
        If first(1, i) = other(1, i) Then Refuse "Edit did not change the source."
        If EngineSheetRead_Matches(first, other) Then Refuse "Missed a change in case."
        other(1, i) = ""
        RejectChunks other
        other(1, i) = 1#
        RejectChunks other
        other(1, i) = first(1, i)
    Next i
    other(1, 3) = "vt1:"
    RejectChunks other
    ' The 8000-character build target is checked separately on generated examples.
    ' Live entries may use the full worksheet cell. Require both adjacent boundaries.
    other(1, 3) = "v" & String$(7998, "a") & "|"
    EngineSheetRead_RequireChunks other
    other(1, 3) = "v" & String$(7999, "a") & "|"
    EngineSheetRead_RequireChunks other
    other(1, 3) = "v" & String$(32765, "a") & "|"
    EngineSheetRead_RequireChunks other
    other(1, 3) = "v" & String$(32766, "a") & "|"
    RejectChunks other
    ReDim other(1 To 1, 1 To 5)
    If EngineSheetRead_Matches(first, other) Then Refuse "Missed a width change."
    ReDim other(1 To 6, 1 To 1)
    RejectChunks other
    If EngineSheetRead_Matches(first, "scalar") Then Refuse "Missed a type change."
    If EngineSheetRead_Matches("Old", "old") Then Refuse "Scalar mismatch."
    If Not EngineSheetRead_Matches("Old", "Old") Then Refuse "Lost fixture context."
End Sub
"""
        self.exercise_reader('ExerciseContext', reader, probe)

    def test_raw_expenses(self) -> None:
        """Exercise the actual array loader, including order, exact caps and failed appends."""
        from math import fsum
        from openpyxl import Workbook
        from risk_engine.scenario import _one_offs
        from vba_modules import ENGINE

        source = next(item.path for item in ENGINE if item.name == 'EngineSheetRead').read_text(encoding='ascii')
        reader = source[source.index('Private Function ExpenseBlank'):source.index("' End of expense array reader.")]
        raw = Workbook()
        raw.active.title = 'Inputs'
        entries = ((2032, 10**12), (1900, 1), (2032, .00005), (9999, None), (2032, .00005), (None, 0))
        for row, (year, amount) in enumerate(entries, 75):
            raw.active[f'B{row}'] = year
            raw.active[f'C{row}'] = amount
        totals = _one_offs(raw)
        self.assertNotEqual(totals[2032], fsum(v for y, v in entries if y == 2032))
        self.assertEqual(sorted(totals.items()), [(1900, 1.), (2032, 10.**12), (9999, 0.)])
        probe = """
Private Sub BadExpense(ByRef cellsIn As Variant, ByVal place As String)
    Dim reason As String
    EngineInputs_Clear
    On Error Resume Next
    LoadExpenses cellsIn
    reason = Err.Description
    Err.Clear
    On Error GoTo 0
    If InStr(1, reason, place) = 0 Then Refuse "Expected " & place & " but got " & reason
    If EngineInputs_BlockTotal() <> 0 Then Refuse "Partial expense block."
End Sub

Private Sub ExerciseExpenses()
    Dim valuesIn As Variant
    Dim i As Long
    ReDim valuesIn(1 To 9, 1 To 2)
    EngineInputs_Clear
    valuesIn(1, 1) = ""
    valuesIn(2, 2) = 0#
    LoadExpenses valuesIn
    If EngineInputs_RowTotal(1) <> 1 Then Refuse "Missing empty row."
    For i = 1 To 2
        If EngineInputs_Kind(1, 1, i) <> ENGINE_CELL_BLANK Then Refuse "Expected blank."
    Next i
    EngineInputs_Clear
    For i = 1 To 8
        valuesIn(i, 1) = 2050#
        valuesIn(i, 2) = 1000000000000#
    Next i
    LoadExpenses valuesIn
    If EngineInputs_Number(1, 1, 2) <> 8000000000000# Then Refuse "Eight entries at cap."
    valuesIn(9, 1) = 2050#
    BadExpense valuesIn, "B83"
    valuesIn(9, 1) = ""
    valuesIn(9, 2) = 0#
    BadExpense valuesIn, "C83"
    valuesIn(9, 2) = ""
    valuesIn(8, 2) = 1000000000000.01
    BadExpense valuesIn, "InputAboveCap: Inputs!C82"
    valuesIn(8, 2) = -1#
    BadExpense valuesIn, "C82"
    valuesIn(8, 2) = False
    BadExpense valuesIn, "C82"
    valuesIn(8, 2) = "5"
    BadExpense valuesIn, "C82"
    valuesIn(8, 2) = 1#
    valuesIn(8, 1) = ""
    BadExpense valuesIn, "B82"
    valuesIn(8, 1) = 2026.5
    BadExpense valuesIn, "B82"
    valuesIn(8, 1) = 1899#
    BadExpense valuesIn, "B82"
    valuesIn(8, 1) = 10000#
    BadExpense valuesIn, "B82"
    valuesIn(8, 1) = "2026"
    BadExpense valuesIn, "B82"
    ReDim valuesIn(1 To 9, 1 To 2)
    valuesIn(1, 1) = 2032#
    valuesIn(1, 2) = 1000000000000#
    valuesIn(2, 1) = 1900#
    valuesIn(2, 2) = 1#
    valuesIn(3, 1) = 2032#
    valuesIn(3, 2) = 0.00005
    valuesIn(4, 1) = 9999#
    valuesIn(5, 1) = 2032#
    valuesIn(5, 2) = 0.00005
    valuesIn(6, 2) = 0#
    LoadExpenses valuesIn
    If EngineInputs_BlockLabel(1) <> "OneOffs" Then Refuse "Bad expense label."
    If EngineInputs_RowTotal(1) <> 3 Then Refuse "Expected three expense years."
    If EngineInputs_Number(1, 1, 1) <> 1900# Or EngineInputs_Number(1, 1, 2) <> 1# Then Refuse "First expense."
    If EngineInputs_Number(1, 2, 1) <> 2032# Then Refuse "Second expense."
    If EngineInputs_Number(1, 2, 2) - 1000000000000# <> 0# Then Refuse "Changed addition order."
    If EngineInputs_Number(1, 3, 1) <> 9999# Or EngineInputs_Number(1, 3, 2) <> 0# Then Refuse "Last expense."
End Sub
"""
        self.exercise_reader('ExerciseExpenses', reader, probe)

    def test_resolved_plan_and_law(self) -> None:
        """Probe the exact array routines with selected and dormant Medicare records."""
        from vba_modules import ENGINE
        source = next(item.path for item in ENGINE if item.name == 'EngineSheetRead').read_text(encoding='ascii')

        def section(start: str, end: str) -> str:
            return source[source.index(start):source.index(end, source.index(start))]

        reader = (section('Private Sub LoadCell', "' Read one block") +
                  section('Private Function ExpenseBlank', "' Keep the years sorted") +
                  section('Private Function PlanEntry', "' Locate the editable") +
                  section('Private Function ReturnUsed', "' Gather one area"))
        probe = """
Private Sub ExerciseLinks()
    Dim valuesIn As Variant
    Dim formulas As Variant
    Dim entries As Variant
    Dim enteredFormulas As Variant
    Dim r As Long
    Dim c As Long
    Dim k As Long
    Dim reason As String
    Dim wanted As String
    For k = 0 To 6
        ReDim valuesIn(1 To 9, 1 To 2)
        ReDim formulas(1 To 9, 1 To 2)
        ReDim entries(1 To 8, 1 To 2)
        ReDim enteredFormulas(1 To 8, 1 To 2)
        For r = 1 To 8
            For c = 1 To 2
                formulas(r, c) = ExpenseLink(r, c)
                valuesIn(r, c) = ""
            Next c
        Next r
        entries(2, 1) = 2028#
        entries(2, 2) = 15#
        valuesIn(2, 1) = 2028#
        valuesIn(2, 2) = 15#
        Select Case k
            Case 1
                enteredFormulas(2, 2) = "=10+5"
                wanted = "Enter a literal for Inputs!C76"
            Case 2
                valuesIn(2, 2) = 16#
                wanted = "Recalculate Inputs!C76"
            Case 3
                formulas(2, 2) = ExpenseLink(1, 2)
                wanted = "Changed link at Inputs!C76"
            Case 4
                formulas(9, 1) = "=0"
                wanted = "Remove the formula at Inputs!B83"
            Case 5
                valuesIn(5, 1) = 0#
                wanted = "Recalculate Inputs!B79"
            Case 6
                valuesIn(2, 2) = "15"
                wanted = "Recalculate Inputs!C76"
        End Select
        Err.Clear
        On Error Resume Next
        ValidateExpenseLinks valuesIn, formulas, entries, enteredFormulas
        reason = Err.Description
        Err.Clear
        On Error GoTo 0
        If reason <> wanted Then Refuse "Expected " & wanted & " got " & reason
    Next k
End Sub

Private Sub ExercisePlan()
    Dim rawIn As Variant
    Dim formulaIn As Variant
    Dim region As String
    Dim r As Long
    Dim k As Long
    Dim b As Long
    Dim reason As String
    ExerciseLinks
    For k = 1 To 4
        EngineInputs_Clear
        ReDim rawIn(1 To PLAN_ROW_TOTAL, 1 To 1)
        For r = 1 To PLAN_ROW_TOTAL
            rawIn(r, 1) = 0#
        Next r
        rawIn(4, 1) = 1#
        rawIn(7, 1) = "Probe"
        rawIn(8, 1) = 63#
        rawIn(9, 1) = 65#
        rawIn(10, 1) = 64#
        rawIn(14, 1) = 0.03
        rawIn(41, 1) = 0.04
        rawIn(44, 1) = 500#
        ' Both claim at 67 (cp5-h1-1). A blank says nothing of last year's wages, the basis and month of a benefit, or HSA coverage.
        rawIn(45, 1) = 67#
        rawIn(147, 1) = 67#
        rawIn(143, 1) = Empty
        For r = 148 To 153
            rawIn(r, 1) = Empty
        Next r
        rawIn(53, 1) = 95#
        rawIn(54, 1) = 90#
        rawIn(55, 1) = 100#
        rawIn(62, 1) = 40000#
        rawIn(67, 1) = ""
        rawIn(101, 1) = 1#
        rawIn(104, 1) = 65#
        rawIn(105, 1) = 65#
        rawIn(122, 1) = 1300#
        rawIn(123, 1) = 1400#
        rawIn(130, 1) = 2026#
        rawIn(132, 1) = ""
        rawIn(133, 1) = "ignored"
        rawIn(136, 1) = "KS"
        rawIn(137, 1) = "Joint"
        rawIn(138, 1) = "MFJ"
        rawIn(139, 1) = "MFJ"
        rawIn(140, 1) = 2025#
        rawIn(141, 1) = 2026#
        rawIn(72, 1) = ""
        If k = 2 Then
            rawIn(137, 1) = "Single"
            rawIn(90, 1) = "unused"
        End If
        If k = 4 Then
            rawIn(101, 1) = 0#
            rawIn(106, 1) = ""
            rawIn(90, 1) = "unused"
            On Error Resume Next
            ReadPlanEntries rawIn, region
            reason = Err.Description
            Err.Clear
            On Error GoTo 0
            If InStr(1, reason, "Inputs!B90") = 0 Then Refuse "Invalid Joint split accepted."
            rawIn(90, 1) = 0.5
        End If
        If k = 3 Then
            rawIn(53, 1) = 63#
            rawIn(132, 1) = 0#
            rawIn(138, 1) = ""
        End If
        ReadPlanEntries rawIn, region
        If region <> "KS" Then Refuse "Lost jurisdiction."
        If EngineInputs_Kind(1, 133, 1) <> 0 Or EngineInputs_Kind(1, 136, 1) <> 0 Then Refuse "Unmasked."
        If EngineInputs_Number(1, 72, 1) <> 0# Then Refuse "Missing Marketplace default."
        If k = 2 Then
            If EngineInputs_Number(1, 55, 1) <> 0# Then Refuse "Single survivor amount."
            If EngineInputs_Number(1, 9, 1) <> 0# Then Refuse "Single spouse age."
            If EngineInputs_Number(1, 90, 1) <> 1# Then Refuse "Single split."
            If EngineInputs_Number(1, 105, 1) <> 126# Then Refuse "Single coverage."
        Else
            If EngineInputs_Number(1, 55, 1) <> 100# Then Refuse "Applied a second survivor share."
        End If
        If k = 4 Then
            ' With yearly budgets the spouse of 66 has Medicare in the first year, so both returns are kept.
            If EngineInputs_Number(1, 106, 1) <> 0# Then Refuse "Dormant medical value."
            If EngineInputs_Number(1, 123, 1) <> 1400# Then Refuse "Lost second return of yearly budgets."
        ElseIf k = 3 Then
            If EngineInputs_Number(1, 132, 1) <> 0# Then Refuse "Replaced explicit zero."
            If EngineInputs_Number(1, 123, 1) <> -1# Then Refuse "Unexpected second return."
        Else
            If EngineInputs_Number(1, 132, 1) <> 0.03 Then Refuse "Missing medical default."
            If EngineInputs_Number(1, 123, 1) <> 1400# Then Refuse "Lost second return."
        End If
        If k = 1 Or k = 4 Then
            If EngineInputs_Number(1, 122, 1) <> 1300# Then Refuse "Lost first return."
            If EngineInputs_Text(1, 138, 1) <> "MFJ" Then Refuse "Lost filing status."
        Else
            If EngineInputs_Number(1, 122, 1) <> -1# Then Refuse "Dormant income."
            If EngineInputs_Kind(1, 138, 1) <> 0 Or EngineInputs_Kind(1, 140, 1) <> 0 Then Refuse "Dormant details."
        End If
    Next k
    ReDim rawIn(1 To LAW_ROW_TOTAL, 1 To LAW_COLUMN_TOTAL)
    ReDim formulaIn(1 To LAW_ROW_TOTAL, 1 To LAW_COLUMN_TOTAL)
    rawIn(1, 1) = "text"
    rawIn(2, 1) = 15#
    formulaIn(2, 1) = "=3*5"
    rawIn(3, 1) = 15#
    formulaIn(3, 1) = "15"
    ' The reader refuses a table without its life-expectancy divisors.
    For r = 99 To 131
        rawIn(r, 2) = 20#
        formulaIn(r, 2) = "20"
        If r <= 113 Then rawIn(r, 8) = 20#
        If r <= 113 Then formulaIn(r, 8) = "20"
    Next r
    ReadLiterals rawIn, formulaIn
    If EngineInputs_Kind(2, 1, 1) <> 0 Or EngineInputs_Kind(2, 2, 1) <> 0 Then Refuse "Loaded a label or formula."
    If EngineInputs_Number(2, 3, 1) <> 15# Then Refuse "Missing literal."
End Sub
"""
        self.exercise_reader('ExercisePlan', reader, probe)

    def test_real_base_blocks(self) -> None:
        """Exercise the six-block entry without a sample rate, even for an empty horizon."""
        inputs = opening.opening_households()
        for name in ('ks-single', 'ca-joint', 'older-joint-both-living'):
            with self.subTest(name=name):
                plan = inputs[name]
                steps = 0 if name == 'ks-single' else 5
                plan = fixture.changed_plan(plan, name, {53: plan.values[8] + steps})
                base = opening.run_household(name, plan)
                opening.write_supplied(self.folder, base, (None,))
                fixture.write_manifest(self.folder, fixture.Manifest(
                    'blocks', fields_digest(LEDGER_FIELDS), {'households': 1, 'years': steps}))
                blocks = fixture.base_blocks(plan)
                path = self.folder / name / 'inputs.txt'
                target = self.folder / 'actual_ledger.txt'

                def run(data: dict[str, Any]) -> parity.Outcome:
                    fixture.write_blocks(path, data)
                    return parity.run_macro(self.profile, 'Standard.ParityFunding.ParityFunding_Run',
                                            {parity.FOLDER_VARIABLE: str(self.folder)}, done=self.folder / 'done.txt',
                                            started=self.folder / 'started.txt', limit=180)

                if name == 'ks-single':
                    for invalid in (dict(list(blocks.items())[:-1]), {**blocks, 'Market': [[1.]]},
                                    dict(reversed(list(blocks.items()))), {**blocks, 'Rules': [[1.]] * 4},
                                    {**blocks, 'OneOffs': [[None, 4.]]}, {**blocks, 'OneOffs': [[2027., 1.], [2027., 2.]]}):
                        target.write_text('stale\n', encoding='ascii')
                        failed = run(invalid)
                        self.assertEqual(failed.status, 'failed', failed)
                        self.assertFalse(target.exists())
                result = run(blocks)
                self.assertEqual(result.status, 'done', result)
                actual, repeats = fixture.read_ledger(target, NAMES)
                self.assertFalse(repeats)
                report = parity.compare_values(expected(name, plan, (None,)), actual, NAMES)
                self.assertTrue(report.exact, report.summary() + str(report.first))
                print(f'{name}: {report.compared} six-block values matched.', flush=True)

    def test_input_mode_recovery(self) -> None:
        """Switch full with payroll, base, malformed base, full, and full with payroll within one process."""
        plans = opening.opening_households()
        name = 'ks-single'
        raw = plans[name]
        plan = fixture.changed_plan(raw, name, {53: raw.values[8] + 2})
        standard = opening.run_household(name, plan)
        opening.write_supplied(self.folder, standard, (None,))
        payroll = 'payroll-ks-joint'
        full = opening.run_household(payroll, plans[payroll])
        ten = opening._blocks(full)
        base = fixture.base_blocks(plan)
        self.assertEqual(len(ten), 10)
        market = fixture.plan_blocks(plan, (0.,))['Market']
        seven = {**base, 'Market': market}
        for filename, blocks in (
            ('seven', seven), ('seven_short', {**base, 'Market': market[:-1]}),
            ('seven_long', {**base, 'Market': [*market, [0.]]}),
            ('seven_wide', {**base, 'Market': [[*row, 0.] for row in market]}),
            ('seven_flag', {**base, 'Market': [*market[:8], [1.], *market[9:]]}),
            ('seven_text', {**base, 'Market': [*market[:-1], ['0.06']]}),
            ('seven_name', {**base, 'market': market}),
            ('ten', ten), ('six', base), ('invalid', {**base, 'Rules': [[False]] * 3}),
            ('extra', {**ten, 'Unexpected': [[1.]]}),
            ('eight', dict(list(ten.items())[:8])),
            ('empty_pay', {**fixture.plan_blocks(fixture.changed_plan(raw, name, {53: raw.values[8]}), (0.,)),
                           'Payroll': ten['Payroll']}),
        ):
            fixture.write_blocks(self.folder / f'{filename}.txt', blocks)
        sources = parity.loader_sources()
        marker = '    LoadProjection folderName, householdName, baseOnly'
        self.assertEqual(sources['ParityFunding'].count(marker), 1)
        instrumented = sources['ParityFunding'].replace(marker, '    ExerciseLoads folderName\n' + marker)
        instrumented += """
' A clean load must not inherit any previous sample or employee.
Private Sub ExerciseLoads(ByVal folderName As String)
    Dim probe As Double
    Dim rejected As Long
    ParityLoader_ReadBlocks folderName & "/ten.txt"
    EnginePlan_Load
    If EnginePlan_PayrollTotal() < 1 Then Refuse "Missing payroll."
    EngineFacts_Build False
    If Not EngineFacts_PayConfirmed(1) Then Refuse "Payroll control must be a working year."
    ParityLoader_ReadBlocks folderName & "/six.txt"
    EnginePlan_LoadBase
    If EnginePlan_PayrollTotal() <> 0 Then Refuse "Stale payroll."
    On Error Resume Next
    probe = EngineFacts_Pay(1, PAY_PRE_TAX_CASH)
    If InStr(1, Err.Description, "Rebuild projection inputs") <> 0 Then rejected = rejected + 1
    Err.Clear
    probe = EngineFacts_YearTotal()
    If InStr(1, Err.Description, "Rebuild projection inputs") <> 0 Then rejected = rejected + 1
    Err.Clear
    On Error GoTo 0
    If rejected <> 2 Then Refuse "Stale facts after base load."
    rejected = 0
    On Error Resume Next
    probe = EnginePlan_SampleTotal()
    If Err.Number <> 0 Then rejected = rejected + 1
    Err.Clear
    probe = EnginePlan_Sample(1)
    If Err.Number <> 0 Then rejected = rejected + 1
    Err.Clear
    probe = EnginePlan_PayrollWhole(1, 1)
    If Err.Number <> 0 Then rejected = rejected + 1
    Err.Clear
    EngineFacts_Build True
    If Err.Number <> 0 Then rejected = rejected + 1
    Err.Clear
    On Error GoTo 0
    If rejected <> 4 Then Refuse "Leaked optional block."
    ParityLoader_ReadBlocks folderName & "/invalid.txt"
    On Error Resume Next
    EnginePlan_LoadBase
    If Err.Number <> 0 Then rejected = rejected + 1
    Err.Clear
    probe = EnginePlan_Number(8)
    If Err.Number <> 0 Then rejected = rejected + 1
    Err.Clear
    On Error GoTo 0
    If rejected <> 6 Then Refuse "Partial base is readable."
    On Error Resume Next
    ParityLoader_ReadBlocks folderName & "/extra.txt"
    If InStr(1, Err.Description, "Too many input blocks") <> 0 Then rejected = rejected + 1
    Err.Clear
    On Error GoTo 0
    If rejected <> 7 Then Refuse "Unexpected eleventh block."
    ParityLoader_ReadBlocks folderName & "/eight.txt"
    On Error Resume Next
    EnginePlan_Load
    If InStr(1, Err.Description, "nine input blocks") <> 0 Then rejected = rejected + 1
    Err.Clear
    On Error GoTo 0
    If rejected <> 8 Then Refuse "Unexpected eight-block plan."
    ParityLoader_ReadBlocks folderName & "/empty_pay.txt"
    EnginePlan_Load
    On Error Resume Next
    EngineFacts_Build False
    If InStr(1, Err.Description, "Confirm dated payroll") <> 0 Then rejected = rejected + 1
    Err.Clear
    On Error GoTo 0
    If rejected <> 9 Then Refuse "Unexpected payroll on an empty plan."
    ParityLoader_ReadBlocks folderName & "/ks-single/inputs.txt"
    EnginePlan_Load
    If EnginePlan_PayrollTotal() <> 0 Or EnginePlan_SampleTotal() <> 2 Then Refuse "Bad recovery."
    ParityLoader_ReadBlocks folderName & "/ten.txt"
    EnginePlan_Load
    If EnginePlan_PayrollTotal() < 1 Then Refuse "Lost payroll."
    CheckProductMarket folderName
End Sub

' Refusal must come from this loader, and neither a prior plan nor a partial one may be read.
Private Sub WrongProductMarket(ByVal path As String, ByVal fragment As String)
    Dim failure As Long
    Dim reason As String
    Dim probe As Double
    ParityLoader_ReadBlocks path
    On Error Resume Next
    EnginePlan_LoadMarket
    failure = Err.Number
    reason = Err.Description
    Err.Clear
    probe = EnginePlan_Number(8)
    If Err.Number <> ENGINE_ERROR Then failure = 0
    Err.Clear
    On Error GoTo 0
    If failure <> ENGINE_ERROR Or InStr(1, reason, fragment) = 0 Then Refuse "Wrong market refusal " & path & ": " & reason
    If EngineFacts_Ready() Or EngineStatePolicy_Ready() Or EngineMarket_Next() <> 0 Then Refuse "Leaked market state."
End Sub

' Preserve the selected jurisdiction, law and annual constants through the seventh-block reload.
Private Sub CheckProductMarket(ByVal folderName As String)
    Dim rates(0 To 0) As Double
    Dim probe As Double
    Dim rejected As Long
    EngineStatePolicy_Select SP_KANSAS
    ParityLoader_ReadBlocks folderName & "/seven.txt"
    EnginePlan_LoadMarket
    If EnginePlan_PayrollTotal() <> 0 Then Refuse "Carried payroll into a market plan."
    On Error Resume Next
    probe = EnginePlan_SampleTotal()
    If Err.Number = ENGINE_ERROR Then rejected = rejected + 1
    Err.Clear
    probe = EnginePlan_Sample(1)
    If Err.Number = ENGINE_ERROR Then rejected = rejected + 1
    Err.Clear
    On Error GoTo 0
    If rejected <> 2 Then Refuse "A market plan acquired Samples."
    EngineFacts_Build False
    EnginePolicy_Build
    EngineStatePolicy_Build
    If EngineStatePolicy_Value(1, SPV_STATE_KIND) <> SK_KANSAS Then Refuse "Lost market jurisdiction."
    If EngineKernel_Project(2, False, rates) <> 0 Then Refuse "Annual constants missing after loading Market."
    EngineMarket_Start 2033, False, True, ""
    If EngineMarket_Next() <> 1 Then Refuse "Market did not start."
    On Error Resume Next
    EnginePlan_LoadBase
    If InStr(1, Err.Description, "six input blocks") <> 0 Then rejected = rejected + 1
    Err.Clear
    EnginePlan_Load
    If InStr(1, Err.Description, "nine input blocks") <> 0 Then rejected = rejected + 1
    Err.Clear
    On Error GoTo 0
    If rejected <> 4 Or EngineMarket_Next() <> 0 Then Refuse "Market crossed input modes."
    WrongProductMarket folderName & "/six.txt", "seven input blocks"
    WrongProductMarket folderName & "/eight.txt", "seven input blocks"
    WrongProductMarket folderName & "/ten.txt", "seven input blocks"
    WrongProductMarket folderName & "/seven_name.txt", "load order"
    WrongProductMarket folderName & "/seven_short.txt", "market block size"
    WrongProductMarket folderName & "/seven_long.txt", "market block size"
    WrongProductMarket folderName & "/seven_wide.txt", "market block size"
    WrongProductMarket folderName & "/seven_flag.txt", "market setting type"
    WrongProductMarket folderName & "/seven_text.txt", "market setting type"
    ParityLoader_ReadBlocks folderName & "/seven.txt"
    EnginePlan_LoadMarket
    EngineMarket_Start 2033, False, True, ""
    If EngineMarket_Next() <> 1 Then Refuse "No recovery after invalid Market."
End Sub
"""
        parity.install_profile(self.profile, {**sources, 'ParityFunding': instrumented})
        try:
            result = parity.run_macro(self.profile, 'Standard.ParityFunding.ParityFunding_Run',
                                      {parity.FOLDER_VARIABLE: str(self.folder)}, done=self.folder / 'done.txt',
                                      started=self.folder / 'started.txt', limit=180)
            self.assertEqual(result.status, 'done', result)
            self.assertEqual(int((self.folder / 'answered.txt').read_text()), 2)
        finally:
            parity.install_profile(self.profile, sources)

    def test_review_and_state_refusal_precedence(self) -> None:
        """An eager price failure precedes a first-year review. A later opening failure is never reached."""
        name = 'ks-single'
        raw = opening.opening_households()[name]
        plan = fixture.changed_plan(raw, name, {53: raw.values[8] + 5}, law={'B219': 1})
        base = opening.run_household(name, plan)
        clean = parity.loader_sources()
        target = self.folder / 'actual_ledger.txt'
        try:
            for fail_at in (0, 2, 3, 4):
                with self.subTest(refusal=fail_at):
                    reviews = {1: (2029 if fail_at else 2027, 'NoProgress', 6, False, 5)}
                    modules = review_seam.host_sources(clean, reviews)
                    if fail_at:
                        anchor = '    If EngineStatePolicy_Status(k) <> PS_PRICED Then Fault'
                        self.assertEqual(modules['EngineYear'].count(anchor), 1)
                        modules['EngineYear'] = modules['EngineYear'].replace(
                            anchor, f'    If k = {fail_at} Then Fault "Control at opening."\n' + anchor)
                    parity.install_profile(self.profile, modules)
                    if fail_at == 4:
                        self.compare(name, plan, (None,), reviews)
                        continue
                    opening.write_supplied(self.folder, base, (None,))
                    fixture.write_manifest(self.folder, fixture.Manifest(
                        'ledger', fields_digest(LEDGER_FIELDS), {'households': 1, 'years': 5}))
                    if not fail_at:
                        policy = KANSAS_CANDIDATE_POLICY
                        (self.folder / name / 'state.txt').write_text(
                            f'{policy.jurisdiction}\n{policy.version}\n', encoding='ascii')
                    target.write_text('obsolete\n', encoding='ascii')
                    result = parity.run_macro(self.profile, 'Standard.ParityFunding.ParityFunding_Run',
                                              {parity.FOLDER_VARIABLE: str(self.folder)}, done=self.folder / 'done.txt',
                                              started=self.folder / 'started.txt', limit=180)
                    self.assertEqual(result.status, 'failed', result)
                    self.assertIn('Control at opening' if fail_at else 'state policy does not price', result.detail)
                    self.assertFalse(target.exists())
                    self.assertFalse((self.folder / 'answered.txt').exists())
        finally:
            parity.install_profile(self.profile, clean)
        self.compare(name, plan, (None,))

    def test_registered_rows(self) -> None:
        """Opening, jointly held balances, conversion history, state-specific tax and confirmed payroll."""
        plans = opening.opening_households()
        for name in ('ks-single', 'ca-joint', 'tx-single', 'payroll-fl-joint-fixed', 'x-or-joint-retry',
                     'x-tx-single-aca', 'constructed-signed-zero'):
            with self.subTest(name=name):
                plan = plans[name]
                tapes: tuple[Any, ...] = (None,)
                if name == 'ks-single':
                    plan = fixture.changed_plan(plan, name, {53: plan.values[8]})
                if name == 'x-tx-single-aca':
                    plan = fixture.changed_plan(plan, name, {8: 50, 10: 50, 53: 57})
                    flat = ((0.,) * 4,) * 7
                    tapes = (None, flat, ((.125, -.25, .5, -.5), *flat[1:]), None)
                self.compare(name, plan, tapes)

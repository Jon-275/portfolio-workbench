"""Offline controls for the two nightly report routes. Never run a host here."""

from collections import Counter
from dataclasses import asdict
import json
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any
import unittest
from unittest.mock import patch

import engine_candidate_workbook as candidate
import engine_parity as parity
import ledger_fields
from risk_engine import ledger as annual_ledger
import nightly_parity as nightly
import nightly_reports as reports
import report_equivalence as b13
import shown_verdict as shown


class Routes(unittest.TestCase):
    def test_host_and_partition(self) -> None:
        """Neither suite can skip the host or claim coverage for a partial matrix."""
        with patch.object(parity, 'SOFFICE', None), patch.object(candidate, 'build_candidate') as build:
            for run in (reports.equivalence, reports.verdict):
                self.assertEqual(run(1, 1, 30).state, 'missing-host')
                for args in ((0, 1, 30), (1, 2, 30), (1, 1, 0), (1, 1, float('nan'))):
                    with self.assertRaises(ValueError):
                        run(*args)
            build.assert_not_called()

    def test_deadline_precedes_next_host(self) -> None:
        """A spent budget stops the launch itself."""
        with patch.object(parity, 'run_macro') as run:
            with self.assertRaises(TimeoutError):
                reports._bounded(run, 0)(limit=600)
            run.assert_not_called()

    def test_real_command_order_and_host_refusal(self) -> None:
        """A failed profile or expired macro never lets a partial capture count."""
        def build(tree: str) -> Path:
            """Provide a disposable source without invoking the workbook builder."""
            book = candidate.CACHE / candidate.NAME
            book.write_bytes(b'candidate')
            book.with_name('release-example.xlsx').write_bytes(b'release')
            return book

        with (patch.object(parity, 'SOFFICE', 'offline'), patch.object(candidate, 'build_candidate', build),
              patch.object(shown, 'verify_engine_candidate'), patch.object(shown, 'write_values') as write,
              patch.object(shown, 'install'), patch.object(parity, 'create_profile') as profile,
              patch.object(parity, 'run_macro') as macro, patch.object(shown.calc, 'run_commands') as calc):
            profile.return_value = parity.Outcome('missing', 0, 'missing host')
            self.assertEqual(reports.verdict(1, 1, 30).state, 'missing-host')
            calc.assert_not_called()
            profile.return_value = parity.Outcome('done', 1)
            calc.return_value = shown.calc.StateRun(parity.Outcome('timeout', 11, 'failed first capture'), ())
            result = reports.verdict(1, 1, 30)
            self.assertEqual(result.state, 'timeout')
            self.assertEqual(result.compared, 0)
            self.assertEqual(write.call_args.args[1], calc.call_args.args[1])
            self.assertEqual(calc.call_args.args[3], ['call CalculatePlan',
                             ' '.join(('capture', 'shown', *shown.AREAS)), 'inputs loaded.txt'])
            self.assertLessEqual(profile.call_args.kwargs['limit'], 30.)
            macro.assert_not_called()

    def test_missing_pair_and_candidate_drift_fail(self) -> None:
        """The original pair must be present before the job and unchanged after it."""
        def build(tree: str) -> Path:
            """Provide a disposable source without invoking the workbook builder."""
            book = candidate.CACHE / candidate.NAME
            book.write_bytes(b'candidate')
            return book

        def observe(found: nightly.Measured, book: Path, release: Path, root: Path) -> None:
            """Simulate an observer writing to the original."""
            book.write_bytes(b'changed')

        with patch.object(parity, 'SOFFICE', 'offline'), patch.object(candidate, 'build_candidate', build):
            with patch.object(reports, '_reports', observe):
                found = reports.equivalence(1, 1, 30)
                self.assertEqual(found.state, 'error')
                self.assertIn('release-example.xlsx', found.detail)
            original = build

            def pair(tree: str) -> Path:
                """Also create the companion so the run reaches the integrity check."""
                path = original(tree)
                path.with_name('release-example.xlsx').write_bytes(b'release')
                return path

            with (patch.object(candidate, 'build_candidate', pair), patch.object(reports, '_reports', observe),
                  patch.object(shown, 'verify_engine_candidate')):
                found = reports.equivalence(1, 1, 30)
                self.assertEqual(found.state, 'error')
                self.assertIn('changed', found.detail)


class Equivalence(unittest.TestCase):
    def setUp(self) -> None:
        """Keep the per-plan scope even when exercising errors on individual positions."""
        self.counts = Counter(b13.COUNTS)
        self.counts[b13.DETAIL] -= len(b13.GRID)
        self.detail = {'named': {'!'.join(key): [None, ['str', '']]
                                 for key in b13.BANNERS | b13.GUIDE | b13.CAPTIONS},
                       'market_checks': {f'Risk_Data!Z{r}': ['b', str(int(r <= 40))] for r in range(15, 45)},
                       'unexpected': {}, 'ledger': {'positions': 1210, 'unused': 65,
                       'empty_as_blank': [], 'writer_normalizations': [], 'source_review': {},
                       'raw_changes': {}, 'unexpected': {}}}
        self.summary = dict(market_checks=30, formulas=22725, release_formulas=23847, converted=1122, literal_slots=1210,
                            blank_ledger=0, raw_ledger_changes=0, source_review=0, writer_zeros=0,
                            exceptions=8, differences=0, subcent_unfunded=0, normalized=[])

    def test_matrix_includes_literal_tail_and_named_changes(self) -> None:
        """All thirteen plans include each physically unused position and each exception."""
        self.assertEqual(reports.PLANS, tuple(b13.cases()))
        found = nightly.Measured()
        for name in reports.PLANS:
            reports._report(found, name, self.counts, self.detail, dict(self.summary, plan=name))
        self.assertEqual(found.compared, 311155)
        self.assertEqual(found.counts['market_checks'], 390)
        self.assertEqual(sum(found.compared_by_field.values()), found.compared)
        for key, value in reports.REPORT_PINS.items():
            self.assertEqual(found.counts[key], value, key)
        self.assertTrue(any('Appendix!B24' in line for line in found.named))

    def test_release_pair_and_fresh_per_case_reports(self) -> None:
        """Count a real comparison only after reading this run's matching detail."""
        with TemporaryDirectory() as folder:
            root = Path(folder)
            book, release = root / 'candidate.xlsm', root / 'release-example.xlsx'
            common = {(sheet, str(i)) for sheet, count in self.counts.items() for i in range(count)}
            formulas = (common | b13.GRID, common | b13.BANNERS | b13.CAPTIONS | b13.MARKET_CHECKS)

            def perform(name: str, candidate: Path, original: Path, scope: Any, out: Path) -> dict[str, Any]:
                """Return correct counts but omit the final evidence file."""
                self.assertEqual((candidate, original, out), (book, release, root))
                self.assertIs(scope, formulas)
                if name != 'mo-joint':
                    (out / f'{name}.json').write_text(json.dumps(self.detail))
                return dict(self.summary, plan=name)

            with patch.object(b13, 'census', return_value=formulas), patch.object(b13, 'run_one', perform):
                found = nightly.Measured()
                with self.assertRaisesRegex(FileNotFoundError, 'mo-joint'):
                    reports._reports(found, book, release, root)
                self.assertEqual(found.counts['plans'], 12)

    def test_cannot_replace_a_named_exception_or_drop_a_slot(self) -> None:
        """Reject equal-sized but different scopes and an unsupported shortfall."""
        for missing in ({}, {**self.detail['market_checks'], 'Risk_Data!Z41': ['b', '1']}):
            with self.assertRaises(ValueError):
                reports._report(nightly.Measured(), 'ca-single', self.counts, dict(self.detail, market_checks=missing),
                                dict(self.summary, plan='ca-single'))
        for item in [dict(self.summary, market_checks=29), dict(self.summary, literal_slots=1209), dict(self.summary, subcent_unfunded=1),
                     dict(self.summary, plan='tx-joint')]:
            with self.assertRaises(ValueError):
                reports._report(nightly.Measured(), 'ca-single', self.counts, self.detail, dict(plan='ca-single') | item)
        self.detail['named'].pop('Summary!B1')
        self.detail['named']['Summary!B8'] = None
        with self.assertRaises(ValueError):
            reports._report(nightly.Measured(), 'ca-single', self.counts, self.detail,
                            dict(self.summary, plan='ca-single'))

    def test_real_differences_and_signed_zero_transfers_stay_visible(self) -> None:
        """A reader sign change has a distinct diagnosis from approved writer behavior."""
        found = nightly.Measured()
        self.detail['unexpected']['Summary!B8'] = [['str', 'YES'], ['str', 'NO']]
        ledger = self.detail['ledger']
        fields = {f.name: f for f in ledger_fields.comparison_fields()}
        active = fields['conversion_detail.active_modeled']
        short = fields['conversion_detail.shortfall']
        active_cell = f'{b13.DETAIL}!{active.column}{active.row}'
        written = f'{b13.DETAIL}!{short.column}22'
        reviewed = f'{b13.DETAIL}!{short.column}35'
        ledger['unexpected'][active_cell] = {'transfer': 'b', 'live': 'n 0 0 0 0'}
        ledger['writer_normalizations'] = [written]
        ledger['source_review'][reviewed] = {'scalar': '0 0 0 0', 'transfer': 'n 0 0 0 0',
                                             'raw': [['n', '-0'], ['n', '0']]}
        reports._report(found, 'ca-single', self.counts, self.detail, None)
        self.assertEqual(found.differing, 2)
        self.assertEqual(sum(found.by_impact.values()), 2)
        self.assertTrue(any(written in line for line in found.named))
        self.assertEqual(len(found.changed_on_read), 1)
        self.assertIn(f'ca-single {reviewed}', found.changed_on_read[0])

    def test_other_writer_zeros_are_named_and_never_exempt_read_changes(self) -> None:
        """Keep the addresses for writer changes outside conversion detail."""
        found = nightly.Measured()
        error = annual_ledger.CHECKS_TAX_BALANCE_ERROR
        changed = f'{error.sheet}!{error.column}{annual_ledger.FIRST_ROW + 1}'
        summary = dict(self.summary, plan='ca-single', normalized=[changed])
        reports._report(found, 'ca-single', self.counts, self.detail, summary)
        self.assertTrue(any(changed in line for line in found.named))
        self.assertFalse(found.changed_on_read)
        self.assertEqual(found.by_impact, {})

    def test_absent_live_result_cannot_be_a_pass(self) -> None:
        """An empty difference list alone proves nothing."""
        with self.assertRaises(ValueError):
            reports._report(nightly.Measured(), 'ca-single', self.counts, self.detail, None)


class Verdict(unittest.TestCase):
    @staticmethod
    def sample(name: str) -> tuple[Any, Any, dict[tuple[str, str], Any]]:
        """Construct the live observation shape from real Python pricing for offline controls."""
        inputs = reports._recorded(name)
        path = shown.base_population.price(inputs)[1]
        actual: dict[tuple[str, str], Any] = {('Engine_State', 'B2'): 'current', ('Report_Data', 'Q2'): len(path.years) + 1}
        for row, year in enumerate(path.years, 5):
            actual['Funding_Detail', f'A{row}'] = year.year
            actual['Funding_Detail', f'M{row}'] = float(year.short)
            actual['Projection', f'BR{row + 1}'] = year.nominal_shortfall
        if name in ('following', 'subcent', 'mutant'):
            actual['Funding_Detail', 'N5'] = 'shortfall under one cent'
        pos, failure, age = {'texas': (0, None, None), 'mutant': (3, 2028, 37)}.get(name, (2, 2027, 36))
        actual.update(shown.readers(path.years[-1].age, pos, failure, age))
        actual['Summary', 'B9'] = 'Less than $0.01' if name in ('following', 'subcent') else 'other message'
        return inputs, path, actual

    def test_population_and_real_reference(self) -> None:
        """Check all cases and the legacy edit without launching Calc."""
        found = nightly.Measured()
        fixture = shown.base_population.fixture
        names = ('texas', 'short', 'subcent', 'following', 'mutant')
        calls = []

        def capture(profile: Path, plan: Path, folder: Path, commands: list[str], *, limit: float) -> Any:
            """Record the copy used and feed only this case to the reader checks."""
            name = names[len(calls)]
            self.assertEqual(plan.name, 'legacy.xlsm' if name == 'mutant' else 'plan.xlsm')
            self.assertEqual(folder.parent.name, name)
            self.assertLessEqual(limit, 420)
            folder.mkdir()
            inputs, _, actual = self.sample(name)
            fixture.write_blocks(folder / 'loaded.txt', fixture.base_blocks(inputs))
            (folder / 'shown.txt').write_text(name)
            parse.return_value = ('protected', actual)
            calls.append(name)
            return shown.calc.StateRun(parity.Outcome('done', 1), ('call CalculatePlan -> done|',))

        with (TemporaryDirectory() as folder, patch.object(shown, 'verify_engine_candidate'),
              patch.object(shown, 'write_values'), patch.object(shown, 'legacy_copy') as legacy,
              patch.object(shown, 'install'), patch.object(shown, 'parse') as parse,
              patch.object(parity, 'create_profile', return_value=parity.Outcome('done', 1)),
              patch.object(shown.calc, 'run_commands', capture)):
            root = Path(folder)
            reports._verdicts(found, root / 'candidate.xlsm', root / 'release.xlsx', root)
            legacy.assert_called_once_with(root / 'mutant/plan.xlsm', root / 'mutant/legacy.xlsm')
            self.assertEqual(tuple(calls), names)
            self.assertEqual(parse.call_count, 5)
        self.assertEqual(found.compared, 246)
        self.assertEqual(found.counts['read'], 11785)
        self.assertEqual(sum(found.compared_by_field.values()), found.compared)
        suite = nightly.Suite('shown-verdict', 'cp3-k6', 'live', 'sheet', pins=reports.VERDICT_PINS)
        self.assertEqual(nightly.suite_state(suite, [dict(shard=1, **asdict(found))]), ('pass', []))

    def test_mutant_and_ordinary_are_not_interchangeable(self) -> None:
        """The larger second gap changes only the legacy result."""
        _, path, correct = self.sample('following')
        _, _, legacy = self.sample('mutant')
        for name, cells in [('mutant', correct), ('following', legacy),
                            ('following', {**correct, ('Funding_Detail', 'M5'): 0}),
                            ('following', {**correct, ('Engine_State', 'B2'): 'stale'}),
                            ('following', {**correct, ('Summary', 'B9'): ''})]:
            found = nightly.Measured()
            reports._shown(found, name, path, cells)
            self.assertGreater(found.differing, 0, name)

    def test_changed_input_named_and_red(self) -> None:
        """Replaying the one-year dump in a two-year case exposes the precise row."""
        found = nightly.Measured()
        inputs, path, cells = self.sample('following')
        fixture = shown.base_population.fixture
        with TemporaryDirectory() as folder:
            dump = Path(folder) / 'loaded.txt'
            fixture.write_blocks(dump, fixture.base_blocks(reports._recorded('subcent')))
            reports._read(found, 'following', inputs, dump)
        reports._shown(found, 'following', path, cells)
        self.assertEqual(len(found.changed_on_read), 1)
        self.assertIn('following Plan!R53C1', found.changed_on_read[0])
        suite = nightly.Suite('shown-verdict', 'cp3-k6', 'live', 'sheet')
        self.assertEqual(nightly.suite_state(suite, [dict(shard=1, **asdict(found))])[0], 'read-changed')

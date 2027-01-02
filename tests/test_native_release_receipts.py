"""The Mac evidence of a release: the owner build, the thirteen rows, their times and the public records.

Nothing here starts Excel or LibreOffice. ``Records.test_the_release_workbook_has_its_records`` prints
which case it checked: before the release commit there are no v1.9.0 records, and a pass is no proof of them.
"""
from __future__ import annotations

from collections.abc import Callable, Iterator, Mapping
from contextlib import contextmanager
from copy import deepcopy
from hashlib import sha256
import json
from pathlib import Path
import shutil
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from typing import Any
import unittest
from unittest.mock import patch

from openpyxl.utils.cell import get_column_letter

import build_site as site
import candidate_layout
import example_values
import mac_release_rows as rows
from native_base_plan import read_modules
from release_workbook import APPROVED_WORKBOOKS, EngineReleaseReceipt
from risk_engine.market_batch import MarketTapeReceipt
import six_state_release_matrix as matrix
from workbook_evidence import digest, read_json, write_json
from workbook_formulas import EMPTY, Cell

ROOT = Path(__file__).resolve().parents[1]
WORKBOOK = 'workbook/portfolioworkbench-model.xlsm'
PIN = dict(machine='arm64', macos='26.7.3', build='25G342', python='3.12.0')
LIVE = 'native-risk-v6|fictional'
RECORDS = (f'docs/releases/{rows.RELEASE}.md', f'docs/development/{rows.RELEASE}-mac-qualification.md',
           f'docs/development/{rows.EVIDENCE}', f'docs/development/{rows.SPEC}')


def sha(text: str) -> str:
    """Make a fictional digest."""
    return sha256(text.encode()).hexdigest()


def check_release(root: Path) -> str:
    """Check the four public records of the tracked workbook, once the receipt of this release approves it."""
    workbook = digest(root / WORKBOOK)
    if APPROVED_WORKBOOKS.get(workbook) != EngineReleaseReceipt(rows.RELEASE):
        return 'The v1.9.0 evidence is not recorded yet. Only fictional records were checked.'
    for name in RECORDS:
        rows.refuse_private(name, (root / name).read_text(encoding='utf-8'))
    rows.check_evidence(*(read_json(root / name) for name in RECORDS[2:]), workbook)
    return f'The v1.9.0 evidence of workbook {workbook} was checked.'


class OwnerBuild(unittest.TestCase):
    """The release build compares its setup with a pin that was written before it."""

    def setUp(self) -> None:
        """Stand in for the build: it stamps the workbook, or refuses the host, as the real one does."""
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.folder = Path(folder.name)
        self.pin, self.approval, self.book = (self.folder / name for name in ('pin.json', 'approved.json', 'out.xlsm'))
        self.enterContext(patch.object(example_values, 'host_key', return_value=PIN))
        self.enterContext(patch.object(example_values.subprocess, 'check_output', side_effect=self.git))

        def build(template: Path, destination: Path, *, owner_pin: Mapping[str, object] | None = None) -> object:
            """Copy a workbook that holds VBA modules."""
            stamp = example_values.build_stamp(owner_pin)
            shutil.copyfile(template, destination)
            return example_values.ExampleReceipt(stamp, 60, 58_968, ())

        self.build = self.enterContext(patch.object(example_values, 'build_from_template', side_effect=build))

    def git(self, command: list[str], **_: object) -> str | bytes:
        """Answer as a clean checkout."""
        if 'ls-tree' in command:
            return b''
        return '' if 'status' in command else '1' * 40 + '\n' + '2' * 40 + '\n'

    def run_build(self) -> object:
        """Build with the pin file of this test."""
        return example_values.build_owner_release(ROOT / WORKBOOK, self.book, self.pin, self.approval)

    def test_the_approval_names_the_stamp_the_workbook_and_its_modules(self) -> None:
        """mac_qualification.py compares exactly these three facts with the workbook."""
        write_json(self.pin, PIN)
        self.run_build()
        stamp = dict(schema=1, commit='1' * 40, tree='2' * 40, host_key=PIN, status='owner Mac')
        modules = {name: sha(text) for name, text in read_modules(self.book).items()}
        self.assertEqual(read_json(self.approval), dict(stamp=stamp, sha256=digest(self.book), modules=modules))

    def test_another_host_or_an_unusable_pin_is_refused(self) -> None:
        """A pin of another build, an empty pin and a pin that holds nothing must not stamp a release."""
        for text in (json.dumps(PIN | {'build': '25G999'}), '{}', 'null', '[]', 'not JSON'):
            with self.subTest(pin=text):
                self.pin.write_text(text)
                with self.assertRaises(ValueError):
                    self.run_build()
                self.assertFalse(self.approval.exists() or self.book.exists())

    def test_an_older_approval_is_never_replaced(self) -> None:
        """Refuse before the build, not after it."""
        write_json(self.pin, PIN)
        self.approval.write_text('reviewed')
        with self.assertRaises(FileExistsError):
            self.run_build()
        self.build.assert_not_called()
        self.approval.unlink()
        with patch.object(example_values.subprocess, 'check_output', return_value=RECORDS[0].encode()) as query:
            with self.assertRaisesRegex(ValueError, 'before the artifact commit'):
                self.run_build()
        args = query.call_args.args[0]
        self.assertIn('ls-tree', args)
        self.assertEqual(set(args[args.index('--') + 1:]), set(RECORDS))
        self.build.assert_not_called()
        self.assertFalse(self.approval.exists() or self.book.exists())


class Rows(unittest.TestCase):
    """Every kind of comparison has its count and one digest for each side."""

    def setUp(self) -> None:
        """Make one fictional plan: a base view, a market batch with its tapes, and the save that holds both."""
        self.view = SimpleNamespace(cells={
            (sheet, row, column): None if row > 48 else row + index / 7
            for sheet, columns in candidate_layout.headers().items() for row in range(5, 131)
            for index, (column, _) in enumerate(columns)})
        path = SimpleNamespace(years=[None] * 43)
        self.market: dict[tuple[str, str], object] = {}
        for row in range(8, 2041):
            self.market.update({('Risk_Trials', f'{column}{row}'): value for column, value in
                                dict(A=row - 7, B=LIVE, L=1.5, AE=2 + row / 9, FD=row / 3, JY=row / 7, JZ=LIVE).items()})
        for row in (8, 9, 10):
            self.market.update({('Funding_Path_Data', f'{column}{row}'): value for column, value in
                                dict(A=row, B=LIVE, D=2026, GBH=LIVE).items()})
        self.market.update({('Risk_Data', f'Z{row}'): value for row, value in
                            zip(range(6, 15), ('complete', 46_020.5, LIVE, 'Updated', 1000, 2026, 8, 9, 10))})
        self.saved = {key: Cell(None, value, 's' if isinstance(value, str) else 'n') for key, value in self.market.items()}
        self.saved.update({(sheet, f'{column}{row}'): Cell(None, value, 'n')
                           for (sheet, row, column), value in self.view.cells.items() if value is not None})
        self.saved['Engine_State', 'BB3'] = Cell('live', LIVE, 'f')
        self.enterContext(patch.object(rows, 'load_plan_inputs', return_value='plan'))
        self.enterContext(patch.object(rows.base_population, 'price', return_value=(self.view, path)))
        self.enterContext(patch.object(rows, 'market_cells', side_effect=self.price))
        self.enterContext(patch.object(rows, 'FormulaView', side_effect=self.opened))
        self.tapes = self.recorded(MarketTapeReceipt())

    def recorded(self, tape: MarketTapeReceipt) -> dict[str, str]:
        """Record a short tape for every outcome."""
        for index in range(2033):
            tape.record(index, index + 1, [(2027, 1.02)], [(.01, .02, .03, index / 1e4)])
        return tape.fingerprints(2033)

    def price(self, plan: object, live: str, stamp: float, *, tape: MarketTapeReceipt) -> dict[tuple[str, str], object]:
        """Return what Python works out, for the save's own record and clock."""
        self.assertEqual((plan, live, stamp), ('plan', LIVE, 46_020.5))
        self.recorded(tape)
        return dict(self.market)

    @contextmanager
    def opened(self, path: Path) -> Iterator[SimpleNamespace]:
        """Read the fictional save."""
        yield SimpleNamespace(cell=lambda sheet, address: self.saved.get((sheet, address), EMPTY))

    def compared(self) -> dict[str, tuple[int, str, str]]:
        """Compare the fictional save."""
        return rows.case_comparisons(Path('reopened.xlsm'), self.tapes)

    def test_all_eleven_kinds_have_their_exact_counts_and_equal_digests(self) -> None:
        """A changed value changes the digests of the kinds that hold it, on both sides."""
        first = self.compared()
        self.assertEqual({kind: item[0] for kind, item in first.items()},
                         dict(base=58_968, years=43, pairs=1_000, stresses=33, outcomes=2_033, histories=3,
                              positions=595_820, rank_ids=3, contexts=4_073, returns=2_033, inflation=2_033))
        self.assertTrue(all(item[1] == item[2] for item in first.values()))
        self.assertEqual(len({item[1] for item in first.values()}), 11)
        moved = {'FD8': ('pairs', 'outcomes', 'positions', 'returns'),
                 'AE2040': ('stresses', 'outcomes', 'positions', 'inflation')}
        for address, kinds in moved.items():
            with self.subTest(address=address):
                key = 'Risk_Trials', address
                before = self.market[key], self.saved[key]
                self.market[key], self.saved[key] = 7.25, Cell(None, 7.25, 'n')
                changed = self.compared()
                self.assertEqual({kind for kind in first if first[kind] != changed[kind]}, set(kinds))
                self.market[key], self.saved[key] = before

    def test_one_different_cell_is_refused_by_name(self) -> None:
        """The last bit of a market value, a base value past the plan and a rank each count."""
        sheet, columns = next(iter(candidate_layout.headers().items()))
        last = f'{columns[1][0]}{candidate_layout.LAST_ROW}'
        for key, value, message in (
                (('Risk_Trials', 'JY2040'), Cell(None, 2040 / 7 * (1 + 2 ** -52), 'n'), 'differ at Risk_Trials!'),
                ((sheet, last), Cell(None, 0, 'n'), f'base: Excel and Python differ at {sheet}!{last}'),
                (('Risk_Data', 'Z14'), Cell(None, 11, 'n'), 'rank_ids: Excel and Python differ at Risk_Data!Z14'),
                (('Risk_Data', 'Z8'), Cell('live', LIVE, 'f'), 'Risk_Data!Z8 is not a saved engine output')):
            with self.subTest(key=key), patch.dict(self.saved, {key: value}), self.assertRaisesRegex(ValueError, message):
                self.compared()

    def test_other_tapes_and_extra_values_are_refused(self) -> None:
        """The audit's tapes must be the ones priced here, and Python may not hold a value Excel has no cell for."""
        self.tapes['return_tape_sha256'] = sha('other')
        with self.assertRaisesRegex(ValueError, 'different market tapes'):
            self.compared()
        self.market['Risk_Trials', 'KA8'] = 1.
        with self.assertRaisesRegex(ValueError, 'outside the saved ranges'):
            self.compared()

    def test_a_wrong_count_is_refused(self) -> None:
        """One comparison too few does not make a row."""
        self.assertEqual(rows.compare('rank_ids', 1, [('Z12', '1', '1')])[0], 1)
        with self.assertRaisesRegex(ValueError, 'compared 1 instead of 3'):
            rows.compare('rank_ids', 3, [('Z12', '1', '1')])

    def test_the_first_open_needs_every_base_value_and_an_empty_comparison(self) -> None:
        """Excel for Mac gives an empty text for an empty cell. Anything else in the comparison grid is a result."""
        with TemporaryDirectory() as name:
            folder = Path(name)
            blocks = [[['' if self.view.cells[sheet, row, column] is None else self.view.cells[sheet, row, column]
                        for column, _ in columns] for row in range(5, 131)]
                      for sheet, columns in candidate_layout.headers().items()]
            (folder / 'initial.json').write_text(json.dumps([[], *blocks]))
            grid = [[''] * 22 for _ in range(55)]
            (folder / 'open.json').write_text(json.dumps([[], [], [], grid, []]))
            found = rows.base_comparisons(Path('book.xlsm'), folder)
            self.assertEqual({kind: item[0] for kind, item in found.items()}, dict(base=58_968, comparison_blanks=1_210))
            for changed, message in ((grid[:-1], 'compared 1,188 instead of 1,210'),
                                     ([*grid[:-1], [0, *grid[-1][1:]]], 'comparison_blanks: Excel and Python differ at .*59')):
                (folder / 'open.json').write_text(json.dumps([[], [], [], changed, []]))
                with self.subTest(message=message), self.assertRaisesRegex(ValueError, message):
                    rows.base_comparisons(Path('book.xlsm'), folder)


class Records(unittest.TestCase):
    """The two public files hold thirteen complete rows, honest times and nothing private."""

    def setUp(self) -> None:
        """Write a fictional bundle and make the record that belongs to it."""
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.folder = Path(folder.name)
        self.workbook = sha('workbook')
        candidate = self.folder / 'candidate.xlsm'
        candidate.write_bytes(b'workbook')
        self.assertEqual(digest(candidate), self.workbook)
        self.staged = matrix.ordinary_spec(candidate)
        write_json(self.folder / 'spec.json', self.staged)
        self.spec = rows.portable_spec(self.staged)
        cases = [self.case(name) for name in site.MAC_CASES]
        times = {name: dict(cold=21.5, warm=[20.0 + index / 10]) for index, name in enumerate(matrix.CASES)}
        times['mo-joint'] = dict(cold=21.5, warm=[24.0, 24.5, 24.1])
        times = {rows.EXAMPLE: dict(cold=22.0, warm=[21.0, 21.0, 21.1]), **times}
        self.evidence = dict(
            schema=rows.SCHEMA, release='v1.9.0', candidate_sha256=self.workbook, build_commit='1' * 40,
            build_tree='2' * 40, host=PIN, host_sha256=sha('host'), chip='Fictional chip', excel_build='16.118',
            reconciled_runs=13, total_runs=13, cases=cases, times=times, over_30_seconds=[],
            spec_sha256=digest(self.folder / 'spec.json'), portable_spec=rows.SPEC,
            portable_spec_note=rows.SPEC_NOTE, tape_note=rows.TAPE_NOTE, times_note=rows.TIMES_NOTE)

    def case(self, name: str) -> dict[str, Any]:
        """Make one complete fictional row."""
        shipped = name == 'shipped-base'
        files = {file: sha(f'{name}/{file}') for file in (rows.BASE_FILES if shipped else rows.CASE_FILES)}
        item: dict[str, Any] = dict(
            case=name, excel_build='16.118', files=files,
            session_sha256=files['session.json' if shipped else 'evidence.json'],
            comparisons={kind: [count, sha(name + kind), sha(name + kind)]
                         for kind, count in site.mac_counts(name).items()})
        if not shipped:
            item['tapes'] = {key: sha(key + name.partition('-')[2]) for key in matrix.SHARED_MARKET_TAPES}
        return item

    def check(self, evidence: dict[str, Any] | None = None, spec: dict[str, Any] | None = None) -> None:
        """Check a pair of records against the fictional workbook."""
        rows.check_evidence(evidence or self.evidence, spec or self.spec, self.workbook)

    def test_a_complete_record_passes_and_becomes_the_release_rows(self) -> None:
        """The rows read from the public file satisfy the site's own rule for thirteen Mac runs."""
        self.check()
        made = rows.rows(json.loads(json.dumps(self.evidence)))
        mac = dict.fromkeys(site.MAC_FIELDS, 'fictional') | dict(architecture='Apple Silicon')
        manifest = dict(schema_version=1, version='v1.9.0', source_commit='3' * 40, guides_revision='3' * 40,
                        compatibility=dict(mac=dict(status='supported', label='Mac',
                                                    evidence=dict(mac, reconciled_runs=13, total_runs=13)),
                                           windows=dict(status='unverified', label='Windows')),
                        downloads=dict.fromkeys(site.DOWNLOAD_SOURCES, self.workbook),
                        previews=dict.fromkeys(site.PREVIEWS, self.workbook))
        release = site.MacRelease('3' * 40, '3' * 40, made[0].identity, mac, site.mac_run_digest(made))
        self.assertEqual(site.verify_mac_runs(json.dumps(manifest).encode(), release=release, rows=made), (13, 13))

    def refused(self, message: str, change: Callable[[dict[str, Any], dict[str, Any]], object]) -> None:
        """Plant one fault in a copy of both records and require its refusal."""
        evidence, spec = deepcopy(self.evidence), deepcopy(self.spec)
        change(evidence, spec)
        with self.subTest(message=message), self.assertRaisesRegex(ValueError, message):
            self.check(evidence, spec)

    def test_incomplete_or_mixed_rows_are_refused(self) -> None:
        """A count, a kind, a digest, a session, a case, a file, the build and the tapes are each held."""
        self.refused('ca-single: wrong or missing', lambda e, _: e['cases'][1]['comparisons']['positions'].__setitem__(0, 595_823))
        self.refused('ca-single: wrong or missing', lambda e, _: e['cases'][1]['comparisons'].pop('returns'))
        self.refused('shipped-base: wrong or missing', lambda e, _: e['cases'][0]['comparisons'].pop('comparison_blanks'))
        self.refused('digests differ', lambda e, _: e['cases'][2]['comparisons']['base'].__setitem__(1, sha('other')))
        self.refused('digests differ', lambda e, _: e['cases'][2]['comparisons'].update(base=[58_968, 'x', 'x']))
        self.refused('same Excel session', lambda e, _: (
            e['cases'][3].update(session_sha256=e['cases'][4]['session_sha256']),
            e['cases'][3]['files'].update({'evidence.json': e['cases'][4]['session_sha256']})))
        self.refused('thirteen cases', lambda e, _: e['cases'].pop())
        self.refused('thirteen cases', lambda e, _: e.update(total_runs=12))
        self.refused('hashes of its files', lambda e, _: e['cases'][5]['files'].pop('stale.xlsm'))
        self.refused('on Excel 16.118', lambda e, _: e['cases'][6].update(excel_build='16.119'))
        self.refused('Joint cases used different', lambda e, _: e['cases'][2]['tapes'].update(return_tape_sha256=sha('x')))
        self.refused('another workbook', lambda e, _: e.update(candidate_sha256=sha('other')))
        self.refused('another workbook', lambda _, s: s.update(candidate_sha256=sha('other')))
        self.refused('do not show', lambda e, _: e.pop('tape_note'))
        self.refused('do not show', lambda e, _: e.update(times_note='Measured.'))

    def test_times_are_complete_and_slow_cases_are_named(self) -> None:
        """Both times, three warm runs where they are asked for, and every case over 30 seconds by name."""
        def slow(evidence: dict[str, Any], *, named: bool) -> None:
            """Make one case slow, with its repeats."""
            evidence['times']['or-single'] = dict(cold=30.1, warm=[29.0, 29.0, 29.0])
            evidence['over_30_seconds'] = ['or-single'] if named else []

        self.refused('Name every case over 30 seconds: or-single', lambda e, _: slow(e, named=False))
        named = deepcopy(self.evidence)
        slow(named, named=True)
        self.check(named)
        self.refused('Name every case over 30 seconds: none', lambda e, _: e.update(over_30_seconds=['tx-joint']))
        self.refused('Texas Example and of all twelve', lambda e, _: e['times'].pop(rows.EXAMPLE))
        self.refused('ks-single: give one cold run', lambda e, _: e['times']['ks-single'].pop('cold'))
        self.refused('ks-single: give one cold run', lambda e, _: e['times']['ks-single'].update(cold=0))
        self.refused(f'{rows.EXAMPLE}: needs 3', lambda e, _: e['times'][rows.EXAMPLE]['warm'].pop())
        self.refused('mo-joint: needs 3', lambda e, _: e['times']['mo-joint']['warm'].pop())
        self.refused('fl-joint: needs 3', lambda e, _: e['times'].update(
            {'fl-joint': dict(cold=27.5, warm=[20.0]), 'mo-joint': dict(cold=28.0, warm=[24.0] * 3)}))

    def test_private_text_is_refused(self) -> None:
        """Keep both records portable, with the verifier for each filing and no private paths."""
        for text in ('/Users/someone/plan.xlsm', '/home/runner/work', 'C:\\Users\\someone', 'someone@example.com', 'someone@host',
                     'studio.local', '/Volumes/Plans', '/private/var/folders/x1'):
            self.refused('private path or address', lambda e, _, text=text: e.update(chip=text))
            with self.subTest(text=text), self.assertRaisesRegex(ValueError, 'notes.md holds a private'):
                rows.refuse_private('notes.md', f'Checked in {text}.')
        self.refused('staged spec', lambda e, _: e.pop('spec_sha256'))
        self.refused('staged spec', lambda e, _: e.update(spec_sha256='bad'))
        self.refused('staged spec', lambda e, _: e.update(portable_spec='other.json'))
        self.refused('staged spec', lambda e, _: e.pop('portable_spec_note'))
        self.refused('recognized shared-state', lambda _, s: s.update(fixture_mode='other'))
        self.refused('private path or address|expected the portable verifier', lambda _, s: s.update(self.staged))
        self.refused('ca-joint: expected', lambda _, s: s['cases']['ca-joint']['verify'].__setitem__(-1, 'Single'))
        self.refused('independent verifier', lambda _, s: s['cases']['fl-single'].update(verify=[]))
        self.refused('private path or address', lambda _, s: s['cases']['ca-joint'].update(note='/Users/someone'))

    def test_a_case_uses_only_the_files_its_audit_read(self) -> None:
        """A save changed after the audit, or a receipt of another workbook, gives no row."""
        case = self.folder / 'tx-single'
        case.mkdir()
        for name in rows.CASE_FILES - {'native.json', 'evidence.json'}:
            (case / name).write_text(name)
        write_json(case / 'native.json', dict(first_seconds=22.5, seconds=21.25, summary_observation='Fictional'))
        tapes = dict.fromkeys(matrix.SHARED_MARKET_TAPES, sha('tape'))
        audit = dict(case='tx-single', candidate_sha256=self.workbook, spec_sha256=digest(self.folder / 'spec.json'),
                     excel_build='16.118', ranked_ids=[1, 2, 3], independent=dict(tapes, outcomes=2033),
                     artifact_sha256={name: digest(case / name) for name in rows.CASE_FILES - {'evidence.json'}})
        write_json(case / 'evidence.json', audit)
        with patch.object(rows, 'case_comparisons', return_value={'base': (1, 'a', 'a')}) as compared:
            record = rows.case_record(self.folder, 'tx-single')
            compared.assert_called_once_with(case / 'reopened.xlsm', tapes)
            self.assertEqual(record['times'], dict(cold=22.5, warm=[21.25]))
            self.assertEqual(record['session_sha256'], digest(case / 'evidence.json'))
            (case / 'reopened.xlsm').write_text('changed')
            with self.assertRaisesRegex(ValueError, 'not the files the audit read'):
                rows.case_record(self.folder, 'tx-single')

    def test_nothing_is_written_until_the_whole_record_passes(self) -> None:
        """The script checks what it writes, takes the repeats from the times file and hides this Mac's paths."""
        base, times, approved = self.folder / 'base', self.folder / 'times.json', self.folder / 'approved.json'
        evidence, spec = self.folder / rows.EVIDENCE, self.folder / rows.SPEC
        base.mkdir()
        for name in rows.BASE_FILES:
            (base / name).write_text(json.dumps(dict(excel_build='16.118', elapsed_seconds=[1.5, 1.6], name=name)))
        report = read_json(base / 'base.json')
        write_json(approved, dict(sha256=self.workbook, stamp=dict(commit='1' * 40, tree='2' * 40, host_key=PIN)))

        def audited(_: Path, name: str) -> dict[str, Any]:
            """Give each case its two measured times."""
            return dict(self.case(name), times=dict(cold=21.5, warm=[20.0]))

        with (patch.object(rows.mac_qualification, 'verify', return_value=report),
              patch.object(rows.matrix, 'checked_matrix', return_value=(self.staged, [])),
              patch.object(rows, 'case_record', side_effect=audited),
              patch.object(rows, 'check_output', return_value='Fictional chip\n'),
              patch.object(rows, 'base_comparisons',
                           return_value=self.evidence['cases'][0]['comparisons'])):
            arguments = Path('book.xlsm'), base, approved, times, self.folder, evidence, spec
            for repeats, message in (({rows.EXAMPLE: dict(cold=21, warm=[20, 20, 20])}, 'needs 3 warm runs'),
                                     ({'ca-joint': dict(warm=[20, 20])}, 'must name texas-example'),
                                     ({rows.EXAMPLE: dict(cold=21, warm=[20, 20, 20]),
                                       'ca-joint': dict(cold=1, warm=[20, 20])}, 'ca-joint: give only warm repeats')):
                times.write_text(json.dumps(repeats))
                with self.subTest(message=message), self.assertRaisesRegex(ValueError, message):
                    rows.write(*arguments)
                self.assertFalse(evidence.exists() or spec.exists())
            times.write_text(json.dumps({rows.EXAMPLE: dict(cold=31, warm=[20, 20, 20]),
                                         **{name: dict(warm=[20, 20]) for name in matrix.CASES}}))
            printed = rows.write(*arguments)
        record = read_json(evidence)
        self.assertEqual(printed, site.mac_run_digest(rows.rows(record)))
        self.assertEqual((record['over_30_seconds'], record['times']['ca-joint']),
                         ([rows.EXAMPLE], dict(cold=21.5, warm=[20.0, 20, 20])))
        self.assertEqual(record['cases'][0]['plan_seconds'], [1.5, 1.6])
        self.assertEqual(read_json(spec), self.spec)
        self.assertEqual(record['spec_sha256'], digest(self.folder / 'spec.json'))

    def test_a_release_needs_all_four_records(self) -> None:
        """Once an engine receipt approves the workbook, a missing or a private record fails."""
        root = self.folder / 'release'
        for name in (WORKBOOK, *RECORDS):
            (root / name).parent.mkdir(parents=True, exist_ok=True)
        (root / WORKBOOK).write_bytes(b'workbook')
        self.assertIn('not recorded yet', check_release(root))
        with patch.dict(APPROVED_WORKBOOKS, {self.workbook: EngineReleaseReceipt('v1.9.0')}):
            for name, record in zip(RECORDS[2:], (self.evidence, self.spec), strict=True):
                write_json(root / name, record)
            (root / RECORDS[1]).write_text('Checked.')
            with self.assertRaises(FileNotFoundError):
                check_release(root)
            (root / RECORDS[0]).write_text('Notes.')
            self.assertIn(self.workbook, check_release(root))
            (root / RECORDS[1]).write_text('Checked in /Users/someone.')
            with self.assertRaisesRegex(ValueError, 'mac-qualification.md holds a private'):
                check_release(root)

    def test_the_release_workbook_has_its_records(self) -> None:
        """Check the real records if there are any, and say which case this was."""
        print(check_release(ROOT))


if __name__ == '__main__':
    unittest.main()

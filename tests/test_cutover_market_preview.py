"""Bounded B3 routing proof. The full paired population and private receipts remain separate."""

from __future__ import annotations

from collections.abc import Mapping
from dataclasses import replace
import os
from pathlib import Path
import shutil
import stat
from tempfile import TemporaryDirectory
from types import MappingProxyType
from typing import Any
import unittest
from unittest.mock import patch

import engine_candidate_workbook as candidate
import engine_fixture as fixture
import engine_market_export as export
import input_order
import market_b3_pilot as pilot
import market_full as full
import market_matrix as matrix
import market_thousand as runs
import python_baseline_model
import saved_ledger
from base_population import CORRECTED_LAW
from package_macro import verify_engine_candidate
from reader_refusal_census_cases import moved_entries
from risk_engine.plan_inputs import PlanInputs, load_plan_inputs

CASE = 'ks-single'
NAME = 'ks-single seed 2026 vary on'
LEGS = ('original', 'observed')
Inventory = tuple[dict[str, str], dict[str, tuple[int, int, int, int]]]


class PreviewControls(unittest.TestCase):
    """Challenge the real verifier with disposable Python captures. Never start Calc."""

    @classmethod
    def setUpClass(cls) -> None:
        """Generate a short independent plan without requiring a downloaded candidate."""
        cls.raw = tracked_household(saved_ledger.entries(pilot.baseline.read(CASE)))
        cls.plan = export.run_inputs(cls.raw, pairs=5, seed=2026, vary=True)
        cls.cache = TemporaryDirectory()
        cls.addClassCleanup(cls.cache.cleanup)
        cls.source = Path(cls.cache.name)
        numbers, texts = full._expected(cls.plan)
        tape, _ = matrix.oracle(cls.plan)
        for leg in LEGS:
            folder = cls.source / leg
            folder.mkdir()
            full.write_request(folder, full.opening.run_household(CASE, cls.plan))
            for file, token in zip(runs.MARKERS, ('started', 'done', '5'), strict=True):
                (folder / file).write_text(token)
            fixture.write_ledger(folder / 'numbers.txt', numbers)
            (folder / 'texts.txt').write_text(''.join(f'{b} {r} {c} {v}\n' for (b, r, _, c), v in texts.items()))
        folder = cls.source / 'observed'
        (folder / 'matrix_counts.txt').write_text('1\n8\n41\n45\n44\n2\n')
        (folder / 'matrix_tape.txt').write_text(''.join(
            fixture.ledger_line(k, v) for k, v in tape['matrix_tape.txt'][0].items()))

    def setUp(self) -> None:
        """Isolate every mutation from subsequent checks."""
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name).resolve()
        self.pair = shutil.copytree(self.source, self.root / 'pair')

    def test_candidate_binding(self) -> None:
        """Do not silently fall back to an unrelated cache or the baseline workbook."""
        path = self.root / 'candidate.xlsm'
        with (patch.dict(os.environ, {'ENGINE_CANDIDATE': ''}),
              patch.object(candidate, 'candidate', return_value=path) as locate,
              patch(__name__ + '.verify_engine_candidate') as verify,
              patch(__name__ + '.load_plan_inputs', side_effect=[self.raw, replace(self.raw, values={})]) as read):
            with self.assertRaises(ValueError):
                candidate_setting()
            locate.assert_not_called()
            os.environ['ENGINE_CANDIDATE'] = str(path)
            self.assertTrue(pilot.same_input(candidate_setting().inputs, self.plan))
            locate.assert_called_once_with(build=False)
            verify.assert_called_once_with(path)
            self.assertEqual({call.args[0] for call in read.call_args_list}, {path})
            with self.assertRaisesRegex(ValueError, 'inputs'):
                candidate_setting()

    def test_complete_pair(self) -> None:
        """Prove distinct empty captures and both loaders are required before success."""
        def replay(folder: Path, setting: export.DrawSetting, mode: str, limit: int, control: bool) -> None:
            """Supply only the precomputed files belonging to the selected loader."""
            self.assertEqual((setting.name, mode, limit), (NAME, 'normal', 1200))
            self.assertTrue(pilot.same_input(setting.inputs, self.plan))
            self.assertEqual(list(folder.iterdir()), [])
            shutil.copytree(self.source / ('original' if control else 'observed'), folder, dirs_exist_ok=True)

        setting = export.DrawSetting(NAME, self.plan, 5, export.run_codes(5))
        fresh = self.root / 'fresh'
        fresh.mkdir()
        with patch.object(matrix, 'run_host', side_effect=replay) as launch:
            run_pair(fresh, setting)
            self.assertEqual([call.kwargs['control'] for call in launch.call_args_list], [True, False])

        def reuse(folder: Path, setting: export.DrawSetting, mode: str, limit: int, control: bool) -> None:
            """A second invocation cannot replace a file belonging to the first."""
            replay(folder, setting, mode, limit, control)
            if not control:
                shutil.copyfile(folder / 'numbers.txt', folder.parent / 'replacement')
                (folder.parent / 'replacement').replace(folder.parent / 'original' / 'numbers.txt')

        replaced = self.root / 'replaced'
        replaced.mkdir()
        with patch.object(matrix, 'run_host', side_effect=reuse), self.assertRaisesRegex(ValueError, 'changed'):
            run_pair(replaced, setting)

    def test_missing_or_changed_request(self) -> None:
        """Even identical damage in both input trees must be detected."""
        for kind in ('symlink', 'hardlink', 'record', 'leg', 'extra'):
            with self.subTest(kind=kind):
                root = shutil.copytree(self.source, self.root / kind)
                target = root / 'observed' / 'numbers.txt'
                original = root / 'original' / 'numbers.txt'
                if kind == 'symlink':
                    target.unlink()
                    target.symlink_to(original)
                elif kind == 'hardlink':
                    target.unlink()
                    target.hardlink_to(original)
                elif kind == 'extra':
                    (root / 'original' / 'unexpected').mkdir()
                else:
                    folder = root / 'observed'
                    if kind == 'record':
                        folder /= 'record'
                    outside = self.root / f'{kind}-outside'
                    folder.rename(outside)
                    folder.symlink_to(outside, target_is_directory=True)
                with self.assertRaises(ValueError):
                    verify_pair(root, self.plan)
        check = matrix.check

        def alter_peer(folder: Path, *args: Any, **kwargs: Any) -> dict[str, Any]:
            """Corrupt the completed original while the instrumented answer is being checked."""
            if folder.name == 'observed':
                (folder.parent / 'original' / 'numbers.txt').write_text('changed')
            return check(folder, *args, **kwargs)

        other = shutil.copytree(self.source, self.root / 'other')
        with patch.object(matrix, 'check', side_effect=alter_peer), self.assertRaisesRegex(ValueError, 'changed'):
            verify_pair(other, self.plan)
        for leg in LEGS:
            with (self.pair / leg / 'constants.txt').open('a') as stream:
                stream.write('0\n')
        with self.assertRaisesRegex(ValueError, 'request'):
            verify_pair(self.pair, self.plan)
        for leg in LEGS:
            (self.pair / leg / 'constants.txt').unlink()
        with self.assertRaisesRegex(ValueError, 'request'):
            verify_pair(self.pair, self.plan)

    def test_ordered_tape(self) -> None:
        """An unchanged map with physically misordered entries must fail."""
        file = self.pair / 'observed' / 'matrix_tape.txt'
        rows = file.read_text().splitlines(keepends=True)
        for changed in ([rows[1], rows[0], *rows[2:]], rows[:-1], rows + ['\n']):
            file.write_text(''.join(changed))
            with self.assertRaisesRegex(ValueError, 'tape'):
                verify_pair(self.pair, self.plan)

    def test_wrong_leg_or_counts(self) -> None:
        """Reject leaked observer data, missing outputs, stale tails and false reuse."""
        for leg, file, content in (('original', 'matrix_tape.txt', ''), ('observed', 'matrix_counts.txt', None),
                                   ('observed', 'numbers.txt', 'duplicate'), ('original', 'answered.txt', '4'),
                                   ('observed', 'matrix_counts.txt', '1\n8\n41\n45\n43\n3\n'),
                                   ('original', 'started.txt', 'done'), ('original', 'numbers.txt', 'tail'),
                                   ('observed', 'texts.txt', '1 1 1 wrong\n')):
            with self.subTest(leg=leg, file=file):
                target = self.pair / leg / file
                if content is None:
                    target.unlink()
                elif content == 'duplicate':
                    first = target.read_text().splitlines(keepends=True)[0]
                    with target.open('a') as stream:
                        stream.write(first)
                elif content == 'tail':
                    with target.open('a') as stream:
                        stream.write(fixture.ledger_line((1, 2033, 0, 285), -0.))
                else:
                    target.write_text(content)
                with self.assertRaises((AssertionError, ValueError)):
                    verify_pair(self.pair, self.plan)
                target.unlink(missing_ok=True)
                if (original := self.source / leg / file).exists():
                    shutil.copyfile(original, target)


def tracked_household(edits: Mapping[str, Mapping[str, Any]]) -> PlanInputs:
    """Return the recorded household as this release holds it: one older surcharge figure and two headings corrected (cp5-h5a), two notes (cp6-u1)."""
    tracked = python_baseline_model.entered(edits)
    return replace(tracked, law=MappingProxyType({**tracked.law, **CORRECTED_LAW}))


def candidate_setting() -> export.DrawSetting:
    """Use the downloaded project's actual inputs and prove this is the canonical matrix plan."""
    pilot.require_checkout()
    if not os.environ.get(candidate.ENVIRONMENT):
        raise ValueError('The preview requires the downloaded ENGINE_CANDIDATE.')
    path = candidate.candidate(build=False)
    verify_engine_candidate(path)
    edits = saved_ledger.entries(pilot.baseline.read(CASE))
    tracked = tracked_household(edits)
    actual = load_plan_inputs(path, overrides={
        **edits, input_order.SHEET: moved_entries(edits[input_order.SHEET], input_order.V1_VERSION, input_order.NATIVE_VERSION)})
    # The digest names the layout too, and the v1.7.0 file has no release rows. Every value it covers is compared here.
    if not pilot.same_input(actual, replace(tracked, digest=actual.digest)):
        raise ValueError('Candidate inputs differ from the tracked Kansas household.')
    plan = export.run_inputs(actual, pairs=5, seed=2026, vary=True)
    return export.DrawSetting(NAME, plan, 5, export.run_codes(5))


def check_order(path: Path, tape: matrix.Ledger) -> None:
    """Check the physical paired execution order and the three ranked replays, including signed zeros."""
    issued = (1, 1001, 2, 1002, 3, 1003, 4, 1004, 5, 1005, *range(2001, 2014),
              *range(2101, 2114), *range(2201, 2208), 5, 3, 2)
    if len(tape) != 1740 or list(dict.fromkeys(key[:2] for key in tape)) != list(enumerate(issued, 1)):
        raise ValueError('Changed Kansas tape population.')
    with path.open(encoding='ascii') as stream:
        for key, value in tape.items():
            if stream.readline() != fixture.ledger_line(key, value):
                raise ValueError(f'Wrong tape value or physical order at {key}.')
        if stream.read(1):
            raise ValueError('Extra tape record.')


def inventory(folder: Path) -> Inventory:
    """Bind private, direct files and directory identities as well as the complete file hashes."""
    if folder != folder.resolve() or not folder.is_dir():
        raise ValueError('Expected a direct capture directory.')
    identities = {}
    for entry in (folder, *folder.rglob('*')):
        info = entry.lstat()
        name = entry.relative_to(folder).as_posix()
        if name in ('.', 'record'):
            if not stat.S_ISDIR(info.st_mode):
                raise ValueError(f'Expected a direct capture directory at {entry}.')
        elif not stat.S_ISREG(info.st_mode) or info.st_nlink != 1:
            raise ValueError(f'Expected a private regular capture file at {entry}.')
        identities[name] = (info.st_dev, info.st_ino, info.st_ctime_ns, info.st_mtime_ns)
    return runs.files(folder), identities


def pair_inventory(root: Path) -> dict[str, Inventory]:
    """Require exactly the two independent captures at the comparison boundary."""
    if {entry.name for entry in root.iterdir()} != set(LEGS):
        raise ValueError('Missing or additional Kansas capture.')
    return {leg: inventory(root / leg) for leg in LEGS}


def verify_pair(root: Path, plan: PlanInputs, completed: dict[str, Inventory] | None = None) -> None:
    """Regenerate the typed request, then compare each complete destination independently and across legs."""
    before = pair_inventory(root)
    if completed is not None and before != completed:
        raise ValueError('A capture changed between loader runs.')
    answers, expected = matrix.oracle(plan)
    if expected['ranks'] != [5, 3, 2] or expected['eligible'] != 2:
        raise ValueError('Unexpected Kansas ranks or reuse eligibility.')
    with TemporaryDirectory() as tmp:
        request = Path(tmp)
        full.write_request(request, full.opening.run_household(CASE, plan))
        inputs = runs.files(request)
    outputs = []
    for leg in LEGS:
        folder = root / leg
        original = leg == 'original'
        files, _ = before[leg]
        probes = () if original else matrix.PROBES
        if set(files) != {*inputs, *runs.MARKERS, *runs.FULL_ANSWERS, *probes} or inputs.items() - files.items():
            raise ValueError(f'{leg}: changed request or incorrect capture files.')
        runs.marker_check(folder, 5)
        if not original:
            check_order(folder / 'matrix_tape.txt', answers['matrix_tape.txt'][0])
            if (folder / 'matrix_counts.txt').read_text('ascii').splitlines() != ['1', '8', '41', '45', '44', '2']:
                raise ValueError('Wrong execution counts.')
        measured = matrix.check(folder, 'normal', answers, expected, plan, control=original)
        fields = ('cells', 'numbers', 'texts', 'blanks', 'paths', 'audits',
                  'reviews', 'refusals', 'excluded', 'skipped')
        if tuple(measured[k] for k in fields) != (595823, 1840, 95, 593888, 43, 3, 0, 0, 0, 0):
            raise ValueError(f'{leg}: incomplete Kansas comparison.')
        outputs.append([files[name] for name in runs.FULL_ANSWERS])
    if pair_inventory(root) != before:
        raise ValueError('A capture changed during comparison.')
    if outputs[0] != outputs[1]:
        raise ValueError('Original and observed answer bytes differ.')


def run_pair(root: Path, setting: export.DrawSetting) -> None:
    """Require two fresh requests in separate host profiles, with probes on the second only."""
    completed = {}
    for leg in LEGS:
        folder = root / leg
        folder.mkdir()
        matrix.run_host(folder, setting, 'normal', limit=1200, control=leg == 'original')
        completed[leg] = inventory(folder)
    verify_pair(root, setting.inputs, completed)


class CandidateInCalc(unittest.TestCase):
    """Only the full-workbook arm can supply the original project and the required Calc host."""

    def test_original_and_observed_match(self) -> None:
        """Check five pairs, all stresses and ranked replays on both loaders."""
        if not matrix.parity.calc_required():
            self.skipTest('Full workbook lane requires ENGINE_PARITY_REQUIRE_CALC=1')
        with TemporaryDirectory() as tmp:
            run_pair(Path(tmp).resolve(), candidate_setting())
        print('KS preview ks-single seed 2026 vary on: normal 5 pairs, 2 legs, 43 outcomes, '
              '3 replays, 595823 positions per leg, ordered tape verified.', flush=True)

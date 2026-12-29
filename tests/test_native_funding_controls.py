"""Offline checks of the native-only controls. Excel belongs to the lead."""

from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import engine_fixture as fixture
import native_funding_controls as controls
import engine_facts_mac as facts


class Controls(unittest.TestCase):
    def test_host_must_detect_a_narrowed_cent(self) -> None:
        """A valid wide cent must produce exactly overflow 6 in the narrowed copy."""
        self.assertEqual(controls.sentinel()[0].expected[-1], 3_000_000_000.)
        with TemporaryDirectory() as folder:
            path = Path(folder) / 'actual.txt'
            fixture.write_ledger(path, {(0, 0, 1, 1): 6.})
            controls.verify_overflow(path)
            for value in (0., 5., 7.):
                fixture.write_ledger(path, {(0, 0, 1, 1): value})
                with self.assertRaises(ValueError):
                    controls.verify_overflow(path)
            fixture.write_ledger(path, {(0, 0, 1, 1): 6., (0, 1, 1, 2): 1.})
            with self.assertRaises(ValueError):
                controls.verify_overflow(path)

    def test_only_two_separate_lab_changes(self) -> None:
        """Instrumentation never reaches the production engine or the ordinary probe run."""
        original = facts.expected_sources()
        for kind, changed in [('plain', set()), ('timed', {'ParityFunding'}), ('mutant', {'EngineLegal'})]:
            altered = controls.overlay(original, kind)
            self.assertEqual(set(altered), set(original))
            self.assertEqual({name for name in original if original[name] != altered[name]}, changed)
            if changed:
                with self.assertRaises(ValueError):
                    controls.overlay(altered, kind)
        self.assertIn('Dim cent As Long', controls.overlay(original, 'mutant')['EngineLegal'])
        self.assertEqual(controls.overlay(original, 'timed')['ParityFunding'].count('Timer'), 2)

    def test_both_timings_are_required(self) -> None:
        """No per-call claims from a lone Timer reading or stale, duplicated, empty or reordered rows."""
        with TemporaryDirectory() as folder:
            path = Path(folder) / 'times.txt'
            path.write_text('1 8 256\n2 16 512\n')
            self.assertEqual(controls.timings(path), [(8, .125), (16, .125)])
            for invalid in ('1 8 1\n2 8 150\n', '1 8 128\n2 9 128\n', '1 1\n', '2 1\n1 1\n', '1 0\n2 1\n', '1 1\n1 1\n', '1 1\n2 1\n2 2\n'):
                path.write_text(invalid)
                with self.assertRaises(ValueError):
                    controls.timings(path)

    def test_no_reopen_or_discard_after_launch_errors(self) -> None:
        """When Excel cannot confirm closure, leave the test session for recovery."""
        from unittest.mock import patch
        with TemporaryDirectory() as folder:
            root = Path(folder)
            book = root / 'test.xlsm'
            book.write_bytes(b'fixture')
            with patch.object(controls.annual, 'FundingExcelHost') as host, patch.object(facts, 'package', return_value=book), \
                    patch.object(controls, 'instrument'), patch.object(controls, 'fixtures', return_value={}), \
                    patch.object(controls.native, 'Excel') as excel:
                host.return_value.session.return_value = root
                excel.return_value.call.side_effect = OSError('open failed')
                with self.assertRaises(OSError):
                    controls.run_group(root.parent, 'plain')
                self.assertEqual(excel.return_value.call.call_count, 1)
                host.return_value.discard.assert_not_called()

    def test_unconfirmed_open_or_close_preserves_year_session(self) -> None:
        """Keep the isolated year fixture available if Excel may still have it open."""
        from unittest.mock import patch
        with TemporaryDirectory() as folder:
            root = Path(folder)
            book = root / 'test.xlsm'
            book.write_bytes(b'fixture')
            # The host's own discard holds the guard (safe_to_discard), so the removal beneath it is watched.
            for i, actions in enumerate(([OSError('open')], ['policy-unchanged|/build', 'ran', OSError('close')])):
                host = controls.annual.FundingExcelHost()
                with patch.object(host, 'session', return_value=root), \
                        patch('excel_session.discard_working_copy') as discard, \
                        patch.object(facts, 'package', return_value=book), patch.object(controls.annual.years, 'write_years'), \
                        patch.object(controls.native, 'Excel') as excel:
                    excel.return_value.pid.return_value = '42'
                    excel.return_value.call.side_effect = actions
                    with self.assertRaises(OSError):
                        controls.annual.run_route(root / str(i), host, [])
                    discard.assert_not_called()

    def test_offline_gate_in_workflow(self) -> None:
        """Use the existing native discovery step exactly once."""
        workflow = controls.annual.ROOT / '.github/workflows/workbook-checks.yml'
        self.assertNotIn(" -p 'test_native_funding_controls.py'", workflow.read_text())
        self.assertIn("          python -m unittest discover -s tests -p 'test_native_*.py'\n",
                      workflow.read_text())

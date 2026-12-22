"""A new example build must finish writing results before packaging the macros."""
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

import example_values as writer


class ExamplePackage(unittest.TestCase):
    """Exercise the order of the three build steps without invoking a second calculation."""

    def test_publish(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)
            source, destination = root / 'draft.xlsx', root / 'out.xlsm'
            source.write_bytes(b'draft')

            def layout(draft, engine, *, distinguish_unrun):
                self.assertTrue(distinguish_unrun)
                self.assertEqual(draft, source)
                engine.write_bytes(b'engine')

            def price(engine, priced, *, owner_pin):
                self.assertEqual(engine.read_bytes(), b'engine')
                self.assertIsNone(owner_pin)
                priced.write_bytes(b'current')
                return 'receipt'

            def package(priced, out):
                self.assertEqual(priced.suffix, '.xlsx')
                self.assertEqual(priced.read_bytes(), b'current')
                out.write_bytes(b'packaged')

            with patch('engine_candidate.build', layout), patch.object(writer, 'write_example', price), \
                    patch('package_macro.package_engine_candidate', package):
                self.assertEqual(writer.build_example(source, destination), 'receipt')
                self.assertEqual(destination.read_bytes(), b'packaged')
                with self.assertRaises(FileExistsError):
                    writer.build_example(source, destination)

    def test_template_to_workbook(self) -> None:
        """The command authors the draft once and withholds the workbook on audit failure."""
        from contextlib import ExitStack
        import check_workbook_commit

        with TemporaryDirectory() as folder, ExitStack() as patches:
            root = Path(folder)
            template, output = root / 'template.xlsx', root / 'plan.xlsm'
            template.write_bytes(b'input')
            steps = []

            def invoke(command: list, *, check: bool) -> None:
                self.assertTrue(check)
                steps.append(Path(command[1]).name)
                if len(steps) == 1:
                    self.assertEqual(command[2:4], ['--test-ordered-state-catalog-runtime', template])
                self.assertTrue(Path(command[-2]).is_file())
                Path(command[-1]).write_bytes(b'draft')

            def publish(draft: Path, destination: Path, *, owner_pin: dict | None) -> str:
                self.assertEqual(draft.read_bytes(), b'draft')
                self.assertIsNone(owner_pin)
                destination.write_bytes(b'packaged')
                return 'receipt'

            patches.enter_context(patch.object(writer.subprocess, 'run', invoke))
            patches.enter_context(patch.object(writer, 'build_example', publish))
            audit = patches.enter_context(patch.object(check_workbook_commit, 'audit_engine_candidate',
                                                      side_effect=[1, 0]))
            with self.assertRaisesRegex(ValueError, 'audit'):
                writer.build_from_template(template, output)
            self.assertFalse(output.exists())
            self.assertEqual(steps, ['model_plan.py', 'author_model.py', 'package_model.py'])
            self.assertEqual(writer.build_from_template(template, output), 'receipt')
            self.assertTrue(audit.call_args.kwargs['shipped'])
            self.assertEqual(output.read_bytes(), b'packaged')
            self.assertEqual(set(root.iterdir()), {template, output})
            with self.assertRaises(FileExistsError):
                writer.build_from_template(template, output)
            self.assertEqual(len(steps), 6)

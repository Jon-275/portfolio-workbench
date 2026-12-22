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

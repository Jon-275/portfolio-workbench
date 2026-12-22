"""Keep the engine drivers usable once the desktop benchmark is retired."""
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch


class DriverSupport(TestCase):
    """Exercise the shared session and evidence functions without launching Excel."""

    def test_one_working_copy(self) -> None:
        """The container session is private and its input remains unchanged."""
        import excel_session as session
        from workbook_evidence import digest, read_json, write_json

        with TemporaryDirectory() as folder, patch.object(session, 'EXCEL_DOCUMENTS', Path(folder)):
            path = Path(folder) / 'fixture.xlsm'
            path.write_bytes(b'fixture')
            working = session.excel_working_copy(path.name)
            session.copy_new(path, working)
            receipt = path.with_suffix('.json')
            write_json(receipt, {'source': digest(working)})
            self.assertEqual(read_json(receipt), {'source': digest(path)})
            with self.assertRaises(FileExistsError):
                session.copy_new(path, working)
            with self.assertRaises(ValueError):
                session.discard_working_copy(path)
            session.discard_working_copy(working)
            self.assertFalse(working.parent.exists())
            self.assertEqual(path.read_bytes(), b'fixture')

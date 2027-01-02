"""Keep a staged plan's inputs and calculations while removing the preceding run."""
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook

from example_reference import prepare


class Reference(TestCase):
    """A new reference starts with entered data and no usable saved result from another run."""

    def test_restores_unrun(self):
        with TemporaryDirectory() as folder:
            src, out = (Path(folder) / name for name in ('fixture.xlsm', 'base.xlsx'))
            book = Workbook()
            book.active.title = 'Plan Inputs'
            for sheet in ('Risk_Trials', 'Funding_Path_Data', 'Path_Ledger', 'Engine_State', 'Risk_Data',
                          'Conversion Detail'):
                book.create_sheet(sheet)
            book.active['D15'] = 95
            book['Risk_Data']['Z1'] = '=IF(Z6="complete","current","none")'
            book['Risk_Trials']['KA8'] = '=2+2'
            old = [('Risk_Data', 'Z6'), ('Risk_Data', 'Z8'), ('Risk_Trials', 'JZ2040'),
                   ('Funding_Path_Data', 'GBH10'), ('Path_Ledger', 'N3'),
                   ('Conversion Detail', 'V59'), ('Engine_State', 'J105')]
            for sheet, address in old:
                book[sheet][address] = 'prior'
            book.save(src)
            book.close()
            with ZipFile(src, 'a') as archive:
                archive.writestr('xl/vbaProject.bin', b'placeholder')
            prepare(src, out)
            with ZipFile(out) as archive:
                self.assertNotIn('xl/vbaProject.bin', archive.namelist())
            held = load_workbook(out, read_only=True)
            try:
                self.assertEqual(held.active['D15'].value, 95)
                self.assertEqual(held['Risk_Trials']['KA8'].value, '=2+2')
                self.assertEqual(held['Risk_Data']['Z1'].data_type, 'f')
                for sheet, address in old:
                    self.assertIsNone(held[sheet][address].value, address)
            finally:
                held.close()

    def test_completed_market(self):
        """A completed reference cannot pass the fresh example's status check."""
        from unittest.mock import Mock
        import example_uno_worker as worker
        doc, state, risk, live = Mock(), Mock(), Mock(), Mock()
        doc.getSheets.return_value.getByName.side_effect = {'Engine_State': state, 'Risk_Data': risk}.__getitem__
        state.getCellRangeByName.return_value.getValue.return_value = 1.
        state.getCellRangeByName.return_value.getString.return_value = 'current'
        state.getCellRangeByPosition.return_value = live
        live.getDataArray.return_value = (('key',),)
        state.isProtected.return_value = False
        risk.getCellRangeByName.return_value.getString.return_value = 'current'
        self.assertEqual(worker.snapshot(doc, {}, market_status='current'), (('key',), {}))
        with self.assertRaisesRegex(ValueError, 'Risk_Data'):
            worker.snapshot(doc, {})
        with self.assertRaises(ValueError):
            worker.snapshot(doc, {}, market_status='stale')

    def test_reference_sequence(self):
        """The same staged plan supplies the entered inputs, base values and paired market batch."""
        from unittest.mock import patch
        from example_reference import refresh
        from risk_engine.market_batch import MarketTapeReceipt
        with TemporaryDirectory() as folder:
            src, out = Path(folder) / 'source.xlsm', Path(folder) / 'reference.xlsx'
            tape = MarketTapeReceipt()
            events = []

            def clear(source, destination):
                self.assertEqual(source, src)
                destination.write_bytes(b'entered')

            def published(source, destination, *, recalculate):
                self.assertEqual(source.read_bytes(), b'entered')
                recalculate(source, destination)

            def market(source, destination, **kwargs):
                self.assertIs(kwargs['tape'], tape)
                self.assertEqual(source.read_bytes(), b'none')
                destination.write_bytes(b'priced')

            def recalc(source, destination, *, soffice, timeout, market_status='none'):
                events.append((source.read_bytes(), soffice, timeout, market_status))
                destination.write_bytes(market_status.encode())

            with patch('example_reference.prepare', clear), patch('example_reference.write_example', published), \
                    patch('example_market.write_market', market), patch('example_reference.recalculate', recalc):
                refresh(src, out, soffice='calc', timeout=42, tape=tape)
            self.assertEqual(events, [(b'entered', 'calc', 42, 'none'), (b'priced', 'calc', 42, 'current')])
            self.assertEqual(out.read_bytes(), b'current')

    def test_release_and_state_routes(self) -> None:
        """The example and state references both rebuild from entered inputs."""
        from unittest.mock import patch
        import release_example_run
        import shared_state_verify

        with TemporaryDirectory() as folder:
            release = Path(folder) / 'release.xlsm'
            out = Path(folder) / 'priced.xlsx'
            with patch.object(release_example_run, 'refresh') as publish:
                release_example_run.run_release_example(release, out, 'calc', 57)
                publish.assert_called_once_with(release, out, soffice='calc', timeout=57)
            with patch.object(shared_state_verify, 'refresh', side_effect=RuntimeError('halt')) as build, \
                    patch.object(shared_state_verify, 'reconcile_current') as compare:
                with self.assertRaisesRegex(RuntimeError, 'halt'):
                    shared_state_verify.verify_case(release, out, 'TX', 'Single', soffice='calc', timeout=57)
                self.assertEqual(build.call_args.args[0], release)
                self.assertEqual(build.call_args.kwargs['soffice'], 'calc')
                self.assertEqual(build.call_args.kwargs['timeout'], 57)
                self.assertIsInstance(build.call_args.kwargs['tape'], shared_state_verify.MarketTapeReceipt)
                compare.assert_not_called()

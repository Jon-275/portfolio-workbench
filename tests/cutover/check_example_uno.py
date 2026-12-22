"""I7 offline controls for the disposable UNO adapter, without launching Calc."""
from __future__ import annotations

from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
import sys
from unittest.mock import Mock, patch
from zipfile import ZipFile

import example_uno as adapter
import example_uno_worker as worker
import xlsx_values as xlsx

X, R = xlsx.X[1:-1], xlsx.R[1:-1]
EXACT = 1.0000000000000002
SOURCE = ('<c r="A1"><f t="array" ref="A1:B1">1</f></c><c r="B1"/>'
          '<c r="C1"><f t="shared" ref="C1:D1" si="0">A1</f></c><c r="D1"><f t="shared" si="0"/></c>')
TYPES = ('<c r="A1"><v>1</v></c><c r="B1" t="b"><v>1</v></c>'
         '<c r="C1" t="str"><v>x</v></c><c r="D1"><v>0</v></c>')


def package(path: Path, cells: str) -> None:
    """Construct only the sheet and relationship parts this adapter reads."""
    with ZipFile(path, 'x') as book:
        book.writestr('xl/workbook.xml', f'<workbook xmlns="{X}" xmlns:r="{R}"><sheets>'
                      '<sheet name="Report" r:id="a"/><sheet name="Engine_State" r:id="b"/></sheets></workbook>')
        book.writestr('xl/_rels/workbook.xml.rels', '<Relationships><r Id="a" Target="a.xml"/>'
                      '<r Id="b" Target="b.xml"/></Relationships>')
        for name, body in [('a', cells), ('b', '')]:
            book.writestr(f'xl/{name}.xml', f'<worksheet xmlns="{X}"><sheetData>'
                          f'<row r="1">{body}</row></sheetData></worksheet>')
        book.writestr('xl/vbaProject.bin', b'fixture')


class Uno(TestCase):
    """Exercise the package handoff separately from the document calls."""

    def test_package(self) -> None:
        """Use the disposable export for type, never for numbers or source formula text."""
        with TemporaryDirectory() as folder:
            source = Path(folder, 'source.xlsm')
            saved = Path(folder, 'stored.xlsm')
            package(source, SOURCE)
            before = source.read_bytes()

            def run(copy: Path, target: Path, addresses: dict, **options) -> tuple:
                """Supply the pre-save values and the deliberately rounded export."""
                self.assertNotEqual(copy, source)
                self.assertEqual(copy.read_bytes(), before)
                self.assertEqual(set(addresses['Report']), {'A1', 'B1', 'C1', 'D1'})
                package(target, types)
                return ['one', 'two'], {'Report': {'A1': EXACT, 'B1': 1., 'C1': 'x', 'D1': -0.}}

            with patch.object(adapter, '_run', run):
                types = TYPES.replace('t="b"', 't="e"')
                with self.assertRaisesRegex(ValueError, 'Report!B1'):
                    adapter.calculate(source, saved)
                self.assertFalse(saved.exists())
                types = TYPES
                result = adapter.calculate(source, saved)['Report']
            self.assertEqual(result['A1'].hex(), EXACT.hex())
            self.assertIs(result['B1'], True)
            self.assertEqual(result['D1'].hex(), (-0.).hex())
            self.assertEqual(result['C1'], 'x')
            self.assertEqual(source.read_bytes(), before)
            with ZipFile(saved) as book:
                self.assertIn(b'B14', book.read('xl/b.xml'))
                self.assertIn(b'C14', book.read('xl/b.xml'))
                self.assertIn(SOURCE.encode(), book.read('xl/a.xml'))
                self.assertEqual(book.read('xl/vbaProject.bin'), b'fixture')

    def test_bulk(self) -> None:
        """A single bulk read captures four results after the two recalculations."""
        doc, state, risk, report = Mock(), Mock(), Mock(), Mock()
        doc.getSheets.return_value.getByName.side_effect = {
            'Engine_State': state, 'Risk_Data': risk, 'Report': report}.__getitem__
        count, base, live, stored = Mock(), Mock(), Mock(), Mock()
        count.getValue.return_value = 2.
        base.getString.return_value = 'current'
        state.getCellRangeByName.side_effect = {'B2': base, 'B5': count}.__getitem__
        state.getCellRangeByPosition.side_effect = lambda *key: live if key == (1, 12, 2, 12) else stored
        live.getDataArray.return_value = (('a', 'b'),)
        stored.getDataArray.return_value = live.getDataArray.return_value
        state.isProtected.return_value = True
        market = risk.getCellRangeByName.return_value
        market.getString.return_value = 'none'
        field = report.getCellRangeByPosition.return_value
        field.getDataArray.return_value = ((EXACT, 1., 'x', -0.),)
        addresses = {'Report': {f'{column}1': (i, 1) for i, column in enumerate('ABCD', 1)}}
        context, values = worker.snapshot(doc, addresses)
        self.assertEqual(doc.calculateAll.call_count, 2)
        state.getCellRangeByPosition.assert_any_call(1, 13, 2, 13)
        stored.setDataArray.assert_called_once_with((('a', 'b'),))
        self.assertEqual(list(context), ['a', 'b'])
        self.assertEqual(values['Report']['A1'], EXACT)
        field.getDataArray.assert_called_once()
        for status, name in [(base, 'Engine_State!B2'), (market, 'Risk_Data!Z1')]:
            original = status.getString.return_value
            status.getString.return_value = 'stale'
            with self.assertRaisesRegex(ValueError, name):
                worker.snapshot(doc, addresses)
            status.getString.return_value = original
        stored.getDataArray.return_value = (('a', 'changed'),)
        with self.assertRaisesRegex(ValueError, 'Engine_State!B14'):
            worker.snapshot(doc, addresses)
        stored.getDataArray.return_value = live.getDataArray.return_value
        field.getDataArray.return_value = ((None, 1., 'x', -0.),)
        with self.assertRaisesRegex(ValueError, 'Report!A1'):
            worker.snapshot(doc, addresses)


class MacRoute(TestCase):
    """macOS refuses the bundled interpreter outside the office, so the worker runs inside it."""

    def launch(self, folder: Path, *, code: int = 0, error: str = '', write: bool = True,
               hang: bool = False) -> tuple[list, dict]:
        """Run the adapter with a recorded launch, returning the command and its environment."""
        office = folder / 'LibreOffice.app' / 'Contents' / 'MacOS' / 'soffice'
        office.parent.mkdir(parents=True)
        office.write_text('')
        work = folder / 'work'
        work.mkdir()
        seen: dict = {}

        def popen(command: list, **options) -> Mock:
            """Record the launch and leave what the in-office worker would leave."""
            seen.update(command=[str(part) for part in command], options=options)
            if error:
                (work / 'error.txt').write_text(error)
            if write:
                (work / 'results.json').write_text('[["one"], {"Report": {"A1": 1.0}}]')
            process = Mock(returncode=code, pid=4242)
            process.communicate.return_value = (b'', b'')
            if hang:
                process.communicate.side_effect = adapter.subprocess.TimeoutExpired(command, 5)
            return process

        with patch.object(sys, 'platform', 'darwin'), patch.object(adapter.shutil, 'which', return_value=str(office)), \
                patch.object(adapter.subprocess, 'Popen', popen), patch.object(adapter.os, 'killpg') as kill:
            seen['kill'] = kill
            result = adapter._run(work / 'example.xlsx', work / 'export.xlsx', {'Report': {'A1': (1, 1)}},
                                  soffice=None, timeout=5, market_status='none')
        return [seen, result]

    def test_worker_runs_inside_the_office(self) -> None:
        """Start only the office program, with the worker as a script of its disposable profile."""
        with TemporaryDirectory() as name:
            folder = Path(name).resolve()
            seen, result = self.launch(folder)
            command, env = seen['command'], seen['options']['env']
            self.assertEqual(command[0], str(folder / 'LibreOffice.app/Contents/MacOS/soffice'))
            self.assertFalse(any(part.endswith('Resources/python') for part in command))
            profile = folder / 'work' / 'profile'
            self.assertIn(f'-env:UserInstallation={profile.as_uri()}', command)
            self.assertEqual(command[-1], 'vnd.sun.star.script:fm_example_worker.py$in_office?language=Python&location=user')
            script = profile / 'user' / 'Scripts' / 'python' / 'fm_example_worker.py'
            self.assertEqual(script.read_bytes(), Path(worker.__file__).read_bytes())
            self.assertEqual((env['FM_EXAMPLE_COPY'], env['FM_EXAMPLE_TARGET'], env['FM_EXAMPLE_MARKET']),
                             (str(folder / 'work/example.xlsx'), str(folder / 'work/export.xlsx'), 'none'))
            self.assertEqual(result, (['one'], {'Report': {'A1': 1.0}}))

    def test_worker_failure_is_reported(self) -> None:
        """A recorded worker error or a missing result can never pass as a calculation."""
        for options, message in [(dict(error='ValueError: Expected current at Engine_State!B2'), 'Engine_State!B2'),
                                 (dict(write=False), 'no results'), (dict(code=1), 'Example Calc worker failed')]:
            with self.subTest(options=options), TemporaryDirectory() as name:
                with self.assertRaisesRegex(RuntimeError, message):
                    self.launch(Path(name).resolve(), **options)

    def test_hung_office_is_killed_and_its_recorded_cause_kept(self) -> None:
        """An office that never exits ends its whole process group, and the result it left is not used."""
        for error, message in [('', 'did not finish in 5 seconds. It recorded no error'),
                               ('ValueError: Expected none at Risk_Data!Z1', 'did not finish in 5 seconds. .*Risk_Data!Z1')]:
            with self.subTest(error=error), TemporaryDirectory() as name:
                kills = []
                with patch.object(adapter.os, 'killpg', lambda pid, sig: kills.append((pid, sig))), \
                        self.assertRaisesRegex(RuntimeError, message):
                    self.launch_unpatched_kill(Path(name).resolve(), error)
                self.assertEqual(kills, [(4242, adapter.signal.SIGKILL)])

    def launch_unpatched_kill(self, folder: Path, error: str) -> None:
        """Launch a hung office with the caller's own process-group kill in place."""
        office = folder / 'LibreOffice.app' / 'Contents' / 'MacOS' / 'soffice'
        office.parent.mkdir(parents=True)
        office.write_text('')
        work = folder / 'work'
        work.mkdir()

        def popen(command: list, **options) -> Mock:
            """Leave a complete-looking result behind an office that never exits."""
            if error:
                (work / 'error.txt').write_text(error)
            (work / 'results.json').write_text('[["one"], {"Report": {"A1": 1.0}}]')
            process = Mock(returncode=None, pid=4242)
            process.communicate.side_effect = adapter.subprocess.TimeoutExpired(command, 5)
            return process

        with patch.object(sys, 'platform', 'darwin'), patch.object(adapter.shutil, 'which', return_value=str(office)), \
                patch.object(adapter.subprocess, 'Popen', popen):
            adapter._run(work / 'example.xlsx', work / 'export.xlsx', {'Report': {'A1': (1, 1)}},
                         soffice=None, timeout=5, market_status='none')

    def test_export_forbids_document_macros_and_link_updates(self) -> None:
        """The copy opens hidden with macros never executed and links not updated, and always closes."""
        from types import SimpleNamespace

        uno = SimpleNamespace(createUnoStruct=lambda name: SimpleNamespace(Name=None, Value=None),
                              getConstantByName=lambda name: name.rsplit('.', 2)[-2:])
        with TemporaryDirectory() as name:
            folder = Path(name)
            (folder / 'cells.json').write_text('{}')
            desktop, doc = Mock(), Mock()
            desktop.loadComponentFromURL.return_value = doc
            with patch.dict(sys.modules, {'uno': uno}), patch.object(worker, 'snapshot', return_value=(['one'], {})):
                worker._export(desktop, folder / 'example.xlsx', folder / 'export.xlsx', 'none')
                url, frame, flags, options = desktop.loadComponentFromURL.call_args.args
                self.assertEqual((url, frame, flags), ((folder / 'example.xlsx').as_uri(), '_blank', 0))
                self.assertEqual({item.Name: item.Value for item in options},
                                 {'Hidden': True, 'Silent': True, 'MacroExecutionMode': ['MacroExecMode', 'NEVER_EXECUTE'],
                                  'UpdateDocMode': ['UpdateDocMode', 'NO_UPDATE']})
                self.assertEqual((folder / 'results.json').read_text(), '[["one"], {}]')
                doc.close.assert_called_once_with(True)
                doc.reset_mock()
                (folder / 'results.json').unlink()
                with patch.object(worker, 'snapshot', side_effect=ValueError('stale')), self.assertRaises(ValueError):
                    worker._export(desktop, folder / 'example.xlsx', folder / 'export.xlsx', 'none')
                self.assertFalse((folder / 'results.json').exists())
                doc.close.assert_called_once_with(True)

    def test_in_office_entry_records_its_error_and_closes_the_office(self) -> None:
        """The office must end and the failure must reach the caller, whatever the worker raised."""
        with TemporaryDirectory() as name:
            folder = Path(name)
            desktop = Mock()
            env = dict(FM_EXAMPLE_COPY=str(folder / 'example.xlsx'), FM_EXAMPLE_TARGET=str(folder / 'export.xlsx'),
                       FM_EXAMPLE_MARKET='none')
            context = Mock()
            context.getDesktop.return_value = desktop
            with patch.dict(worker.os.environ, env), patch.object(worker, 'XSCRIPTCONTEXT', context, create=True), \
                    patch.object(worker, '_export', side_effect=ValueError('Expected current at Engine_State!B2')):
                worker.in_office()
            self.assertIn('Engine_State!B2', (folder / 'error.txt').read_text())
            desktop.terminate.assert_called_once_with()

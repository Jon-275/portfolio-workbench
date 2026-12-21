"""Check the host bridge against struct, including the sign and exponent boundaries."""

from pathlib import Path
import re
import struct
import sys
from tempfile import TemporaryDirectory
import unittest

import calc_binary
import engine_fixture
import engine_parity as parity
import ledger_fields as ledger

VALUES = (0., -0., 1., -1., 0.1, -0.1, 1.0000000000000002, sys.float_info.max, -sys.float_info.max,
          sys.float_info.min, -sys.float_info.min, 2. ** -1074, -(2. ** -1074),
          sys.float_info.min - 2. ** -1074, float.fromhex('0x1.0000080000000p+0'))


def location(field: str, offset: int = 0) -> str:
    """The diagnostic reports the active ledger address without absolute markers."""
    return ledger.ref(field, ledger.FIRST_ROW + offset).replace('$', '')


class WordOrder(unittest.TestCase):
    def completed(self, outcome: parity.Outcome) -> None:
        verdict, reason = parity.settle(outcome, required=parity.calc_required())
        if verdict == 'skip':
            self.skipTest(reason)
        self.assertEqual(verdict, 'run', reason)

    def test_bytes_before_classifying_cells(self) -> None:
        """Drive the exact conversion body, including both 32-bit sign positions."""
        primary = location('projection.primary_age')
        spouse = location('projection.spouse_age')
        cash = location('cash_flow.net_cash_need_before_tax', 1)
        detail = location('funding_detail.pieces_all_passes', 13)
        lines = ['    ProbeOne ParityCodec_Decode(' + ', '.join(engine_fixture.encode(x).split()) + ')'
                 for x in VALUES]
        writer = (Path(__file__).resolve().parents[1] / 'tools/vba/engine/EngineWriter.bas').read_text('ascii')
        methods = re.findall(r'^Private Function (?:ReportNumber|ZeroNotice)\(.*?^End Function$', writer, re.M | re.S)
        self.assertEqual(len(methods), 2)
        negative = ', '.join(engine_fixture.encode(-0.).split())
        tiny = ', '.join(engine_fixture.encode(2. ** -1074).split())
        module = '''Option Explicit
Private Type ReportWords
    lowPart As Long
    highPart As Long
End Type
Private Sub Refuse(ByVal why As String)
    Err.Raise 20820, "Probe", why
End Sub
Private Sub ReportBits(ByVal value As Double, ByRef words As ReportWords)
''' + calc_binary.CALC + '''
End Sub
Private Sub ProbeOne(ByVal value As Double)
    Dim words As ReportWords
    ReportBits value, words
    Print #1, CStr(words.highPart) & " " & CStr(words.lowPart)
End Sub
''' + '\n'.join(methods) + f'''
Private Sub Exercise()
    Dim zeros As Long
    Dim places As String
    Dim result As Double
    Dim words As ReportWords
    result = ReportNumber(ParityCodec_Decode({negative}), "{primary}", zeros, places)
    ReportBits result, words
    Print #1, CStr(words.highPart) & " " & CStr(words.lowPart)
    result = ReportNumber(0#, "{spouse}", zeros, places)
    result = ReportNumber(ParityCodec_Decode({negative}), "{cash}", zeros, places)
    ReportBits result, words
    Print #1, CStr(words.highPart) & " " & CStr(words.lowPart)
    Print #1, ZeroNotice(zeros, places)
    On Error GoTo Refused
    result = ReportNumber(ParityCodec_Decode({tiny}), "{detail}", zeros, places)
    Print #1, "Unexpected success."
    Exit Sub
Refused:
    Print #1, Err.Description
End Sub
Public Sub Probe()
    Dim root As String
    root = Environ("WORD_CONTROLS")
    Open root & "/words.txt" For Output As #1
''' + '\n'.join(lines) + '''
    Close #1
    Open root & "/classification.txt" For Output As #1
    Exercise
    Close #1
    Open root & "/done.txt" For Output As #1
    Print #1, "done"
    Close #1
End Sub'''
        with TemporaryDirectory() as folder:
            root = Path(folder).resolve()
            profile = root / 'profile'
            self.completed(parity.create_profile(profile))
            parity.install_profile(profile, {'WordProbe': module, 'ParityCodec': parity.harness_sources()['ParityCodec']})
            self.completed(parity.run_macro(profile, 'Standard.WordProbe.Probe', {'WORD_CONTROLS': str(root)},
                                            done=root / 'done.txt', limit=20))
            words = (root / 'words.txt').read_text(encoding='ascii').splitlines()
            self.assertEqual([tuple(map(int, line.split())) for line in words],
                             [struct.unpack('>ii', struct.pack('>d', x)) for x in VALUES])

            classified = (root / 'classification.txt').read_text(encoding='ascii').splitlines()
            self.assertEqual(classified[:3], ['0 0', '0 0',
                                              f'2 negative zeros written as zero at {primary}, {cash}.'])
            self.assertEqual(len(classified), 4)
            self.assertIn(f'Subnormal result at {detail}', classified[3])


class MarketDateBridge(unittest.TestCase):
    def test_only_workbook_epoch_is_supplied_by_calc(self) -> None:
        """Calc lacks ThisWorkbook.Date1904. Keep the real clock and Excel's exact adjustment."""
        from unittest.mock import patch

        with patch.object(parity, 'install_profile') as install:
            calc_binary.install(Path('profile'), market=True)
        driver = install.call_args.args[1]['EngineStateDriver']
        self.assertIn('mDocument.getNumberFormatSettings().getPropertyValue("NullDate")', driver)
        self.assertIn('DateSerial(1904, 1, 1)', driver)
        self.assertIn('DateSerial(1899, 12, 30)', driver)
        self.assertIn('Unexpected date system.', driver)
        self.assertIn('Replace(reader, "ThisWorkbook.Date1904", epochFlag)', driver)
        self.assertNotIn('Replace(reader, "Now"', driver)
        source = (Path(__file__).resolve().parents[1] / 'tools/vba/engine/EngineSheetRead.bas').read_text('ascii')
        self.assertEqual(source.count('ThisWorkbook.Date1904'), 1)
        self.assertIn('If ThisWorkbook.Date1904 Then EngineSheetRead_MarketStamp = EngineSheetRead_MarketStamp - 1462',
                      source)

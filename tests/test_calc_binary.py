"""Check the host bridge against struct, including the sign and exponent boundaries."""

from pathlib import Path
import struct
import sys
from tempfile import TemporaryDirectory
import unittest

import calc_binary
import engine_fixture
import engine_parity as parity

VALUES = (0., -0., 1., -1., 0.1, -0.1, 1.0000000000000002, sys.float_info.max, -sys.float_info.max,
          sys.float_info.min, -sys.float_info.min, 2. ** -1074, -(2. ** -1074),
          sys.float_info.min - 2. ** -1074, float.fromhex('0x1.0000080000000p+0'))


class WordOrder(unittest.TestCase):
    def completed(self, outcome: parity.Outcome) -> None:
        verdict, reason = parity.settle(outcome, required=parity.calc_required())
        if verdict == 'skip':
            self.skipTest(reason)
        self.assertEqual(verdict, 'run', reason)

    def test_bytes_before_classifying_cells(self) -> None:
        """Drive the exact conversion body, including both 32-bit sign positions."""
        lines = ['    ProbeOne ParityCodec_Decode(' + ', '.join(engine_fixture.encode(x).split()) + ')'
                 for x in VALUES]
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
Public Sub Probe()
    Dim root As String
    root = Environ("WORD_CONTROLS")
    Open root & "/words.txt" For Output As #1
''' + '\n'.join(lines) + '''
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

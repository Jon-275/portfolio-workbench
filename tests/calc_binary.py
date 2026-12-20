"""Translate only the native eight-byte copy on an in-memory Calc test document."""

from pathlib import Path

import engine_parity as parity
import engine_state_calc as calc

NATIVE = """    Dim raw As ReportDouble
    raw.amount = value
    LSet words = raw"""

# DataOutputStream writes network byte order. Sign-extend only the first byte
# of each 32-bit word. Each intermediate result fits in a signed Long.
CALC = """    Dim sink As Object
    Dim stream As Object
    Dim octets As Variant
    Dim upper As Long
    Dim lower As Long
    Dim i As Long
    Set sink = CreateUnoService("com.sun.star.io.SequenceOutputStream")
    Set stream = CreateUnoService("com.sun.star.io.DataOutputStream")
    stream.setOutputStream(sink)
    stream.writeDouble(value)
    octets = sink.getWrittenBytes()
    If UBound(octets) <> 7 Then Refuse "Invalid double width."
    upper = octets(0)
    lower = octets(4)
    For i = 1 To 3
        upper = upper * 256 + (CLng(octets(i)) And 255)
        lower = lower * 256 + (CLng(octets(i + 4)) And 255)
    Next i
    words.highPart = upper
    words.lowPart = lower"""


def translated(source: str) -> str:
    """Only a unique native byte-copy body may change."""
    if source.count(NATIVE) != 1 or source.count('LSet ') != 1 or CALC in source:
        raise ValueError('Expected the one reviewed LSet operation.')
    return source.replace(NATIVE, CALC)


def _literal(code: str) -> str:
    return ' & Chr$(10) & _\n        '.join('"' + line.replace('"', '""') + '"' for line in code.splitlines())


def install(profile: Path) -> None:
    """Use the ordinary state driver with one change in the disposable loaded library."""
    from vba_modules import ENGINE

    source = next(m for m in ENGINE if m.name == 'EngineWriter').path.read_text(encoding='ascii')
    translated(source)
    driver = calc.DRIVER.read_text(encoding='ascii')
    driver += '\n' + Path(__file__).with_name('calc_reports.bas').read_text(encoding='ascii')
    driver = driver.replace('        Case "save"', '''        Case "reports"
            ReportRead words
        Case "plan"
            words(0) = "Plan Inputs"
            words = Split("set|" & Join(words, "|"), "|")
            SetCell words
        Case "status"
            LogLine textLine & " " & mDocument.Sheets.getByName("Engine_State").getCellByPosition(1, 1).getString()
        Case "save"''')
    anchor = '    mProvider = mDocument.getScriptProvider()'
    if driver.count(anchor) != 1:
        raise ValueError('Unexpected state driver.')
    code = f'''    Dim library As Object
    Dim writer As String
    Dim nativeBody As String
    Dim calcBody As String
    Set library = mDocument.BasicLibraries.getByName("VBAProject")
    writer = library.getByName("EngineWriter")
    nativeBody = {_literal(NATIVE)}
    calcBody = {_literal(CALC)}
    If UBound(Split(writer, nativeBody)) <> 1 Then Err.Raise 20820, "Calc", "Native copy changed."
    If UBound(Split(writer, "LSet ")) <> 1 Then Err.Raise 20820, "Calc", "Unexpected copy."
    library.replaceByName("EngineWriter", Replace(writer, nativeBody, calcBody))'''
    parity.install_profile(profile, {'ParityCodec': parity.harness_sources()['ParityCodec'],
                                     'EngineStateDriver': driver.replace(anchor, code + '\n' + anchor)})

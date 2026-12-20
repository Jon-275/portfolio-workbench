"""Translate the native byte copy and cell snapshot on an in-memory Calc test document."""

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


VALUE2 = "    ReportSnapshot = area.Value2"
UNO = """    Dim sourceSheet As Object
    Dim rows As Variant
    Dim rowValues As Variant
    Dim result() As Variant
    Dim r As Long
    Dim c As Long
    If ConvertFromURL(ThisComponent.URL) <> ThisWorkbook.FullName Then Refuse "Wrong Calc document."
    Set sourceSheet = ThisComponent.Sheets.getByIndex(area.Worksheet.index - 1)
    rows = sourceSheet.getCellRangeByName(area.Address).getDataArray()
    ReDim result(1 To UBound(rows) + 1, 1 To UBound(rows(0)) + 1)
    For r = 0 To UBound(rows)
        rowValues = rows(r)
        For c = 0 To UBound(rowValues)
            If VarType(rowValues(c)) <> vbString Or Len(rowValues(c)) > 0 Then
                result(r + 1, c + 1) = rowValues(c)
            End If
        Next c
    Next r
    ReportSnapshot = result"""


def translated(source: str) -> str:
    """Require each native operation exactly once."""
    if source.count(NATIVE) != 1 or source.count('LSet ') != 1 or CALC in source:
        raise ValueError('Expected the one reviewed LSet operation.')
    if source.count(VALUE2) != 1 or UNO in source:
        raise ValueError('Expected the native report snapshot.')
    return source.replace(NATIVE, CALC).replace(VALUE2, UNO)


def _literal(code: str) -> str:
    return ' & Chr$(10) & _\n        '.join('"' + line.replace('"', '""') + '"' for line in code.splitlines())


def install(profile: Path) -> None:
    """Use the ordinary state driver with two host operations adapted inside the temporary copy."""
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
    writer = Replace(writer, nativeBody, calcBody)
    nativeBody = {_literal(VALUE2)}
    calcBody = {_literal(UNO)}
    If UBound(Split(writer, nativeBody)) <> 1 Then Err.Raise 20820, "Calc", "Unexpected snapshot."
    library.replaceByName("EngineWriter", Replace(writer, nativeBody, calcBody))'''
    parity.install_profile(profile, {'ParityCodec': parity.harness_sources()['ParityCodec'],
                                     'EngineStateDriver': driver.replace(anchor, code + '\n' + anchor)})

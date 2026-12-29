"""Translate the native byte copy and exact report I/O on an in-memory Calc test document."""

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
    If ThisComponent.URL <> "__LOADED_URL__" Then Refuse "Wrong Calc document."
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


BULK = """Private Sub WriteRectangle(ByVal area As Range, ByVal block As Variant)
    Dim target As Object
    Dim rect As Object
    Dim r As Long
    Dim c As Long
    If ThisComponent.URL <> "__LOADED_URL__" Then Refuse "Wrong Calc document."
    Set target = ThisComponent.Sheets.getByIndex(area.Worksheet.index - 1)
    Set rect = target.getCellRangeByName(area.Address)
    For r = 1 To UBound(block, 1)
        For c = 1 To UBound(block, 2)
            If VarType(block(r, c)) = vbString Then
                rect.getCellByPosition(c - 1, r - 1).setString(block(r, c))
            ElseIf Not IsEmpty(block(r, c)) Then
                rect.getCellByPosition(c - 1, r - 1).setValue(block(r, c))
                If rect.getCellByPosition(c - 1, r - 1).getValue() <> block(r, c) Then Refuse "Immediate write changed the number."
            End If
        Next c
    Next r
End Sub"""

WRITES = tuple((f'        LedgerArea(k).Value2 = {name}(k)', f'        WriteRectangle LedgerArea(k), {name}(k)')
               for name in ('ledgers', 'mPrior'))


def translated(source: str) -> str:
    """Require each native operation exactly once."""
    if source.count(NATIVE) != 1 or source.count('LSet ') != 1 or CALC in source:
        raise ValueError('Expected the one reviewed LSet operation.')
    if source.count(VALUE2) != 1 or UNO in source:
        raise ValueError('Expected the native report snapshot.')
    for native, equivalent in WRITES:
        if source.count(native) != 1:
            raise ValueError('Expected one assignment per report group.')
        source = source.replace(native, equivalent)
    return source.replace(NATIVE, CALC).replace(VALUE2, UNO) + '\n' + BULK


def _literal(code: str) -> str:
    return ' & Chr$(10) & _\n        '.join('"' + line.replace('"', '""') + '"' for line in code.splitlines())


def _assignments() -> str:
    """Match the forward write and rollback independently."""
    return '\n'.join(f'''    If UBound(Split(writer, "{before}")) <> 1 Then Err.Raise 20820, "Calc", "Unexpected write."
    writer = Replace(writer, "{before}", "{after}")''' for before, after in WRITES)


def install(profile: Path, *, product: bool = True, market: bool = False) -> None:
    """Keep the scalar fixture on Value2. Only product tests use exact UNO report I/O."""
    from vba_modules import ENGINE

    source = next(m for m in ENGINE if m.name == 'EngineWriter').path.read_text(encoding='ascii')
    translated(source)
    driver = calc.DRIVER.read_text(encoding='ascii')
    if product:
        # Dump exactly what Calculate loaded. Reloading would mask stale values.
        reload = '    CallEngine "EngineSheetRead", "EngineSheetRead_Load", none'
        if driver.count(reload) != 1:
            raise ValueError('Unexpected block dump.')
        driver = driver.replace(reload, '')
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
    if market:
        case = '        Case "reports"'
        if driver.count(case) != 1:
            raise ValueError('Expected the product report driver.')
        driver = driver.replace(case, '''        Case "capture"
            MarketCapture words
        Case "yields"
            LogLine textLine & " " & CStr(CallEngine("EngineRunner", "EngineRunner_MarketYields", none))
''' + case)
        driver += '\n' + Path(__file__).with_name('calc_market_reports.bas').read_text(encoding='ascii')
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
'''
    if product:
        code += f'''    nativeBody = {_literal(VALUE2)}
    If Len(mDocument.URL) = 0 Or InStr(mDocument.URL, Chr$(34)) > 0 Then Err.Raise 20820, "Calc", "Invalid URL."
    calcBody = {_literal(UNO)}
    calcBody = Replace(calcBody, "__LOADED_URL__", mDocument.URL)
    If UBound(Split(writer, nativeBody)) <> 1 Then Err.Raise 20820, "Calc", "Unexpected snapshot."
    writer = Replace(writer, nativeBody, calcBody)
    calcBody = {_literal(BULK)}
    writer = writer & Chr$(10) & Replace(calcBody, "__LOADED_URL__", mDocument.URL)
{_assignments()}
'''
    code += '    library.replaceByName("EngineWriter", writer)'
    if market:
        # Only the loaded copy in the disposable profile gets the host's actual date origin.
        code += '''
    Dim reader As String
    Dim epochFlag As String
    Dim originDate As Variant
    Dim dateValueHeld As Date
    originDate = mDocument.getNumberFormatSettings().getPropertyValue("NullDate")
    dateValueHeld = DateSerial(originDate.Year, originDate.Month, originDate.Day)
    If dateValueHeld = DateSerial(1904, 1, 1) Then
        epochFlag = "True"
    ElseIf dateValueHeld = DateSerial(1899, 12, 30) Then
        epochFlag = "False"
    Else
        Err.Raise 20820, "Calc", "Unexpected date system."
    End If
    reader = library.getByName("EngineSheetRead")
    If UBound(Split(reader, "ThisWorkbook.Date1904")) <> 1 Then Err.Raise 20820, "Calc", "Unexpected date count."
    library.replaceByName("EngineSheetRead", Replace(reader, "ThisWorkbook.Date1904", epochFlag))
'''
    parity.install_profile(profile, {'ParityCodec': parity.harness_sources()['ParityCodec'],
                                     'EngineStateDriver': driver.replace(anchor, code + '\n' + anchor)})

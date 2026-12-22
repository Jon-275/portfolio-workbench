Option Explicit

' Test-only UNO driver. Workbook macros never execute.
Private mBook As Object
Private mFolder As String

Private Sub RecordText(ByVal fileName As String, ByVal value As String)
    Dim f As Integer
    f = FreeFile
    Open mFolder & "/" & fileName For Output As #f
    Print #f, value
    Close #f
End Sub

' Before serialization, retain the release's full binary values, including signed zeros.
Private Sub ExportBlock(ByVal f As Integer, ByVal sheetName As String, ByVal blockName As String)
    Dim region As Object
    Dim zeros As Integer
    Dim rows As Variant
    Dim fields As Variant
    Dim r As Long
    Dim c As Long
    region = mBook.Sheets.getByName(sheetName).getCellRangeByName(blockName)
    rows = region.getDataArray()
    If sheetName = "Conversion Detail" Or sheetName = "Income_Targeting" Then
        zeros = FreeFile
        Open mFolder & "/zeros.txt" For Append As #zeros
    End If
    For r = 0 To UBound(rows)
        fields = rows(r)
        For c = 0 To UBound(fields)
            If VarType(fields(c)) = vbString Then
                Print #f, "text"
            ElseIf VarType(fields(c)) = vbDouble Then
                Print #f, ParityCodec_Encode(fields(c))
                If zeros > 0 And fields(c) = 0 Then
                    Print #zeros, blockName & " " & CStr(r) & " " & CStr(c) & " " & _
                        ParityCodec_Encode(region.getCellByPosition(c, r).getValue())
                End If
            Else
                Err.Raise 20820, "B13", "Unexpected release value on " & sheetName & " " & blockName
            End If
        Next c
    Next r
    If zeros > 0 Then Close #zeros
End Sub

Private Sub ExportRelease()
    Dim f As Integer
    ParityCodec_Begin mFolder
    f = FreeFile
    Open mFolder & "/values.txt" For Output As #f
    ' EXPORT_BLOCKS
    Close #f
    ParityCodec_End
End Sub

Private Sub BindContext()
    Dim state As Object
    Dim started As Double
    Dim elapsed As Double
    Dim col As Long
    Dim live As String
    state = mBook.Sheets.getByName("Engine_State")
    If state.getCellRangeByName("B2").getString() <> "none" Then Err.Raise 20821, "B13", "Expected unbound plan"
    If state.getCellRangeByName("B1").getString() <> "EXPECTED_VERSION" Then Err.Raise 20822, "B13", "Wrong version"
    mBook.enableAutomaticCalculation(False)
    state.unprotect("")
    For col = 1 To 7
        live = state.getCellByPosition(col, 103).getString()
        If Len(live) = 0 Then Err.Raise 20823, "B13", "Empty comparison context"
        state.getCellByPosition(col, 104).setString(live)
        If col <= 6 Then
            live = state.getCellByPosition(col, 12).getString()
            If Len(live) = 0 Then Err.Raise 20824, "B13", "Empty plan context"
            state.getCellByPosition(col, 13).setString(live)
        End If
    Next col
    state.protect("")
    started = Timer
    mBook.enableAutomaticCalculation(True)
    mBook.calculateAll()
    elapsed = Timer - started
    If elapsed < 0 Then elapsed = elapsed + 86400
    RecordText "binding-ms.txt", CStr(CLng(1000 * elapsed))
    If state.getCellRangeByName("B2").getString() <> "current" Then Err.Raise 20825, "B13", "State is not current"
    If state.getCellRangeByName("B3").getString() <> "" Then Err.Raise 20826, "B13", "Base banner visible"
    If state.getCellRangeByName("B101").getString() <> "current" Then Err.Raise 20827, "B13", "Stale conversion"
    If state.getCellRangeByName("B102").getString() <> "" Then Err.Raise 20828, "B13", "Conversion banner visible"
End Sub

Public Sub RunReports()
    Dim options(0 To 2) As New com.sun.star.beans.PropertyValue
    Dim target(0 To 0) As New com.sun.star.beans.PropertyValue
    Dim request() As String
    Dim source As String
    Dim detail As String
    On Error GoTo Failed
    mFolder = Environ("B13_FOLDER")
    RecordText "started.txt", "started"
    source = Environ("B13_INPUT")
    options(0).Name = "Hidden"
    options(0).Value = True
    options(1).Name = "MacroExecutionMode"
    options(1).Value = 0
    options(2).Name = "UpdateDocMode"
    options(2).Value = 0
    mBook = StarDesktop.loadComponentFromURL(ConvertToURL(mFolder & "/" & source), "_blank", 0, options())
    mBook.calculateAll()
    If source = "release.xlsx" Then
        ExportRelease
    Else
        BindContext
        ParityCodec_Begin mFolder
        request = Split("reports Conversion_Detail 5 59 1 22 ledger.txt", " ")
        ReportRead request
        ParityCodec_End
    End If
    target(0).Name = "FilterName"
    target(0).Value = "Calc MS Excel 2007 XML"
    mBook.storeToURL(ConvertToURL(mFolder & "/saved.xlsx"), target())
    mBook.close(True)
    RecordText "done.txt", "done"
    Exit Sub
Failed:
    detail = "Error " & CStr(Err.Number) & ": " & Err.Description
    Resume Cleanup
Cleanup:
    On Error Resume Next
    ParityCodec_End
    Reset
    mBook.close(True)
    RecordText "error.txt", detail
    RecordText "done.txt", "failed"
End Sub

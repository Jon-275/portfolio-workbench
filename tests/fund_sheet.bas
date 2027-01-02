Option Explicit

' LibreOffice driver for test_fund_plan. This is LibreOffice Basic that uses the UNO API. It is not VBA, it is
' never packaged, and it never runs in Excel. tests/fund_sheet.py installs it beside ParityCodec.
'
' Sheet_Run opens a workbook with its macros disabled and automatic calculation off, and runs commands.txt:
'   n|t|b|f <sheet> <address> <value>   type a number, a text or a formula into a cell, or clear it;
'   hold <sheet> <range> <range>        write the values of the first range into the second;
'   read <label> <sheet> <address> ...  calculate what changed and log each cell as a token.
' A sheet name has an underscore for each space. A text is percent-encoded.

Private mFolder As String
Private mDocument As Object

' Write one line of text to a new file.
Private Sub WriteText(ByVal path As String, ByVal content As String)
    Dim f As Integer
    f = FreeFile
    Open path For Output As #f
    Print #f, content
    Close #f
End Sub

' One cell or range of the workbook. A sheet is found by its name with underscores for spaces.
Private Function Place(ByVal sheetWord As String, ByVal address As String) As Object
    Dim label As String
    label = sheetWord
    If Not mDocument.Sheets.hasByName(label) Then label = Join(Split(label, "_"), " ")
    Place = mDocument.Sheets.getByName(label).getCellRangeByName(address)
End Function

' The token of one cell: a number, a text, a blank or an error.
Private Function Token(ByVal cell As Object) As String
    If cell.getError() <> 0 Then
        Token = "e"
    ElseIf cell.getType() = 0 Then
        Token = "b"
    ElseIf cell.getType() = 1 Then
        Token = "n " & ParityCodec_Encode(cell.getValue())
    ElseIf cell.getType() = 3 And cell.FormulaResultType2 = 1 Then
        Token = "n " & ParityCodec_Encode(cell.getValue())
    Else
        Token = "t " & ParityCodec_Quote(cell.getString())
    End If
End Function

' Run one command and give what it logs.
Private Function RunCommand(ByVal textLine As String) As String
    Dim words() As String
    Dim k As Long
    words = Split(textLine, " ")
    Select Case words(0)
        Case "n"
            Place(words(1), words(2)).setValue(ParityCodec_FromTokens(words, 3))
        Case "t"
            Place(words(1), words(2)).setString(ParityCodec_Unquote(words(3)))
        Case "f"
            Place(words(1), words(2)).setFormula(ParityCodec_Unquote(words(3)))
        Case "b"
            Place(words(1), words(2)).clearContents(23)
        Case "hold"
            mDocument.calculate()
            Place(words(1), words(3)).setDataArray(Place(words(1), words(2)).getDataArray())
        Case "read"
            mDocument.calculate()
            RunCommand = words(1)
            For k = 2 To UBound(words) Step 2
                RunCommand = RunCommand & "|" & Token(Place(words(k), words(k + 1)))
            Next k
        Case Else
            Err.Raise 20820, "Sheet", "Unknown command: " & textLine
    End Select
End Function

' Open the workbook, take the protection off this copy, and run every command.
Private Sub RunCommands()
    Dim options(0 To 1) As New com.sun.star.beans.PropertyValue
    Dim f As Integer
    Dim g As Integer
    Dim k As Long
    Dim textLine As String
    Dim answer As String
    options(0).Name = "Hidden"
    options(0).Value = True
    options(1).Name = "MacroExecutionMode"
    options(1).Value = 0
    f = FreeFile
    Open mFolder & "/commands.txt" For Input As #f
    Line Input #f, textLine
    mDocument = StarDesktop.loadComponentFromURL(ConvertToURL(mFolder & "/" & textLine), "_blank", 0, options())
    mDocument.enableAutomaticCalculation(False)
    For k = 0 To mDocument.Sheets.getCount() - 1
        If mDocument.Sheets.getByIndex(k).isProtected() Then mDocument.Sheets.getByIndex(k).unprotect("")
    Next k
    mDocument.calculateAll()
    ParityCodec_Begin mFolder
    g = FreeFile
    Open mFolder & "/results.txt" For Output As #g
    Do While Not EOF(f)
        Line Input #f, textLine
        answer = RunCommand(textLine)
        If answer <> "" Then Print #g, answer
    Loop
    Close #g
    Close #f
    ParityCodec_End
    mDocument.close(True)
End Sub

' Headless entry point: the folder comes from the environment.
Public Sub Sheet_Run()
    Dim message As String
    mFolder = Environ("FUND_SHEET_DIR")
    On Error GoTo Failed
    WriteText mFolder & "/started.txt", "started"
    RunCommands
    WriteText mFolder & "/done.txt", "done"
    Exit Sub
Failed:
    message = "Error " & CStr(Err.Number) & ": " & Err.Description
    Resume Cleanup
Cleanup:
    On Error Resume Next
    Reset
    If Not IsNull(mDocument) Then mDocument.close(True)
    WriteText mFolder & "/error.txt", message
    WriteText mFolder & "/done.txt", "failed"
End Sub

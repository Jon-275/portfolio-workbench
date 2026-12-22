' Read one rectangle directly through Calc before saving, including all empty cells.
Private Sub ReportRead(ByRef words() As String)
    Dim sheet As Object
    Dim cell As Object
    Dim f As Integer
    Dim r As Long
    Dim c As Long
    Dim token As String
    If words(1) = "Conversion_Detail" Then words(1) = "Conversion Detail"
    sheet = mDocument.Sheets.getByName(words(1))
    f = FreeFile
    Open mFolder & "/" & words(6) For Output As #f
    For r = CLng(words(2)) To CLng(words(3))
        For c = CLng(words(4)) To CLng(words(5))
            cell = sheet.getCellByPosition(c - 1, r - 1)
            Select Case cell.getType()
                Case 0
                    token = "b"
                Case 1
                    token = "n " & ParityCodec_Encode(cell.getValue())
                Case 2
                    token = "t " & ParityCodec_Quote(cell.getString())
                Case Else
                    Err.Raise 20820, "ReportRead", "Unexpected formula at " & words(1) & " " & CStr(r) & " " & CStr(c)
            End Select
            Print #f, token
        Next c
    Next r
    Close #f
End Sub

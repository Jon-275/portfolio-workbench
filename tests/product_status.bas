' Exercise the actual formula after the last protected checkpoint. Never save this copy.
Private Sub CheckPrecedence()
    Dim sheet As Object
    Dim stored As Object
    Dim original As Variant
    Dim i As Long
    Dim state As Object
    sheet = mDocument.Sheets.getByName("Engine_State")
    sheet.unprotect("")
    stored = sheet.getCellRangeByName("B14:I14")
    state = sheet.getCellRangeByName("B2")
    original = stored.getDataArray()
    If state.getString() <> "current" Then Err.Raise 20820, "Status", "Expected a completed calculation"
    For i = 0 To 15
        sheet.getCellRangeByName("B4").setValue(IIf((i And 8) = 0, 61, 0))
        stored.setDataArray(original)
        If (i And 2) <> 0 Then sheet.getCellRangeByName("I14").setString("changed")
        If (i And 4) = 0 Then stored.clearContents(23)
        If (i And 1) = 0 Then
            sheet.getCellRangeByName("B6").clearContents(23)
        Else
            sheet.getCellRangeByName("B6").setValue(2029)
        End If
        mDocument.calculate()
        If state.getError() <> 0 Or state.getType() <> 3 Then Err.Raise 20820, "Status", "Invalid status formula"
        LogLine "precedence " & CStr(i) & " " & state.getString()
    Next i
End Sub

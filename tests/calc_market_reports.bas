
' Disposable profile only. Sample cached formula results before any save or recalculation.
' ~ stands for a space in a sheet name. ? marks a formula region. - marks the completely empty tail of the trial table.
Private Sub MarketCapture(ByRef words() As String)
    Dim k As Long
    Dim sheet As Object
    Dim area As Object
    Dim bounds As Variant
    Dim descriptor As String
    Dim parts() As String
    Dim areaKind As String
    Dim rows As Variant
    Dim rowValues As Variant
    Dim token As String
    Dim f As Integer
    Dim r As Long
    Dim c As Long
    If Not mDocument.isAutomaticCalculationEnabled() Then Err.Raise 20820, "MarketCapture", "Calculation left off."
    descriptor = "protected "
    For k = 0 To mDocument.Sheets.getCount() - 1
        sheet = mDocument.Sheets.getByIndex(k)
        If sheet.isProtected() Then
            descriptor = descriptor & "1"
        Else
            descriptor = descriptor & "0"
        End If
    Next k
    f = FreeFile
    Open mFolder & "/" & words(1) & ".txt" For Output As #f
    Print #f, descriptor
    For k = 2 To UBound(words)
        descriptor = words(k)
        Print #f, descriptor
        areaKind = Left(descriptor, 1)
        If areaKind = "?" Or areaKind = "-" Then descriptor = Mid(descriptor, 2)
        parts = Split(Join(Split(descriptor, "~"), " "), "!")
        sheet = mDocument.Sheets.getByName(parts(0))
        area = sheet.getCellRangeByName(parts(1))
        If areaKind = "-" Then
            If area.queryContentCells(23).getCount() <> 0 Then Err.Raise 20820, "MarketCapture", "Occupied tail: " & descriptor
        Else
            If areaKind <> "?" Then
                If area.queryContentCells(16).getCount() <> 0 Then Err.Raise 20820, "MarketCapture", "Formula: " & descriptor
            End If
            bounds = area.getRangeAddress()
            rows = area.getDataArray()
            If UBound(rows) <> bounds.EndRow - bounds.StartRow Then Err.Raise 20820, "MarketCapture", "Short height."
            For r = 0 To UBound(rows)
                rowValues = rows(r)
                If UBound(rowValues) <> bounds.EndColumn - bounds.StartColumn Then Err.Raise 20820, "MarketCapture", "Short width."
                For c = 0 To UBound(rowValues)
                    If areaKind = "?" Then
                        If area.getCellByPosition(c, r).getType() <> 3 Or area.getCellByPosition(c, r).getError() <> 0 Then
                            Err.Raise 20820, "MarketCapture", "Invalid formula: " & descriptor
                        End If
                    End If
                    token = ""
                    If VarType(rowValues(c)) = 8 Then
                        If Len(rowValues(c)) > 0 Then token = "t " & rowValues(c)
                    Else
                        token = "n " & ParityCodec_Encode(rowValues(c))
                    End If
                    If Len(token) > 0 Then
                        Print #f, CStr(bounds.StartRow + r + 1) & " " & CStr(bounds.StartColumn + c + 1) & " " & token
                    End If
                Next c
            Next r
        End If
    Next k
    Print #f, "end"
    Close #f
End Sub

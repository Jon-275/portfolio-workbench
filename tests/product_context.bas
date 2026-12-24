' Driver observations only. The workbook contains no observer or fault seam.
Private Function ProbeCell(ByVal sheetLabel As String, ByVal address As String) As Object
    ProbeCell = mDocument.Sheets.getByName(sheetLabel).getCellRangeByName(address)
End Function

Private Sub ContextWitness()
    Dim none() As Variant
    Dim f As Integer
    f = FreeFile
    Open mFolder & "/witness.txt" For Output As #f
    Print #f, CStr(CallEngine("EngineSheetRead", "WitnessCalls", none))
    Print #f, ParityCodec_Encode(ProbeCell("Plan Inputs", "D70").getValue())
    Print #f, ProbeCell("Engine_State", "L75").getString()
    Print #f, ProbeCell("Engine_State", "L35").getString()
    Print #f, ProbeCell("Engine_State", "L126").getString()
    Print #f, ParityCodec_Encode(ProbeCell("Inputs", "B55").getValue())
    Close #f
End Sub

Private Sub ProbeValue(ByVal sheetLabel As String, ByVal address As String)
    Dim item As Object
    item = ProbeCell(sheetLabel, address)
    If item.getError() = 0 Or item.getString() <> "#VALUE!" Then
        Err.Raise 20820, "Context", "Expected VALUE error at " & sheetLabel & "!" & address & " got " & item.getString()
    End If
End Sub

Private Sub ContextEdit(ByVal tag As String)
    Dim plan As Object
    Dim entry As Object
    Dim limit As Object
    Dim target As Object
    Dim resolved As Object
    Dim law As Object
    Dim helper As Object
    Dim holder As Object
    Dim formula As String
    Dim titleCell As Object
    Dim observed As String
    plan = mDocument.Sheets.getByName("Plan Inputs")
    titleCell = plan.getCellRangeByName("D11")
    entry = plan.getCellRangeByName("E28")
    limit = plan.getCellRangeByName("C139")
    target = ProbeCell("Projection", "A130")
    resolved = ProbeCell("Inputs", "B55")
    law = ProbeCell("Tax_Tables", "B6")
    helper = mDocument.Sheets.getByName("Engine_State")
    holder = plan.getCellRangeByName("D28")
    formula = "=""x""+1"
    Select Case tag
        Case "imported"
            ' Calc imports an OOXML Boolean as a formula. Check its type before entering the
            ' literal numeric value seen by Value2. Native Excel tests own logical admission.
            If entry.getType() <> 3 Or entry.getValue() <> 1 Then Err.Raise 20820, "Context", "Expected Calc logical import"
            If helper.getCellRangeByName("L35").getString() <> "fn1.00000000000000E+00|" Then Err.Raise 20820, "Context", "Logical kind changed"
            entry.setValue(1)
        Case "text"
            entry.setString("TRUE")
            mDocument.calculateAll()
            If helper.getCellRangeByName("L35").getString() <> "vt4:TRUE|" Then Err.Raise 20820, "Context", "Missing text kind"
        Case "result"
            If target.getType() <> 0 Then Err.Raise 20820, "Context", "Expected unused result"
            target.setFormula("=1")
        Case "resultback"
            If target.getFormula() <> "=1" Or target.getValue() <> 1 Then Err.Raise 20820, "Context", "Result formula lost"
            Dim resultSheet As Object
            resultSheet = mDocument.Sheets.getByName("Projection")
            If Not resultSheet.isProtected() Then Err.Raise 20820, "Context", "Expected protected ledger"
            resultSheet.unprotect("")
            target.clearContents(23)
            If target.getType() <> 0 Then Err.Raise 20820, "Context", "Formula was not removed"
            resultSheet.protect("")
        Case "space"
            ' The installed driver uses VBA compatibility mode. Avoid the code page used by Chr and Asc.
            mTitle = titleCell.getString()
            If titleCell.getType() <> 2 Or Len(mTitle) = 0 Then Err.Raise 20820, "Context", "Expected D11 title"
            titleCell.setString(ChrW(160))
            observed = titleCell.getString()
            If titleCell.getType() <> 2 Or Len(observed) <> 1 Then
                Err.Raise 20820, "Context", "D11 expected one text character, length " & CStr(Len(observed))
            End If
            If AscW(observed) <> 160 Then
                Err.Raise 20820, "Context", "D11 expected U+00A0, observed code " & CStr(AscW(observed))
            End If
        Case "joint"
            titleCell.setString(mTitle)
            If titleCell.getString() <> mTitle Then Err.Raise 20820, "Context", "D11 title was not restored"
            plan.getCellRangeByName("D10").setFormula("=""Joint""")
            mDocument.calculateAll()
            If helper.getCellRangeByName("L126").getString() <> "ft5:Joint|" Then Err.Raise 20820, "Context", "Missing formula marker"
        Case "entry"
            plan.getCellRangeByName("D10").setString("Joint")
            holder.setFormula(formula)
            mDocument.calculateAll()
            ProbeValue "Plan Inputs", "D28"
            ProbeValue "Inputs", "B25"
        Case "law"
            holder.setValue(15000)
            law.setFormula(formula)
            mDocument.calculateAll()
            ProbeValue "Tax_Tables", "B6"
        Case "derived"
            law.setValue(0.1)
            mResolved = resolved.getFormula()
            If Left(mResolved, 1) <> "=" Then Err.Raise 20820, "Context", "Missing B55 formula"
            resolved.setFormula(formula)
            mDocument.calculateAll()
            ProbeValue "Inputs", "B55"
        Case "long"
            resolved.setFormula(mResolved)
            entry.setString(String(32767, "x"))
            mDocument.calculateAll()
            If Len(entry.getString()) <> 32767 Then Err.Raise 20820, "Context", "Input text truncated"
        Case "expense"
            entry.setString("TRUE")
            limit.setValue(1000000000000.01)
        Case "money"
            limit.setValue(1000000000000#)
            plan.getCellRangeByName("D18").setValue(1000000000000.01)
        Case "recovered"
            plan.getCellRangeByName("D18").setValue(1000000000000#)
        Case Else
            Err.Raise 20820, "Context", "Unexpected witness"
    End Select
    mDocument.calculateAll()
End Sub

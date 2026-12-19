Option Explicit

' The funding modes of the parity harness (unit K-5). Never packaged into the product workbook. Needs
' ParityCodec, ParityHarness and the engine's kernel modules (EngineMath), so it is installed only beside them.
'
' ParityFunding_Run takes its folder from the ENGINE_PARITY_DIR environment variable (headless LibreOffice).
' ParityFunding_RunIn takes it as an argument (Excel on the Mac). Both follow the rules of Parity_RunIn:
' started.txt first, every run-time error trapped, error.txt on a failure, done.txt last ("done" or "failed"),
' and no dialog (port rule 17).
'
'   legal   (built by unit K-5a1, next commit) the manifest names the mode legal and carries the digest of the probe field list,
'           which this module holds. probes.txt holds "count n", then one probe a line: the operation
'           code, the number of operands, then each operand in the exact transport. actual.txt gets
'           ledger lines "0 output probe field value": field 1 the status (0, or the error number the
'           probe's fault raised), field 2 each value under output 1 and up, only when the status is 0.
'           An operation not built yet ends the run as failed, naming the unit that builds it.
'           Python: tests/engine_funding_export.py writes the probes and its expected answers.
'   funding, table   built by unit K-5b; base, audit, paths   built by unit K-5f. Each ends the run as
'           failed with "Parity mode <name> is not built yet".

Private Const PARITY_FUNDING_REFUSED As Long = 20707
Private Const PARITY_FUNDING_NOT_BUILT As Long = 20708
' The digest of tests/parity_fields.PROBE_FIELDS; a test holds the two equal.
Private Const PROBE_FIELDS_DIGEST As String = "f4cb3ea9df19e58a68d1f469106c269d617727558c062f726ded1d8c93d47550"

' The probe being answered, for the failure message.
Private mProbe As Long

' Stop with the harness's own error number and a plain reason.
' Rule: a probe file that is not the one Python writes ends the run as failed, named.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Sub Refuse(ByVal reason As String)
    Err.Raise PARITY_FUNDING_REFUSED, "ParityFunding", reason
End Sub

' The mode the manifest names; mode legal must carry the probe list's digest, and a probe manifest must count its
' probes (count_probes), which is returned in probes.
' Rule: a manifest written for another field list is refused, never read.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Private Function ReadManifest(ByVal folderName As String, ByRef probes As Long) As String
    Dim lines() As String
    Dim total As Long
    Dim k As Long
    Dim found As String
    Dim carried As String
    probes = -1
    total = ParityCodec_ReadLines(folderName & "/manifest.txt", lines)
    For k = 1 To total
        If Left(lines(k), 5) = "mode " Then found = Mid(lines(k), 6)
        If Left(lines(k), 14) = "fields_digest " Then carried = Mid(lines(k), 15)
        If Left(lines(k), 13) = "count_probes " Then probes = ParityCodec_Whole(Mid(lines(k), 14))
    Next k
    If found = "legal" Then
        If carried <> PROBE_FIELDS_DIGEST Then Refuse "manifest.txt was written for another probe field list."
        If probes < 0 Then Refuse "manifest.txt does not count the probes."
    End If
    ReadManifest = found
End Function

' Run the mode the manifest names in the given folder. Always leaves done.txt; error.txt names a failure.
' Rule: every harness entry point traps its errors, writes a result file and a done-file, and shows no dialog.
' Source: record:vba-port-rules
Public Sub ParityFunding_RunIn(ByVal folderName As String)
    Dim message As String
    Dim modeName As String
    Dim probes As Long
    On Error GoTo Failed
    mProbe = 0
    Parity_WriteText folderName & "/started.txt", "started"
    modeName = ReadManifest(folderName, probes)
    If modeName = "funding" Or modeName = "table" Then
        Err.Raise PARITY_FUNDING_NOT_BUILT, "ParityFunding", "Parity mode " & modeName & " is not built yet (unit K-5b)."
    ElseIf modeName = "base" Or modeName = "audit" Or modeName = "paths" Then
        Err.Raise PARITY_FUNDING_NOT_BUILT, "ParityFunding", "Parity mode " & modeName & " is not built yet (unit K-5f)."
    ElseIf modeName <> "legal" Then
        Refuse "ParityFunding_Run runs the modes legal, funding, table, base, audit and paths, not " & modeName & "."
    End If
    Err.Raise PARITY_FUNDING_NOT_BUILT, "ParityFunding", "Parity mode legal is not built yet (unit K-5a1)."
    Exit Sub
Failed:
    message = "Error " & CStr(Err.Number) & ": " & Err.Description & " (probe " & CStr(mProbe) & ")"
    Resume Cleanup
Cleanup:
    On Error Resume Next
    Reset
    ParityCodec_End
    Parity_WriteText folderName & "/error.txt", message
    Parity_WriteText folderName & "/done.txt", "failed"
End Sub

' Headless entry point: the folder comes from the environment.
' Rule: the CI harness reads its folder from ENGINE_PARITY_DIR.
' Source: record:how-the-vba-engine-is-checked-decision-a9
Public Sub ParityFunding_Run()
    ParityFunding_RunIn Environ("ENGINE_PARITY_DIR")
End Sub

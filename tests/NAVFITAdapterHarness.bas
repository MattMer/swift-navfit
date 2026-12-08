Attribute VB_Name = "NAVFITAdapterHarness"
Option Compare Binary
Option Explicit
Private checks As Long
Private Sub Check(ByVal condition As Boolean, ByVal message As String)
    checks = checks + 1
    If Not condition Then Err.Raise vbObjectError + 5200, , message
End Sub
Public Function TestNAVFITAdapter(ByVal sourcePath As String, ByVal outputPath As String) As String
    Dim blockSeen As Boolean, rankSeen As Boolean, stage As String
    Dim source As DAO.Database, target As DAO.Database, r As DAO.Recordset, t As DAO.Recordset, values As Object, row As Variant, parts As Variant, k As Variant, n As Long, id As Long, incoming As Object, saved As Object, key As Variant
    On Error GoTo Failed
    checks = 0
    For Each k In Array("EVAL", "CHIEFEVAL", "FITREP")
        Check NAVFITMapRows(CStr(k)).Count = IIf(k = "CHIEFEVAL", 97, IIf(k = "EVAL", 76, 75)), "Incomplete saved-field coverage"
        For n = 0 To 5
            Check NAVFITEncode(NAVFITDecode(n, "trait"), "trait") = n, "Trait code round trip"
            Check NAVFITEncode(NAVFITDecode(n, "promotion"), "promotion") = n, "Promotion code round trip"
        Next
    Next
    'CHIEFEVAL block 42: NAVFIT98A stores a Long, 0 when blank.
    Check IsNull(NAVFITDecode(0, "rank")) And NAVFITDecode(12, "rank") = "12", "Rank decode"
    Check NAVFITEncode(Null, "rank") = 0 And NAVFITEncode("", "rank") = 0 And NAVFITEncode("7", "rank") = 7, "Rank encode"
    Check NAVFITDecode("26SEP30", "counseling", 2000) = "2026-09-30", "Counseling decode"
    Check NAVFITEncode("2026-09-30", "counseling") = "26SEP30", "Counseling encode"
    For Each k In Array("NOT REQ", "NOT PERF")
        Check NAVFITDecode(CStr(k), "counseling") = CStr(k), "Counseling status decode without century"
        Check NAVFITEncode(CStr(k), "counseling") = CStr(k), "Counseling status encode"
    Next
    Check NAVFITMergeDecision("base", "base", "incoming") = "Accept returned", "Incoming edit not recognized"
    Check NAVFITMergeDecision("base", "local", "base") = "Keep current", "Local edit lost"
    Check NAVFITMergeDecision("base", "local", "local") = "Keep current", "Same edit conflict"
    Check NAVFITMergeDecision("base", "local", "incoming") = "Conflict", "Conflict missed"
    Check NAVFITMergeDecision(Null, "", "incoming") = "Conflict", "Null/empty conflict missed"
    Check NAVFITMergeDecision(Null, Null, "") = "Accept returned", "Null/empty change missed"
    Set source = DBEngine.OpenDatabase(sourcePath, False, True)
    FileCopy sourcePath, outputPath
    Set target = DBEngine.OpenDatabase(outputPath)
    Set r = source.OpenRecordset("SELECT * FROM Reports WHERE ReportType Is Not Null ORDER BY ReportID", dbOpenSnapshot)
    Do While Not r.EOF
        Set values = NAVFITReadFields(r, 2000)
        Set t = target.OpenRecordset("SELECT * FROM Reports WHERE ReportID=" & r!ReportID, dbOpenDynaset)
        t.Edit: NAVFITWriteFields t, values: t.Update
        For Each row In NAVFITMapRows(values("FormKind"))
            parts = Split(row, "|")
            Check SameFieldValue(r.Fields(parts(1)).Value, t.Fields(parts(1)).Value), "Native value changed: " & values("FormKind") & " " & parts(1)
        Next
        t.Close: r.MoveNext
    Loop
    r.Close: source.Close: target.Close
    Call ConfigureWorkspace("SYNTHETIC NAVFIT ADAPTER", "Synthetic Tester")
    Call OpenReviewFile(sourcePath)
    For n = 2 To 4
        Set incoming = FullNAVFITImportValues(n, 2000)
        id = ImportReviewedReport(n, incoming("SourceHash"), 2000)
        Set saved = SavedFields(id)
        For Each key In incoming.Keys
            If key <> "SourceHash" Then Check SameFieldValue(incoming(key), saved(key)), "Imported field mismatch " & key
        Next
        Check DCount("*", "ImportReceipt", "ReportID=" & id & " AND AdapterVersion='navfit-full-v1/local-CStr'") = 1, "Full receipt missing"
        'Block 44 (Qualifications) is EVAL-only; other types keep it as a retained native value.
        If saved("FormKind") = "EVAL" Then
            Check InStr(Nz(saved("Qualifications"), ""), "SYNTHETIC EVAL Qualifications" & vbCrLf) = 1, "EVAL block 44 not imported": blockSeen = True
        Else
            Check IsNull(saved("Qualifications")), saved("FormKind") & " imported block 44"
        End If
        'Block 42 (SummaryRank) is CHIEFEVAL-only.
        If saved("FormKind") = "CHIEFEVAL" Then
            Check saved("SummaryRank") = "3", "CHIEFEVAL block 42 not imported": rankSeen = True
        Else
            Check IsNull(saved("SummaryRank")), saved("FormKind") & " imported block 42"
        End If
    Next
    Call CloseReviewFile
    Check blockSeen, "No EVAL import checked block 44"
    Check rankSeen, "No CHIEFEVAL import checked block 42"
    'Block 8 as NAVFIT98A stores it: any case and spacing is accepted; a value Swift does
    'not list comes in blank instead of stopping the import, and the receipt keeps it.
    stage = "block8 unit"
    For Each k In Array(Array("REGULAR", "REGULAR"), Array("  regular ", "REGULAR"), Array("Frocked", "FROCKED"), Array("selected", "SELECTED"), Array("Spot", "SPOT"), Array("APPROVED", Null), Array("FROCK", Null), Array("   ", Null), Array("", ""))
        Check SameFieldValue(ImportedPromotionStatus(k(0)), k(1)), "Block 8 import of '" & k(0) & "'"
    Next
    Check IsNull(ImportedPromotionStatus(Null)), "Blank block 8 import"
    Dim oddPath As String, statuses As Variant
    oddPath = Left$(outputPath, Len(outputPath) - 6) & "-block8.accdb"
    stage = "block8 copy": FileCopy sourcePath, oddPath
    statuses = Array("regular ", "APPROVED", "Frocked")
    Set target = DBEngine.OpenDatabase(oddPath)
    For n = 2 To 4
        target.Execute "UPDATE Reports SET PromotionStatus='" & statuses(n - 2) & "' WHERE ReportID=" & n, dbFailOnError
    Next
    target.Close
    stage = "block8 open": Call OpenReviewFile(oddPath, False)
    For n = 2 To 4
        stage = "block8 values " & n: Set incoming = FullNAVFITImportValues(n, 2000)
        stage = "block8 import " & n: id = ImportReviewedReport(n, incoming("SourceHash"), 2000)
        stage = "block8 saved " & n: Set saved = SavedFields(id)
        Check SameFieldValue(saved("PromotionStatus"), ImportedPromotionStatus(statuses(n - 2))), "Imported block 8 for '" & statuses(n - 2) & "': " & Nz(saved("PromotionStatus"), "(blank)")
        stage = "block8 receipt " & n
        Set r = CurrentDb.OpenRecordset("SELECT Count(*) FROM ImportRawValue AS V INNER JOIN ImportReceipt AS R ON V.ImportReceiptID=R.ImportReceiptID WHERE R.ReportID=" & id & " AND V.SourceTable='Reports' AND V.FieldKey='PromotionStatus' AND V.RawValue='" & statuses(n - 2) & "'", dbOpenSnapshot)
        Check r.Fields(0).Value >= 1, "Receipt lost the original block 8 '" & statuses(n - 2) & "'"
        r.Close
    Next
    Call CloseReviewFile
    TestNAVFITAdapter = "PASS: " & checks & " NAVFIT adapter assertions": Exit Function
Failed:
    TestNAVFITAdapter = "FAIL at " & stage & ": " & Err.Number & " " & Err.Description
End Function

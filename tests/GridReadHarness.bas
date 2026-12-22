Attribute VB_Name = "GridReadHarness"
Option Explicit
Private checks As Long
Private loadMessage As String
Private Sub Check(ByVal ok As Boolean, ByVal message As String)
 If Not ok Then Err.Raise vbObjectError + 8671, , message
 checks = checks + 1
End Sub
Private Function LoadError() As Long
 On Error GoTo Failed
 UXGridLoad
 Exit Function
Failed:
 LoadError = Err.Number: loadMessage = Err.Description
End Function
' A revision with a field missing must stop the member grid, not show a gap.
Public Function TestGridReads() As String
 Dim id As Long, g As Long, failure As Long
 On Error GoTo Failed
 ConfigureWorkspace "SYNTHETIC GRID READS", "Tester"
 id = CommitDraft(0, "EVAL", "Synthetic", "Member", #1/1/2026#, #9/30/2026#, "", "Test", "", , Array("4.0", "4.0", "4.0", "4.0", "4.0", "4.0", "4.0"), Array("Observed", "Promotable"))
 g = CreateSummaryGroup("Grid", "EVAL", "E5"): AddGroupMember g, id, "E5"
 DoCmd.OpenForm "frmMajorWorkbench": Forms!frmMajorWorkbench!cboGroup = g: Forms!frmMajorWorkbench!uxMode = "Comparison"
 Check UXOpenComparison(), "Open historical"
 SnapshotFullCopy CurrentRevision(id)
 CurrentDb.Execute "DELETE FROM RevisionValue WHERE RevisionID=" & CurrentRevision(id) & " AND FieldKey='Trait39'", dbFailOnError
 failure = LoadError(): Check failure = vbObjectError + 4007, "Missing revision field error changed: " & failure & " " & loadMessage
 Check Forms!frmUXComparison!uxTraitGrid.Form.Recordset Is Nothing, "Failed cache remained bound"
 Check UXGridPendingCount() = 0, "Failed load created pending edits"
 CurrentDb.Execute "INSERT INTO RevisionValue (RevisionID,FieldKey,ValueText,IsNullValue) VALUES (" & CurrentRevision(id) & ",'Trait39','4.0',False)", dbFailOnError
 Check UXGridLoad(), "Reload after failed cache failed"
 Check UXCloseComparison(False), "Close historical"
 TestGridReads = "PASS: " & checks & " missing-field grid assertions": Exit Function
Failed:
 TestGridReads = "FAIL after " & checks & ": " & Err.Number & " " & Err.Description
End Function

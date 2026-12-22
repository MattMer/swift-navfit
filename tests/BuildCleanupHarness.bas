Attribute VB_Name = "BuildCleanupHarness"
Option Explicit
Private checks As Long
Private Sub Check(ByVal ok As Boolean, ByVal message As String)
 If Not ok Then Err.Raise 5, , message
 checks = checks + 1
End Sub
Public Function TestBuildCleanup() As String
 Dim folder As Long, child As Long, id As Long, other As Long, operation As Long, selection As String, failure As Long
 On Error GoTo Failed
 ConfigureWorkspace "SYNTHETIC BUILD CLEANUP", "Build tester"
 ' The app no longer creates or moves folders, but history from older workspaces can still be undone.
 folder = CreateFolder("Preserved organizational folder")
 child = CreateFolder("Child folder", folder)
 id = CommitDraft(0, "EVAL", "Cleanup fixture", "SYNTHETIC MEMBER", Null, Null, "")
 AssignFolder id, folder
 other = CommitDraft(0, "EVAL", "Batch fixture", "SYNTHETIC SECOND", Null, Null, "")
 selection = CStr(id) & "," & CStr(other)
 operation = ApplyFolderBatch(selection, child, FolderBatchStamp(selection))
 Check UndoFolderBatch(operation), "Folder batch undo failed"
 Check DLookup("FolderID", "Report", "ReportID=" & id) = folder And IsNull(DLookup("FolderID", "Report", "ReportID=" & other)), "Undo lost original folder assignments"
 operation = ApplyFolderBatch(selection, child, FolderBatchStamp(selection))
 AssignFolder id, folder
 On Error Resume Next
 UndoFolderBatch operation
 failure = Err.Number: Err.Clear: On Error GoTo Failed
 Check failure <> 0 And DLookup("FolderID", "Report", "ReportID=" & other) = child, "Stale undo partially changed folder assignments"
 operation = BeginOperation("Synthetic interrupted", "Fixture only")
 DoCmd.OpenForm "frmOperations": Forms!frmOperations!lstOperations = operation: OperationDetails
 Check InStr(Forms!frmOperations!txtOutcome, "Started or interrupted") > 0, "Interrupted operation not explained"
 DoCmd.Close acForm, "frmOperations", acSaveNo
 TestBuildCleanup = "PASS: " & checks & " build cleanup and folder-history checks": Exit Function
Failed:
 TestBuildCleanup = "FAIL after " & checks & ": " & Err.Number & " " & Err.Description
End Function

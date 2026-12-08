Attribute VB_Name = "UXAdminFeedbackHarness"
Option Explicit
Private checks As Long
Private Sub Check(ByVal ok As Boolean, ByVal message As String)
    If Not ok Then Err.Raise vbObjectError + 6950, , message
    checks = checks + 1
End Sub
Public Function TestUXAdminFeedback() As String
    Dim id As Long, groupID As Long, revision As Long, duplicate As Long, kind As Variant, rate As Variant, key As Variant
    Dim f As Access.Form, s As Access.Form, changes As Object, proposal As Long, templateID As Long, runID As Long
    On Error GoTo Failed
    ConfigureWorkspace "SYNTHETIC ADMIN FEEDBACK", "Tester"
    For Each kind In Array("EVAL", "CHIEFEVAL", "FITREP")
        id = CommitDraft(0, CStr(kind), "Admin test", "Synthetic member", #1/1/2026#, #9/30/2026#, "", "Test", "")
        DoCmd.OpenForm "frmEditor", , , , , , CStr(id)
        Set f = Forms!frmEditor: Set s = f!uxFieldSurface.Form
        Check UXSectionName(0) = "Admin data", "Admin section caption incorrect"
        Check s!txtOfficialName.Visible And s!txtReportingSeniorName.Visible, "Admin data did not combine member and senior fields"
        Check Not s!txtMemberFirstName.Visible And Not s!txtReportingSeniorLastName.Visible, "Redundant fields exposed"
        'NAVPERS 1616/27 block 20 is the date and a result list; the other forms keep the summary code.
        If kind = "CHIEFEVAL" Then
            Check s!txtReadinessDetail.Visible And Not s!txtReadinessSummary.Visible, "Chief block 20 is not the date and result"
        Else
            Check Not s!txtReadinessDetail.Visible And s!txtReadinessSummary.Visible, "Readiness result exposed outside the Chief form"
        End If
        Check s!txtCommandEmployment.Visible, "Block 28 absent"
        s!txtCommandEmployment = "Synthetic deployment and command achievement"
        Check UXSurfaceEdited("CommandEmployment"), "Block 28 edit failed"
        revision = CurrentRevision(id)
        Check CheckpointEditor(), "Block 28 checkpoint failed"
        Check DLookup("CommandEmployment", "RecoveryDraft", "ReportID=" & id) = "Synthetic deployment and command achievement", "Checkpoint omitted Block 28"
        Check UXSelectSection(4), "Trait section failed"
        Check f!txtCommandEmployment = "Synthetic deployment and command achievement" And CurrentRevision(id) = revision, "Section navigation lost or saved pending Block 28"
        ' Fixed page layout: shared guidance starts level with block 33 and covers through block 39;
        ' Chief evaluations show per-trait guidance instead.
        If kind = "CHIEFEVAL" Then
            Check s!uxChiefGuidance33.Visible And s!uxChiefGuidance39.Visible, "Chief trait guidance missing"
        Else
            Check s!uxTraitGuidance.Visible And s!uxTraitGuidance.Top = s!cboTrait33.Top And s!uxTraitGuidance.Top + s!uxTraitGuidance.Height >= s!cboTrait39.Top + s!cboTrait39.Height, "Trait guidance does not span the trait list"
        End If
        Check SaveEditor(), "Block 28 save failed"
        Check MajorRevisionValue(CurrentRevision(id), "CommandEmployment") = "Synthetic deployment and command achievement", "Block 28 revision missing"
        duplicate = DuplicateDraft(id)
        Check DLookup("CommandEmployment", "Report", "ReportID=" & duplicate) = "Synthetic deployment and command achievement", "Duplicate lost Block 28"
        Check UXLeaveEditor(), "Editor leave failed"
    Next
    groupID = CreateSummaryGroup("Feedback group", "FITREP", "O3"): AddGroupMember groupID, id, "O3"
    DoCmd.OpenForm "frmMajorWorkbench": Forms!frmMajorWorkbench!cboGroup = groupID
    Check Forms!frmMajorWorkbench!uxDefaultsEditor.OnClick = "=UXOpenGroupDefaults()", "Defaults requires intermediate navigation"
    Check Forms!frmMajorWorkbench!uxComparison.OnClick = "=UXOpenComparison()", "Comparison requires intermediate navigation"
    Check Forms!frmMajorWorkbench!lstReports.OnDblClick = "=UXGroupRowOpen()", "Member double click missing"
    Forms!frmMajorWorkbench!uxMode = "Comparison"
    Check UXOpenComparison(), "Comparison failed"
    Set f = Forms!frmUXComparison: Set s = f!uxTraitGrid.Form
    Check s!Member.OnClick = "=UXGridOpenReport()", "Comparison name click missing"
    s!AssignmentRecommendationA = "INSTRUCTOR"
    Check UXGridEdit("AssignmentRecommendationA"), "Immediate cell save failed: " & f!lblStatus.Caption
    Check DLookup("AssignmentRecommendationA", "Report", "ReportID=" & id) = "INSTRUCTOR", "Cell did not save report"
    s!AssignmentRecommendationB = "RECRUITER"
    Check UXGridEdit("AssignmentRecommendationB"), "Repeated cell save failed: " & f!lblStatus.Caption
    proposal = ProposeMeetingField(f!txtMeeting, id, "AssignmentRecommendationA", "STAFF")
    UXRefreshComparisonPreview
    f!lstProposals.Selected(1) = True
    Check UXApplyComparison(), "Reviewed proposal apply failed: " & f!lblStatus.Caption
    Check DLookup("AssignmentRecommendationA", "Report", "ReportID=" & id) = "STAFF", "Reviewed proposal not committed"
    UXCloseComparison
    templateID = CreateRouteTemplate("Approval test", CStr(MajorAuthor()), "Synthetic")
    runID = StartRoute(id, templateID, groupID)
    DecideRouteStep runID, "Accepted", "Synthetic acceptance"
    ApproveSavedRoute runID, "Synthetic approval"
    Check UXOpenComparison(), "Approved comparison did not open"
    Set f = Forms!frmUXComparison: Set s = f!uxTraitGrid.Form
    revision = CurrentRevision(id)
    s!AssignmentRecommendationA = "OPERATIONS"
    Check Not UXGridEdit("AssignmentRecommendationA", vbNo), "Declining approval reopening saved a change"
    Check CurrentRevision(id) = revision And DLookup("WorkflowState", "Report", "ReportID=" & id) = "Approved", "Declining reopening altered approval"
    s!AssignmentRecommendationA = "OPERATIONS"
    Check UXGridEdit("AssignmentRecommendationA", vbYes), "Approved cell could not reopen and save: " & f!lblStatus.Caption
    Check DLookup("WorkflowState", "Report", "ReportID=" & id) = "Draft" And DLookup("RunState", "RouteRun", "RunID=" & runID) = "Reopened", "Approval history not retained on reopening"
    Check DLookup("AssignmentRecommendationA", "Report", "ReportID=" & id) = "OPERATIONS", "Reopened change not persisted"
    UXCloseComparison
    DoCmd.OpenForm "frmMyWork": UXLoadWorkQueue
    Check Forms!frmMyWork!uxContributor = MajorAuthor(), "My Work contributor missing"
    DoCmd.OpenForm "frmSnippets": LoadSnippets
    For Each rate In NavyWriterRates()
        Forms!frmSnippets!cboRateFilter = CStr(rate): LoadSnippets
        Check Forms!frmSnippets!lstSnippets.ListCount > 0, "Empty snippet rate: " & CStr(rate)
    Next
    revision = DCount("*", "NarrativeSnippet"): EnsureStarterSnippets
    Check DCount("*", "NarrativeSnippet") = revision, "Starter population duplicated examples"
    DoCmd.OpenForm "frmUXSeniorEditor", , , , , , "0"
    For Each key In Array("ReportingSeniorLastName", "ReportingSeniorFirstInitial", "ReportingSeniorMiddleInitial")
        Check Not Forms!frmUXSeniorEditor.Controls("rs" & key).Visible, "Directory exposes redundant name part"
    Next
    Check Not RSSeniorDirty(), "Blank directory has phantom pending values"
    DoCmd.Close acForm, "frmUXSeniorEditor", acSaveNo
    CheckLegacyBlock28
    CheckBlock44Backfill
    CheckBlock42Backfill
    TestUXAdminFeedback = "PASS: " & checks & " admin, Block 28, Block 42 and 44 backfill, comparison and snippet assertions": Exit Function
Failed:
    TestUXAdminFeedback = "FAIL after " & checks & ": " & Err.Number & " " & Err.Description
End Function
Private Sub CheckLegacyBlock28()
    Dim id As Long, revision As Long, receipt As Long, db As DAO.Database, r As DAO.Recordset, values As Object
    id = CommitDraft(0, "EVAL", "Legacy source", "Synthetic legacy member", Null, Null, "")
    revision = CurrentRevision(id): Set db = CurrentDb
    Check DCount("*", "RevisionChange", "RevisionID=" & revision & " AND FieldKey='CommandEmployment'") = 0, "New report logged untouched Block 28"
    Set r = db.OpenRecordset("ImportReceipt", dbOpenDynaset)
    r.AddNew: r!ReceiptGuid = NewIdentity(): r!SourceHash = String$(64, "0"): r!ExternalReportID = 42: r!ReportID = id
    r!AuthorProfileID = MajorAuthor(): r!ImportedAt = Now(): r!AdapterVersion = "navfit-full-v1/local-CStr": r!IsUndone = False
    r.Update: r.Bookmark = r.LastModified: receipt = r!ImportReceiptID: r.Close
    Set r = db.OpenRecordset("ImportRawValue", dbOpenDynaset)
    r.AddNew: r!ImportReceiptID = receipt: r!SourceTable = "Folders": r!SourceRow = 42
    r!FieldOrdinal = 1: r!FieldKey = "Achievements": r!DAOType = 12: r!RawValue = "Wrong folder default": r!IsNullValue = False: r.Update
    'SourceRow is the row's position in the source file; each row's ReportID identifies it.
    r.AddNew: r!ImportReceiptID = receipt: r!SourceTable = "Reports": r!SourceRow = 0
    r!FieldOrdinal = 0: r!FieldKey = "ReportID": r!DAOType = 4: r!RawValue = "41": r!IsNullValue = False: r.Update
    r.AddNew: r!ImportReceiptID = receipt: r!SourceTable = "Reports": r!SourceRow = 0
    r!FieldOrdinal = 1: r!FieldKey = "Achievements": r!DAOType = 12: r!RawValue = "Another report's achievements": r!IsNullValue = False: r.Update
    r.AddNew: r!ImportReceiptID = receipt: r!SourceTable = "Reports": r!SourceRow = 1
    r!FieldOrdinal = 0: r!FieldKey = "ReportID": r!DAOType = 4: r!RawValue = "42": r!IsNullValue = False: r.Update
    r.AddNew: r!ImportReceiptID = receipt: r!SourceTable = "Reports": r!SourceRow = 1
    r!FieldOrdinal = 1: r!FieldKey = "Achievements": r!DAOType = 12: r!RawValue = "Original native command achievements": r!IsNullValue = False: r.Update: r.Close
    'A current first revision records Block 28 in its snapshot, so the native value is not projected.
    Check IsNull(StoredBlock28(id)), "New report projected retained native Block 28"
    Set values = SavedFields(id)
    Check IsNull(values("CommandEmployment")), "New report export used retained native Block 28"
    Check IsNull(Block28FromRevision(revision)), "New revision invented projected Block 28 snapshot text"
    SnapshotFullCopy revision
    db.Execute "DELETE FROM RevisionValue WHERE RevisionID=" & revision & " AND FieldKey='CommandEmployment'", dbFailOnError
    db.Execute "DELETE FROM RevisionChange WHERE RevisionID=" & revision & " AND FieldKey='CommandEmployment'", dbFailOnError
    db.Execute "UPDATE ReportRevision SET SnapshotSchema=23, FieldDefinitionVersion=Null WHERE RevisionID=" & revision, dbFailOnError
    Check StoredBlock28(id) = "Original native command achievements", "Legacy Block 28 projection used wrong source row"
    Set values = SavedFields(id)
    Check values("CommandEmployment") = "Original native command achievements", "Export values omitted legacy Block 28 provenance"
    Check IsNull(DLookup("CommandEmployment", "Report", "ReportID=" & id)), "Read-only projection changed a saved report"
    Check IsNull(Block28FromRevision(revision)), "Old revision invented a recorded Block 28 value"
    Set values = CreateObject("Scripting.Dictionary"): values.Add "Title", "Legacy source renamed"
    Call CommitSavedFields(id, revision, values, "Unrelated saved-field edit")
    Check CurrentRevision(id) <> revision And Nz(StoredBlock28(id), "") = "Original native command achievements", "Unrelated save cleared legacy Block 28"
    revision = CurrentRevision(id)
    Set values = CreateObject("Scripting.Dictionary"): values.Add "CommandEmployment", Null
    Call CommitSavedFields(id, revision, values, "Explicitly clear inherited Block 28")
    Check CurrentRevision(id) <> revision And IsNull(StoredBlock28(id)), "Explicit clear revived prior native Block 28"
    Check DCount("*", "RevisionChange", "RevisionID=" & CurrentRevision(id) & " AND FieldKey='CommandEmployment' AND Not OldIsNull AND NewIsNull") = 1, "Inherited Block 28 clear lost its actual prior value"
    Check DCount("*", "ImportRawValue", "ImportReceiptID=" & receipt & " AND RawValue='Original native command achievements'") = 1, "Explicit clear removed provenance"
    Set values = CreateObject("Scripting.Dictionary"): values.Add "Title", "Legacy clear retained"
    Call CommitSavedFields(id, CurrentRevision(id), values, "Routine save after inherited clear")
    Check IsNull(StoredBlock28(id)), "Routine save revived cleared native Block 28"
End Sub
'Schema 46 restores EVAL block 44 from the retained NAVFIT98A Qualifications column.
Private Function SyntheticNavfitReceipt(ByVal id As Long, ByVal nativeID As Long, ByVal applied As Long, ByVal text As String, Optional ByVal undone As Boolean = False) As Long
    Dim r As DAO.Recordset
    Set r = CurrentDb.OpenRecordset("ImportReceipt", dbOpenDynaset)
    r.AddNew: r!ReceiptGuid = NewIdentity(): r!SourceHash = String$(64, "0"): r!ExternalReportID = nativeID: r!ReportID = id
    r!AuthorProfileID = MajorAuthor(): r!ImportedAt = Now(): r!AdapterVersion = "navfit-full-v1/local-CStr": r!IsUndone = undone: r!AppliedRevisionID = applied
    r.Update: r.Bookmark = r.LastModified: SyntheticNavfitReceipt = r!ImportReceiptID: r.Close
    Set r = CurrentDb.OpenRecordset("ImportRawValue", dbOpenDynaset)
    r.AddNew: r!ImportReceiptID = SyntheticNavfitReceipt: r!SourceTable = "Folders": r!SourceRow = nativeID
    r!FieldOrdinal = 1: r!FieldKey = "Qualifications": r!DAOType = 12: r!RawValue = "Wrong folder default": r!IsNullValue = False: r.Update
    'Row 0 is another report in the same NAVFIT98A file; row 1 is this one.
    r.AddNew: r!ImportReceiptID = SyntheticNavfitReceipt: r!SourceTable = "Reports": r!SourceRow = 0
    r!FieldOrdinal = 0: r!FieldKey = "ReportID": r!DAOType = 4: r!RawValue = CStr(nativeID + 100): r!IsNullValue = False: r.Update
    r.AddNew: r!ImportReceiptID = SyntheticNavfitReceipt: r!SourceTable = "Reports": r!SourceRow = 0
    r!FieldOrdinal = 1: r!FieldKey = "Qualifications": r!DAOType = 12: r!RawValue = "Another report's qualifications": r!IsNullValue = False: r.Update
    r.AddNew: r!ImportReceiptID = SyntheticNavfitReceipt: r!SourceTable = "Reports": r!SourceRow = 1
    r!FieldOrdinal = 0: r!FieldKey = "ReportID": r!DAOType = 4: r!RawValue = CStr(nativeID): r!IsNullValue = False: r.Update
    r.AddNew: r!ImportReceiptID = SyntheticNavfitReceipt: r!SourceTable = "Reports": r!SourceRow = 1
    r!FieldOrdinal = 1: r!FieldKey = "Qualifications": r!DAOType = 12: r!RawValue = text: r!IsNullValue = False: r.Update: r.Close
End Function
Private Sub MakePreBlock44(ByVal id As Long)
    'Before schema 46 no snapshot recorded block 44 and the cache column was empty.
    CurrentDb.Execute "DELETE FROM RevisionValue WHERE FieldKey='Qualifications' AND RevisionID In (SELECT RevisionID FROM ReportRevision WHERE ReportID=" & id & ")", dbFailOnError
    CurrentDb.Execute "UPDATE ReportRevision SET FieldDefinitionVersion=2,ValueCount=Null,ValueHash=Null WHERE ReportID=" & id, dbFailOnError
    CurrentDb.Execute "UPDATE Report SET Qualifications=Null WHERE ReportID=" & id, dbFailOnError
End Sub
Private Sub CheckBlock44Backfill()
    Dim id As Long, before As Long, applied As Long, fitrep As Long, undone As Long, recorded As Long, values As Object, text As String, restoredCount As Long
    text = "Synthetic qualification: completed a fictional course." & vbCrLf & "Synthetic award."
    'Revision 1 is created before the import, so it predates the imported text.
    id = CommitDraft(0, "EVAL", "Block 44 source", "Synthetic block 44 member", Null, Null, "")
    before = CurrentRevision(id)
    Set values = CreateObject("Scripting.Dictionary"): values.Add "Title", "Block 44 imported"
    Call CommitSavedFields(id, before, values, "Synthetic NAVFIT import")
    applied = CurrentRevision(id)
    Call SyntheticNavfitReceipt(id, 44, applied, text)
    Set values = CreateObject("Scripting.Dictionary"): values.Add "DraftNotes", "Later local edit"
    Call CommitSavedFields(id, applied, values, "Later edit")
    MakePreBlock44 id
    'Other report types never carry block 44, an undone import is not used and a
    'recorded value (even an empty one) is never replaced.
    fitrep = CommitDraft(0, "FITREP", "Block 44 FITREP", "Synthetic officer", Null, Null, "")
    Call SyntheticNavfitReceipt(fitrep, 45, CurrentRevision(fitrep), "FITREP qualifications text")
    MakePreBlock44 fitrep
    undone = CommitDraft(0, "EVAL", "Block 44 undone", "Synthetic undone member", Null, Null, "")
    Call SyntheticNavfitReceipt(undone, 46, CurrentRevision(undone), "Undone import text", True)
    MakePreBlock44 undone
    recorded = CommitDraft(0, "EVAL", "Block 44 recorded", "Synthetic recorded member", Null, Null, "")
    Call SyntheticNavfitReceipt(recorded, 47, CurrentRevision(recorded), "Native text never applied")
    'Workspace import runs the restore inside its transaction.
    DBEngine.Workspaces(0).BeginTrans
    restoredCount = MigrateQualifications()
    DBEngine.Workspaces(0).CommitTrans
    Check restoredCount >= 1, "Block 44 restored nothing"
    Check Nz(DLookup("Qualifications", "Report", "ReportID=" & id), "") = text, "Block 44 cache not restored"
    AssertReportCache id
    Check SavedFields(id)("Qualifications") = text, "Saved values omit restored block 44"
    Check DCount("*", "RevisionValue", "FieldKey='Qualifications' AND RevisionID=" & before) = 0, "Revision before the import gained block 44"
    Check DCount("*", "RevisionValue", "FieldKey='Qualifications' AND RevisionID>=" & applied & " AND RevisionID In (SELECT RevisionID FROM ReportRevision WHERE ReportID=" & id & ")") = DCount("*", "ReportRevision", "ReportID=" & id & " AND RevisionID>=" & applied & " AND Not Nz(ValuesDisposed,False)"), "Import and later revisions not all restored"
    Check DCount("*", "ReportEvent", "ReportID=" & id & " AND EventKind='Block 44 restored from NAVFIT98A'") = 1, "Restore event missing"
    Check IsNull(DLookup("Qualifications", "Report", "ReportID=" & fitrep)) And DCount("*", "ReportEvent", "ReportID=" & fitrep & " AND EventKind Like 'Block 44*'") = 0, "FITREP gained block 44"
    Check IsNull(DLookup("Qualifications", "Report", "ReportID=" & undone)) And DCount("*", "ReportEvent", "ReportID=" & undone & " AND EventKind Like 'Block 44*'") = 0, "Undone import restored block 44"
    Check IsNull(DLookup("Qualifications", "Report", "ReportID=" & recorded)) And DCount("*", "ReportEvent", "ReportID=" & recorded & " AND EventKind Like 'Block 44*'") = 0, "Recorded block 44 replaced"
    AssertReportCache fitrep: AssertReportCache undone: AssertReportCache recorded
    'Running again changes nothing.
    Call MigrateQualifications
    Check DCount("*", "ReportEvent", "ReportID=" & id & " AND EventKind Like 'Block 44*'") = 1, "Second restore repeated the event"
    'The restored value is the report's own from here: a later save keeps it.
    Set values = CreateObject("Scripting.Dictionary"): values.Add "Title", "Block 44 kept"
    Call CommitSavedFields(id, CurrentRevision(id), values, "Routine save after restore")
    Check RevisionFields(CurrentRevision(id))("Qualifications") = text And Nz(DLookup("Qualifications", "Report", "ReportID=" & id), "") = text, "Routine save changed restored block 44"
    AssertReportCache id
End Sub
'Schema 52 restores CHIEFEVAL block 42 from the retained NAVFIT98A SummaryRank (Long, 0 when blank).
Private Sub AddSyntheticRank(ByVal receipt As Long, ByVal rank As String)
    Dim r As DAO.Recordset
    Set r = CurrentDb.OpenRecordset("ImportRawValue", dbOpenDynaset)
    r.AddNew: r!ImportReceiptID = receipt: r!SourceTable = "Reports": r!SourceRow = 0
    r!FieldOrdinal = 2: r!FieldKey = "SummaryRank": r!DAOType = 4: r!RawValue = "9": r!IsNullValue = False: r.Update
    r.AddNew: r!ImportReceiptID = receipt: r!SourceTable = "Reports": r!SourceRow = 1
    r!FieldOrdinal = 2: r!FieldKey = "SummaryRank": r!DAOType = 4: r!RawValue = rank: r!IsNullValue = False: r.Update
    r.Close
End Sub
Private Sub MakePreBlock42(ByVal id As Long)
    'Schema 51: sealed sparse revisions at catalogue 3, no block 42 row, empty cache.
    Dim r As DAO.Recordset
    CurrentDb.Execute "DELETE FROM RevisionValue WHERE FieldKey='SummaryRank' AND RevisionID In (SELECT RevisionID FROM ReportRevision WHERE ReportID=" & id & ")", dbFailOnError
    CurrentDb.Execute "UPDATE ReportRevision SET FieldDefinitionVersion=3 WHERE ReportID=" & id, dbFailOnError
    Set r = CurrentDb.OpenRecordset("SELECT RevisionID FROM ReportRevision WHERE ReportID=" & id & " AND ValueHash Is Not Null", dbOpenSnapshot)
    Do While Not r.EOF: SealRevision CurrentDb, CLng(r!RevisionID): r.MoveNext: Loop
    r.Close
    CurrentDb.Execute "UPDATE Report SET SummaryRank=Null WHERE ReportID=" & id, dbFailOnError
End Sub
Private Sub CheckBlock42Backfill()
    Dim id As Long, before As Long, applied As Long, blankRank As Long, evalReport As Long, values As Object, receipt As Long, restoredCount As Long
    id = CommitDraft(0, "CHIEFEVAL", "Block 42 source", "Synthetic chief member", Null, Null, "")
    before = CurrentRevision(id)
    Set values = CreateObject("Scripting.Dictionary"): values.Add "Title", "Block 42 imported"
    Call CommitSavedFields(id, before, values, "Synthetic NAVFIT import")
    applied = CurrentRevision(id)
    receipt = SyntheticNavfitReceipt(id, 52, applied, "")
    AddSyntheticRank receipt, "3"
    Set values = CreateObject("Scripting.Dictionary"): values.Add "DraftNotes", "Later local edit"
    Call CommitSavedFields(id, applied, values, "Later edit")
    MakePreBlock42 id
    Check DCount("*", "ReportRevision", "ReportID=" & id & " AND ValueHash Is Not Null") > 0, "Block 42 fixture has no sealed revision"
    'A native 0 is blank, and an EVAL has no block 42.
    blankRank = CommitDraft(0, "CHIEFEVAL", "Block 42 blank", "Synthetic blank chief", Null, Null, "")
    receipt = SyntheticNavfitReceipt(blankRank, 53, CurrentRevision(blankRank), "")
    AddSyntheticRank receipt, "0"
    MakePreBlock42 blankRank
    evalReport = CommitDraft(0, "EVAL", "Block 42 EVAL", "Synthetic EVAL member", Null, Null, "")
    receipt = SyntheticNavfitReceipt(evalReport, 54, CurrentRevision(evalReport), "")
    AddSyntheticRank receipt, "2"
    MakePreBlock42 evalReport
    DBEngine.Workspaces(0).BeginTrans
    restoredCount = MigrateSummaryRank(CurrentDb)
    DBEngine.Workspaces(0).CommitTrans
    Check restoredCount >= 1, "Block 42 restored nothing"
    Check Nz(DLookup("SummaryRank", "Report", "ReportID=" & id), "") = "3", "Block 42 cache not restored"
    AssertReportCache id
    Check SavedFields(id)("SummaryRank") = "3", "Saved values omit restored block 42"
    'Restored sealed revisions are resealed, so they still pass the checksum.
    AssertRevisionSeal applied, RevisionValueRows(CurrentDb, applied)
    AssertRevisionSeal CurrentRevision(id), RevisionValueRows(CurrentDb, CurrentRevision(id))
    Check DCount("*", "RevisionValue", "FieldKey='SummaryRank' AND RevisionID=" & before) = 0, "Revision before the import gained block 42"
    Check DCount("*", "ReportEvent", "ReportID=" & id & " AND EventKind='Block 42 restored from NAVFIT98A'") = 1, "Block 42 restore event missing"
    Check IsNull(DLookup("SummaryRank", "Report", "ReportID=" & blankRank)) And DCount("*", "ReportEvent", "ReportID=" & blankRank & " AND EventKind Like 'Block 42*'") = 0, "Native 0 restored as a rank"
    Check IsNull(DLookup("SummaryRank", "Report", "ReportID=" & evalReport)) And DCount("*", "ReportEvent", "ReportID=" & evalReport & " AND EventKind Like 'Block 42*'") = 0, "EVAL gained block 42"
    AssertReportCache blankRank: AssertReportCache evalReport
    Call MigrateSummaryRank(CurrentDb)
    Check DCount("*", "ReportEvent", "ReportID=" & id & " AND EventKind Like 'Block 42*'") = 1, "Second block 42 restore repeated the event"
End Sub



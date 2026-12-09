Attribute VB_Name = "modSwift"
Option Compare Database
Option Explicit

Private Type SwiftGuid
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type
Private Declare PtrSafe Function CoCreateGuid Lib "ole32" (ByRef value As SwiftGuid) As Long
Private Declare PtrSafe Function StringFromGUID2 Lib "ole32" (ByRef value As SwiftGuid, ByVal buffer As LongPtr, ByVal capacity As Long) As Long
Public Const APP_VERSION As String = "0.61.0"
'Release date (yyyy-mm-dd), set when a release is built; empty in development builds.
Public Const APP_RELEASE_DATE As String = "2026-12-08"
'Where newer releases are published. Shown as text only: Swift never connects to it.
Public Const APP_UPDATES_URL As String = "https://github.com/MattMer/swift-navfit/releases/latest"
Public Const SCHEMA_VERSION As Long = 52

Public Function NewIdentity() As String
    Dim value As SwiftGuid, buffer As String, result As Long
    If CoCreateGuid(value) <> 0 Then Err.Raise vbObjectError + 100, "modSwift.NewIdentity", "Could not create a stable identity."
    buffer = String$(39, vbNullChar)
    result = StringFromGUID2(value, StrPtr(buffer), 39)
    If result = 0 Then Err.Raise vbObjectError + 101, "modSwift.NewIdentity", "Could not format identity."
    NewIdentity = Left$(buffer, result - 1)
End Function

' Bind DAO query parameters using an owned database reference kept alive until
' execution completes; return RecordsAffected and let callers handle transactional failures.
Private Function ExecuteParams(ByVal statement As String, ParamArray values() As Variant) As Long
    Dim ownedDB As DAO.Database
    Set ownedDB = CurrentDb
    Dim q As DAO.QueryDef, i As Long
    Set q = ownedDB.CreateQueryDef("", statement)
    For i = 0 To UBound(values)
        q.Parameters(i).Value = values(i)
    Next
    q.Execute dbFailOnError
    ExecuteParams = q.RecordsAffected
    q.Close
End Function

Private Function ProfileID() As Long
    ProfileID = ActiveContributorID()
End Function

' A UIC as stored: trimmed, upper case, up to 5 letters and digits; "" when none.
Public Function CommandUICText(ByVal value As String) As String
    Dim i As Long
    value = UCase$(Trim$(value))
    If Len(value) > 5 Then Err.Raise vbObjectError + 105, "modSwift.CommandUICText", "A UIC has at most 5 letters and digits."
    For i = 1 To Len(value)
        If Not Mid$(value, i, 1) Like "[A-Z0-9]" Then Err.Raise vbObjectError + 105, "modSwift.CommandUICText", "A UIC has only letters and digits."
    Next
    CommandUICText = value
End Function

' The command name and UIC shown at the top of the screens.
Public Function CommandHeading() As String
    Dim uic As String
    CommandHeading = Nz(DLookup("CommandName", "Workspace"), "Swift NAVFIT")
    uic = Nz(DLookup("CommandUIC", "Workspace"), "")
    If Len(uic) > 0 Then CommandHeading = CommandHeading & " (" & uic & ")"
End Function

' Settings & Help > Command name and UIC: change them, with a line in operation history.
Public Function CommandDetailsSave(ByVal commandName As String, ByVal commandUIC As String) As Boolean
    Dim before As String, operation As Long
    commandName = Trim$(commandName): commandUIC = CommandUICText(commandUIC)
    If Len(commandName) = 0 Then Err.Raise vbObjectError + 103, "modSwift.CommandDetailsSave", "Enter a command name."
    If Len(commandName) > 120 Then Err.Raise vbObjectError + 104, "modSwift.CommandDetailsSave", "The command name must be 120 characters or fewer."
    If DCount("*", "Workspace", "WorkspaceID=1") <> 1 Then Err.Raise vbObjectError + 106, "modSwift.CommandDetailsSave", "Complete workspace setup first."
    before = CommandHeading()
    operation = BeginOperation("Change command details", "From " & before)
    ExecuteParams "PARAMETERS n Text(120), u Text(5); UPDATE Workspace SET CommandName=n, CommandUIC=IIf(u='',Null,u) WHERE WorkspaceID=1", commandName, commandUIC
    FinishOperation operation, "Completed", "From " & before & " to " & CommandHeading()
    UXLoadContext
    CommandDetailsSave = True
End Function

Public Function ConfigureWorkspace(ByVal commandName As String, ByVal displayName As String, Optional ByVal commandUIC As String = "") As Boolean
    Dim w As DAO.Workspace, db As DAO.Database, r As DAO.Recordset, pid As Long
    commandName = Trim$(commandName): displayName = Trim$(displayName): commandUIC = CommandUICText(commandUIC)
    If Len(commandName) = 0 Or Len(displayName) = 0 Then Err.Raise vbObjectError + 103, "modSwift.ConfigureWorkspace", "Enter a command name and contributor name."
    If Len(commandName) > 120 Or Len(displayName) > 120 Then Err.Raise vbObjectError + 104, "modSwift.ConfigureWorkspace", "Names must be 120 characters or fewer."
    If DCount("*", "Workspace", "WorkspaceID=1") > 0 Then Call ActiveContributorID
    Set w = DBEngine.Workspaces(0): Set db = CurrentDb
    On Error GoTo Failed
    w.BeginTrans
    pid = Nz(DLookup("ActiveProfileID", "Workspace", "WorkspaceID=1"), 0)
    If pid = 0 Then
        Set r = db.OpenRecordset("UserProfile", dbOpenDynaset)
        r.AddNew: r!ProfileGuid = NewIdentity(): r!DisplayName = displayName: r.Update
        r.Bookmark = r.LastModified: pid = r!UserProfileID: r.Close
        Set r = db.OpenRecordset("Workspace", dbOpenDynaset)
        r.AddNew: r!WorkspaceID = 1: r!WorkspaceGuid = NewIdentity()
    Else
        ExecuteParams "PARAMETERS p Text(120), id Long; UPDATE UserProfile SET DisplayName=p WHERE UserProfileID=id", displayName, pid
        Set r = db.OpenRecordset("SELECT * FROM Workspace WHERE WorkspaceID=1", dbOpenDynaset)
        r.Edit
    End If
    r!CommandName = commandName: r!ActiveProfileID = pid
    If Len(commandUIC) > 0 Then r!CommandUIC = commandUIC
    r.Update: r.Close
    w.CommitTrans
    BindActiveContributor pid
    ConfigureWorkspace = True
    Exit Function
Failed:
    Dim swiftPrimary As Object
    Set swiftPrimary = SwiftFailure("modSwift", "ConfigureWorkspace", "Execute", Err.number, Err.description, Err.source, "Unknown")
    SwiftRollback w, swiftPrimary
    On Error GoTo 0
    SwiftRaise swiftPrimary
End Function

'Callers pass one append-only recordset per commit. A full dynaset reopened per field
'costs time proportional to the table inside a transaction with pending inserts.
Private Sub Snapshot(ByVal r As DAO.Recordset, ByVal revisionID As Long, ByVal fieldName As String, ByVal value As Variant)
    r.AddNew: r!RevisionID = revisionID: r!FieldKey = fieldName
    r!ValueText = value: r!IsNullValue = IsNull(value): r.Update
End Sub

Private Sub AppendChange(ByVal r As DAO.Recordset, ByVal revisionID As Long, ByVal fieldName As String, ByVal oldValue As Variant, ByVal newValue As Variant)
    r.AddNew: r!RevisionID = revisionID: r!FieldKey = fieldName
    r!OldValue = oldValue: r!NewValue = newValue
    r!OldIsNull = IsNull(oldValue): r!NewIsNull = IsNull(newValue)
    r.Update
End Sub

Private Function FieldText(ByVal value As Variant) As Variant
    If IsNull(value) Then
        FieldText = Null
    ElseIf VarType(value) = vbDate Then
        FieldText = Format$(value, "yyyy-mm-dd")
    Else
        FieldText = CStr(value)
    End If
End Function

' Validate and atomically commit report values, their revision snapshot and audit changes.
' Keep the report write cursor alive through revision-pointer assignment to avoid DAO
' lock failures; invalidate editor context after a successful local save.
Public Function CommitDraft(ByVal reportID As Long, ByVal formKind As String, ByVal title As String, ByVal memberName As String, ByVal startDate As Variant, ByVal endDate As Variant, ByVal notes As String, Optional ByVal reason As String = "Draft save", Optional ByVal officialComments As Variant, Optional ByVal administration As Variant, Optional ByVal traits As Variant, Optional ByVal assessment As Variant, Optional ByVal promotionStatus As Variant, Optional ByVal reportingSenior As Variant, Optional ByVal reportContext As Variant, Optional ByVal memberDetails As Variant, Optional ByVal serviceDetails As Variant, _
    Optional ByVal decisionDetails As Variant, Optional ByVal reportPeople As Variant, Optional ByVal partyNames As Variant, Optional ByVal commandEmployment As Variant, Optional ByVal additionalFields As Variant, Optional ByVal auditOperationID As Long = 0, Optional ByVal syncDirectory As Boolean = True, Optional ByVal expectedRevision As Long = 0) As Long
    Dim step As String
    Dim w As DAO.Workspace, db As DAO.Database, r As DAO.Recordset, rev As DAO.Recordset, snapshotRows As DAO.Recordset, changeRows As DAO.Recordset
    Dim keys As Variant, previous() As Variant, current() As Variant, i As Long
    Dim revisionID As Long, seq As Long, parentID As Variant, pid As Long, changed As Boolean
    Dim oldHead As Long, retention As String, historyBefore As Object, narrativeChanged As Boolean, actualChangedKeys As String
    Dim priorEmployment As Variant
    If formKind <> "EVAL" And formKind <> "CHIEFEVAL" And formKind <> "FITREP" Then Err.Raise vbObjectError + 105, "modSwift.CommitDraft", "Choose EVAL, CHIEFEVAL, or FITREP."
    If Len(title) > UXFieldLimit("Title") Or Len(memberName) > UXFieldLimit("MemberName") Then Err.Raise vbObjectError + 106, "modSwift.CommitDraft", "Title or member name exceeds local draft capacity."
    If Not IsNull(startDate) Then
        If Not IsDate(startDate) Then Err.Raise vbObjectError + 107, "modSwift.CommitDraft", "Start date is not a valid date."
        startDate = DateValue(startDate)
    End If
    If Not IsNull(endDate) Then
        If Not IsDate(endDate) Then Err.Raise vbObjectError + 108, "modSwift.CommitDraft", "End date is not a valid date."
        endDate = DateValue(endDate)
    End If
    pid = ProfileID()
    If reportID > 0 Then AssertReportCache reportID
    keys = DraftFieldKeys()
    ReDim previous(0 To UBound(keys)): ReDim current(0 To UBound(keys))
    For i = 0 To UBound(keys)
        previous(i) = Null
        current(i) = Null
    Next
    current(0) = formKind: current(1) = title: current(2) = memberName
    current(3) = FieldText(startDate): current(4) = FieldText(endDate): current(5) = notes
    If IsMissing(officialComments) Then
        If reportID = 0 Then current(6) = Null Else current(6) = StoredOfficialNarrative(reportID)
    Else
        If Not IsNull(officialComments) And VarType(officialComments) <> vbString Then Err.Raise vbObjectError + 117, "modSwift.CommitDraft", "Official narrative must be text or null."
        current(6) = officialComments
    End If
    If Not IsMissing(commandEmployment) Then
        If Not IsNull(commandEmployment) And VarType(commandEmployment) <> vbString Then Err.Raise vbObjectError + 118, "modSwift.CommitDraft", "Block 28 must be text or null."
        current(78) = commandEmployment
    End If
    If Not IsMissing(administration) Then
        administration = ValidateAdministration(administration)
        For i = 0 To 4: current(7 + i) = administration(i): Next
    End If
    If Not IsMissing(traits) Then
        traits = ValidateTraits(traits)
        For i = 0 To 6: current(12 + i) = traits(i): Next
    End If
    If Not IsMissing(assessment) Then
        assessment = ValidateAssessment(assessment)
        current(19) = assessment(0): current(20) = assessment(1)
    End If
    If Not IsMissing(serviceDetails) Then
        serviceDetails = ValidateServiceDetails(serviceDetails)
        For i = 0 To 5: current(43 + i) = serviceDetails(i): Next
    End If
    If Not IsMissing(decisionDetails) Then
        decisionDetails = ValidateDecisionDetails(decisionDetails)
        For i = 0 To 5: current(49 + i) = decisionDetails(i): Next
    End If
    If Not IsMissing(reportPeople) Then
        reportPeople = ValidateReportPeople(reportPeople)
        For i = 0 To 12: current(55 + i) = reportPeople(i): Next
    End If
    If Not IsMissing(partyNames) Then
        partyNames = ValidatePartyNames(partyNames)
        For i = 0 To 9: current(68 + i) = partyNames(i): Next
    End If
    If Not IsMissing(memberDetails) Then
        memberDetails = ValidateMemberDetails(memberDetails)
        For i = 0 To 6: current(36 + i) = memberDetails(i): Next
    End If
    If Not IsMissing(reportContext) Then
        reportContext = ValidateReportContext(reportContext)
        For i = 0 To 8: current(27 + i) = reportContext(i): Next
    End If
    If Not IsMissing(reportingSenior) Then
        reportingSenior = ValidateReportingSenior(reportingSenior)
        For i = 0 To 4: current(22 + i) = reportingSenior(i): Next
    End If
    If Not IsMissing(promotionStatus) Then current(21) = ValidatePromotionStatus(promotionStatus)
    Set w = DBEngine.Workspaces(0): Set db = CurrentDb
    On Error GoTo Failed
    w.BeginTrans
    If reportID = 0 Then
        Set r = db.OpenRecordset("Report", dbOpenDynaset)
        r.AddNew: r!ReportGuid = NewIdentity(): r!CreatedAt = Now(): r!WorkflowState = "Draft"
        r!IsArchived = False: changed = True: seq = 1: parentID = Null
    Else
        step = "lock report"
        Set r = db.OpenRecordset("SELECT * FROM Report WHERE ReportID=" & reportID, dbOpenDynaset)
        If r.EOF Then Err.Raise vbObjectError + 109, "modSwift.CommitDraft", "Report does not exist."
        'Lock this report's row (a recordset edit locks the record; an UPDATE statement
        'would lock a whole page and hold up people saving other reports). Two people
        'saving the same report take turns, and the second sees the first one's revision.
        r.Edit
        If expectedRevision > 0 And Nz(r!CurrentRevisionID, 0) <> expectedRevision Then Err.Raise vbObjectError + 900, "modSwift.CommitDraft", "A newer revision exists. Checkpoint these edits, then recover them as a new draft to avoid overwriting it."
        If r!IsArchived Then Err.Raise vbObjectError + 110, "modSwift.CommitDraft", "Recover archived reports before editing."
        If r!WorkflowState <> "Draft" Then Err.Raise vbObjectError + 111, "modSwift.CommitDraft", "Reopen locked reports before editing."
        If r!formKind <> formKind Then Err.Raise vbObjectError + 112, "modSwift.CommitDraft", "Report type cannot change after creation."
        If IsMissing(administration) Then
            For i = 7 To 11: current(i) = r.Fields(keys(i)).Value: Next
        End If
        If IsMissing(traits) Then
            For i = 12 To 18: current(i) = r.Fields(keys(i)).Value: Next
        End If
        If IsMissing(assessment) Then current(19) = r!ObservationStatus.Value: current(20) = r!PromotionRecommendation.Value
        If IsMissing(promotionStatus) Then current(21) = r!PromotionStatus.Value
        If IsMissing(reportingSenior) Then
            For i = 22 To 26: current(i) = r.Fields(keys(i)).Value: Next
        End If
        If IsMissing(reportContext) Then
            For i = 27 To 35: current(i) = r.Fields(keys(i)).Value: Next
        End If
        If IsMissing(memberDetails) Then
            For i = 36 To 42: current(i) = r.Fields(keys(i)).Value: Next
        End If
        If IsMissing(serviceDetails) Then
            For i = 43 To 48: current(i) = r.Fields(keys(i)).Value: Next
        End If
        If IsMissing(decisionDetails) Then
            For i = 49 To 54: current(i) = r.Fields(keys(i)).Value: Next
        End If
        If IsMissing(reportPeople) Then
            For i = 55 To 67: current(i) = r.Fields(keys(i)).Value: Next
        End If
        If IsMissing(partyNames) Then
            For i = 68 To 77: current(i) = r.Fields(keys(i)).Value: Next
        End If
        If IsMissing(commandEmployment) Then current(78) = StoredBlock28(reportID)
        For i = 79 To UBound(keys): current(i) = r.Fields(keys(i)).Value: Next
        If Not IsMissing(additionalFields) Then
            For i = 79 To UBound(keys): current(i) = additionalFields(CStr(keys(i))): Next
        End If
        For i = 79 To UBound(keys)
            ValidateCatalogueField CStr(keys(i)), current(i): current(i) = FieldText(current(i))
        Next
        For i = 0 To UBound(keys)
            If i = 78 Then previous(i) = FieldText(StoredBlock28(reportID)) Else previous(i) = FieldText(r.Fields(keys(i)).Value)
            If IsNull(previous(i)) <> IsNull(current(i)) Or StrComp(Nz(previous(i), ""), Nz(current(i), ""), vbBinaryCompare) <> 0 Then changed = True
        Next
        If Not changed Then
            r.Close
            If syncDirectory Then SyncReportDirectory reportID
            w.CommitTrans: Call UXEditorContextChanged(): CommitDraft = reportID: Exit Function
        End If
        'Under review only the holder saves; Members-grid saves are logged instead.
        RouteSaveGuard reportID
        oldHead = r!CurrentRevisionID: parentID = oldHead
        priorEmployment = previous(78)
        For i = 0 To UBound(keys)
            If Not SameFieldValue(previous(i), current(i)) Then
                If Len(actualChangedKeys) > 0 Then actualChangedKeys = actualChangedKeys & "|"
                actualChangedKeys = actualChangedKeys & CStr(keys(i))
            End If
            If RetainedNarrativeKey(CStr(keys(i)), formKind) Then
                If Not SameFieldValue(previous(i), current(i)) Then narrativeChanged = True
            End If
        Next
        If RevisionRetentionKind(oldHead) = "Working" Then
            'A different writer during an active route is a review context boundary:
            'keep its field ownership instead of assigning the bundle to the next writer.
            If CLng(MajorScalar("SELECT AuthorProfileID FROM ReportRevision WHERE RevisionID=" & oldHead)) <> pid And PersistenceCount("RouteRun", "ReportID=" & reportID & " AND RunState In ('Pending','Accepted')") > 0 Then
                SwiftSetField db, "RevisionRetention", "RetentionKind", "Protected", "RevisionID=" & oldHead
            Else
                parentID = MajorScalar("SELECT ParentRevisionID FROM ReportRevision WHERE RevisionID=" & oldHead)
            End If
        End If
        step = "number revision"
        Set rev = db.OpenRecordset("SELECT Max(RevisionNumber) FROM ReportRevision WHERE ReportID=" & reportID, dbOpenSnapshot)
        seq = Nz(rev.Fields(0).Value, 0) + 1: rev.Close: Set rev = Nothing
        If r.EditMode = dbEditNone Then r.Edit
    End If
    If reportID = 0 And Not IsMissing(additionalFields) Then
        For i = 79 To UBound(keys): current(i) = additionalFields(CStr(keys(i))): Next
    End If
    For i = 79 To UBound(keys)
        ValidateCatalogueField CStr(keys(i)), current(i): current(i) = FieldText(current(i))
    Next
    step = "write report"
    r!FormKind = formKind: r!Title = title: r!MemberName = memberName
    r!PeriodStart = startDate: r!PeriodEnd = endDate: r!DraftNotes = notes: r!OfficialComments = current(6): r!ModifiedAt = Now()
    For i = 7 To UBound(keys): r.Fields(keys(i)) = current(i): Next
    r.Update: r.Bookmark = r.LastModified: reportID = r!ReportID
    If oldHead = 0 Then retention = "Checkpoint" Else If narrativeChanged Then retention = "Narrative" Else retention = "Working"
    If Not IsNull(parentID) Then Set historyBefore = RevisionFields(CLng(parentID))
    step = "add revision"
    Set rev = db.OpenRecordset("ReportRevision", dbOpenDynaset)
    rev.AddNew: rev!ReportID = reportID: rev!RevisionNumber = seq: rev!ParentRevisionID = parentID
    rev!AuthorProfileID = pid: rev!CommittedAt = Now(): rev!Reason = Left$(reason, 255): rev!SnapshotSchema = SCHEMA_VERSION
    rev!FieldDefinitionVersion = FIELD_DEFINITION_VERSION
    'Sparse snapshot (L03): only fields with a value get a row; a missing field is empty.
    rev!ValueEncoding = 1
    rev.Update: rev.Bookmark = rev.LastModified: revisionID = rev!RevisionID: rev.Close: Set rev = Nothing
    Set snapshotRows = db.OpenRecordset("RevisionValue", dbOpenDynaset, dbAppendOnly)
    Set changeRows = db.OpenRecordset("RevisionChange", dbOpenDynaset, dbAppendOnly)
    step = "write values"
    SetRevisionRetention revisionID, retention, IIf(oldHead = 0, "Created", "")
    For i = 0 To UBound(keys)
        If Not historyBefore Is Nothing Then previous(i) = historyBefore(CStr(keys(i)))
        If oldHead > 0 And i = 78 Then
            'A legacy snapshot can contain Null while the editor inherits native
            'Block 28 text. Preserve an actual clear of that inherited value;
            'a synthetic Null-to-Null diff would lose its authorship marker.
            If SameFieldValue(previous(i), current(i)) And Not SameFieldValue(priorEmployment, current(i)) Then previous(i) = priorEmployment
        End If
        If Not IsNull(current(i)) Then Snapshot snapshotRows, revisionID, CStr(keys(i)), current(i)
        'A first save starts from Null, so fields left empty log nothing (L03).
        If IsNull(previous(i)) <> IsNull(current(i)) Or StrComp(Nz(previous(i), ""), Nz(current(i), ""), vbBinaryCompare) <> 0 Then
            AppendChange changeRows, revisionID, CStr(keys(i)), previous(i), current(i)
        End If
    Next
    snapshotRows.Close: Set snapshotRows = Nothing
    step = "seal revision"
    SealRevision db, revisionID
    changeRows.Close: Set changeRows = Nothing
    'Keep the report write cursor alive through revision linking.
    'A second SQL update can contend with its uncommitted record lock.
    r.Edit: r!CurrentRevisionID = revisionID: r.Update
    r.Close: Set r = Nothing
    step = "report head"
    SelectReportHead reportID, revisionID
    WriteRevisionFacts revisionID
    AssertReportCache reportID
    step = "audit"
    AuditRecord "Revision", revisionID, auditOperationID
    If Not IsEmpty(parentID) And Not IsNull(parentID) Then RouteRecordSave db, reportID, revisionID, actualChangedKeys
    step = "directory and retire"
    If syncDirectory Then SyncReportDirectory reportID
    RetireWorkingRevision oldHead
    w.CommitTrans
    Call UXEditorContextChanged(): CommitDraft = reportID
    Exit Function
Failed:
    Dim swiftPrimary As Object
    Set swiftPrimary = SwiftFailure("modSwift", "CommitDraft", "Execute: " & step, Err.number, Err.description, Err.source, "Unknown")
    Dim failure As Long, explanation As String
    failure = CLng(swiftPrimary("Number")): explanation = CStr(swiftPrimary("Description"))
    SwiftRollback w, swiftPrimary
    If Not r Is Nothing Then SwiftClose r, swiftPrimary, "r"
    If Not rev Is Nothing Then SwiftClose rev, swiftPrimary, "rev"
    If Not snapshotRows Is Nothing Then SwiftClose snapshotRows, swiftPrimary, "snapshotRows"
    If Not changeRows Is Nothing Then SwiftClose changeRows, swiftPrimary, "changeRows"
    On Error GoTo 0
    SwiftRaise swiftPrimary
End Function

Public Function ArchiveDraft(ByVal reportID As Long, ByVal archived As Boolean, Optional ByVal auditOperationID As Long = 0) As Boolean
    Dim w As DAO.Workspace, pid As Long
    pid = ProfileID()
    If DCount("*", "Report", "ReportID=" & reportID) = 0 Then Err.Raise vbObjectError + 113, "modSwift.ArchiveDraft", "Report does not exist."
    Set w = DBEngine.Workspaces(0)
    On Error GoTo Failed
    w.BeginTrans
    ExecuteParams "PARAMETERS flag Bit, id Long; UPDATE Report SET IsArchived=flag, ModifiedAt=Now() WHERE ReportID=id", archived, reportID
    'An archived report leaves review; recovering it does not restart the old review.
    If archived Then Call EndOpenReviews(reportID, "Ended because the report was archived.")
    Dim eventRow As DAO.Recordset
    Set eventRow = CurrentDb.OpenRecordset("ReportEvent", dbOpenDynaset)
    eventRow.AddNew: eventRow!ReportID = reportID: eventRow!AuthorProfileID = pid: eventRow!EventAt = Now(): eventRow!EventKind = IIf(archived, "Archived", "Recovered")
    eventRow.Update: eventRow.Bookmark = eventRow.LastModified
    AuditRecord "Report event", CLng(eventRow!ReportEventID), auditOperationID: eventRow.Close
    w.CommitTrans: Call UXEditorContextChanged(): ArchiveDraft = True: Exit Function
Failed:
    Dim swiftPrimary As Object
    Set swiftPrimary = SwiftFailure("modSwift", "ArchiveDraft", "Execute", Err.number, Err.description, Err.source, "Unknown")
    SwiftRollback w, swiftPrimary: Err.Raise CLng(swiftPrimary("Number")), "ArchiveDraft", CStr(swiftPrimary("Description"))
End Function

Private Function RevisionValue(ByVal revisionID As Long, ByVal key As String) As Variant
    Dim value As Variant
    If Not RevisionStoredValue(revisionID, key, value) Then Err.Raise vbObjectError + 114, "modSwift.RevisionValue", "Revision snapshot is incomplete."
    RevisionValue = value
End Function

Public Function RestoreDraft(ByVal reportID As Long, ByVal revisionID As Long) As Long
    If Nz(DLookup("ReportID", "ReportRevision", "RevisionID=" & revisionID), 0) <> reportID Then Err.Raise vbObjectError + 115, "modSwift.RestoreDraft", "Revision belongs to another report."
    If RevisionValuesDisposed(revisionID) Then Err.Raise vbObjectError + 116, "modSwift.RestoreDraft", "This draft's contents were disposed of after signing. Only signed and current revisions can be restored."
    RestoreDraft = CommitDraft(reportID, RevisionValue(revisionID, "FormKind"), Nz(RevisionValue(revisionID, "Title"), ""), Nz(RevisionValue(revisionID, "MemberName"), ""), RevisionValue(revisionID, "PeriodStart"), RevisionValue(revisionID, "PeriodEnd"), Nz(RevisionValue(revisionID, "DraftNotes"), ""), "Restore revision " & revisionID, NarrativeRevisionValue(revisionID), AdministrationFromRevision(revisionID), TraitsFromRevision(revisionID), AssessmentFromRevision(revisionID), PromotionStatusFromRevision(revisionID), ReportingSeniorFromRevision(revisionID), ReportContextFromRevision(revisionID), MemberDetailsFromRevision(revisionID), ServiceDetailsFromRevision(revisionID), DecisionDetailsFromRevision(revisionID), ReportPeopleFromRevision(revisionID), PartyNamesFromRevision(revisionID), Block28FromRevision(revisionID), RevisionFields(revisionID))
End Function

Public Function DuplicateDraft(ByVal reportID As Long) As Long
    Dim ownedDB As DAO.Database
    Set ownedDB = CurrentDb
    Dim r As DAO.Recordset, link As DAO.Recordset, failure As Long, source As String, message As String
    Set r = ownedDB.OpenRecordset("SELECT * FROM Report WHERE ReportID=" & reportID, dbOpenSnapshot)
    If r.EOF Then Err.Raise vbObjectError + 116, "modSwift.DuplicateDraft", "Report does not exist."
    'The copy is the same Sailor: keep the original's member link and its trust
    'state instead of matching the name again.
    Set link = ownedDB.OpenRecordset("SELECT m.MemberID,m.MatchState FROM MemberReport AS m INNER JOIN CommandMember AS c ON m.MemberID=c.MemberID WHERE c.IsArchived=False AND m.ReportID=" & reportID, dbOpenSnapshot)
    If Not link.EOF Then DirectoryCreationContext link!MemberID, Nz(link!MatchState, "Provisional"), "Duplicated report"
    link.Close
    On Error GoTo Failed
    DuplicateDraft = CommitDraft(0, r!FormKind, Left$("Copy of " & Nz(r!Title, ""), 160), Nz(r!MemberName, ""), r!PeriodStart, r!PeriodEnd, Nz(r!DraftNotes, ""), "Duplicate report " & reportID, r!OfficialComments, Array(r!OfficialName.Value, r!RankRate.Value, r!Designator.Value, r!UnitUIC.Value, r!ShipStation.Value), Array(r!Trait33.Value, r!Trait34.Value, r!Trait35.Value, r!Trait36.Value, r!Trait37.Value, r!Trait38.Value, r!Trait39.Value), Array(r!ObservationStatus.Value, r!PromotionRecommendation.Value), r!PromotionStatus.Value, Array(r!ReportingSeniorName.Value, r!ReportingSeniorGrade.Value, r!ReportingSeniorDesignator.Value, r!ReportingSeniorTitle.Value, r!ReportingSeniorUIC.Value), ReportContextFromRecordset(r), MemberDetailsFromRecordset(r), ServiceDetailsFromRecordset(r), DecisionDetailsFromRecordset(r), ReportPeopleFromRecordset(r), PartyNamesFromRecordset(r), StoredBlock28(reportID), SavedFields(reportID))
    DirectoryCreationContext 0
    r.Close
    Exit Function
Failed:
    failure = Err.Number: source = Err.Source: message = Err.Description
    DirectoryCreationContext 0
    Err.Raise failure, source, message
End Function

Public Function Startup() As Boolean
    Startup = SwiftAppStartup()
End Function

Public Function SwiftAppStartup() As Boolean
    On Error GoTo Failed
    SwiftApplyAppIcon
    'With a separate data file, find it before anything reads a table.
    If Not DataLinkReady() Then Exit Function
    If Nz(DLookup("SchemaVersion", "AppMetadata"), 0) <> SCHEMA_VERSION Then
        MsgBox "Unsupported Swift schema. Open this file with its matching application version.", vbCritical
        Application.Quit acQuitSaveNone
        Exit Function
    End If
    If CurrentProject.AllForms("frmEditor").IsLoaded Or UXGridPendingCount() > 0 Then Err.Raise 5, "modSwift.SwiftAppStartup", "Finish pending report edits before restarting contributor selection."
    If CurrentProject.AllForms("frmHome").IsLoaded Then DoCmd.Close acForm, "frmHome", acSaveNo
    ResetActiveContributor
    ShowContributorStartup
    UXLoadContext
    UXHideAccessObjects
    SwiftAppStartup = True: Exit Function
Failed:
    MsgBox "Swift NAVFIT could not start. Error " & Err.Number & ": " & Err.Description, vbExclamation, "Swift NAVFIT startup"
End Function

' Shows the Swift NAVFIT icon on the title bar, taskbar and forms. Access reads AppIcon from
' a file, so the icon in modAppIcon is written once per computer under ProgramData, a path
' that is the same for every user. If it cannot be written, Access keeps its own icon.
Public Sub SwiftApplyAppIcon()
    Dim folder As String, iconPath As String, partPath As String, dom As Object, node As Object, stream As Object
    On Error GoTo Done
    folder = Environ$("ProgramData")
    If Len(folder) = 0 Then folder = Environ$("LOCALAPPDATA")
    If Len(folder) = 0 Then Exit Sub
    folder = folder & "\Swift NAVFIT"
    If Len(Dir$(folder, vbDirectory)) = 0 Then MkDir folder
    iconPath = folder & "\swift-navfit-" & Left$(AppIconHash(), 12) & ".ico"
    If Len(Dir$(iconPath)) = 0 Then
        partPath = iconPath & "." & NewIdentity() & ".part"
        Set dom = CreateObject("MSXML2.DOMDocument.6.0"): Set node = dom.createElement("icon")
        node.DataType = "bin.base64": node.Text = AppIconData()
        Set stream = CreateObject("ADODB.Stream"): stream.Type = 1: stream.Open
        stream.Write node.nodeTypedValue: stream.SaveToFile partPath, 2: stream.Close
        If Len(Dir$(iconPath)) = 0 Then Name partPath As iconPath Else Kill partPath
    End If
    SetAppIconProperty "AppIcon", dbText, iconPath
    SetAppIconProperty "UseAppIconForFrmRpt", dbBoolean, True
    Application.RefreshTitleBar
Done:
End Sub

Private Sub SetAppIconProperty(ByVal propertyName As String, ByVal propertyType As Long, ByVal value As Variant)
    Dim db As DAO.Database, current As Variant
    Set db = CurrentDb
    On Error Resume Next
    current = db.Properties(propertyName).Value
    If Err.Number <> 0 Then
        Err.Clear
        db.Properties.Append db.CreateProperty(propertyName, propertyType, value)
    ElseIf current <> value Then
        db.Properties(propertyName).Value = value
    End If
End Sub

Public Function OpenScreen(ByVal formName As String) As Boolean
    On Error GoTo Failed
    If Not HasActiveContributor() Then
        OpenScreen = ShowContributorStartup(): Exit Function
    End If
    If UXLegacyTool(formName) <> "" Then OpenScreen = UXLegacyToolOpen(UXLegacyTool(formName)): Exit Function
    If UXIsWorkspace(formName) Or formName = "frmUXHelp" Then OpenScreen = UXNavigate(formName): Exit Function
    If formName = "frmSnippets" Then UXResetSnippetOrigin
    DoCmd.OpenForm formName
    Forms(formName).SetFocus
    OpenScreen = True: Exit Function
Failed:
    MsgBox SwiftErrorText(), vbExclamation
End Function

Public Function SaveSetup() As Boolean
    On Error GoTo Failed
    ConfigureWorkspace Nz(Forms!frmSetup!txtCommand, ""), Nz(Forms!frmSetup!txtProfile, "")
    DoCmd.Close acForm, "frmSetup": DoCmd.OpenForm "frmHome": SaveSetup = True: Exit Function
Failed:
    MsgBox SwiftErrorText(), vbExclamation
End Function

Public Function LoadHome() As Boolean
    Forms!frmHome!uxContributor.RowSource = "SELECT UserProfileID,DisplayName FROM UserProfile WHERE IsRetired=False ORDER BY DisplayName"
    Forms!frmHome!uxContributor = ProfileID()
    Forms!frmHome!uxContributorStatus.Caption = ""
    Forms!frmHome!lblCommand.Caption = CommandHeading()
    Forms!frmHome!lblProfile.Caption = "Contributor: " & Nz(DLookup("DisplayName", "UserProfile", "UserProfileID=" & ProfileID()), "")
    Forms!frmHome!cmdRecovery.Caption = "Recover pending edits (" & DCount("*", "RecoveryDraft", "AuthorProfileID=" & ProfileID()) & ")"
    UXDashboardRefresh
    LoadHome = True
End Function

Public Function LoadLibrary() As Boolean
    Call UXAssertView("frmLibrary")
    RefreshFolders
    If IsNull(Forms!frmLibrary!cboArchive) Then Forms!frmLibrary!cboArchive = "Active"
    UXMemberRankChoices Forms!frmLibrary, "Report"
    Call UXReportFilterChoices
    Call RefreshLibrary()
    LoadLibrary = True
End Function
' Archive and Unarchive share one place on Reports: the selected report decides
' which one is shown, so the two are never offered together.
Public Function UXLibraryArchiveState() As Boolean
    Dim f As Access.Form, id As Long, archived As Boolean
    On Error GoTo Finished
    Set f = Forms!frmLibrary
    id = Nz(f!lstReports.Value, 0)
    If id > 0 Then archived = Nz(DLookup("IsArchived", "Report", "ReportID=" & id), False) Else archived = (Nz(f!cboArchive, "Active") = "Archived")
    On Error Resume Next
    If Screen.ActiveControl.Name = IIf(archived, "cmdArchive", "cmdRecover") Then f!lstReports.SetFocus
    On Error GoTo Finished
    If archived Then f!cmdRecover.Visible = True: f!cmdArchive.Visible = False Else f!cmdArchive.Visible = True: f!cmdRecover.Visible = False
    UXLibraryArchiveState = True
Finished:
End Function

Public Function EditSelected(Optional ByVal createNew As Boolean = False) As Boolean
    Dim id As Long
    If Not createNew Then
        id = Nz(Forms!frmLibrary!lstReports.Value, 0)
        If id = 0 Then MsgBox "Select a report first.", vbInformation: Exit Function
    End If
    If CurrentProject.AllForms("frmEditor").IsLoaded Then
        MsgBox "Close the current editor before opening another report.", vbInformation: Exit Function
    End If
    Call UXCaptureReportList
    DoCmd.OpenForm "frmEditor", , , , , , CStr(id)
    EditSelected = True
End Function

Public Function LoadEditor() As Boolean
    Dim ownedDB As DAO.Database
    Set ownedDB = CurrentDb
    Dim f As Form, r As DAO.Recordset, id As Long, block As Long, seniorKey As Variant
    Call UXAssertView(UX_EDITOR_VIEW)
    UXForgetWholeNOB
    UXFixedForgetLayout
    Set f = Forms!frmEditor: id = Val(Nz(f.OpenArgs, "0")): f!txtReportID = id
    f!cboKind = "EVAL"
    If id > 0 Then
        AssertReportCache id
        Set r = ownedDB.OpenRecordset("SELECT * FROM Report WHERE ReportID=" & id, dbOpenSnapshot)
        f!cboKind = r!FormKind: f!txtTitle = r!Title: f!txtMember = r!MemberName
        f!txtStart = r!PeriodStart: f!txtEnd = r!PeriodEnd: f!txtNotes = r!DraftNotes: f!txtOfficialComments = r!OfficialComments
        f!txtOfficialName = r!OfficialName: f!txtRankRate = r!RankRate: f!txtDesignator = r!Designator: f!txtUnitUIC = r!UnitUIC: f!txtShipStation = r!ShipStation
        For block = 33 To 39: f.Controls("cboTrait" & block) = r.Fields("Trait" & block).Value: Next
        For Each seniorKey In ReportingSeniorKeys(): f.Controls("txt" & seniorKey) = r.Fields(seniorKey).Value: Next
        For Each seniorKey In ReportContextKeys(): f.Controls("txt" & seniorKey) = r.Fields(seniorKey).Value: Next
        For Each seniorKey In MemberDetailsKeys(): f.Controls("txt" & seniorKey) = r.Fields(seniorKey).Value: Next
        For Each seniorKey In ServiceDetailsKeys(): f.Controls("txt" & seniorKey) = r.Fields(seniorKey).Value: Next
        For Each seniorKey In DecisionDetailsKeys(): f.Controls("txt" & seniorKey) = r.Fields(seniorKey).Value: Next
        For Each seniorKey In ReportPeopleKeys(): f.Controls("txt" & seniorKey) = r.Fields(seniorKey).Value: Next
        For Each seniorKey In PartyNamesKeys(): f.Controls("txt" & seniorKey) = r.Fields(seniorKey).Value: Next
        f!txtCommandEmployment = StoredBlock28(id)
        Dim fieldKeys As Variant, fieldIndex As Long
        fieldKeys = DraftFieldKeys()
        For fieldIndex = 79 To UBound(fieldKeys)
            f.Controls(UXFieldControl(CStr(fieldKeys(fieldIndex)))) = r.Fields(CStr(fieldKeys(fieldIndex))).Value
        Next
        f!cboPromotionStatus = r!PromotionStatus
        f!cboObservationStatus = r!ObservationStatus: f!cboPromotionRecommendation = r!PromotionRecommendation
        f!lblSaved.Caption = "Saved current report at " & r!ModifiedAt
        UXEnable f!cmdSave, Not r!IsArchived
        UXEnable f!cmdRestore, Not r!IsArchived
        r.Close: UXEnable f!cboKind, False
        Select Case NAVFITImportScope(id)
            Case "Full report": f!lblImportOrigin.Caption = "Imported from NAVFIT."
            Case "Narrative only": f!lblImportOrigin.Caption = "Imported narrative only."
        End Select
    End If
    If id = 0 Then UXSeedGlobalDefaults
    Call InitializeTraitEditor()
    Call RefreshNarrativeLabel()
    Call RefreshRevisions
    Call BeginEditorRecovery()
    Call UXEditorStart()
    'Someone else editing the same report (two people on one data file).
    PresenceEditing id
    If id > 0 And UXHasControl(f, "uxError") Then
        If Len(PresenceEditingText(id)) > 0 Then f!uxError.Caption = Left$(PresenceEditingText(id), 255)
    End If
    LoadEditor = True
End Function

Private Sub RefreshRevisions()
    Dim f As Form
    Set f = Forms!frmEditor
    f!lstRevisions.RowSource = "SELECT RevisionID, RevisionNumber AS [Revision], CommittedAt AS [Saved], IIf(Nz(ValuesDisposed,False),'[Draft contents disposed] ','') & RevisionHistoryLabel(RevisionID,Reason) AS [Note] FROM ReportRevision WHERE ReportID=" & Nz(f!txtReportID, 0) & " AND " & HistoryRevisionPredicate("ReportRevision") & " ORDER BY RevisionNumber DESC"
    f!lstRevisions.Requery
End Sub

Public Function SaveEditor() As Boolean
    Dim f As Form, id As Long, w As DAO.Workspace, trans As Boolean, committed As Boolean, stage As String, oldRevision As Long, attempt As Long
    On Error GoTo Failed
    Set f = Forms!frmEditor
    stage = "Capture and validate pending values"
    UXFlushSurface
    UXFormatTypedFields
    SwiftFreshRead
    Call GuardEditorBaseline()
    If Nz(f!txtReportID, 0) > 0 Then oldRevision = CurrentRevision(CLng(f!txtReportID))
TryAgain:
    Set w = DBEngine.Workspaces(0): w.BeginTrans: trans = True
    stage = "Write draft revision"
    id = CommitDraft(Nz(f!txtReportID, 0), Nz(f!cboKind, ""), Nz(f!txtTitle, ""), Nz(f!txtMember, ""), f!txtStart, f!txtEnd, Nz(f!txtNotes, ""), "Draft save", f!txtOfficialComments, AdministrationFromEditor(), TraitsFromEditor(), AssessmentFromEditor(), f!cboPromotionStatus.Value, ReportingSeniorFromEditor(), ReportContextFromEditor(), MemberDetailsFromEditor(), ServiceDetailsFromEditor(), DecisionDetailsFromEditor(), ReportPeopleFromEditor(), PartyNamesFromEditor(), f!txtCommandEmployment.Value, EditorPendingFields(), expectedRevision:=EditorBaseRevision())
    stage = "Clear committed checkpoint"
    Call DiscardEditorCheckpoint()
    If oldRevision > 0 And oldRevision <> CurrentRevision(id) Then RetireWorkingRevision oldRevision, True
    stage = "Commit save"
    w.CommitTrans: trans = False: committed = True
    stage = "Refresh saved report display"
    f!txtReportID = id: UXEnable f!cboKind, False: f!lblSaved.Caption = "Saved current report at " & Format$(Now(), "h:nn:ss AM/PM") & " - local draft"
    RefreshRevisions
    If CurrentProject.AllForms("frmLibrary").IsLoaded Then LoadLibrary
    Call ResetEditorBaseline()
    Call RefreshTraitSummary()
    f!lblRecovery.Caption = "Recovery: no unsaved edits to checkpoint."
    If UXHasControl(f, "uxReviewSetup") Then UXHeaderReviewState
    SaveEditor = True: Exit Function
Failed:
    'Another session saving the same records at the same moment: undo this attempt and
    'try again before reporting it. Each try re-checks that nobody saved this report first.
    If trans And Not committed And SwiftLockConflict(Err.Number) And attempt < SWIFT_LOCK_TRIES Then
        On Error Resume Next
        w.Rollback
        On Error GoTo Failed
        trans = False: attempt = attempt + 1
        SwiftLockWait attempt
        Resume TryAgain
    End If
    Dim swiftPrimary As Object
    Set swiftPrimary = SwiftFailure("modSwift", "SaveEditor", stage, Err.Number, Err.Description, Err.Source, IIf(committed, "Committed", IIf(trans, "Active", "Not started")))
    Dim message As String
    message = CStr(swiftPrimary("Description"))
    If trans Then SwiftRollback w, swiftPrimary
    On Error GoTo 0
    message = SwiftFailureText(swiftPrimary)
    If Not UXShowSaveError(message, committed) Then MsgBox message, vbExclamation
    SaveEditor = committed
End Function

Public Function CloseEditor() As Boolean
    CloseEditor = UXLeaveEditor()
End Function

'The active import receipt that restoring revisionID would undo: the import is the
'report's latest change and revisionID is the state it replaced. Zero asks for an
'import that created the draft (it has no prior state; archiving undoes it).
Public Function ImportUndoReceipt(ByVal reportID As Long, ByVal revisionID As Long) As Long
    Dim before As String
    If revisionID = 0 Then before = "BeforeRevisionID Is Null" Else before = "BeforeRevisionID=" & revisionID
    ImportUndoReceipt = Nz(MajorScalar("SELECT Max(i.ImportReceiptID) FROM ImportReceipt AS i INNER JOIN Report AS r ON i.ReportID=r.ReportID WHERE i.ReportID=" & reportID & " AND i." & before & " AND i.AppliedRevisionID=r.CurrentRevisionID AND (i.IsUndone=False OR i.IsUndone Is Null) AND r.IsArchived=False AND r.WorkflowState='Draft'"), 0)
End Function

Public Function RestoreSelected() As Boolean
    Dim id As Long, revisionID As Long
    On Error GoTo Failed
    id = Nz(Forms!frmEditor!txtReportID, 0): revisionID = Nz(Forms!frmEditor!lstRevisions, 0)
    If revisionID = 0 Then MsgBox "Select a revision first.": Exit Function
    'Restoring the state an import replaced is that import's undo: it also releases
    'the source file so the same file can be imported again.
    Dim receipt As Long
    receipt = ImportUndoReceipt(id, revisionID)
    If receipt > 0 Then
        If MsgBox("Undo the import? The values from before the import are restored as a new revision, and the same file can be imported again. Unsaved entries will be discarded.", vbOKCancel + vbQuestion) <> vbOK Then Exit Function
        If Not UXLeaveEditor("Discard") Then Exit Function
        UndoNarrativeImport receipt
        DoCmd.OpenForm "frmEditor", , , , , , CStr(id)
        RestoreSelected = True: Exit Function
    End If
    If MsgBox("Restore selected values as a new revision? Unsaved entries will be discarded.", vbOKCancel + vbQuestion) <> vbOK Then Exit Function
    RestoreDraft id, revisionID
    Call DiscardEditorCheckpoint()
    DoCmd.Close acForm, "frmEditor", acSaveNo
    DoCmd.OpenForm "frmEditor", , , , , , CStr(id)
    RestoreSelected = True: Exit Function
Failed:
    MsgBox SwiftErrorText(), vbExclamation
End Function

Public Function LibraryAction(ByVal action As String) As Boolean
    Dim id As Long
    On Error GoTo Failed
    id = Nz(Forms!frmLibrary!lstReports, 0)
    If id = 0 Then MsgBox "Select a report first.": Exit Function
    If CurrentProject.AllForms("frmEditor").IsLoaded Then MsgBox "Close the editor before changing library reports.": Exit Function
    Select Case action
        Case "Archive"
            If ReportHasOpenReview(id) Then
                Dim holderWhere As String
                Call ReviewHolder(id, holderWhere)
                If MsgBox("This report is under review (" & holderWhere & "). Archiving it ends that review. Archive it?", vbOKCancel + vbQuestion, "Archive report") <> vbOK Then Exit Function
            End If
            'Archiving a draft an import created, unchanged since, is that import's undo.
            If ImportUndoReceipt(id, 0) > 0 Then UndoNarrativeImport ImportUndoReceipt(id, 0) Else ArchiveDraft id, True
        Case "Recover": ArchiveDraft id, False
        Case "Duplicate": DuplicateDraft id
    End Select
    Call LoadLibrary()
    LibraryAction = True: Exit Function
Failed:
    MsgBox SwiftErrorText(), vbExclamation
End Function

Public Function LoadSupport() As Boolean
    Forms!frmSupport!txtDiagnostics = "Swift " & APP_VERSION & vbCrLf & "Schema " & SCHEMA_VERSION & vbCrLf & "Access " & Application.Version & " build " & Application.Build & vbCrLf & "File: " & CurrentProject.FullName & vbCrLf & WorkspaceSizeText(WorkspaceFileBytes()) & vbCrLf & "NAVFIT adapter: 76 EVAL, 75 FITREP and 97 CHIEFEVAL mapped saved values; 128 native columns retained; report/group export and guarded return preview; verify files in NAVFIT98A" & vbCrLf & "Policy validation: limited live report/group diagnostics with source references; not Navy-ready certification" & vbCrLf & "PDF import: limited structured-field mapping with preview and provenance" & vbCrLf & "Timestamps: workstation local time; offset capture not yet implemented" & vbCrLf & "Local profiles and audit records are not strong authentication or tamper-resistant security."
    LoadSupport = True
End Function



Private Function NarrativeRevisionValue(ByVal revisionID As Long) As Variant
    'Schema 1/2 revisions predate the official narrative field.
    If DCount("*", "RevisionValue", "RevisionID=" & revisionID & " AND FieldKey='OfficialComments'") = 0 Then
        NarrativeRevisionValue = Null
    Else
        NarrativeRevisionValue = RevisionValue(revisionID, "OfficialComments")
    End If
End Function

Private Function StoredOfficialNarrative(ByVal reportID As Long) As Variant
    Dim ownedDB As DAO.Database
    Set ownedDB = CurrentDb
    Dim r As DAO.Recordset
    Set r = ownedDB.OpenRecordset("SELECT OfficialComments FROM Report WHERE ReportID=" & reportID, dbOpenSnapshot)
    If r.EOF Then Err.Raise vbObjectError + 109, "modSwift.StoredOfficialNarrative", "Report does not exist."
    StoredOfficialNarrative = r!OfficialComments
    r.Close
End Function

Public Function RefreshNarrativeLabel() As Boolean
    Dim block As String
    Select Case Nz(Forms!frmEditor!cboKind, "")
        Case "CHIEFEVAL": block = "40"
        Case "EVAL": block = "43"
        Case "FITREP": block = "41"
        Case Else: block = "?"
    End Select
    Forms!frmEditor!lblOfficialComments.Caption = "Official narrative, block " & block & " (separate from draft notes)"
    Forms!frmEditor!lblNarrativeCount.Caption = CStr(Len(Nz(Forms!frmEditor!txtOfficialComments, ""))) & " characters"
    RefreshNarrativeLabel = True
End Function

Public Function Block28FromRevision(ByVal revisionID As Long) As Variant
    If Not MajorRevisionHasField(revisionID, "CommandEmployment") Then
        If RevisionSnapshotSchema(revisionID) >= 24 Then Err.Raise vbObjectError + 119, "modSwift.Block28FromRevision", "Block 28 is missing from this revision."
        Block28FromRevision = Null
    Else
        Block28FromRevision = MajorRevisionValue(revisionID, "CommandEmployment")
    End If
End Function

Public Function StoredBlock28(ByVal reportID As Long) As Variant
    Dim db As DAO.Database, r As DAO.Recordset, receipt As Variant, nativeID As Long
    StoredBlock28 = Null: If reportID = 0 Then Exit Function
    Set db = CurrentDb
    StoredBlock28 = DLookup("CommandEmployment", "Report", "ReportID=" & reportID)
    If Not IsNull(StoredBlock28) Then Exit Function
    Set r = db.OpenRecordset("SELECT c.RevisionChangeID FROM RevisionChange AS c INNER JOIN ReportRevision AS v ON c.RevisionID=v.RevisionID WHERE v.ReportID=" & reportID & " AND c.FieldKey='CommandEmployment'", dbOpenSnapshot)
    If Not r.EOF Then r.Close: Exit Function
    r.Close
    'Only reports whose first revision predates Block 28 use the native value. Since
    'L03 a first save no longer logs an empty Block 28, so check its snapshot too.
    Set r = db.OpenRecordset("SELECT TOP 1 v.FieldKey FROM RevisionValue AS v WHERE v.FieldKey='CommandEmployment' AND v.RevisionID=(SELECT Min(RevisionID) FROM ReportRevision WHERE ReportID=" & reportID & ")", dbOpenSnapshot)
    If Not r.EOF Then r.Close: Exit Function
    r.Close
    'A sparse first revision holds Block 28 even when it was empty.
    If RevisionIsSparse(Nz(MajorScalar("SELECT Min(RevisionID) FROM ReportRevision WHERE ReportID=" & reportID), 0)) Then Exit Function
    receipt = MajorScalar("SELECT Max(ImportReceiptID) FROM ImportReceipt WHERE ReportID=" & reportID & " AND IsUndone=False AND AdapterVersion='navfit-full-v1/local-CStr'")
    If IsNull(receipt) Then Exit Function
    StoredBlock28 = NativeReportMemo(CLng(receipt), "Achievements")
End Function

'A retained NAVFIT98A memo for the imported report, or Null. ImportRawValue keeps every
'row of the source file; SourceRow is the row's position there, so the report's row is
'the one whose own ReportID is the receipt's ExternalReportID.
'daoType 4 reads a Long column (SummaryRank); db is a data file being upgraded.
Public Function NativeReportMemo(ByVal receipt As Long, ByVal fieldKey As String, Optional ByVal daoType As Long = 12, Optional ByVal db As DAO.Database = Nothing) As Variant
    Dim r As DAO.Recordset, nativeID As Long, sourceTable As String, row As Long
    NativeReportMemo = Null
    'Recordsets, not DLookup: workspace import calls this inside its transaction, whose
    'uncommitted rows domain functions do not see.
    If db Is Nothing Then Set db = CurrentDb
    Set r = db.OpenRecordset("SELECT ExternalReportID FROM ImportReceipt WHERE ImportReceiptID=" & receipt, dbOpenSnapshot)
    If Not r.EOF Then nativeID = Nz(r!ExternalReportID, 0)
    r.Close
    Set r = db.OpenRecordset("SELECT SourceTable,SourceRow FROM ImportRawValue WHERE ImportReceiptID=" & receipt & " AND SourceTable IN ('Reports','RawReports') AND FieldKey='ReportID' AND Not IsNullValue AND RawValue=" & QuoteSQL(CStr(nativeID)) & " ORDER BY SourceTable DESC", dbOpenSnapshot)
    If r.EOF Then r.Close: Exit Function
    sourceTable = r!SourceTable: row = r!SourceRow: r.Close
    Set r = db.OpenRecordset("SELECT RawValue,IsNullValue FROM ImportRawValue WHERE ImportReceiptID=" & receipt & " AND SourceTable=" & QuoteSQL(sourceTable) & " AND SourceRow=" & row & " AND FieldKey=" & QuoteSQL(fieldKey) & " AND DAOType=" & daoType, dbOpenSnapshot)
    If Not r.EOF Then
        If Not r!IsNullValue Then NativeReportMemo = Nz(r!RawValue.Value, "")
    End If
    r.Close
End Function

Public Function UXCommandDetailsLoad() As Boolean
    With Forms!frmUXCommandDetails
        !txtDetailsCommand = Nz(DLookup("CommandName", "Workspace"), "")
        !txtDetailsUIC = Nz(DLookup("CommandUIC", "Workspace"), "")
        !lblCommandStatus.Caption = "New reports start with this UIC; existing reports keep theirs."
    End With
    UXCommandDetailsLoad = True
End Function

Public Function UXCommandDetailsSave() As Boolean
    On Error GoTo Failed
    With Forms!frmUXCommandDetails
        UXCommandDetailsSave = CommandDetailsSave(Nz(!txtDetailsCommand, ""), Nz(!txtDetailsUIC, ""))
        !txtDetailsUIC = Nz(DLookup("CommandUIC", "Workspace"), "")
        !lblCommandStatus.Caption = "Saved: " & CommandHeading() & "."
    End With
    Exit Function
Failed:
    Forms!frmUXCommandDetails!lblCommandStatus.Caption = SwiftErrorText()
End Function

Public Function UXCommandDetailsClose() As Boolean
    DoCmd.Close acForm, "frmUXCommandDetails", acSaveNo
    UXCommandDetailsClose = True
End Function

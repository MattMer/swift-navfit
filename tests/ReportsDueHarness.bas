Attribute VB_Name = "ReportsDueHarness"
Option Explicit
'F03: reports due from the periodic calendar and departures, cleared by a draft.
Private checks As Long
Private Sub Check(ByVal ok As Boolean, ByVal message As String)
    If Not ok Then Err.Raise vbObjectError + 7890, , message
    checks = checks + 1
End Sub
'The due item key for a member and basis, or "" when it is not listed.
Private Function DueKey(ByVal items As Collection, ByVal name As String, ByVal basis As String) As String
    Dim item As Variant, listed As String
    'Items show the official report name (EVANS, FIVE); tests name members by display name.
    listed = Nz(DLookup("ReportName", "CommandMember", "FullName='" & Replace(name, "'", "''") & "'"), name)
    For Each item In items
        If item(1) = listed And item(3) = basis Then DueKey = item(0) & "|" & item(3) & "|" & Format$(item(5), "yyyy-mm-dd"): Exit Function
    Next
End Function
'The name a member is listed under in reports due.
Private Function ListedAs(ByVal items As Collection, ByVal memberID As Long) As String
    Dim item As Variant
    For Each item In items
        If item(0) = memberID Then ListedAs = item(1): Exit Function
    Next
End Function
Private Function Refused(ByVal action As String, ByVal key As String) As Boolean
    On Error GoTo Failed
    If action = "create" Then Call CreateDueDraft(key) Else Call DismissDue(key, "")
    Exit Function
Failed:
    Refused = True
End Function
Private Function BatchRefused(ByVal keys As Collection) As Boolean
    On Error GoTo Failed
    Call CreateDueBatch(keys)
    Exit Function
Failed:
    BatchRefused = True
End Function
'Observed recommendations for a group's two members, in report order.
Private Sub SetRecommendation(ByVal groupID As Long, ByVal first As String, ByVal second As String)
    Dim r As DAO.Recordset, changes As Object, value As String
    Set r = CurrentDb.OpenRecordset("SELECT ReportID FROM GroupMember WHERE GroupID=" & groupID & " ORDER BY ReportID", dbOpenSnapshot)
    value = first
    Do While Not r.EOF
        Set changes = CreateObject("Scripting.Dictionary"): changes.Add "ObservationStatus", "Observed": changes.Add "PromotionRecommendation", value
        Call CommitSavedFields(CLng(r!ReportID), CurrentRevision(CLng(r!ReportID)), changes, "Synthetic recommendation")
        value = second: r.MoveNext
    Loop
    r.Close
End Sub
Private Function DateRefused(ByVal member As Long, ByVal value As String) As Boolean
    On Error GoTo Failed
    Call SaveDirectoryMember(member, DLookup("VersionCounter", "CommandMember", "MemberID=" & member), DLookup("FullName", "CommandMember", "MemberID=" & member), Nz(DLookup("ReportName", "CommandMember", "MemberID=" & member), ""), Nz(DLookup("RankRate", "CommandMember", "MemberID=" & member), ""), "", "Manual", , , value)
    Exit Function
Failed:
    DateRefused = True
End Function
Private Sub SetDateReported(ByVal member As Long, ByVal value As String)
    Call SaveDirectoryMember(member, DLookup("VersionCounter", "CommandMember", "MemberID=" & member), DLookup("FullName", "CommandMember", "MemberID=" & member), Nz(DLookup("ReportName", "CommandMember", "MemberID=" & member), ""), Nz(DLookup("RankRate", "CommandMember", "MemberID=" & member), ""), "", "Manual", , , value)
End Sub
Public Function TestReportsDue() As String
    Dim items As Collection, missing As Long, asOf As Date, e5 As Long, e6 As Long, o3 As Long, e9 As Long, chief As Long, key As String, id As Long, other As Long, changes As Object, dismissal As Long, ldo As Long, roster As Object
    On Error GoTo Failed
    ConfigureWorkspace "SYNTHETIC REPORTS DUE", "Coordinator"
    e5 = SaveDirectoryMember(0, 0, "EVANS FIVE", "EVANS, FIVE", "IT2", "")
    e6 = SaveDirectoryMember(0, 0, "EDWARDS SIX", "EDWARDS, SIX", "IT1", "")
    o3 = SaveDirectoryMember(0, 0, "OWENS THREE", "OWENS, THREE", "LT", "")
    e9 = SaveDirectoryMember(0, 0, "MASTER CHIEF", "CHIEF, MASTER", "ITCM", "")
    chief = SaveDirectoryMember(0, 0, "CHIEF SEVEN", "SEVEN, CHIEF", "ITC", "")
    Call SaveDirectoryMember(0, 0, "NO RANK", "RANK, NO", "", "")
    asOf = #2/1/2026#

    ' Periodic dates by paygrade, within 90 days ahead or 90 days overdue.
    Set items = ReportsDueItems(asOf, missing)
    Check missing = 1, "Member without rank/rate not counted"
    Check DueKey(items, "EVANS FIVE", "Periodic") = e5 & "|Periodic|2026-03-15", "E-5 periodic date wrong"
    Check ListedAs(items, e5) = "EVANS, FIVE", "Reports due not listed as LAST, FIRST"
    Check DueKey(items, "EDWARDS SIX", "Periodic") = e6 & "|Periodic|2025-11-15", "Overdue E-6 periodic missing"
    Check DueKey(items, "OWENS THREE", "Periodic") = o3 & "|Periodic|2026-01-31", "O-3 periodic date wrong"
    Check DueKey(items, "MASTER CHIEF", "Periodic") = e9 & "|Periodic|2026-04-15", "E-9 periodic before NAVADMIN 132/26 missing"
    Check DueKey(items, "CHIEF SEVEN", "Periodic") = "", "E-7 periodic outside the window listed"
    Check items(1)(5) <= items(items.Count)(5), "Due list not soonest first"
    Check DueKey(ReportsDueItems(#7/1/2026#), "MASTER CHIEF", "Periodic") = "", "E-9 still due after NAVADMIN 132/26"
    'LDO captains: exempt by the roster's designator or the latest confirmed FITREP's; other and unknown captains are not.
    ldo = SaveDirectoryMember(0, 0, "LIMA CAPTAIN", "CAPTAIN, LIMA", "CAPT", "")
    Call SaveDirectoryMember(0, 0, "UNRESTRICTED CAPTAIN", "CAPTAIN, URL", "CAPT", "")
    Check DueKey(ReportsDueItems(#6/2/2026#), "LIMA CAPTAIN", "Periodic") = ldo & "|Periodic|2026-07-31", "Captain with no designator not due"
    id = CommitDraft(0, "FITREP", "Prior", "LIMA CAPTAIN", #8/1/2024#, #7/31/2025#, "")
    Set changes = CreateObject("Scripting.Dictionary"): changes.Add "Designator", "6110"
    Call CommitSavedFields(id, CurrentRevision(id), changes, "LDO")
    LinkReportDirectoryMember id, ldo, CurrentRevision(id), DLookup("VersionCounter", "CommandMember", "MemberID=" & ldo), "Synthetic link"
    Check DueKey(ReportsDueItems(#6/2/2026#), "LIMA CAPTAIN", "Periodic") <> "", "LDO captain exempted before 3 Jun 2026"
    Check DueKey(ReportsDueItems(#7/1/2026#), "LIMA CAPTAIN", "Periodic") = "", "LDO captain still due after NAVADMIN 132/26"
    Check DueKey(ReportsDueItems(#7/1/2026#), "UNRESTRICTED CAPTAIN", "Periodic") <> "", "Captain with no designator exempted"
    Set roster = RUADDecode(Null): roster("DESG") = "1110"
    CurrentDb.Execute "UPDATE CommandMember SET RUADData='" & Replace(RUADEncode(roster, "LIMA CAPTAIN"), "'", "''") & "' WHERE MemberID=" & ldo, dbFailOnError
    Check DueKey(ReportsDueItems(#7/1/2026#), "LIMA CAPTAIN", "Periodic") <> "", "Roster designator did not come first"
    Set roster = RUADDecode(Null): roster("DESG") = "6110H"
    CurrentDb.Execute "UPDATE CommandMember SET RUADData='" & Replace(RUADEncode(roster, "LIMA CAPTAIN"), "'", "''") & "' WHERE MemberID=" & ldo, dbFailOnError
    Check DueKey(ReportsDueItems(#7/1/2026#), "LIMA CAPTAIN", "Periodic") = "", "Roster LDO captain still due"
    CurrentDb.Execute "INSERT INTO MemberDeparture (MemberID,Basis,ExpectedDate,DepartureState,CreatedBy,CreatedAt,VersionCounter) VALUES (" & ldo & ",'PRD',#2026-08-20#,'Pending'," & MajorAuthor() & ",Now(),1)", dbFailOnError
    Check DueKey(ReportsDueItems(#7/1/2026#), "LIMA CAPTAIN", "Detachment") <> "", "LDO captain's detachment report not due"
    Check DueFormKind("E6") = "EVAL" And DueFormKind("E7") = "CHIEFEVAL" And DueFormKind("O3") = "FITREP" And DueFormKind("W2") = "FITREP", "Report form by paygrade wrong"

    ' Create draft clears the item and links the member.
    key = DueKey(items, "EVANS FIVE", "Periodic")
    id = CreateDueDraft(key)
    Check DLookup("FormKind", "Report", "ReportID=" & id) = "EVAL" And DLookup("PeriodEnd", "Report", "ReportID=" & id) = #3/15/2026#, "Draft form or period wrong"
    Check DLookup("ReportRegular", "Report", "ReportID=" & id) = "Yes" And DLookup("OccasionPeriodic", "Report", "ReportID=" & id) = "Yes", "Draft occasion wrong"
    Check DLookup("MemberID", "MemberReport", "ReportID=" & id) = e5, "Draft not linked to the member"
    Check DueKey(ReportsDueItems(asOf), "EVANS FIVE", "Periodic") = "", "Draft did not clear the due report"
    Check Refused("create", key), "Second draft created for a satisfied report"

    ' A Concurrent-only report does not satisfy the Regular periodic report.
    other = CommitDraft(0, "EVAL", "Concurrent", "EDWARDS SIX", #1/1/2025#, #11/15/2025#, "")
    Set changes = CreateObject("Scripting.Dictionary"): changes.Add "ReportConcurrent", "Yes"
    Call CommitSavedFields(other, CurrentRevision(other), changes, "Concurrent only")
    LinkReportDirectoryMember other, e6, CurrentRevision(other), DLookup("VersionCounter", "CommandMember", "MemberID=" & e6), "Synthetic link"
    Check DueKey(ReportsDueItems(asOf), "EDWARDS SIX", "Periodic") <> "", "Concurrent-only report cleared the periodic report"

    ' Dismiss needs a reason; undo brings the item back.
    key = DueKey(ReportsDueItems(asOf), "OWENS THREE", "Periodic")
    Check Refused("dismiss", key), "Dismissed without a reason"
    dismissal = DismissDue(key, "Transferred before the periodic date")
    Check DueKey(ReportsDueItems(asOf), "OWENS THREE", "Periodic") = "", "Dismissed report still listed"
    UndoDueDismissal dismissal
    Check DueKey(ReportsDueItems(asOf), "OWENS THREE", "Periodic") <> "", "Undone dismissal not listed again"

    ' A departure owes a detachment report, cleared by its draft.
    CurrentDb.Execute "INSERT INTO MemberDeparture (MemberID,Basis,ExpectedDate,ConfirmedDate,DepartureState,CreatedBy,CreatedAt,VersionCounter) VALUES (" & e5 & ",'PRD',#2026-04-20#,#2026-04-20#,'Confirmed'," & MajorAuthor() & ",Now(),1)", dbFailOnError
    key = DueKey(ReportsDueItems(asOf), "EVANS FIVE", "Detachment")
    Check key = e5 & "|Detachment|2026-04-20", "Detachment report not due"
    id = CreateDueDraft(key)
    Check DLookup("OccasionDetachment", "Report", "ReportID=" & id) = "Yes" And DLookup("PeriodStart", "Report", "ReportID=" & id) = #3/16/2026#, "Detachment draft wrong or did not start after the last report"
    Check DueKey(ReportsDueItems(asOf), "EVANS FIVE", "Detachment") = "", "Detachment draft did not clear the item"
    Check InStr(ReportsDueRows(), """OWENS, THREE""") > 0 And InStr(ReportsDueRows(), """OWENS THREE""") = 0, "Due list rows not LAST, FIRST"

    ' Date reported: entered on the profile, copied into new drafts, moved forward by a saved report.
    Check DateRefused(e6, "not a date") And DateRefused(e6, Format$(DateAdd("yyyy", 2, Date), "yyyy-mm-dd")), "Invalid date reported accepted"
    SetDateReported e6, "2024-06-10"
    Check DLookup("DateReported", "CommandMember", "MemberID=" & e6) = #6/10/2024#, "Profile date reported not saved"
    id = CreateDueDraft(DueKey(ReportsDueItems(asOf), "EDWARDS SIX", "Periodic"))
    Check DLookup("DateReported", "Report", "ReportID=" & id) = "2024-06-10", "Draft did not take the profile's date reported"
    Set changes = CreateObject("Scripting.Dictionary"): changes.Add "DateReported", "2025-01-05"
    Call CommitSavedFields(id, CurrentRevision(id), changes, "Reported again")
    Check DLookup("DateReported", "CommandMember", "MemberID=" & e6) = #1/5/2025#, "A newer date reported on a report did not update the profile"
    Set changes = CreateObject("Scripting.Dictionary"): changes.Add "DateReported", "2023-01-01"
    Call CommitSavedFields(id, CurrentRevision(id), changes, "Older date")
    Check DLookup("DateReported", "CommandMember", "MemberID=" & e6) = #1/5/2025#, "An older report date moved the profile back"
    Call SaveDirectoryMember(e6, DLookup("VersionCounter", "CommandMember", "MemberID=" & e6), "EDWARDS SIX", "EDWARDS, SIX", "IT1", "")
    Check DLookup("DateReported", "CommandMember", "MemberID=" & e6) = #1/5/2025#, "A save without the date cleared it"
    SetDateReported e6, ""
    Check IsNull(DLookup("DateReported", "CommandMember", "MemberID=" & e6)), "Blank did not clear date reported"

    ' Drafts + group: several due reports become drafts in new summary groups, one per
    ' report type, paygrade, basis and due date, all or nothing.
    Dim baker As Long, carter As Long, keys As Collection, groups As Collection, groupsBefore As Long, reportsBefore As Long, created As Long, e5Group As Long, g As Variant
    baker = SaveDirectoryMember(0, 0, "BAKER FIVE", "BAKER, FIVE", "IT2", "")
    carter = SaveDirectoryMember(0, 0, "CARTER FIVE", "CARTER, FIVE", "IT2", "")
    Set items = ReportsDueItems(asOf)
    Set keys = New Collection
    keys.Add DueKey(items, "BAKER FIVE", "Periodic"): keys.Add DueKey(items, "CARTER FIVE", "Periodic"): keys.Add DueKey(items, "OWENS THREE", "Periodic")
    keys.Add e5 & "|Periodic|2026-03-15" ' already drafted above: refuses the whole batch
    groupsBefore = DCount("*", "SummaryGroup"): reportsBefore = DCount("*", "Report")
    Check BatchRefused(keys), "Batch with an already drafted report was accepted"
    Check DCount("*", "SummaryGroup") = groupsBefore And DCount("*", "Report") = reportsBefore, "Refused batch left drafts or groups behind"
    keys.Remove 4
    Set groups = New Collection
    created = CreateDueBatch(keys, groups)
    Check created = 3 And groups.Count = 2, "Batch did not make 3 drafts in 2 groups: " & created & " / " & groups.Count
    For Each g In groups
        If DLookup("Paygrade", "SummaryGroup", "GroupID=" & g) = "E5" Then e5Group = g
    Next
    Check e5Group > 0 And DLookup("Title", "SummaryGroup", "GroupID=" & e5Group) = "E5 EVAL periodic, ending 2026-03-15", "E-5 group title wrong"
    Check DCount("*", "GroupMember", "GroupID=" & e5Group) = 2, "E-5 group does not hold both drafts"
    Check DueKey(ReportsDueItems(asOf), "BAKER FIVE", "Periodic") = "" And DueKey(ReportsDueItems(asOf), "OWENS THREE", "Periodic") = "", "Batch drafts did not clear the due items"
    ' The group caption shows the EP and EP+MP spread beside the PSG RSCA.
    Check GroupPromotionSpread(e5Group) = "EP/MP: no observed recommendations yet", "Spread without recommendations: " & GroupPromotionSpread(e5Group)
    SetRecommendation e5Group, "Early Promote", "Must Promote"
    Check GroupPromotionSpread(e5Group) = "EP 1 of 1 | EP+MP 2 of 2 (2 observed)", "Spread wrong: " & GroupPromotionSpread(e5Group)
    SetRecommendation e5Group, "Early Promote", "Early Promote"
    Check InStr(GroupPromotionSpread(e5Group), "EP 2 of 1") = 1 And InStr(GroupPromotionSpread(e5Group), "over limit") > 0, "Over-limit spread not flagged: " & GroupPromotionSpread(e5Group)
    Check InStr(UXGroupSeniorCaption(e5Group), "| EP 2 of 1") > 0, "Group caption lacks the spread"

    ' The Create drafts and a group window: defaults from the selection, a list of the
    ' drafts, an editable name and an optional senior; one window per planned group.
    Dim fox As Long, senior As Long, values As Object, dueGroup As Long, f As Access.Form, foxKey As String
    Call SaveDirectoryMember(0, 0, "DIXON FIVE", "DIXON, FIVE", "IT2", "")
    Call SaveDirectoryMember(0, 0, "ELLIS FIVE", "ELLIS, FIVE", "IT2", "")
    fox = SaveDirectoryMember(0, 0, "FOX THREE", "FOX, THREE", "LT", "")
    Set values = RSSeniorValues(0): values("ReportingSeniorName") = "SENIOR, DUE R": values("ReportingSeniorSSN") = "000000029"
    senior = RSSaveSenior(0, "Synthetic due senior", values)
    Set items = ReportsDueItems(asOf): foxKey = DueKey(items, "FOX THREE", "Periodic")
    Set keys = New Collection
    keys.Add DueKey(items, "DIXON FIVE", "Periodic"): keys.Add DueKey(items, "ELLIS FIVE", "Periodic")
    Check Len(foxKey) > 0, "O-3 member not due": keys.Add foxKey
    groupsBefore = DCount("*", "SummaryGroup")
    Check UXDueCreateGroupFor(keys), "Create drafts and a group window did not open"
    Set f = Forms!frmUXDueGroup
    Check f!cboKind = "EVAL" And f!cboPaygrade = "E5" And f!txtTitle = "E5 EVAL periodic, ending 2026-03-15 (2)", "Window defaults wrong: " & f!txtTitle & " / " & f!cboKind & " / " & f!cboPaygrade
    Check f!lstPlan.ListCount = 2 And InStr(f!lstPlan.Column(1, 0) & f!lstPlan.Column(1, 1), "DIXON, FIVE") > 0, "Drafts to be created not listed"
    If Len(foxKey) > 0 Then Check InStr(f!lblStatus.Caption, "Group 1 of 2") > 0, "Several groups not explained: " & f!lblStatus.Caption
    f!cboPaygrade = "E4"
    Check Not UXDueGroupCreate(), "A paygrade that does not suit the Sailors was accepted"
    Check InStr(f!lblStatus.Caption, "cannot be in") > 0 And DCount("*", "SummaryGroup") = groupsBefore, "Refused group left something behind: " & f!lblStatus.Caption
    f!cboPaygrade = "E5": f!txtTitle = "Synthetic due group": f!cboSenior = senior
    Dim made As Boolean
    made = UXDueGroupCreate()
    If Not made Then Check False, "Create group and drafts failed: " & f!lblStatus.Caption
    Check made, "Create group and drafts failed"
    dueGroup = Nz(DLookup("GroupID", "SummaryGroup", "Title='Synthetic due group'"), 0)
    Check dueGroup > 0 And DCount("*", "GroupMember", "GroupID=" & dueGroup) = 2, "Named group does not hold both drafts"
    Check DLookup("SeniorID", "GroupRSCABaseline", "GroupID=" & dueGroup) = senior, "Group senior not saved"
    Check DCount("*", "Report", "ReportingSeniorSSN='000000029' AND ReportID In (SELECT ReportID FROM GroupMember WHERE GroupID=" & dueGroup & ")") = 2, "Drafts lack the senior's details"
    If Len(foxKey) > 0 Then
        Check CurrentProject.AllForms("frmUXDueGroup").IsLoaded, "Second group window did not open"
        Check Forms!frmUXDueGroup!cboPaygrade = "O3" And Forms!frmUXDueGroup!cboKind = "FITREP" And Forms!frmUXDueGroup!lstPlan.ListCount = 1 And InStr(Forms!frmUXDueGroup!lblStatus.Caption, "Created Synthetic due group") = 1, "Second group window wrong"
        DoCmd.Close acForm, "frmUXDueGroup", acSaveNo
        Check DueKey(ReportsDueItems(asOf), "FOX THREE", "Periodic") <> "", "Cancelled group still made its draft"
    Else
        Check Not CurrentProject.AllForms("frmUXDueGroup").IsLoaded, "Window stayed open after its only group"
    End If
    TestReportsDue = "PASS: " & checks & " reports-due calendar, draft, dismissal, detachment and date-reported assertions": Exit Function
Failed:
    TestReportsDue = "FAIL after " & checks & ": " & Err.Number & " " & Err.Description
End Function

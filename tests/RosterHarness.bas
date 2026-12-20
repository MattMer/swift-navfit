Attribute VB_Name = "RosterHarness"
Option Explicit
'F02: roster snapshots, departures from PRD and from absence, matching and rank.
Private checks As Long
Private Sub Check(ByVal ok As Boolean, ByVal message As String)
    If Not ok Then Err.Raise vbObjectError + 7790, , message
    checks = checks + 1
End Sub
'One synthetic NRRM roster; each person is "NAME|RATE|UIC|PRD".
Private Function WriteRoster(ByVal people As Variant) As String
    Dim stream As Object, text As String, key As Variant, person As Variant, parts As Variant, cells As String, value As String
    For Each key In RUADKeys(): text = text & IIf(Len(text) > 0, ",", "") & key: Next
    For Each person In people
        parts = Split(person, "|"): cells = ""
        For Each key In RUADKeys()
            Select Case key
                Case "NAME": value = parts(0)
                Case "DESG", "RATE/RANK": value = parts(1)
                Case "UIC", "TRUIC", "UMUIC": value = parts(2)
                Case "PRD": value = parts(3)
                Case "E/O": value = "Enlisted"
                Case "SELRES TYPE": value = "Drilling"
                Case Else: value = "SYN"
            End Select
            cells = cells & IIf(Len(cells) > 0, ",", "") & """" & value & """"
        Next
        text = text & vbCrLf & cells
    Next
    WriteRoster = Environ$("TEMP") & "\Swift-roster-" & Mid$(NewIdentity(), 2, 36) & ".csv"
    Set stream = CreateObject("ADODB.Stream"): stream.Type = 2: stream.Charset = "utf-8": stream.Open
    stream.WriteText text: stream.SaveToFile WriteRoster, 2: stream.Close
End Function
'Load, match every row (refresh the named member or create one), preview, apply. As in
'the import window, a row that needs a choice is left for Apply to skip.
Private Function ImportRoster(ByVal people As Variant, ByVal complete As Boolean, Optional ByVal rankFor As String = "") As Long
    Dim path As String
    path = WriteRoster(people)
    ImportRoster = ImportPath(path, complete, rankFor)
    Kill path
End Function
Private Function ImportPath(ByVal path As String, ByVal complete As Boolean, Optional ByVal rankFor As String = "") As Long
    Dim i As Long, row As Object, summary As String
    Call RUADLoad(path): Call RUADSuggest
    For i = 1 To RUADCount()
        Set row = RUADRow(i)
        If row("Vacant") Then
        ElseIf row("Suggested") > 0 Then
            RUADChoose i, "Refresh existing", CLng(row("Suggested")), False, (CStr(row("Data")("NAME")) = rankFor)
        ElseIf Not row("Ambiguous") Then
            RUADChoose i, "Create new", 0
        End If
    Next
    RUADSetComplete complete
    summary = RUADPreview()
    Call RUADApply
    ImportPath = DMax("RosterImportID", "RosterImport")
End Function
Private Function ImportRefused(ByVal path As String) As Boolean
    On Error GoTo Refused
    Call ImportPath(path, True)
    Exit Function
Refused:
    ImportRefused = True
End Function
Private Function Departures(ByVal name As String, ByVal state As String, Optional ByVal basis As String = "") As Long
    Departures = Nz(MajorScalar("SELECT Count(*) FROM MemberDeparture AS d INNER JOIN CommandMember AS c ON d.MemberID=c.MemberID WHERE c.FullName='" & name & "' AND d.DepartureState='" & state & "'" & IIf(Len(basis) > 0, " AND d.Basis='" & basis & "'", "")), 0)
End Function
Private Function ResolveRefused(ByVal id As Long, ByVal outcome As String, ByVal detach As Variant, ByVal reason As String) As Boolean
    On Error GoTo Refused
    ResolveDeparture id, DLookup("VersionCounter", "MemberDeparture", "DepartureID=" & id), outcome, detach, reason
    Exit Function
Refused:
    ResolveRefused = True
End Function
Public Function TestRoster() As String
    Dim soon As String, later As String, first As Long, id As Long
    On Error GoTo Failed
    ConfigureWorkspace "SYNTHETIC ROSTER", "Coordinator"
    ' PRD formats NRRM and MNA exports use; a month-only PRD means month end.
    Check RosterPRDDate("2027-03") = #3/31/2027# And RosterPRDDate("202703") = #3/31/2027# And RosterPRDDate("0327") = #3/31/2027#, "Month PRD not read"
    Check RosterPRDDate("03/2027") = #3/31/2027# And RosterPRDDate("2027-03-15") = #3/15/2027# And RosterPRDDate("03/15/2027") = #3/15/2027# And RosterPRDDate("20270315") = #3/15/2027#, "Dated PRD not read"
    'NRRM's spreadsheet export: dd-Mon-yy display, the date serial behind it, or a date value.
    Check RosterPRDDate("31-Dec-30") = #12/31/2030# And RosterPRDDate("5-JAN-2031") = #1/5/2031# And RosterPRDDate("47848") = #12/31/2030# And RosterPRDDate(47848) = #12/31/2030# And RosterPRDDate(#12/31/2030#) = #12/31/2030#, "NRRM spreadsheet PRD not read"
    Check IsNull(RosterPRDDate("31-Abc-30")) And IsNull(RosterPRDDate("30-Feb-30")) And IsNull(RosterPRDDate("12345")), "Unreadable NRRM PRD accepted"
    Check IsNull(RosterPRDDate("SYN")) And IsNull(RosterPRDDate("")) And IsNull(RosterPRDDate("2027-13")) And IsNull(RosterPRDDate("02/30/2027")), "Unreadable PRD accepted"

    soon = Format$(DateAdd("d", 45, Date), "yyyy-mm-dd"): later = Format$(DateAdd("yyyy", 2, Date), "yyyy-mm")
    ' First complete roster: three people, one with a PRD inside the window.
    first = ImportRoster(Array("ALPHA ONE|IT2|11111|" & later, "BRAVO TWO|IT2|11111|" & later, "CHARLIE THREE|IT2|11111|" & soon), True)
    Check DCount("*", "RosterPresence", "RosterImportID=" & first) = 3 And DLookup("ScopeUICs", "RosterImport", "RosterImportID=" & first) = "|11111|", "First snapshot wrong"
    Check Departures("CHARLIE THREE", "Pending", "PRD") = 1 And Departures("ALPHA ONE", "Pending") = 0, "PRD inside the window not flagged"
    Check DLookup("ExpectedDate", "MemberDeparture", "Basis='PRD'") = DateValue(soon), "PRD departure date wrong"

    ' Second complete roster without BRAVO: flagged absent; matching refreshed the others.
    Call ImportRoster(Array("ALPHA ONE|IT2|11111|" & later, "CHARLIE THREE|IT2|11111|" & soon), True)
    Check DCount("*", "CommandMember") = 3, "Matching created duplicate profiles"
    Check Departures("BRAVO TWO", "Pending", "Absent from roster") = 1 And Departures("CHARLIE THREE", "Pending") = 1, "Absent member not flagged, or PRD departure duplicated"

    ' A partial roster flags no one as missing.
    Call ImportRoster(Array("ALPHA ONE|IT2|11111|" & later), False)
    Check Departures("CHARLIE THREE", "Pending", "Absent from roster") = 0 And DCount("*", "MemberDeparture") = 2, "Partial roster flagged missing members"

    ' BRAVO back on a complete roster: Returned. A promotion updates rank only when chosen.
    Call ImportRoster(Array("ALPHA ONE|IT1|11111|" & later, "BRAVO TWO|IT1|11111|" & later, "CHARLIE THREE|IT2|11111|" & soon), True, "BRAVO TWO")
    Check Departures("BRAVO TWO", "Returned") = 1 And Departures("BRAVO TWO", "Pending") = 0, "Returned member still pending"
    Check DLookup("RankRate", "CommandMember", "FullName='BRAVO TWO'") = "IT1" And DLookup("RankRate", "CommandMember", "FullName='ALPHA ONE'") = "IT2", "Rank update ignored the coordinator's choice"

    ' Confirm needs a date; Dismiss needs a reason; both keep the history.
    id = DLookup("DepartureID", "MemberDeparture", "Basis='PRD' AND DepartureState='Pending'")
    Check ResolveRefused(id, "Confirm", Null, "") And ResolveRefused(id, "Dismiss", Null, ""), "Resolve accepted missing date or reason"
    Check PendingDepartureCount() = 1 And InStr(DepartureRows(), "CHARLIE THREE") > 0, "Departure list wrong"
    ResolveDeparture id, DLookup("VersionCounter", "MemberDeparture", "DepartureID=" & id), "Confirm", DateValue(soon), "Orders received"
    Check DLookup("DepartureState", "MemberDeparture", "DepartureID=" & id) = "Confirmed" And DLookup("ConfirmedDate", "MemberDeparture", "DepartureID=" & id) = DateValue(soon), "Confirm not recorded"
    ' My Work lists pending departures only; the box adds confirmed, dismissed and returned.
    Check PendingDepartureCount() = 0 And InStr(DepartureRows(), "CHARLIE THREE") = 0 And InStr(DepartureRows(True), "CHARLIE THREE") > 0 And InStr(DepartureRows(True), "BRAVO TWO") > 0, "Open and all-history lists wrong"
    Check ResolveRefused(id, "Dismiss", Null, "Changed mind"), "A confirmed departure was dismissed"

    ' Departed in the member profile: a past detachment date hides the member; clearing it dismisses.
    Dim charlie As Long, alpha As Long
    charlie = DLookup("MemberID", "CommandMember", "FullName='CHARLIE THREE'"): alpha = DLookup("MemberID", "CommandMember", "FullName='ALPHA ONE'")
    Check ConfirmedDeparture(charlie)(1) = DateValue(soon) And DCount("*", "CommandMember", DepartedMemberSQL() & " AND MemberID=" & charlie) = 0, "A future detachment hid the member"
    SetMemberDeparted charlie, True, DateAdd("d", -1, Date)
    Check DLookup("ConfirmedDate", "MemberDeparture", "DepartureID=" & id) = DateAdd("d", -1, Date) And DCount("*", "CommandMember", DepartedMemberSQL() & " AND MemberID=" & charlie) = 1, "Profile date did not confirm the open departure"
    SetMemberDeparted alpha, True, DateAdd("d", -10, Date)
    Check Departures("ALPHA ONE", "Confirmed", "Member profile") = 1 And DCount("*", "CommandMember", DepartedMemberSQL() & " AND MemberID=" & alpha) = 1, "Profile departure not recorded"
    SetMemberDeparted alpha, True, DateAdd("d", -10, Date)
    Check Departures("ALPHA ONE", "Confirmed") = 1, "Saving the profile again added a departure"
    SetMemberDeparted alpha, False, Null
    Check Departures("ALPHA ONE", "Dismissed", "Member profile") = 1 And IsNull(ConfirmedDeparture(alpha)) And DCount("*", "CommandMember", DepartedMemberSQL() & " AND MemberID=" & alpha) = 0, "Clearing Departed did not dismiss"
    ' No periodic report is due after a member's confirmed detachment date.
    Dim item As Variant
    For Each item In ReportsDueItems(DateAdd("d", 60, Date))
        Check Not (item(0) = charlie And item(3) = "Periodic" And item(5) > DateAdd("d", -1, Date)), "Periodic report due after detachment"
    Next

    ' A skipped possible name change keeps its member off the missing list, with no PRD.
    Dim latest As Long
    Call ImportRoster(Array("DELTA FOUR|IT2|22222|" & later, "ECHO FIVE|IT2|22222|" & later), True)
    latest = ImportRoster(Array("FOUR, DEB|IT2|22222|" & soon), True)
    Check DCount("*", "CommandMember", "FullName='FOUR, DEB'") = 0, "Possible name change created a profile"
    Check Departures("ECHO FIVE", "Pending", "Absent from roster") = 1 And Departures("DELTA FOUR", "Pending") = 0, "Possible name change flagged its member"
    Check DCount("*", "RosterPresence", "RosterImportID=" & latest & " AND MemberID=" & DLookup("MemberID", "CommandMember", "FullName='DELTA FOUR'") & " AND Len(Nz(PRD,''))=0") = 1, "Skipped row's possible member not present, or given its PRD"

    ' A member entered by hand matches a roster row written in report format.
    Dim quinn As Long, path As String
    quinn = SaveDirectoryMember(0, 0, "Quinn Synthname", "SYNTHNAME, QUINN", "IT2", "")
    path = WriteRoster(Array("SYNTHNAME, QUINN|IT2|11111|" & later))
    Call RUADLoad(path): Call RUADSuggest: Kill path
    Check RUADRow(1)("Suggested") = quinn, "Roster name in report format did not match the member"
    TestRoster = "PASS: " & checks & " roster snapshot, departure, matching and rank assertions": Exit Function
Failed:
    TestRoster = "FAIL after " & checks & ": " & Err.Number & " " & Err.Description
End Function

'MNA workbooks written by test-roster.ps1: mna-1 (2 Apr 2025), mna-2 (5 May 2025:
'SYNALPHA renamed, SYNBRAVO gone) and mna-3 (1 Mar 2025, older than both).
Public Function TestMNARoster(ByVal folder As String) As String
    Dim first As Long, imports As Long, summary As String
    On Error GoTo Failed
    checks = 0
    ConfigureWorkspace "SYNTHETIC MNA ROSTER", "Coordinator"
    Check RUADLoad(folder & "\mna-1.xlsx") = 6, "MNA billet rows not read"
    summary = RUADSourceSummary()
    Check InStr(summary, "dated 2025-04-02") > 0 And InStr(summary, "UIC 99999") > 0 And InStr(summary, "pulled by ITC SYNTHETIC PULLER") > 0 And InStr(summary, "000-0000") = 0, "MNA header or POC wrong: " & summary
    Check RUADRow(3)("Vacant") And RUADRow(1)("Data")("PRD") = "2040-12" And RUADRow(1)("Data")("DESG") = "IT2" And RUADRow(1)("DoDID") = "9000000001", "Enlisted row wrong"
    Check RUADRow(4)("Data")("UIC") = "99999" And RUADRow(4)("Data")("UMUIC") = "77777" And RUADRow(5)("Data")("SELRES TYPE") = "IAP", "CAO or IAP row wrong"
    Check RUADRow(6)("Data")("E/O") = "Officer" And RUADRow(6)("Data")("DESG") = "1815H" And RUADRow(6)("Data")("RATE/RANK") = "", "Officer row wrong"

    ' First complete MNA roster: dated snapshot, formatted report names, PRD window.
    imports = DCount("*", "RosterImport")
    first = ImportPath(folder & "\mna-1.xlsx", True)
    Check DLookup("SourceFormat", "RosterImport", "RosterImportID=" & first) = "MNA" And DLookup("AsOfDate", "RosterImport", "RosterImportID=" & first) = #4/2/2025#, "MNA snapshot format or date wrong"
    Check DLookup("ScopeUICs", "RosterImport", "RosterImportID=" & first) = "|99999|" And DCount("*", "RosterPresence", "RosterImportID=" & first) = 5, "MNA snapshot scope wrong"
    Check DLookup("ReportName", "CommandMember", "FullName='SYNALPHA JOHN QUINCY'") = "SYNALPHA, JOHN Q" And DLookup("ReportName", "CommandMember", "FullName='SYNBRAVO MARK ALLEN JR'") = "SYNBRAVO, MARK A JR", "MNA report names wrong"
    Check DLookup("RankRate", "CommandMember", "FullName='SYNCHARLIE PAUL'") = "ITC" And Nz(DLookup("RankRate", "CommandMember", "FullName='SYNECHO RUTH ANN'"), "") = "", "MNA rate or officer rank wrong"
    ' An officer without a rank takes it from their latest report.
    Dim officer As Long, officerReport As Long
    officer = DLookup("MemberID", "CommandMember", "FullName='SYNECHO RUTH ANN'")
    officerReport = CommitDraft(0, "FITREP", "Officer rank", "RANK FIXTURE OFFICER", #1/1/2026#, #6/30/2026#, "")
    CurrentDb.Execute "UPDATE Report SET RankRate='LCDR' WHERE ReportID=" & officerReport, dbFailOnError
    CurrentDb.Execute "UPDATE MemberReport SET MemberID=" & officer & ",MatchState='Confirmed' WHERE ReportID=" & officerReport, dbFailOnError
    Check FillRankFromLatestReport(officer) And DLookup("RankRate", "CommandMember", "MemberID=" & officer) = "LCDR", "Officer rank not taken from the latest report"
    Check Not FillRankFromLatestReport(officer), "A profile rank was replaced"
    Check Departures("SYNCHARLIE PAUL", "Pending", "PRD") = 1 And Departures("SYNALPHA JOHN QUINCY", "Pending") = 0, "MNA PRD window wrong"
    ' Cross-assigned out (we are the TRUIC, another unit the UMUIC): no reports due.
    ' Cross-assigned in (UMUIC here) and IAP (no UMUIC) members stay.
    Dim crossOut As Long, item As Variant, charlie As Long
    charlie = DLookup("MemberID", "CommandMember", "FullName='SYNCHARLIE PAUL'")
    Check RUADCrossAssignedOut(DLookup("RUADData", "CommandMember", "MemberID=" & charlie)), "CAO member not recognized"
    Check Not RUADCrossAssignedOut(DLookup("RUADData", "CommandMember", "FullName='SYNBRAVO MARK ALLEN JR'")) And Not RUADCrossAssignedOut(DLookup("RUADData", "CommandMember", "FullName='SYNDELTA ANNE MARIE'")) And Not RUADCrossAssignedOut(Null), "CAI or IAP member taken for CAO"
    For Each item In ReportsDueItems(#4/2/2025#, , crossOut)
        Check item(0) <> charlie, "CAO member listed in Reports due"
    Next
    Check crossOut = 1, "CAO count wrong: " & crossOut

    ' A renamed member matches by DoD ID; a missing one is flagged.
    Call RUADLoad(folder & "\mna-2.xlsx"): Call RUADSuggest
    Check RUADRow(1)("Suggested") = DLookup("MemberID", "CommandMember", "FullName='SYNALPHA JOHN QUINCY'"), "DoD ID did not match the renamed member"
    Call ImportPath(folder & "\mna-2.xlsx", True)
    Check DCount("*", "CommandMember", "FullName Like 'SYN*'") = 5, "Renamed MNA member duplicated"
    Check Departures("SYNBRAVO MARK ALLEN JR", "Pending", "Absent from roster") = 1 And Departures("SYNDELTA ANNE MARIE", "Pending") = 0, "Absent MNA member not flagged"

    ' An older roster cannot be recorded as complete.
    Check ImportRefused(folder & "\mna-3.xlsx") And DCount("*", "RosterImport") = imports + 2, "Older complete roster accepted"
    ' Possible name change: same surname and first initial, for a member no other row matched.
    Dim bravo As Long
    bravo = DLookup("MemberID", "CommandMember", "FullName='SYNBRAVO MARK ALLEN JR'")
    Call RUADLoad(folder & "\mna-2.xlsx"): RUADRow(1)("DoDID") = ""
    RUADRow(1)("Data")("NAME") = "SYNBRAVO MICHAEL": Call RUADSuggest
    Check RUADRow(1)("Ambiguous") And RUADRow(1)("NameMatch") = "|" & bravo & "|" And RUADRosterSurnameKey("SYNBRAVO MICHAEL") = "SYNBRAVO, M", "MNA possible name change not found: " & RUADRow(1)("NameMatch")
    RUADRow(1)("Data")("NAME") = "SYNBRAVO PETER": Call RUADSuggest
    Check Not RUADRow(1)("Ambiguous") And RUADRow(1)("NameMatch") = "", "A different first initial offered a member"
    RUADRow(1)("Data")("NAME") = "SYNDELTA ALICE": Call RUADSuggest
    Check Not RUADRow(1)("Ambiguous") And RUADRow(4)("Suggested") = DLookup("MemberID", "CommandMember", "FullName='SYNDELTA ANNE MARIE'"), "A member matched by another row offered"
    TestMNARoster = "PASS: " & checks & " MNA roster read, snapshot, DoD ID matching and departure assertions": Exit Function
Failed:
    TestMNARoster = "FAIL after " & checks & ": " & Err.Number & " " & Err.Description
End Function

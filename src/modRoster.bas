Attribute VB_Name = "modRoster"
Option Compare Binary
Option Explicit
'F02: each roster import is a dated snapshot of who was on it. A member missing
'from a newer complete roster for their UIC, or whose PRD is inside the lead
'window, becomes a pending departure for the coordinator to confirm or dismiss.
'Nothing is archived or deleted automatically.
Public Const DEPARTURE_LEAD_DAYS As Long = 90

'A roster PRD as a date: yyyy-mm-dd, mm/dd/yyyy, yyyymmdd, yyyy-mm, yyyymm,
'mm/yyyy, mmyy, dd-Mon-yy or dd-Mon-yyyy (NRRM's spreadsheet display, such as
'31-Dec-30), a spreadsheet date serial (47848) or a value that is already a date.
'A month-only PRD means the last day of that month. Null when it cannot be read.
Public Function RosterPRDDate(ByVal text As Variant) As Variant
    Dim t As String, parts As Variant, y As Long, m As Long, d As Long
    RosterPRDDate = Null
    If VarType(text) = vbDate Then RosterPRDDate = DateValue(text): Exit Function
    t = Trim$(Nz(text, ""))
    If Len(t) = 0 Then Exit Function
    t = Replace(Replace(Replace(t, ".", "-"), "/", "-"), " ", "-")
    'Spreadsheet date serial: 1 is 31 Dec 1899 in Excel's 1900 date system; 36526 is 1 Jan 2000.
    If t Like "#####" Then
        If Val(t) >= 36526 And Val(t) <= 109574 Then RosterPRDDate = DateSerial(1899, 12, 30) + Val(t)
        Exit Function
    End If
    If t Like "#-???-##" Or t Like "##-???-##" Or t Like "#-???-####" Or t Like "##-???-####" Then
        parts = Split(t, "-")
        m = (InStr(1, "JANFEBMARAPRMAYJUNJULAUGSEPOCTNOVDEC", UCase$(parts(1)), vbBinaryCompare) + 2) / 3
        If m < 1 Or (InStr(1, "JANFEBMARAPRMAYJUNJULAUGSEPOCTNOVDEC", UCase$(parts(1)), vbBinaryCompare) - 1) Mod 3 <> 0 Then Exit Function
        d = Val(parts(0)): y = Val(parts(2)): If Len(parts(2)) = 2 Then y = 2000 + y
        If d < 1 Or d > Day(DateSerial(y, m + 1, 0)) Then Exit Function
        RosterPRDDate = DateSerial(y, m, d): Exit Function
    End If
    If t Like "####-##-##" Then
        y = Val(Left$(t, 4)): m = Val(Mid$(t, 6, 2)): d = Val(Right$(t, 2))
    ElseIf t Like "##-##-####" Or t Like "#-##-####" Or t Like "##-#-####" Or t Like "#-#-####" Then
        parts = Split(t, "-"): m = Val(parts(0)): d = Val(parts(1)): y = Val(parts(2))
    ElseIf t Like "########" Then
        y = Val(Left$(t, 4)): m = Val(Mid$(t, 5, 2)): d = Val(Right$(t, 2))
    ElseIf t Like "####-##" Or t Like "####-#" Then
        parts = Split(t, "-"): y = Val(parts(0)): m = Val(parts(1))
    ElseIf t Like "######" Then
        y = Val(Left$(t, 4)): m = Val(Right$(t, 2))
    ElseIf t Like "##-####" Or t Like "#-####" Then
        parts = Split(t, "-"): m = Val(parts(0)): y = Val(parts(1))
    ElseIf t Like "####" Then
        m = Val(Left$(t, 2)): y = 2000 + Val(Right$(t, 2))
    Else
        Exit Function
    End If
    If y < 1900 Or y > 2200 Or m < 1 Or m > 12 Then Exit Function
    If d = 0 Then
        RosterPRDDate = DateSerial(y, m + 1, 0)
    Else
        If d > Day(DateSerial(y, m + 1, 0)) Then Exit Function
        RosterPRDDate = DateSerial(y, m, d)
    End If
End Function

'Record one roster import and who was on it, then flag departures. Runs inside
'the caller's import transaction. present maps MemberID -> Array(UIC, PRD, rank).
Public Function RecordRosterImport(ByVal db As DAO.Database, ByVal sourceFormat As String, ByVal sourceName As String, ByVal sourceHash As String, ByVal scopeUICs As String, ByVal complete As Boolean, ByVal rosterRows As Long, ByVal present As Object, Optional ByVal asOf As Variant) As Long
    Dim r As DAO.Recordset, id As Long, key As Variant, item As Variant, uic As Variant, newest As Variant
    'A roster dated before the last complete one for its UIC would flag the wrong
    'people as missing, so it can be recorded only as a partial roster.
    If Not IsDate(asOf) Then asOf = Date
    If complete Then
        For Each uic In Split(Mid$(scopeUICs, 2), "|")
            If Len(uic) > 0 Then
                newest = MajorScalar("SELECT Max(AsOfDate) FROM RosterImport WHERE IsComplete=True AND ScopeUICs Like " & QuoteSQL("*|" & uic & "|*"))
                If Not IsNull(newest) Then
                    If CDate(newest) > CDate(asOf) Then Err.Raise vbObjectError + 9710, "modRoster.RecordRosterImport", "A newer complete roster for UIC " & uic & " (" & Format$(newest, "yyyy-mm-dd") & ") is already recorded. Import this one without This is the complete roster."
                End If
            End If
        Next
    End If
    Set r = db.OpenRecordset("RosterImport", dbOpenDynaset, dbAppendOnly)
    r.AddNew: r!ImportGuid = NewIdentity(): r!SourceFormat = sourceFormat: r!SourceName = Left$(sourceName, 255): r!SourceHash = sourceHash
    r!AsOfDate = asOf: r!ScopeUICs = scopeUICs: r!IsComplete = complete: r!RosterRows = rosterRows
    r!ImportedBy = MajorAuthor(): r!ImportedAt = Now()
    r.Update: r.Bookmark = r.LastModified: id = r!RosterImportID: r.Close
    Set r = db.OpenRecordset("RosterPresence", dbOpenDynaset, dbAppendOnly)
    For Each key In present.Keys
        item = present(key)
        r.AddNew: r!RosterImportID = id: r!MemberID = CLng(key): r!UIC = Left$(item(0), 12): r!PRD = Left$(item(1), 20): r!RosterRank = Left$(item(2), 12): r.Update
    Next
    r.Close
    DetectDepartures db, id
    RecordRosterImport = id
End Function

Private Function OpenDeparture(ByVal db As DAO.Database, ByVal memberID As Long) As Variant
    OpenDeparture = Null
    Dim r As DAO.Recordset
    Set r = db.OpenRecordset("SELECT DepartureID FROM MemberDeparture WHERE MemberID=" & memberID & " AND DepartureState In ('Pending','Confirmed') ORDER BY DepartureID DESC", dbOpenSnapshot)
    If Not r.EOF Then OpenDeparture = r!DepartureID
    r.Close
End Function

Private Sub AddDeparture(ByVal db As DAO.Database, ByVal memberID As Long, ByVal basis As String, ByVal importID As Long, ByVal prd As Variant)
    Dim r As DAO.Recordset
    Set r = db.OpenRecordset("MemberDeparture", dbOpenDynaset, dbAppendOnly)
    r.AddNew: r!MemberID = memberID: r!Basis = basis: r!RosterImportID = importID: r!PRD = prd: r!ExpectedDate = prd
    r!DepartureState = "Pending": r!CreatedBy = MajorAuthor(): r!CreatedAt = Now(): r!VersionCounter = 1
    r.Update: r.Close
End Sub

'Absent from a complete roster: present in the last earlier complete roster for the
'same UIC, active, and missing now. Back on the roster: an open absence is marked
'Returned. PRD: a readable PRD inside the lead window opens (or updates) a PRD
'departure.
Private Sub DetectDepartures(ByVal db As DAO.Database, ByVal importID As Long)
    Dim snapshot As DAO.Recordset, r As DAO.Recordset, complete As Boolean, scope As String, uic As Variant, previous As Variant, prd As Variant, openID As Variant
    Set snapshot = db.OpenRecordset("SELECT * FROM RosterImport WHERE RosterImportID=" & importID, dbOpenSnapshot)
    complete = Nz(snapshot!IsComplete, False): scope = Nz(snapshot!ScopeUICs, ""): snapshot.Close
    db.Execute "UPDATE MemberDeparture SET DepartureState='Returned',ResolvedBy=" & MajorAuthor() & ",ResolvedAt=Now(),Reason='Back on the roster imported " & Format$(Date, "yyyy-mm-dd") & "',VersionCounter=VersionCounter+1 WHERE DepartureState='Pending' AND Basis='Absent from roster' AND MemberID In (SELECT MemberID FROM RosterPresence WHERE RosterImportID=" & importID & ")", dbFailOnError
    If complete Then
        For Each uic In Split(Mid$(scope, 2), "|")
            If Len(uic) > 0 Then
                previous = MajorScalar("SELECT Max(RosterImportID) FROM RosterImport WHERE IsComplete=True AND RosterImportID<" & importID & " AND ScopeUICs Like " & QuoteSQL("*|" & uic & "|*"))
                If Not IsNull(previous) Then
                    Set r = db.OpenRecordset("SELECT p.MemberID FROM RosterPresence AS p INNER JOIN CommandMember AS c ON p.MemberID=c.MemberID WHERE p.RosterImportID=" & previous & " AND p.UIC=" & QuoteSQL(CStr(uic)) & " AND c.IsArchived=False AND p.MemberID Not In (SELECT MemberID FROM RosterPresence WHERE RosterImportID=" & importID & ")", dbOpenSnapshot)
                    Do While Not r.EOF
                        If IsNull(OpenDeparture(db, r!MemberID)) Then AddDeparture db, r!MemberID, "Absent from roster", importID, Null
                        r.MoveNext
                    Loop
                    r.Close
                End If
            End If
        Next
    End If
    Set r = db.OpenRecordset("SELECT MemberID,PRD FROM RosterPresence WHERE RosterImportID=" & importID, dbOpenSnapshot)
    Do While Not r.EOF
        prd = RosterPRDDate(r!PRD)
        If Not IsNull(prd) Then
            If prd <= DateAdd("d", DEPARTURE_LEAD_DAYS, Date) Then
                openID = OpenDeparture(db, r!MemberID)
                If IsNull(openID) Then
                    AddDeparture db, r!MemberID, "PRD", importID, prd
                Else
                    db.Execute "UPDATE MemberDeparture SET PRD=" & SQLDay(prd) & ",ExpectedDate=" & SQLDay(prd) & ",VersionCounter=VersionCounter+1 WHERE DepartureID=" & openID & " AND Basis='PRD' AND DepartureState='Pending' AND (PRD Is Null OR PRD<>" & SQLDay(prd) & ")", dbFailOnError
                End If
            End If
        End If
        r.MoveNext
    Loop
    r.Close
End Sub
Private Function SQLDay(ByVal value As Date) As String
    SQLDay = "#" & Format$(value, "yyyy-mm-dd") & "#"
End Function

'Confirm records the actual detachment date; Dismiss needs a reason (for example,
'still aboard and missing from that export). Both keep the history.
Public Sub ResolveDeparture(ByVal departureID As Long, ByVal expectedVersion As Long, ByVal outcome As String, ByVal detachDate As Variant, ByVal reason As String)
    Dim r As DAO.Recordset, operation As Long
    If outcome <> "Confirm" And outcome <> "Dismiss" Then Err.Raise vbObjectError + 9701, "modRoster.ResolveDeparture", "Choose Confirm or Dismiss."
    If outcome = "Confirm" And Not IsDate(detachDate) Then Err.Raise vbObjectError + 9702, "modRoster.ResolveDeparture", "Enter the detachment date to confirm the departure."
    If outcome = "Dismiss" And Len(Trim$(reason)) = 0 Then Err.Raise vbObjectError + 9703, "modRoster.ResolveDeparture", "Say why the member is not departing."
    Set r = CurrentDb.OpenRecordset("SELECT * FROM MemberDeparture WHERE DepartureID=" & departureID, dbOpenDynaset)
    If r.EOF Then r.Close: Err.Raise vbObjectError + 9704, "modRoster.ResolveDeparture", "Departure no longer exists."
    'Lock the row before checking its version, so a save another session is finishing is seen.
    r.Edit
    If r!VersionCounter <> expectedVersion Then r.Close: Err.Raise vbObjectError + 9705, "modRoster.ResolveDeparture", "This departure changed. Refresh and try again."
    If r!DepartureState <> "Pending" And Not (r!DepartureState = "Confirmed" And outcome = "Confirm") Then r.Close: Err.Raise vbObjectError + 9706, "modRoster.ResolveDeparture", "Only a pending departure can be resolved."
    operation = BeginOperation(outcome & " departure", "Departure " & departureID & ", member " & r!MemberID)
    If outcome = "Confirm" Then
        r!DepartureState = "Confirmed": r!ConfirmedDate = DateValue(detachDate): r!ExpectedDate = DateValue(detachDate)
    Else
        r!DepartureState = "Dismissed"
    End If
    If Len(Trim$(reason)) > 0 Then r!Reason = Left$(reason, 255)
    r!ResolvedBy = MajorAuthor(): r!ResolvedAt = Now(): r!VersionCounter = r!VersionCounter + 1
    r.Update: r.Close
    FinishOperation operation, "Completed", "Departure " & LCase$(outcome) & "ed; the member profile is unchanged."
End Sub

'The member's confirmed departure as Array(DepartureID, ConfirmedDate), or Null.
Public Function ConfirmedDeparture(ByVal memberID As Long) As Variant
    Dim r As DAO.Recordset
    ConfirmedDeparture = Null
    Set r = CurrentDb.OpenRecordset("SELECT DepartureID,ConfirmedDate FROM MemberDeparture WHERE MemberID=" & memberID & " AND DepartureState='Confirmed' ORDER BY DepartureID DESC", dbOpenSnapshot)
    If Not r.EOF Then ConfirmedDeparture = Array(CLng(r!DepartureID), r!ConfirmedDate.Value)
    r.Close
End Function
'Departed: a confirmed detachment date on or before today. A SQL condition on
'CommandMember.MemberID, for lists that hide departed members.
Public Function DepartedMemberSQL() As String
    DepartedMemberSQL = "MemberID In (SELECT MemberID FROM MemberDeparture WHERE DepartureState='Confirmed' AND ConfirmedDate<=Date())"
End Function
'The Departed box in the member profile. Ticked: confirm the open departure, or
'record a confirmed one, with the detachment date. Cleared: a confirmed departure
'is dismissed. Both keep the history and are journaled.
Public Sub SetMemberDeparted(ByVal memberID As Long, ByVal departed As Boolean, ByVal detachDate As Variant)
    Dim r As DAO.Recordset, operation As Long, id As Long
    If departed And Not IsDate(detachDate) Then Err.Raise vbObjectError + 9707, "modRoster.SetMemberDeparted", "Enter the detachment date for a departed member."
    Set r = CurrentDb.OpenRecordset("SELECT DepartureID,DepartureState,ConfirmedDate,VersionCounter FROM MemberDeparture WHERE MemberID=" & memberID & " AND DepartureState In ('Pending','Confirmed') ORDER BY DepartureID DESC", dbOpenSnapshot)
    If departed Then
        If r.EOF Then
            r.Close
            operation = BeginOperation("Confirm departure", "Member " & memberID & ", marked departed in the member profile")
            Set r = CurrentDb.OpenRecordset("MemberDeparture", dbOpenDynaset, dbAppendOnly)
            r.AddNew: r!MemberID = memberID: r!Basis = "Member profile": r!ExpectedDate = DateValue(detachDate): r!ConfirmedDate = DateValue(detachDate)
            r!DepartureState = "Confirmed": r!Reason = "Marked departed in the member profile": r!CreatedBy = MajorAuthor(): r!CreatedAt = Now()
            r!ResolvedBy = MajorAuthor(): r!ResolvedAt = Now(): r!VersionCounter = 1
            r.Update: r.Close
            FinishOperation operation, "Completed", "Departure confirmed from the member profile."
            Exit Sub
        End If
        If r!DepartureState = "Pending" Or Nz(r!ConfirmedDate, #1/1/1900#) <> DateValue(detachDate) Then
            id = r!DepartureID: operation = r!VersionCounter: r.Close
            ResolveDeparture id, operation, "Confirm", detachDate, "Marked departed in the member profile"
            Exit Sub
        End If
    ElseIf Not r.EOF Then
        If r!DepartureState = "Confirmed" Then
            id = r!DepartureID: r.Close
            operation = BeginOperation("Dismiss departure", "Departure " & id & ", member " & memberID & ", Departed cleared in the member profile")
            CurrentDb.Execute "UPDATE MemberDeparture SET DepartureState='Dismissed',Reason='Departed cleared in the member profile',ResolvedBy=" & MajorAuthor() & ",ResolvedAt=Now(),VersionCounter=VersionCounter+1 WHERE DepartureID=" & id & " AND DepartureState='Confirmed'", dbFailOnError
            FinishOperation operation, "Completed", "Departure dismissed from the member profile."
            Exit Sub
        End If
    End If
    r.Close
End Sub

'My Work list rows: id; member; rate; basis; expected date; state; detected.
'Pending departures only, unless includeAll also lists confirmed, dismissed and
'returned ones.
Public Function DepartureRows(Optional ByVal includeAll As Boolean = False) As String
    Dim r As DAO.Recordset, rows As String, sql As String
    sql = "SELECT d.DepartureID,UXIdentity(c.ReportName,c.FullName) AS ListName,c.RankRate,d.Basis,d.ExpectedDate,d.DepartureState,d.CreatedAt FROM MemberDeparture AS d INNER JOIN CommandMember AS c ON d.MemberID=c.MemberID WHERE c.IsArchived=False"
    If Not includeAll Then sql = sql & " AND d.DepartureState='Pending'"
    Set r = CurrentDb.OpenRecordset(sql & " ORDER BY d.ExpectedDate,UXIdentity(c.ReportName,c.FullName)", dbOpenSnapshot)
    Do While Not r.EOF
        If rows <> "" Then rows = rows & ";"
        rows = rows & r!DepartureID & ";" & UXListCell(r!ListName) & ";" & UXListCell(Nz(r!RankRate, "")) & ";" & UXListCell(r!Basis) & ";" & UXListCell(IIf(IsNull(r!ExpectedDate), "Date unknown", Format$(Nz(r!ExpectedDate, Date), "yyyy-mm-dd"))) & ";" & UXListCell(r!DepartureState) & ";" & UXListCell(Format$(r!CreatedAt, "yyyy-mm-dd"))
        r.MoveNext
    Loop
    r.Close
    DepartureRows = rows
End Function
Public Function PendingDepartureCount() As Long
    PendingDepartureCount = Nz(MajorScalar("SELECT Count(*) FROM MemberDeparture AS d INNER JOIN CommandMember AS c ON d.MemberID=c.MemberID WHERE c.IsArchived=False AND d.DepartureState='Pending'"), 0)
End Function

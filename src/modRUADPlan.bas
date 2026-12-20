Attribute VB_Name = "modRUADPlan"
Option Explicit
'What each roster row would do, for the import window and for Preview. RUADPlanRow sets
'what Apply saves (Version, Name, Rank, ReportName, SSN, SourceKind, Values) and what the
'window shows (Result, Changes, Hand, MatchedName, Detail).

'Row problems Apply skips: a name Create new cannot use, two rows on one member, a missing
'or long name, a name some member already has with no member chosen, or a possible name
'change. Returns the rows whose problem changed.
Public Function RUADCheckRows() As Collection
    Dim taken As Object, creates As Object, refreshes As Object, r As DAO.Recordset, i As Long, row As Object, name As String, problem As String
    Set RUADCheckRows = New Collection
    Set taken = CreateObject("Scripting.Dictionary"): taken.CompareMode = vbTextCompare
    Set creates = CreateObject("Scripting.Dictionary"): creates.CompareMode = vbTextCompare
    Set refreshes = CreateObject("Scripting.Dictionary")
    Set r = CurrentDb.OpenRecordset("SELECT FullName FROM CommandMember", dbOpenSnapshot)
    Do While Not r.EOF: taken(CStr(Nz(r!FullName.Value, ""))) = True: r.MoveNext: Loop
    r.Close
    For i = 1 To RUADCount()
        Set row = RUADRow(i): name = CStr(row("Data")("NAME"))
        If row("Action") = "Create new" Then creates(name) = creates(name) + 1
        If row("Action") = "Refresh existing" Then refreshes(CStr(row("MemberID"))) = refreshes(CStr(row("MemberID"))) + 1
    Next
    For i = 1 To RUADCount()
        Set row = RUADRow(i): name = CStr(row("Data")("NAME")): problem = ""
        If row("Action") = "Skip" Then
            If row("Ambiguous") And Len(row("NameMatch")) > 0 Then
                problem = "New Sailor, or the same Sailor as " & RUADMemberLabels(row("NameMatch")) & "? If the same, choose them under Matched member; if not, choose Create new."
            ElseIf row("Ambiguous") Then
                problem = "More than one member could be this Sailor, or an archived member has this name. Choose the member, or choose Skip."
            End If
        ElseIf Len(name) = 0 Or Len(name) > 120 Then
            problem = "The roster name is blank or longer than 120 characters. Choose Skip."
        ElseIf row("Action") = "Create new" Then
            If taken.Exists(name) Then
                problem = "A member named " & name & " already exists. Choose that member, or choose Skip."
            ElseIf creates(name) > 1 Then
                problem = "Several roster rows would create " & name & ". Match each row to a member, or skip the repeats."
            End If
        ElseIf refreshes(CStr(row("MemberID"))) > 1 Then
            problem = "Another roster row also updates this member. Match each row to a different member, or skip one."
        End If
        If problem <> row("Problem") Then row("Problem") = problem: RUADCheckRows.Add i
    Next
End Function
'Plan every row.
Public Sub RUADPlanAll()
    Dim i As Long
    Call RUADCheckRows
    For i = 1 To RUADCount(): RUADPlanRow i: Next
End Sub
'Plan one changed row, and any other row whose problem the change set or cleared.
Public Sub RUADPlanChanged(ByVal index As Long)
    Dim i As Variant
    For Each i In RUADCheckRows()
        If i <> index Then RUADPlanRow CLng(i)
    Next
    RUADPlanRow index
End Sub
'A row Apply skips because it needs a choice.
Public Function RUADHeld(ByVal row As Object) As Boolean
    RUADHeld = (row("Result") = "Needs your choice")
End Function
'"DOE, JANE A (ET2)" for each member in an "|id|" list, joined by "or".
Public Function RUADMemberLabels(ByVal ids As String) As String
    Dim id As Variant, r As DAO.Recordset, label As String
    For Each id In Split(ids, "|")
        If Len(id) > 0 Then
            Set r = CurrentDb.OpenRecordset("SELECT FullName,ReportName,RankRate FROM CommandMember WHERE MemberID=" & CLng(id), dbOpenSnapshot)
            If Not r.EOF Then
                label = Nz(r!ReportName.Value, ""): If Len(label) = 0 Then label = Nz(r!FullName.Value, "")
                If Len(Nz(r!RankRate.Value, "")) > 0 Then label = label & " (" & r!RankRate & ")"
                RUADMemberLabels = RUADMemberLabels & IIf(Len(RUADMemberLabels) > 0, " or ", "") & label
            End If
            r.Close
        End If
    Next
End Function
Public Function RUADNeedsAttention(ByVal row As Object) As Boolean
    RUADNeedsAttention = (row("Result") = "Needs your choice" Or row("Result") = "Check name" Or row("Hand") > 0)
End Function
Public Function RUADResultCount(ByVal result As String) As Long
    Dim i As Long
    For i = 1 To RUADCount()
        If result = "attention" Then
            If RUADNeedsAttention(RUADRow(i)) Then RUADResultCount = RUADResultCount + 1
        ElseIf RUADRow(i)("Result") = result Then
            RUADResultCount = RUADResultCount + 1
        End If
    Next
End Function
Public Function RUADPlural(ByVal n As Long, ByVal one As String, ByVal many As String) As String
    RUADPlural = n & " " & IIf(n = 1, one, many)
End Function
Public Sub RUADPlanRow(ByVal index As Long)
    Dim row As Object, incoming As Object, values As Object, baseline As Object, r As DAO.Recordset, key As Variant, keep As Boolean, blank As Boolean, hand As Boolean
    Dim lines As String, changes As String, before As Variant, rosterRank As String, head As String, basis As String, count As Long, others As Long
    Set row = RUADRow(index): Set incoming = row("Data")
    row("Changes") = "": row("Hand") = 0&: row("MatchedName") = ""
    If row("Vacant") Then
        RUADFinish row, "Vacant billet", "Vacant billet: no one is created.": Exit Sub
    ElseIf Len(row("Problem")) > 0 Then
        If row("Ambiguous") And Len(row("NameMatch")) > 0 Then row("MatchedName") = "Same as " & RUADMemberLabels(row("NameMatch")) & "?"
        RUADFinish row, "Needs your choice", "Needs your choice: " & row("Problem"): Exit Sub
    ElseIf row("Action") = "Skip" Then
        head = "Skipped: nothing changes for this row."
        If row("Suggested") > 0 Then head = head & " " & Nz(DLookup("FullName", "CommandMember", "MemberID=" & CLng(row("Suggested"))), "") & " still counts as on this roster."
        RUADFinish row, "Skipped", head: Exit Sub
    End If
    If row("Action") = "Create new" Then
        Set values = RUADDecode(Null): Set baseline = CreateObject("Scripting.Dictionary")
        row("Version") = 0&: row("Name") = CStr(incoming("NAME")): row("Rank") = RUADRosterRank(incoming): row("ReportName") = RUADNewReportName(CStr(incoming("NAME")))
        If Len(row("ReportName")) > 27 Then row("ReportName") = ""
        row("SSN") = "": row("SourceKind") = "RUAD"
        head = "New Sailor: " & row("Name") & ". Rank/rate " & IIf(Len(row("Rank")) = 0, "not on the roster", row("Rank")) & "; report name " & IIf(Len(row("ReportName")) = 0, "to be entered", row("ReportName")) & "; SSN to be entered."
    Else
        Set r = CurrentDb.OpenRecordset("SELECT * FROM CommandMember WHERE MemberID=" & CLng(row("MemberID")), dbOpenSnapshot)
        If r.EOF Then
            head = "The matched member no longer exists. Choose another member, or Match again."
        ElseIf r!IsArchived Then
            head = "The matched member is archived. Choose an active member."
        Else
            Set values = RUADDecode(r!RUADData): Set baseline = RUADSourceValues(r!RUADData)
            row("Version") = CLng(r!VersionCounter): row("Name") = CStr(r!FullName): row("Rank") = CStr(Nz(r!RankRate.Value, "")): row("ReportName") = CStr(Nz(r!ReportName.Value, "")): row("SSN") = CStr(Nz(r!MemberSSN.Value, "")): row("SourceKind") = CStr(Nz(r!SourceKind.Value, "Manual"))
        End If
        r.Close: Set r = Nothing
        If Len(head) > 0 Then row("Problem") = head: RUADFinish row, "Needs your choice", "Needs your choice: " & head: Exit Sub
        row("MatchedName") = row("Name")
        rosterRank = RUADRosterRank(incoming)
        If row("UpdateRank") And Len(rosterRank) > 0 And rosterRank <> row("Rank") Then
            lines = lines & "Rate/rank: " & IIf(Len(row("Rank")) = 0, "(blank)", row("Rank")) & " -> " & rosterRank & vbCrLf
            changes = "Rate " & IIf(Len(row("Rank")) = 0, "(blank)", row("Rank")) & " -> " & rosterRank: row("Rank") = rosterRank
        ElseIf rosterRank <> row("Rank") And Len(rosterRank) > 0 Then
            lines = lines & "Rate/rank stays " & row("Rank") & "; the roster says " & rosterRank & ". Tick Update rank/rate to change it." & vbCrLf
        End If
    End If
    'Keep or replace each field exactly as Apply will.
    For Each key In RUADKeys()
        keep = False: blank = False: hand = False: before = values(key)
        If row("Action") = "Refresh existing" Then
            If key = "NAME" Then
                keep = True
            ElseIf Len(Trim$(CStr(incoming(key)))) = 0 And Len(Trim$(Nz(values(key), ""))) > 0 Then
                'A roster with no value (a blank cell, or a column its format lacks) never clears one.
                keep = True: blank = True
            ElseIf baseline.Exists(key) Then
                keep = Not SameFieldValue(values(key), baseline(key)) And Not SameFieldValue(values(key), incoming(key))
            Else
                keep = Len(Nz(values(key), "")) > 0 And Not SameFieldValue(values(key), incoming(key))
            End If
            If keep And key <> "NAME" And Not blank Then hand = True: keep = Not row("ReplaceManual")
        End If
        If Not keep Then values(key) = incoming(key)
        If key = "NAME" Then values(key) = row("Name")
        If row("Action") = "Refresh existing" And key <> "NAME" Then
            If hand Then
                lines = lines & key & ": you entered " & Nz(before, "") & "; the roster says " & incoming(key) & IIf(keep, "; kept.", "; will be replaced.") & vbCrLf
                If Not keep Then row("Hand") = row("Hand") + 1
            ElseIf StrComp(Nz(before, ""), Nz(values(key), ""), vbBinaryCompare) <> 0 Then
                lines = lines & key & ": " & IIf(Len(Nz(before, "")) = 0, "(blank)", before) & " -> " & values(key) & vbCrLf
            End If
            If StrComp(Nz(before, ""), Nz(values(key), ""), vbBinaryCompare) <> 0 Then
                count = count + 1
                If count <= 3 Then changes = changes & IIf(Len(changes) > 0, ", ", "") & key Else others = others + 1
            End If
        End If
    Next
    If others > 0 Then changes = changes & " +" & others
    If row.Exists("Values") Then row.Remove "Values"
    row.Add "Values", values
    If row("Action") = "Create new" Then
        row("Changes") = "New profile": RUADFinish row, "New Sailor", head: Exit Sub
    End If
    row("Changes") = changes
    basis = row("Basis"): If row("MemberID") <> row("Suggested") Then basis = "your choice"
    head = IIf(Len(changes) > 0, "Update ", "No change for ") & row("Name") & ", " & RUADBasisText(basis) & "."
    If basis <> "DoD ID" And Not RUADSameName(CStr(incoming("NAME")), row("Name"), row("ReportName")) Then
        head = head & vbCrLf & "Roster: " & incoming("NAME") & ". Profile: " & IIf(Len(row("ReportName")) > 0, row("ReportName"), row("Name")) & ". Name change or wrong match?"
        RUADFinish row, "Check name", head & vbCrLf & lines
    Else
        RUADFinish row, IIf(Len(changes) > 0, "Update", "No change"), head & vbCrLf & lines
    End If
End Sub
Private Function RUADBasisText(ByVal basis As String) As String
    Select Case basis
        Case "DoD ID": RUADBasisText = "matched by DoD ID"
        Case "roster name": RUADBasisText = "matched by the name from the last roster"
        Case "display name": RUADBasisText = "matched by name"
        Case "report-format name": RUADBasisText = "matched by name in report format"
        Case Else: RUADBasisText = "matched by you"
    End Select
End Function
'The roster name is the profile's, allowing for MNA's missing comma and report format.
Public Function RUADSameName(ByVal roster As String, ByVal fullName As String, ByVal reportName As String) As Boolean
    Dim key As String
    key = RUADReportKey(roster)
    RUADSameName = (StrComp(Trim$(roster), Trim$(fullName), vbTextCompare) = 0 Or key = NavyNameFormat(fullName))
    If Not RUADSameName And Len(reportName) > 0 Then RUADSameName = (key = NavyNameFormat(reportName))
End Function
Private Sub RUADFinish(ByVal row As Object, ByVal result As String, ByVal head As String)
    Dim key As Variant, text As String
    row("Result") = result
    If Right$(head, 2) = vbCrLf Then head = Left$(head, Len(head) - 2)
    text = head & vbCrLf & vbCrLf & "All roster fields" & vbCrLf
    For Each key In RUADKeys(): text = text & "  " & key & ": " & row("Data")(key) & vbCrLf: Next
    row("Detail") = text
End Sub

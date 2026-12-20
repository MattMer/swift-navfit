Attribute VB_Name = "modUXRUADImport"
Option Explicit
Private loading As Boolean, listNote As String
Public Function UXRUADImportOpen() As Boolean
    DoCmd.OpenForm "frmUXRUADImport"
    UXRUADImportOpen = True
End Function
Public Function UXRUADImportChoose() As Boolean
    Dim dialog As Object
    On Error GoTo Failed
    UXEnable Forms!frmUXRUADImport!cmdApply, False
    Set dialog = Application.FileDialog(3)
    dialog.Title = "Choose the command roster (NRRM RUAD CSV or MNA workbook)": dialog.AllowMultiSelect = False
    dialog.Filters.Clear: dialog.Filters.Add "NRRM RUAD CSV or MNA workbook", "*.csv;*.xlsx"
    If dialog.Show <> -1 Then Exit Function
    UXRUADImportChoose = UXRUADImportLoad(CStr(dialog.SelectedItems(1))): Exit Function
Failed:
    Forms!frmUXRUADImport!lblStatus.Caption = SwiftErrorText()
End Function
'Read a roster file and match its rows at once.
Public Function UXRUADImportLoad(ByVal path As String) As Boolean
    Dim f As Access.Form
    On Error GoTo Failed
    Set f = Forms!frmUXRUADImport: UXEnable f!cmdApply, False
    f!lstRows.RowSource = "": f!txtDetails = Null: f!txtPath = Null
    Call RUADLoad(path)
    f!txtPath = path
    f!chkCompleteRoster = False: RUADSetComplete False
    UXRUADImportLoad = UXRUADImportNew(): Exit Function
Failed:
    f!lblStatus.Caption = SwiftErrorText()
End Function
'List the rows; with the filter ticked, only those that need attention, plus keep.
Public Function UXRUADImportRows(Optional ByVal keep As Long = 0) As Boolean
    Dim f As Access.Form, i As Long, row As Object, label As String, text As String, item As String, only As Boolean, wanted As Long, shown As Long
    Set f = Forms!frmUXRUADImport: loading = True
    only = Nz(f!chkAttention, False)
    If only And RUADResultCount("attention") = 0 Then f!chkAttention = False: only = False
    For i = 1 To RUADCount()
        Set row = RUADRow(i)
        If Not only Or i = keep Or RUADNeedsAttention(row) Then
            label = IIf(row("Vacant"), "Vacant billet", CStr(row("Data")("NAME")))
            item = i & ";" & RUADListText(label) & ";" & RUADListText(RUADRosterRank(row("Data"))) & ";" & RUADListText(CStr(row("Result"))) & ";" & RUADListText(CStr(row("MatchedName"))) & ";" & RUADListText(CStr(row("Changes")))
            wanted = wanted + 1
            'A value list holds about 32,000 characters; leave room for sorting, which quotes every cell.
            If Len(text) + Len(item) < 30000 Then text = text & IIf(Len(text) > 0, ";", "") & item: shown = shown + 1
        End If
    Next
    f!lstRows.RowSource = text
    listNote = IIf(shown < wanted, " The list shows " & shown & " of " & wanted & " rows; tick Show only rows that need attention to narrow it.", "")
    If keep > 0 Then f!lstRows = keep
    loading = False: UXRUADImportRows = True
End Function
Private Function RUADListText(ByVal value As String) As String
    RUADListText = """" & Replace(Replace(Replace(value, """", """"""), vbCr, " "), vbLf, " ") & """"
End Function
Public Function UXRUADImportFilter() As Boolean
    Dim keep As Long
    If Not IsNull(Forms!frmUXRUADImport!lstRows) Then keep = CLng(Forms!frmUXRUADImport!lstRows)
    UXRUADImportFilter = UXRUADImportRows(keep)
End Function
Public Function UXRUADImportSelect() As Boolean
    Dim f As Access.Form, row As Object, data As Object
    If loading Then Exit Function
    Set f = Forms!frmUXRUADImport
    If IsNull(f!lstRows) Then Exit Function
    loading = True: Set row = RUADRow(CLng(f!lstRows)): Set data = row("Data")
    'A row waiting for a choice shows no action, so choosing Skip counts as a choice.
    f!cboAction = IIf(row("Ambiguous"), Null, row("Action")): f!cboMatch = IIf(row("MemberID") = 0, Null, row("MemberID")): f!chkReplaceManual = row("ReplaceManual")
    f!chkUpdateRank = row("UpdateRank"): UXEnable f!chkUpdateRank, (row("Action") = "Refresh existing")
    'A possible name change lists its members first, then members with the row's name.
    f!cboMatch.RowSource = "SELECT MemberID,FullName,RankRate FROM CommandMember WHERE IsArchived=False ORDER BY IIf(InStr(" & QuoteSQL(CStr(row("NameMatch"))) & ",'|' & MemberID & '|')>0,0,IIf(FullName=" & QuoteSQL(CStr(data("NAME"))) & ",1,2)),FullName,MemberID"
    f!cboMatch.Requery
    f!txtDetails = row("Detail"): UXEnable f!cboAction, Not row("Vacant"): UXEnable f!cboMatch, Not row("Vacant"): UXEnable f!chkReplaceManual, Not row("Vacant")
    loading = False: UXRUADImportSelect = True
End Function
'A control for the selected row changed. changed is "match" when a member was picked.
Public Function UXRUADImportSelection(Optional ByVal changed As String = "") As Boolean
    Dim f As Access.Form, selected As Long, action As String
    If loading Then Exit Function
    On Error GoTo Failed
    Set f = Forms!frmUXRUADImport: UXEnable f!cmdApply, False
    If IsNull(f!lstRows) Then Exit Function
    selected = CLng(f!lstRows)
    If changed = "match" And Nz(f!cboMatch, 0) > 0 Then f!cboAction = "Refresh existing"
    If IsNull(f!cboAction) Then f!lblStatus.Caption = "Choose an action for this row.": Exit Function
    action = f!cboAction
    If action = "Refresh existing" And Nz(f!cboMatch, 0) = 0 Then
        f!lblStatus.Caption = "Choose the existing member to match this row before previewing.": Exit Function
    End If
    If action <> "Refresh existing" Then f!cboMatch = Null
    'A row that becomes a refresh starts with both roster updates ticked.
    If action = "Refresh existing" And RUADRow(selected)("Action") <> "Refresh existing" Then f!chkReplaceManual = True: f!chkUpdateRank = True
    RUADChoose selected, action, Nz(f!cboMatch, 0), Nz(f!chkReplaceManual, False), Nz(f!chkUpdateRank, False)
    RUADPlanChanged selected
    Call UXRUADImportRows(selected): UXRUADImportSelect
    f!lblStatus.Caption = "Changed. Preview again before Apply." & UXRUADImportBlocked() & listNote
    UXRUADImportSelection = True: Exit Function
Failed:
    f!lblStatus.Caption = SwiftErrorText()
End Function
Private Function UXRUADImportCounts() As String
    Dim pair As Variant, n As Long
    For Each pair In Array("Update|to update|to update", "No change|unchanged|unchanged", "New Sailor|new Sailor|new Sailors", "Check name|to check by name|to check by name", "Needs your choice|needs your choice|need your choice", "Skipped|skipped|skipped", "Vacant billet|vacant billet|vacant billets")
        n = RUADResultCount(Split(pair, "|")(0))
        If n > 0 Then UXRUADImportCounts = UXRUADImportCounts & IIf(Len(UXRUADImportCounts) > 0, ",", "") & " " & RUADPlural(n, Split(pair, "|")(1), Split(pair, "|")(2))
    Next
End Function
Private Function UXRUADImportBlocked() As String
    Dim n As Long
    n = RUADResultCount("Needs your choice")
    If n > 0 Then UXRUADImportBlocked = " " & RUADPlural(n, "row needs", "rows need") & " your choice and will be skipped (Show only rows that need attention lists them)."
End Function
' Match every undecided row: refresh the one existing member it names, create a
' profile when no member has that name, and leave a name some member already has
' for an explicit choice. A refresh takes the roster's fields and rank/rate unless
' the row's boxes are cleared.
Public Function UXRUADImportNew() As Boolean
    Dim i As Long, row As Object, f As Access.Form
    On Error GoTo Failed
    Set f = Forms!frmUXRUADImport: UXEnable f!cmdApply, False
    Call RUADSuggest
    For i = 1 To RUADCount()
        Set row = RUADRow(i)
        If Not row("Vacant") And row("Action") = "Skip" And Not row("Decided") Then
            If row("Suggested") > 0 Then
                RUADChoose i, "Refresh existing", CLng(row("Suggested")), True, True
            ElseIf Not row("Ambiguous") Then
                RUADChoose i, "Create new", 0
            End If
        End If
    Next
    RUADPlanAll
    f!chkAttention = (RUADResultCount("attention") > 0)
    Call UXRUADImportRows: f!txtDetails = Null
    f!lblStatus.Caption = Trim$(RUADSourceSummary() & " " & RUADPlural(RUADCount(), "row", "rows") & ":" & UXRUADImportCounts() & ". Check the rows, then Preview." & listNote)
    UXRUADImportNew = True: Exit Function
Failed:
    Forms!frmUXRUADImport!lblStatus.Caption = SwiftErrorText()
End Function
Public Function UXRUADImportPreview() As Boolean
    Dim f As Access.Form, keep As Long, summary As String
    On Error GoTo Failed
    Set f = Forms!frmUXRUADImport: UXEnable f!cmdApply, False
    summary = RUADPreview()
    If Not IsNull(f!lstRows) Then keep = CLng(f!lstRows)
    If RUADResultCount("Needs your choice") > 0 Then f!chkAttention = True
    Call UXRUADImportRows(keep)
    If keep > 0 Then UXRUADImportSelect
    f!lblStatus.Caption = Trim$(UXRUADImportBlocked() & " " & summary & listNote)
    UXEnable f!cmdApply, True: UXRUADImportPreview = True
    Exit Function
Failed:
    f!lblStatus.Caption = SwiftErrorText()
End Function
Public Function UXRUADImportScope() As Boolean
    UXEnable Forms!frmUXRUADImport!cmdApply, False
    RUADSetComplete Nz(Forms!frmUXRUADImport!chkCompleteRoster, False)
    Forms!frmUXRUADImport!lblStatus.Caption = IIf(RUADComplete(), "Complete roster: members missing from it will be flagged as departing. ", "") & "Preview again before Apply."
    UXRUADImportScope = True
End Function
Public Function UXRUADImportApply() As Boolean
    Dim count As Long, held As Long
    On Error GoTo Failed
    UXEnable Forms!frmUXRUADImport!cmdApply, False
    count = RUADApply(): held = RUADResultCount("Needs your choice")
    Forms!frmUXRUADImport!lblStatus.Caption = "Results: " & RUADPlural(count, "profile", "profiles") & " applied" & IIf(held > 0, "; " & RUADPlural(held, "row that needs your choice was", "rows that need your choice were") & " skipped", "") & ". " & PendingDepartureCount() & " departures are waiting to be confirmed in My Work > Departures."
    If CurrentProject.AllForms("frmUXDirectory").IsLoaded Then UXDirectoryLoad
    UXRUADImportApply = True: Exit Function
Failed:
    Forms!frmUXRUADImport!lblStatus.Caption = SwiftErrorText()
End Function

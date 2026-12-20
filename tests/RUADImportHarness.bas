Attribute VB_Name = "RUADImportHarness"
Option Explicit
Private checks As Long
Private Sub Check(ByVal ok As Boolean, ByVal message As String)
    If Not ok Then Err.Raise vbObjectError + 7785, , message
    checks = checks + 1
End Sub
Private Sub WriteCSV(ByVal path As String, ByVal value As String)
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream"): stream.Type = 2: stream.Charset = "utf-8": stream.Open
    stream.WriteText value: stream.SaveToFile path, 2: stream.Close
End Sub
Private Function TryPreview() As Boolean
    On Error GoTo Rejected
    Dim result As String
    result = RUADPreview(): TryPreview = True
Rejected:
End Function
Private Function TryApply() As Boolean
    On Error GoTo Rejected
    Dim result As Long
    result = RUADApply(): TryApply = True
Rejected:
End Function
Private Function ApplyFailure() As String
    On Error GoTo Rejected
    Dim result As Long
    result = RUADApply(): Exit Function
Rejected:
    ApplyFailure = Err.Number & " " & Err.Description
End Function
'Part 1 display: match on load, Result values, change summary, attention filter, Apply gate.
Private Sub DisplayChecks(ByVal f As Access.Form, ByVal sample As String, ByVal text As String, ByVal path As String)
    Dim i As Long, row As Object, vacant As Long, twins As String, first As Long, bulk As String, lines As Variant, doe As Long, renamed As String
    ' Loading a file matches its rows at once.
    Check UXRUADImportLoad(sample), "Load and match"
    Check RUADRow(2)("Action") = "Refresh existing" And RUADRow(2)("Result") = "No change" And RUADRow(2)("Changes") = "" And RUADRow(2)("MatchedName") = "SYNTHETIC MEMBER 02", "Unchanged row on load: " & RUADRow(2)("Result")
    Check RUADRow(2)("Basis") = "roster name" And InStr(RUADRow(2)("Detail"), "No change for SYNTHETIC MEMBER 02, matched by the name from the last roster.") = 1, "Match basis shown: " & Left$(RUADRow(2)("Detail"), 80)
    For i = 1 To RUADCount()
        If RUADRow(i)("Result") = "Vacant billet" Then vacant = vacant + 1
    Next
    Check vacant = 6 And InStr(f!lblStatus.Caption, "6 vacant billets") > 0, "Vacant billets on load: " & f!lblStatus.Caption
    ' A rate change is listed in Changes and the detail.
    RUADRow(7)("Data")("DESG") = "IT1": RUADPlanChanged 7
    Check RUADRow(7)("Result") = "Update" And RUADRow(7)("Changes") = "Rate IT2 -> IT1, DESG" And InStr(RUADRow(7)("Detail"), "Rate/rank: IT2 -> IT1") > 0 And InStr(RUADRow(7)("Detail"), "DESG: IT2 -> IT1") > 0, "Change summary: " & RUADRow(7)("Changes")
    ' Skip on a matched row sticks, also through Match again.
    f!chkAttention = False: Call UXRUADImportRows
    f!lstRows = 1: UXRUADImportSelect: f!cboAction = "Skip"
    Check UXRUADImportSelection() And RUADRow(1)("Action") = "Skip" And RUADRow(1)("Result") = "Skipped" And Left$(f!txtDetails, 8) = "Skipped:", "Skip a matched row"
    Check UXRUADImportNew() And RUADRow(1)("Action") = "Skip", "Match again kept a chosen Skip"
    ' A member picked by hand whose name differs: Check name.
    first = RUADRow(1)("Suggested")
    f!chkAttention = False: Call UXRUADImportRows
    f!lstRows = 3: UXRUADImportSelect: f!cboMatch = first
    Check UXRUADImportSelection("match") And RUADRow(3)("Action") = "Refresh existing" And RUADRow(3)("Result") = "Check name", "Check name: " & RUADRow(3)("Result")
    Check InStr(f!txtDetails, "Roster: SYNTHETIC MEMBER 03. Profile: Manual report name. Name change or wrong match?") > 0 And InStr(f!txtDetails, "matched by you") > 0, "Check name detail refreshed: " & Left$(f!txtDetails, 120)
    ' A name several members share needs a choice; Apply skips the row.
    SaveDirectoryMember 0, 0, "Synthetic twin", "TWIN, SYNTHETIC", "IT2", ""
    SaveDirectoryMember 0, 0, "Synthetic twin", "TWIN, SYNTHETIC A", "IT2", ""
    twins = Environ$("TEMP") & "\Swift-RUAD-twins-" & NewIdentity() & ".csv"
    WriteCSV twins, Replace(text, "SYNTHETIC MEMBER 05", "Synthetic twin")
    Check UXRUADImportLoad(twins), "Load with a shared name"
    Check RUADRow(5)("Result") = "Needs your choice" And RUADRow(5)("Action") = "Skip" And f!chkAttention, "Shared name needs a choice"
    Check f!lstRows.ListCount = RUADResultCount("attention") And f!lstRows.ListCount < 10, "Filter lists rows that need attention: " & f!lstRows.ListCount
    Check UXRUADImportPreview() And f!cmdApply.Enabled And InStr(f!lblStatus.Caption, "1 row needs your choice and will be skipped") > 0, "Apply on with a row that needs a choice: " & f!lblStatus.Caption
    Check InStr(f!lblStatus.Caption, ", 1 needs your choice,") > 0, "Preview summary counts the row"
    Check UXRUADImportApply() And InStr(f!lblStatus.Caption, "1 row that needs your choice was skipped") > 0, "Apply reports the skipped row: " & f!lblStatus.Caption
    Check DCount("*", "CommandMember", "FullName='Synthetic twin'") = 2 And RUADRow(5)("Result") = "Needs your choice", "Skipped row saved nothing"
    Kill twins
    f!lstRows = 5: UXRUADImportSelect
    Check IsNull(f!cboAction), "Undecided row shows no action"
    f!cboAction = "Skip"
    Check UXRUADImportSelection() And RUADRow(5)("Result") = "Skipped" And Left$(f!txtDetails, 8) = "Skipped:", "Choosing Skip settles the row"
    Check UXRUADImportPreview() And f!cmdApply.Enabled, "Apply on once every row is settled"
    ' A long roster lists what fits and says so.
    ' A new name with a missing member's surname and first initial: same Sailor?
    doe = SaveDirectoryMember(0, 0, "Synthetic Syndoe", "SYNDOE, JANE A", "ET2", "")
    renamed = Environ$("TEMP") & "\Swift-RUAD-renamed-" & NewIdentity() & ".csv"
    WriteCSV renamed, Replace(Replace(text, "SYNTHETIC MEMBER 05", """SYNDOE, JANET B"""), "SYNTHETIC MEMBER 07", """SYNDOE, MARY""")
    Check UXRUADImportLoad(renamed), "Load with a possible name change: " & f!lblStatus.Caption
    Check RUADRow(5)("Result") = "Needs your choice" And RUADRow(5)("Action") = "Skip" And RUADRow(5)("MatchedName") = "Same as SYNDOE, JANE A (ET2)?", "Possible name change held: " & RUADRow(5)("Result") & " " & RUADRow(5)("MatchedName")
    Check InStr(RUADRow(5)("Detail"), "New Sailor, or the same Sailor as SYNDOE, JANE A (ET2)? If the same, choose them under Matched member; if not, choose Create new.") > 0, "Name change question: " & Left$(RUADRow(5)("Detail"), 160)
    Check RUADRow(7)("Result") = "New Sailor", "A different first initial is a new Sailor: " & RUADRow(7)("Result")
    f!chkAttention = False: Call UXRUADImportRows
    f!lstRows = 5: UXRUADImportSelect
    Check IsNull(f!cboAction) And CLng(f!cboMatch.ItemData(0)) = doe, "Possible member listed first"
    f!cboAction = "Create new"
    Check UXRUADImportSelection() And RUADRow(5)("Result") = "New Sailor", "Create new settles a possible name change"
    f!cboMatch = doe
    Check UXRUADImportSelection("match") And RUADRow(5)("Action") = "Refresh existing" And RUADRow(5)("MemberID") = doe And RUADRow(5)("Result") = "Check name", "Matching the possible member: " & RUADRow(5)("Result")
    ' A member another row matched is not offered.
    WriteCSV renamed, Replace(Replace(text, "SYNTHETIC MEMBER 05", """SYNDOE, JANET B"""), "SYNTHETIC MEMBER 06", """SYNDOE, JANE A""")
    Check UXRUADImportLoad(renamed), "Load with the member on another row"
    Kill renamed
    Check RUADRow(6)("Suggested") = doe And RUADRow(5)("Result") = "New Sailor" And Not RUADRow(5)("Ambiguous"), "Member matched by another row offered: " & RUADRow(5)("Result")
    lines = Split(text, vbCrLf): bulk = lines(0)
    For i = 1 To 1000: bulk = bulk & vbCrLf & Replace(lines(1), "SYNTHETIC MEMBER 01", "SYNTHETIC BULK " & Format$(i, "0000")): Next
    WriteCSV path, bulk & vbCrLf
    Check UXRUADImportLoad(path) And RUADCount() = 1000 And f!lstRows.ListCount > 300 And f!lstRows.ListCount < 1000, "Long roster listed: " & f!lstRows.ListCount & " " & f!lblStatus.Caption
    Check InStr(f!lblStatus.Caption, "The list shows " & f!lstRows.ListCount & " of 1000 rows") > 0, "Long roster note: " & f!lblStatus.Caption
End Sub
Public Function TestRUADImport(ByVal sample As String) As String
    Dim i As Long, vacant As Long, selected As Long, count As Long, id As Long, initial As Long, version As Long, second As Long
    Dim row As Object, data As Object, values As Object, doc As Object, db As DAO.Database, r As DAO.Recordset, key As Variant, text As String, summary As String, path As String, failure As String, testSSN As String, stamp As String, f As Access.Form
    Dim owner As Long, reviewer As Long, failed As String, prd As String
    On Error GoTo Failed
    ConfigureWorkspace "SYNTHETIC RUAD TEST", "Roster tester": Set db = CurrentDb
    initial = DCount("*", "CommandMember")
    testSSN = "999888777"
    Do While DCount("*", "CommandMember", "MemberSSN=" & QuoteSQL(testSSN)) > 0: testSSN = Format$(CLng(testSSN) - 1, "000000000"): Loop
    Check RUADLoad(sample) = 66, "Sample count"
    For i = 1 To RUADCount()
        Set row = RUADRow(i)
        If row("Vacant") Then vacant = vacant + 1 Else RUADChoose i, "Create new", 0: selected = selected + 1
    Next
    Check vacant = 6 And selected = 60, "Vacancies and people"
    summary = RUADPreview(): Check InStr(summary, "0 updates, 60 new Sailors, 0 unchanged.") = 1, "Preview totals: " & summary
    Set row = RUADRow(1): Check row("Result") = "New Sailor" And Left$(row("Detail"), 12) = "New Sailor: " And InStr(row("Detail"), "All roster fields") > 0, "Full preview"
    Check RUADApply() = 60, "Atomic initial import"
    Check DCount("*", "CommandMember") = initial + 60, "New people count"
    Set data = row("Data"): id = CLng(DLookup("MemberID", "CommandMember", "FullName=" & QuoteSQL(CStr(data("NAME")))))
    Set r = db.OpenRecordset("SELECT * FROM CommandMember WHERE MemberID=" & id, dbOpenSnapshot)
    Set values = RUADDecode(r!RUADData)
    For Each key In RUADKeys(): Check SameFieldValue(values(key), data(key)), "Column round trip " & key: Next
    Check IsNull(r!MemberSSN) And r!SourceKind = "RUAD", "Provisional identity"
    Check r!RankRate = data("DESG"), "Actual rate rather than billet requirement"
    Set doc = CreateObject("MSXML2.DOMDocument.6.0"): doc.async = False: doc.resolveExternals = False: doc.setProperty "ProhibitDTD", True: doc.LoadXML CStr(r!RUADData)
    Check doc.SelectNodes("/RUAD/Source/Field").Length = 35, "Source baseline"
    version = r!VersionCounter: r.Close
    values("PHONE") = "Manual contact"
    Check SaveDirectoryMember(id, version, CStr(data("NAME")), "Manual report name", "IT2", testSSN, "Manual", values) = id, "Manual edit"
    text = RUADReadText(sample): path = Environ$("TEMP") & "\Swift-RUAD-test-" & NewIdentity() & ".csv"
    WriteCSV path, Replace(text, "[PII]", "Incoming contact")
    Check RUADLoad(path) = 66, "Refresh file"
    Set row = RUADRow(1): Set data = row("Data"): data("UIC") = "00001"
    RUADChoose 1, "Refresh existing", id
    summary = RUADPreview(): Check InStr(row("Detail"), "PHONE: you entered Manual contact; the roster says Incoming contact; kept.") > 0, "Manual conflict preview"
    Check row("Result") = "Update" And row("Changes") = "UIC, ADDRESS, NROWS Email" And row("Hand") = 0 And Left$(row("Detail"), 7) = "Update ", "Changed fields only: " & row("Changes")
    Check RUADApply() = 1, "Refresh"
    Set r = db.OpenRecordset("SELECT * FROM CommandMember WHERE MemberID=" & id, dbOpenSnapshot): Set values = RUADDecode(r!RUADData)
    Check values("PHONE") = "Manual contact", "Manual contact preserved"
    Check values("UIC") = "00001", "Identifier zeroes retained"
    Check r!MemberSSN = testSSN And r!ReportName = "Manual report name" And r!RankRate = "IT2", "Core identity preserved"
    Check DCount("*", "CommandMember") = initial + 60, "No duplicate refresh"
    version = r!VersionCounter: r.Close
    RUADChoose 1, "Refresh existing", id, True: summary = RUADPreview()
    Check InStr(summary, "1 update, 0 new Sailors, 0 unchanged, 1 of your edits would be replaced.") = 1 And InStr(row("Detail"), "; will be replaced.") > 0, "Replaced edit counted: " & summary
    Check RUADApply() = 1, "Explicit conflict override"
    Set values = RUADDecode(DLookup("RUADData", "CommandMember", "MemberID=" & id))
    Check values("PHONE") = "Incoming contact", "Override applied"
    ' A blank roster value never clears a profile value, even with both boxes ticked.
    prd = Nz(values("PRD"), ""): If Len(prd) = 0 Then prd = "2027-06": values("PRD") = prd: Check SaveDirectoryMember(id, DLookup("VersionCounter", "CommandMember", "MemberID=" & id), CStr(data("NAME")), "Manual report name", "IT2", testSSN, "Manual", values) = id, "Profile PRD for blank check"
    data("PHONE") = "": data("PRD") = ""
    RUADChoose 1, "Refresh existing", id, True, True: summary = RUADPreview()
    Check InStr(row("Detail"), "PHONE: Incoming contact") = 0 And InStr(row("Detail"), "PHONE: you entered") = 0, "Blank roster value is not a change"
    Check RUADApply() = 1, "Refresh with blank roster values"
    Check RUADDecode(DLookup("RUADData", "CommandMember", "MemberID=" & id))("PHONE") = "Incoming contact", "Blank roster value kept the profile value"
    Check RUADDecode(DLookup("RUADData", "CommandMember", "MemberID=" & id))("PRD") = prd, "Blank roster PRD kept the profile PRD"
    ' A preview applies only for the contributor who reviewed it.
    RUADChoose 1, "Refresh existing", id: summary = RUADPreview()
    owner = ActiveContributorID(): reviewer = AddContributor("Second roster tester")
    Check SwitchContributor(reviewer), "Switch to second contributor"
    Check InStr(ApplyFailure(), "as the current contributor") > 0, "Another contributor applied the preview"
    Check SwitchContributor(owner), "Switch back to reviewing contributor"
    Check Len(ApplyFailure()) > 0, "Refused preview stayed actionable"
    RUADChoose 1, "Refresh existing", id: summary = RUADPreview()
    version = DLookup("VersionCounter", "CommandMember", "MemberID=" & id)
    stamp = RUADDirectoryStamp()
    SaveDirectoryMember id, version, CStr(data("NAME")), "Manual report name", "IT2", testSSN, "Manual", values
    Check RUADDirectoryStamp() <> stamp, "Directory stamp changed"
    Check Not TryApply(), "Stale preview rejected"
    ' Row problems mark the rows and Preview goes on; Apply stays off.
    RUADChoose 2, "Refresh existing", id: Check TryPreview(), "Repeated match previewed"
    Check RUADRow(1)("Result") = "Needs your choice" And RUADRow(2)("Result") = "Needs your choice" And InStr(RUADRow(2)("Detail"), "Another roster row also updates this member") > 0, "Both rows on one member marked"
    version = DLookup("VersionCounter", "CommandMember", "MemberID=" & id)
    Check RUADApply() = 0 And DLookup("VersionCounter", "CommandMember", "MemberID=" & id) = version, "Rows on one member skipped"
    RUADChoose 2, "Skip", 0: RUADChoose 1, "Create new", 0: Check TryPreview(), "Duplicate name previewed"
    Check RUADRow(1)("Result") = "Needs your choice" And InStr(RUADRow(1)("Detail"), "already exists") > 0 And RUADRow(2)("Result") = "Skipped", "Duplicate name marked"
    count = DCount("*", "CommandMember")
    Check RUADApply() = 0 And DCount("*", "CommandMember") = count, "Duplicate name skipped"
    RUADChoose 1, "Refresh existing", id
    Set row = RUADRow(2): Set data = row("Data"): data("NAME") = "Synthetic late invalid"
    RUADChoose 2, "Create new", 0
    db.TableDefs("CommandMember").Fields("FullName").ValidationRule = "<> 'Synthetic late invalid'"
    summary = RUADPreview(): version = DLookup("VersionCounter", "CommandMember", "MemberID=" & id): count = DCount("*", "CommandMember")
    ' The caller sees the primary DAO validation failure, not a secondary error.
    failed = ApplyFailure()
    Check Left$(failed, 5) = "3317 ", "Late save lost its primary error: " & failed
    Check DLookup("VersionCounter", "CommandMember", "MemberID=" & id) = version And DCount("*", "CommandMember") = count, "Whole batch rolled back"
    db.TableDefs("CommandMember").Fields("FullName").ValidationRule = ""
    RUADChoose 2, "Skip", 0: summary = RUADPreview(): WriteCSV path, text & vbCrLf
    Check Not TryApply(), "Changed source rejected"
    Check Not TryApply(), "Preview cannot apply twice"
    Check RUADCSV("A,B" & vbCrLf & """Line" & vbLf & "two"", ""a""""b""" & vbCrLf).Count = 2, "CSV multiline and escaped quotes"
    DoCmd.OpenForm "frmUXRUADImport": Set f = Forms!frmUXRUADImport
    Check RUADCount() = 0 And Not f!cmdApply.Enabled, "Fresh UI cannot reuse prior preview"
    RUADLoad sample: UXRUADImportRows
    Check f!lstRows.ListCount = 66, "All source rows visible"
    f!lstRows = 1: UXRUADImportSelect
    f!cboAction = "Refresh existing"
    Check Not UXRUADImportSelection(), "Refresh requests explicit identity"
    f!cboMatch = id
    Check UXRUADImportSelection(), "Explicit match accepted"
    Check f!chkReplaceManual And f!chkUpdateRank And RUADRow(1)("ReplaceManual") And RUADRow(1)("UpdateRank"), "A row made a refresh starts with roster fields and rank/rate ticked"
    Check UXRUADImportPreview() And f!cmdApply.Enabled, "Reviewed preview enables apply"
    Check InStr(f!txtDetails, "matched by you") > 0 And InStr(f!txtDetails, "All roster fields") > 0, "UI shows what happens and the roster fields"
    f!chkReplaceManual = True: UXRUADImportSelection
    Check Not f!cmdApply.Enabled, "Changed selection invalidates UI preview"
    ' Match roster rows to members ticks both roster updates; a cleared box stays cleared.
    RUADLoad sample: UXRUADImportRows
    Check UXRUADImportNew(), "Match roster rows to members"
    count = 0
    For i = 1 To RUADCount()
        Set row = RUADRow(i)
        If row("Action") = "Refresh existing" Then
            count = count + 1
            Check row("ReplaceManual") And row("UpdateRank"), "Matched row " & i & " defaults to roster fields and rank/rate"
            If count = 1 Then second = i
        End If
    Next
    Check count > 0, "Rows matched to existing members"
    f!chkAttention = False: Call UXRUADImportRows
    f!lstRows = second: UXRUADImportSelect
    Check f!chkReplaceManual And f!chkUpdateRank And f!chkUpdateRank.Enabled, "Matched row shows both boxes ticked"
    f!chkUpdateRank = False: Check UXRUADImportSelection(), "Clear rank/rate update"
    Check Not RUADRow(second)("UpdateRank") And RUADRow(second)("ReplaceManual"), "Cleared rank/rate box stays cleared on an existing refresh"
    f!chkReplaceManual = False: Check UXRUADImportSelection(), "Clear roster field update"
    Check Not RUADRow(second)("ReplaceManual") And Not f!chkUpdateRank, "Cleared roster field box stays cleared"
    For i = 1 To RUADCount()
        Set row = RUADRow(i)
        If row("Vacant") Then
            f!lstRows = i: UXRUADImportSelect
            Check Not f!cboAction.Enabled And Not f!cboMatch.Enabled, "Vacancy actions disabled"
            Exit For
        End If
    Next
    Call DisplayChecks(f, sample, text, path)
    DoCmd.Close acForm, "frmUXRUADImport", acSaveNo
    Kill path
    TestRUADImport = "PASS: " & checks & " RUAD mapping, identity, refresh, conflict, stale and atomic rollback assertions": Exit Function
Failed:
    failure = "FAIL after " & checks & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    'An open import window holds CommandMember; close it before the table is changed.
    DoCmd.Close acForm, "frmUXRUADImport", acSaveNo
    db.TableDefs("CommandMember").Fields("FullName").ValidationRule = ""
    If Len(path) > 0 Then Kill path
    TestRUADImport = failure
End Function

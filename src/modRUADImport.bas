Attribute VB_Name = "modRUADImport"
Option Explicit
Private rows As Collection, sourcePath As String, sourceText As String, previewStamp As String
Private prepared As Boolean, previewOwner As Long, rosterComplete As Boolean
Private sourceFormat As String, rosterAsOf As Variant, rosterUIC As String, rosterPOC As String
Public Function RUADReset() As Boolean
    Set rows = Nothing: sourcePath = "": sourceText = "": previewStamp = "": prepared = False: previewOwner = 0: rosterComplete = False
    sourceFormat = "": rosterAsOf = Null: rosterUIC = "": rosterPOC = ""
    RUADReset = True
End Function
Public Function RUADReadText(ByVal path As String) As String
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2: stream.Charset = "utf-8": stream.Open
    stream.LoadFromFile path: RUADReadText = stream.ReadText: stream.Close
End Function
Public Function RUADCSV(ByVal text As String) As Collection
    Dim result As New Collection, cells As Collection, cell As String, i As Long, ch As String, quoted As Boolean, closed As Boolean
    Set cells = New Collection
    If Left$(text, 1) = ChrW(&HFEFF) Then text = Mid$(text, 2)
    For i = 1 To Len(text)
        ch = Mid$(text, i, 1)
        If quoted Then
            If ch = """" Then
                If Mid$(text, i + 1, 1) = """" Then cell = cell & ch: i = i + 1 Else quoted = False: closed = True
            Else
                cell = cell & ch
            End If
        ElseIf ch = "," Or ch = vbCr Or ch = vbLf Then
            cells.Add Trim$(cell): cell = "": closed = False
            If ch <> "," Then
                If Not (cells.Count = 1 And cells(1) = "") Then result.Add cells
                Set cells = New Collection
                If ch = vbCr And Mid$(text, i + 1, 1) = vbLf Then i = i + 1
            End If
        ElseIf ch = """" Then
            If Len(Trim$(cell)) > 0 Or closed Then Err.Raise vbObjectError + 7070, "modRUADImport.RUADCSV", "Unexpected CSV quote."
            cell = "": quoted = True
        Else
            If closed And ch <> " " And ch <> vbTab Then Err.Raise vbObjectError + 7070, "modRUADImport.RUADCSV", "Unexpected text after CSV quote."
            If Not closed Then cell = cell & ch
        End If
    Next
    If quoted Then Err.Raise vbObjectError + 7070, "modRUADImport.RUADCSV", "Unclosed CSV quote."
    If cells.Count > 0 Or Len(cell) > 0 Or closed Then
        cells.Add Trim$(cell): result.Add cells
    End If
    Set RUADCSV = result
End Function
Public Function RUADLoad(ByVal path As String) As Long
    Dim parsed As Collection, headers As Object, data As Object, row As Object, fields As Collection, key As Variant, i As Long, j As Long
    prepared = False: Set rows = Nothing: previewStamp = "": previewOwner = 0: rosterComplete = False
    sourceFormat = "NRRM": rosterAsOf = Null: rosterUIC = "": rosterPOC = ""
    sourcePath = path
    If LCase$(Right$(path, 5)) = ".xlsx" Then RUADLoad = RUADLoadMNA(path): Exit Function
    sourceText = RUADReadText(path)
    If Len(sourceText) > 5000000 Then Err.Raise vbObjectError + 7070, "modRUADImport.RUADLoad", "Use a RUAD CSV smaller than 5 MB."
    Set parsed = RUADCSV(sourceText)
    If parsed.Count < 2 Then Err.Raise vbObjectError + 7070, "modRUADImport.RUADLoad", "The CSV has no member rows."
    If parsed.Count > 10001 Then Err.Raise vbObjectError + 7070, "modRUADImport.RUADLoad", "Use no more than 10,000 roster rows."
    Set headers = CreateObject("Scripting.Dictionary"): headers.CompareMode = vbTextCompare
    Set fields = parsed(1)
    For i = 1 To fields.Count
        If headers.Exists(fields(i)) Then Err.Raise vbObjectError + 7070, "modRUADImport.RUADLoad", "Repeated CSV header: " & fields(i)
        headers.Add fields(i), i
    Next
    For Each key In RUADKeys()
        If Not headers.Exists(key) Then Err.Raise vbObjectError + 7070, "modRUADImport.RUADLoad", "Missing RUAD column: " & key
    Next
    If headers.Count <> 35 Then Err.Raise vbObjectError + 7070, "modRUADImport.RUADLoad", "This importer supports the verified 35-column RUAD format."
    Set rows = New Collection
    For i = 2 To parsed.Count
        Set fields = parsed(i)
        If fields.Count <> headers.Count Then Err.Raise vbObjectError + 7070, "modRUADImport.RUADLoad", "CSV row " & i & " has the wrong column count."
        Set data = CreateObject("Scripting.Dictionary")
        For Each key In RUADKeys()
            If Len(fields(headers(key))) > 4000 Then Err.Raise vbObjectError + 7070, "modRUADImport.RUADLoad", "CSV row " & i & ": " & key & " exceeds 4,000 characters."
            data.Add CStr(key), CStr(fields(headers(key)))
        Next
        rows.Add RUADNewRow(data, "")
    Next
    RUADLoad = rows.Count
End Function
Private Function RUADNewRow(ByVal data As Object, ByVal dodid As String) As Object
    Dim row As Object
    Set row = CreateObject("Scripting.Dictionary")
    row.Add "Data", data: row.Add "Action", "Skip": row.Add "MemberID", 0&: row.Add "ReplaceManual", False: row.Add "Suggested", 0&: row.Add "UpdateRank", False
    row.Add "Vacant", (Len(data("NAME")) = 0 Or InStr(1, data("SELRES TYPE"), "Vacant", vbTextCompare) > 0)
    row.Add "DoDID", dodid
    'Display state, kept current by modRUADPlan. Basis: how Suggested was found. Decided: an
    'action was chosen for the row, so Match again leaves it alone.
    row.Add "Basis", "": row.Add "Decided", False: row.Add "Ambiguous", False: row.Add "Problem", ""
    row.Add "NameMatch", "": row.Add "Candidates", ""
    row.Add "Result", "Skipped": row.Add "Changes", "": row.Add "Hand", 0&: row.Add "MatchedName", ""
    row.Add "Detail", "Choose Create new or match an existing member, then preview."
    Set RUADNewRow = row
End Function
'MNA roster workbook: "Date: ..., UIC: ..." at the top, then Enlisted and Officer
'sections, each with a title row and a BIN header row. Every row with an Assign
'Type is a billet (IAP rows have no BIN). Everyone listed counts for the header UIC,
'including members cross-assigned in or out.
Private Function RUADLoadMNA(ByVal path As String) As Long
    Dim cells As Variant, kind As String, headed As Boolean, data As Object, key As Variant, n As Long
    sourceFormat = "MNA": sourceText = SourceFileHash(path)
    Set rows = New Collection
    For Each cells In RUADSheetRows(path)
        n = n + 1
        If Left$(cells(1), 5) = "Date:" And Len(rosterUIC) = 0 Then
            RUADMNAHeader cells(1)
        ElseIf Left$(cells(6), 4) = "POC:" Then
            rosterPOC = Trim$(Mid$(cells(6), 5))
            If InStr(rosterPOC, ",") > 0 Then rosterPOC = Trim$(Left$(rosterPOC, InStr(rosterPOC, ",") - 1))
        ElseIf (Left$(cells(1), 8) = "Enlisted" Or Left$(cells(1), 7) = "Officer") And Len(cells(2)) = 0 Then
            kind = Split(cells(1), " ")(0): headed = False
        ElseIf cells(1) = "BIN" Then
            If Len(kind) = 0 Or cells(8) <> "IRATE" Or cells(13) <> "DoDID" Or cells(14) <> "Name" Or cells(15) <> "PRD" Or cells(20) <> "Assign Type" Or cells(23) <> "TRUIC" Then Err.Raise vbObjectError + 7070, "modRUADImport.RUADLoadMNA", "Unrecognized MNA column headers in row " & n & "."
            headed = True
        ElseIf headed And Len(cells(20)) > 0 Then
            If Len(rosterUIC) = 0 Then Err.Raise vbObjectError + 7070, "modRUADImport.RUADLoadMNA", "The MNA roster has no Date and UIC line above its first section."
            Set data = CreateObject("Scripting.Dictionary")
            For Each key In RUADKeys(): data.Add CStr(key), "": Next
            data("RUIC") = rosterUIC: data("UIC") = rosterUIC: data("E/O") = kind: data("NAME") = cells(14): data("SELRES TYPE") = cells(20)
            data("DESG") = cells(8): If kind = "Enlisted" Then data("RATE/RANK") = cells(8)
            data("BIN") = cells(1): data("ABSC") = cells(2): data("UMUIC") = cells(4): data("AUIC") = cells(5): data("RBSC") = cells(6)
            data("REQ DESG/REQ RTING") = cells(7): data("RFAS") = cells(9): data("NOBC/NEC") = cells(10): data("PRD") = RUADMNAPRD(cells(15))
            data("IMS") = cells(16): data("PNOBC/PNEC") = cells(21): data("TRUIC") = cells(23)
            rows.Add RUADNewRow(data, cells(13))
            If rows.Count > 10000 Then Err.Raise vbObjectError + 7070, "modRUADImport.RUADLoadMNA", "Use no more than 10,000 roster rows."
        End If
    Next
    If Len(rosterUIC) = 0 Or IsNull(rosterAsOf) Then Err.Raise vbObjectError + 7070, "modRUADImport.RUADLoadMNA", "The MNA roster has no readable Date and UIC line."
    If rows.Count = 0 Then Err.Raise vbObjectError + 7070, "modRUADImport.RUADLoadMNA", "The MNA roster has no billet rows."
    RUADLoadMNA = rows.Count
End Function
'Every worksheet row as cells A..W, read as text.
Private Function RUADSheetRows(ByVal path As String) As Collection
    Dim db As DAO.Database, t As DAO.TableDef, r As DAO.Recordset, sheet As String, cells() As String, i As Long, failure As Long, message As String
    Set RUADSheetRows = New Collection
    On Error GoTo Failed
    Set db = DBEngine.OpenDatabase(path, False, True, "Excel 12.0 Xml;HDR=NO;IMEX=1;")
    For Each t In db.TableDefs
        If Len(sheet) = 0 And Right$(Replace(t.Name, "'", ""), 1) = "$" Then sheet = Replace(t.Name, "'", "")
    Next
    If Len(sheet) = 0 Then Err.Raise vbObjectError + 7070, "modRUADImport.RUADSheetRows", "The workbook has no worksheet."
    Set r = db.OpenRecordset("SELECT * FROM [" & sheet & "]", dbOpenSnapshot)
    Do While Not r.EOF
        ReDim cells(1 To 23)
        For i = 1 To 23
            If i <= r.Fields.Count Then cells(i) = Trim$(Nz(r.Fields(i - 1).Value, ""))
        Next
        RUADSheetRows.Add cells: r.MoveNext
        If RUADSheetRows.Count > 20000 Then Err.Raise vbObjectError + 7070, "modRUADImport.RUADSheetRows", "Use a workbook with no more than 20,000 rows."
    Loop
    r.Close: db.Close
    Exit Function
Failed:
    failure = Err.Number: message = Err.Description
    On Error Resume Next
    If Not r Is Nothing Then r.Close
    If Not db Is Nothing Then db.Close
    On Error GoTo 0
    Err.Raise failure, "modRUADImport.RUADSheetRows", "The MNA workbook cannot be read: " & message
End Function
'"Date: Wed Apr 02 17:35:33 EDT 2025,  UIC: 87114"
Private Sub RUADMNAHeader(ByVal text As String)
    Dim stamp As String, parts As Variant, m As Long
    If InStr(text, ",") = 0 Or InStr(1, text, "UIC:", vbTextCompare) = 0 Then Exit Sub
    stamp = Trim$(Mid$(text, 6, InStr(text, ",") - 6))
    Do While InStr(stamp, "  ") > 0: stamp = Replace(stamp, "  ", " "): Loop
    parts = Split(stamp, " ")
    If UBound(parts) >= 3 Then
        If Len(parts(1)) = 3 Then m = InStr(1, "JanFebMarAprMayJunJulAugSepOctNovDec", parts(1), vbTextCompare)
        If m Mod 3 = 1 And IsNumeric(parts(2)) And IsNumeric(parts(UBound(parts))) Then
            If CLng(parts(UBound(parts))) >= 2000 Then rosterAsOf = DateSerial(CLng(parts(UBound(parts))), (m + 2) \ 3, CLng(parts(2)))
        End If
    End If
    rosterUIC = UCase$(Trim$(Mid$(text, InStr(1, text, "UIC:", vbTextCompare) + 4)))
End Sub
'MNA PRD is YYMM (2612 = December 2026).
Private Function RUADMNAPRD(ByVal text As String) As String
    RUADMNAPRD = text
    If text Like "####" Then
        If Val(Right$(text, 2)) >= 1 And Val(Right$(text, 2)) <= 12 Then RUADMNAPRD = "20" & Left$(text, 2) & "-" & Right$(text, 2)
    End If
End Function
'The roster's date, UIC and who pulled it (MNA); "" for an NRRM CSV.
Public Function RUADSourceSummary() As String
    If sourceFormat = "MNA" Then RUADSourceSummary = "MNA roster dated " & Format$(rosterAsOf, "yyyy-mm-dd") & " for UIC " & rosterUIC & IIf(Len(rosterPOC) > 0, ", pulled by " & rosterPOC, "") & "."
End Function
Private Function RUADSourceStamp() As String
    If sourceFormat = "MNA" Then RUADSourceStamp = SourceFileHash(sourcePath) Else RUADSourceStamp = RUADReadText(sourcePath)
End Function
Public Function RUADRow(ByVal index As Long) As Object
    If rows Is Nothing Then Err.Raise vbObjectError + 7070, "modRUADImport.RUADRow", "Choose a roster file first."
    Set RUADRow = rows(index)
End Function
Public Function RUADCount() As Long
    If Not rows Is Nothing Then RUADCount = rows.Count
End Function
Public Sub RUADChoose(ByVal index As Long, ByVal action As String, ByVal memberID As Long, Optional ByVal replaceManual As Boolean = False, Optional ByVal updateRank As Boolean = False)
    Dim row As Object
    Set row = RUADRow(index)
    If action <> "Skip" And action <> "Create new" And action <> "Refresh existing" Then Err.Raise vbObjectError + 7070, "modRUADImport.RUADChoose", "Choose a supported import action."
    If row("Vacant") And action <> "Skip" Then Err.Raise vbObjectError + 7070, "modRUADImport.RUADChoose", "Vacant billets do not create directory members."
    If action = "Refresh existing" And memberID = 0 Then Err.Raise vbObjectError + 7070, "modRUADImport.RUADChoose", "Explicitly choose the existing member."
    row("Action") = action: row("MemberID") = IIf(action = "Refresh existing", memberID, 0): row("ReplaceManual") = replaceManual
    row("UpdateRank") = updateRank And action = "Refresh existing"
    row("Decided") = True: row("Ambiguous") = False
    prepared = False
End Sub
'A complete roster lets members missing from it be flagged as departing (F02).
Public Sub RUADSetComplete(ByVal complete As Boolean)
    rosterComplete = complete: prepared = False
End Sub
Public Function RUADComplete() As Boolean
    RUADComplete = rosterComplete
End Function
'The rate/rank the roster gives a person: DESG for enlisted, RATE/RANK for officers.
Public Function RUADRosterRank(ByVal data As Object) As String
    RUADRosterRank = CStr(data("DESG"))
    If InStr(1, data("E/O"), "Officer", vbTextCompare) > 0 Then RUADRosterRank = CStr(data("RATE/RANK"))
    If Len(RUADRosterRank) > 5 Then RUADRosterRank = ""
End Function
'Suggest the existing member for each row: one active member with the row's DoD ID
'(MNA), or else whose stored roster name, or else whose display name, equals the
'row's name, or else whose name in report format (LAST, FIRST MI) equals the row's.
'Basis records which. A row with no suggestion is Ambiguous until an action is chosen
'when some member already has its name (several members, or an archived one), or when
'an active member no other row matched has its surname and first initial (NameMatch:
'a possible name change). Candidates lists the active members such a row could be.
'Returns how many rows have a suggestion. A suggestion is not identity; the
'coordinator confirms it.
Public Function RUADSuggest() As Long
    Dim byRoster As Object, byName As Object, byDoDID As Object, byReport As Object, bySurname As Object, taken As Object, claimed As Object
    Dim r As DAO.Recordset, row As Object, name As String, values As Object, key As String, field As Variant, hit As Long, basis As String, ids As String, id As Variant
    Set byDoDID = CreateObject("Scripting.Dictionary"): Set byReport = CreateObject("Scripting.Dictionary"): Set bySurname = CreateObject("Scripting.Dictionary")
    Set byRoster = CreateObject("Scripting.Dictionary"): byRoster.CompareMode = vbTextCompare
    Set byName = CreateObject("Scripting.Dictionary"): byName.CompareMode = vbTextCompare
    Set taken = CreateObject("Scripting.Dictionary"): taken.CompareMode = vbTextCompare
    Set claimed = CreateObject("Scripting.Dictionary")
    'Each map holds "|id|id|" lists; one id is a match, more is ambiguous.
    Set r = CurrentDb.OpenRecordset("SELECT MemberID,FullName,ReportName,RUADData,IsArchived FROM CommandMember", dbOpenSnapshot)
    Do While Not r.EOF
        taken(CStr(Nz(r!FullName.Value, ""))) = True
        If Not r!IsArchived Then
            RUADListAdd byName, Trim$(Nz(r!FullName.Value, "")), r!MemberID
            For Each field In Array(r!ReportName, r!FullName)
                RUADListAdd byReport, NavyNameFormat(Nz(field, "")), r!MemberID
            Next
            RUADListAdd bySurname, RUADMemberSurnameKey(r!FullName, r!ReportName), r!MemberID
            If Not IsNull(r!RUADData) Then
                Set values = RUADDecode(r!RUADData)
                RUADListAdd byRoster, Trim$(Nz(values("NAME"), "")), r!MemberID
                RUADListAdd byDoDID, RUADSourceDoDID(r!RUADData), r!MemberID
            End If
        End If
        r.MoveNext
    Loop
    r.Close
    For Each row In rows
        row("Suggested") = 0&: row("Basis") = "": hit = 0
        If Not row("Decided") Then row("Ambiguous") = False: row("NameMatch") = "": row("Candidates") = ""
        If Not row("Vacant") Then
            name = Trim$(CStr(row("Data")("NAME")))
            If byDoDID.Exists(CStr(row("DoDID"))) Then
                hit = RUADListOne(byDoDID(CStr(row("DoDID")))): basis = "DoD ID"
            ElseIf byRoster.Exists(name) Then
                hit = RUADListOne(byRoster(name)): basis = "roster name"
            ElseIf byName.Exists(name) Then
                hit = RUADListOne(byName(name)): basis = "display name"
            Else
                key = RUADReportKey(name): basis = "report-format name"
                If byReport.Exists(key) Then hit = RUADListOne(byReport(key))
            End If
            If hit > 0 Then row("Suggested") = hit: row("Basis") = basis: RUADSuggest = RUADSuggest + 1: claimed(CStr(hit)) = True
            If hit <= 0 And Not row("Decided") And taken.Exists(CStr(row("Data")("NAME"))) Then
                row("Ambiguous") = True
                ids = RUADListGet(byName, name) & RUADListGet(byRoster, name) & RUADListGet(byReport, RUADReportKey(name))
                row("Candidates") = ids
            End If
        End If
        If row("Decided") And row("Action") = "Refresh existing" Then claimed(CStr(row("MemberID"))) = True
    Next
    'A possible name change: only members no other row matched.
    For Each row In rows
        If Not row("Vacant") And Not row("Decided") And row("Suggested") = 0 And Not row("Ambiguous") Then
            ids = ""
            For Each id In Split(RUADListGet(bySurname, RUADRosterSurnameKey(CStr(row("Data")("NAME")))), "|")
                If Len(id) > 0 Then
                    If Not claimed.Exists(CStr(id)) Then ids = ids & "|" & id & "|"
                End If
            Next
            If Len(ids) > 0 Then row("Ambiguous") = True: row("NameMatch") = ids: row("Candidates") = ids
        End If
    Next
End Function
Private Sub RUADListAdd(ByVal map As Object, ByVal key As String, ByVal id As Long)
    If Len(key) = 0 Then Exit Sub
    If Not map.Exists(key) Then
        map.Add key, "|" & id & "|"
    ElseIf InStr(map(key), "|" & id & "|") = 0 Then
        map(key) = map(key) & "|" & id & "|"
    End If
End Sub
Private Function RUADListGet(ByVal map As Object, ByVal key As String) As String
    If map.Exists(key) Then RUADListGet = map(key)
End Function
'The one id in a list, or -1 when it holds several.
Private Function RUADListOne(ByVal ids As String) As Long
    RUADListOne = -1
    If UBound(Split(ids, "||")) = 0 Then RUADListOne = CLng(Replace(ids, "|", ""))
End Function
'SURNAME, I for a member (report name first, as Duplicate Sailor review does) and for a
'roster name; "" when either part is missing.
Public Function RUADMemberSurnameKey(ByVal fullName As Variant, ByVal reportName As Variant) As String
    Dim name As String
    name = NavyNameFormat(Nz(reportName, ""))
    If InStr(name, ",") = 0 Then name = NavyNameFormat(Nz(fullName, ""))
    If InStr(name, ",") > 0 Then RUADMemberSurnameKey = RUADSurnameJoin(DirectorySurname(fullName, reportName), name)
End Function
Public Function RUADRosterSurnameKey(ByVal rosterName As String) As String
    Dim name As String
    name = RUADReportKey(rosterName)
    If InStr(name, ",") > 0 Then RUADRosterSurnameKey = RUADSurnameJoin(DirectorySurname("", Left$(name, InStr(name, ",") - 1) & ","), name)
End Function
Private Function RUADSurnameJoin(ByVal surname As String, ByVal name As String) As String
    Dim initial As String
    initial = Left$(Trim$(Mid$(name, InStr(name, ",") + 1)), 1)
    If Len(surname) > 0 And Len(initial) > 0 Then RUADSurnameJoin = surname & ", " & initial
End Function
'A roster name as LAST, FIRST MI. MNA writes LAST FIRST MIDDLE without the comma.
Public Function RUADReportKey(ByVal name As String) As String
    name = Trim$(name)
    If sourceFormat = "MNA" And InStr(name, ",") = 0 Then name = Replace(name, " ", ", ", 1, 1)
    RUADReportKey = NavyNameFormat(name)
End Function
'A new profile's report name: the roster name, put in report format for MNA.
Public Function RUADNewReportName(ByVal name As String) As String
    RUADNewReportName = name
    If sourceFormat = "MNA" Then RUADNewReportName = NavyNameFormat(Replace(name, " ", ", ", 1, 1))
End Function
Public Function RUADDirectoryStamp() As String
    Dim db As DAO.Database, r As DAO.Recordset
    Set db = CurrentDb: Set r = db.OpenRecordset("SELECT MemberID,VersionCounter,IsArchived FROM CommandMember ORDER BY MemberID", dbOpenSnapshot)
    Do While Not r.EOF
        RUADDirectoryStamp = RUADDirectoryStamp & r!MemberID & ":" & r!VersionCounter & ":" & r!IsArchived & ";": r.MoveNext
    Loop
    r.Close
End Function
Public Function RUADSourceValues(ByVal xml As Variant) As Object
    Dim doc As Object, d As Object, n As Object
    Set d = CreateObject("Scripting.Dictionary")
    If Len(Nz(xml, "")) > 0 Then
        Set doc = CreateObject("MSXML2.DOMDocument.6.0"): doc.async = False: doc.resolveExternals = False: doc.setProperty "ProhibitDTD", True
        If Not doc.LoadXML(CStr(xml)) Then Err.Raise vbObjectError + 7070, "modRUADImport.RUADSourceValues", "Existing roster provenance cannot be read."
        For Each n In doc.SelectNodes("/RUAD/Source/Field"): d.Add CStr(n.getAttribute("key")), n.Text: Next
    End If
    Set RUADSourceValues = d
End Function
'The DoD ID recorded from an MNA roster, or "".
Public Function RUADSourceDoDID(ByVal xml As Variant) As String
    Dim doc As Object, node As Object
    If InStr(1, Nz(xml, ""), "dodid=", vbTextCompare) = 0 Then Exit Function
    Set doc = CreateObject("MSXML2.DOMDocument.6.0"): doc.async = False: doc.resolveExternals = False: doc.setProperty "ProhibitDTD", True
    If Not doc.LoadXML(CStr(xml)) Then Exit Function
    Set node = doc.SelectSingleNode("/RUAD/Source/@dodid")
    If Not node Is Nothing Then RUADSourceDoDID = node.Text
End Function
Private Function RUADSourceXML(ByVal data As Object, ByVal dodid As String) As String
    Dim doc As Object, node As Object, field As Object, key As Variant
    Set doc = CreateObject("MSXML2.DOMDocument.6.0"): doc.async = False: doc.resolveExternals = False: doc.setProperty "ProhibitDTD", True
    doc.LoadXML RUADEncode(data, CStr(data("NAME")))
    Set node = doc.createElement("Source"): node.setAttribute "path", sourcePath: node.setAttribute "importedAt", Format$(Now(), "yyyy-mm-dd hh:nn:ss")
    If sourceFormat = "MNA" Then node.setAttribute "format", "MNA": node.setAttribute "asOf", Format$(rosterAsOf, "yyyy-mm-dd")
    If Len(dodid) > 0 Then node.setAttribute "dodid", dodid
    For Each key In RUADKeys()
        Set field = doc.createElement("Field"): field.setAttribute "key", CStr(key): field.Text = CStr(data(key)): node.appendChild field
    Next
    doc.documentElement.appendChild node: RUADSourceXML = doc.xml
End Function
'Plan every row. Rows with a problem are marked Needs your choice; Apply skips them.
Public Function RUADPreview() As String
    Dim row As Object, i As Long, updates As Long, creates As Long, unchanged As Long, blocked As Long, replaced As Long, skipped As Long, vacant As Long, summary As String
    prepared = False
    If rows Is Nothing Then Err.Raise vbObjectError + 7070, "modRUADImport.RUADPreview", "Choose a roster file first."
    RUADPlanAll
    For i = 1 To rows.Count
        Set row = rows(i)
        Select Case row("Result")
            Case "Needs your choice": blocked = blocked + 1
            Case "Vacant billet": vacant = vacant + 1
            Case "Skipped": skipped = skipped + 1
            Case "New Sailor": creates = creates + 1
            Case Else
                If Len(row("Changes")) > 0 Then updates = updates + 1 Else unchanged = unchanged + 1
        End Select
        replaced = replaced + row("Hand")
        If Not RUADHeld(row) And row("Action") <> "Skip" Then row("SourceXML") = RUADSourceXML(row("Data"), CStr(row("DoDID")))
    Next
    If updates + creates + unchanged + blocked = 0 Then Err.Raise vbObjectError + 7070, "modRUADImport.RUADPreview", "Choose at least one member to create or refresh."
    summary = RUADPlural(updates, "update", "updates") & ", " & RUADPlural(creates, "new Sailor", "new Sailors") & ", " & unchanged & " unchanged"
    If blocked > 0 Then summary = summary & ", " & blocked & IIf(blocked = 1, " needs", " need") & " your choice"
    If replaced > 0 Then summary = summary & ", " & replaced & " of your edits would be replaced"
    summary = summary & "."
    If vacant + skipped > 0 Then summary = summary & " Left out: " & IIf(vacant > 0, RUADPlural(vacant, "vacant billet", "vacant billets"), "") & IIf(vacant > 0 And skipped > 0, ", ", "") & IIf(skipped > 0, skipped & " skipped", "") & "."
    previewStamp = RUADDirectoryStamp(): previewOwner = ActiveContributorID(): prepared = True
    If rosterComplete Then summary = summary & " Complete roster: members on the last complete roster for its UICs who are missing now will be flagged as departing."
    RUADPreview = summary
End Function
'Active members a row that needs a choice could be: those it may name, the member it is
'matched to, or members with the name it would create.
Private Function RUADHeldCandidates(ByVal row As Object) As Collection
    Dim ids As String, r As DAO.Recordset, where As String
    Set RUADHeldCandidates = New Collection
    If row("Ambiguous") Then ids = row("Candidates")
    If row("Action") = "Refresh existing" Then ids = ids & "|" & CLng(row("MemberID")) & "|"
    If Len(ids) > 2 Then ids = Replace(Replace(Mid$(ids, 2, Len(ids) - 2), "||", ","), "|", "") Else ids = ""
    If Len(ids) > 0 Then where = "MemberID In (" & ids & ")"
    If row("Action") = "Create new" And Len(CStr(row("Data")("NAME"))) > 0 Then where = where & IIf(Len(where) > 0, " OR ", "") & "FullName=" & QuoteSQL(CStr(row("Data")("NAME")))
    If Len(where) = 0 Then Exit Function
    Set r = CurrentDb.OpenRecordset("SELECT MemberID FROM CommandMember WHERE IsArchived=False AND (" & where & ")", dbOpenSnapshot)
    Do While Not r.EOF: RUADHeldCandidates.Add CLng(r!MemberID): r.MoveNext: Loop
    r.Close
End Function
Public Function RUADApply() As Long
    Dim w As DAO.Workspace, row As Object, id As Long, op As Long, failure As Long, message As String, started As Boolean
    If Not prepared Then Err.Raise vbObjectError + 7070, "modRUADImport.RUADApply", "Preview the current selections before Apply."
    If RUADSourceStamp() <> sourceText Then prepared = False: Err.Raise vbObjectError + 7070, "modRUADImport.RUADApply", "The roster file changed. Choose it again."
    If RUADDirectoryStamp() <> previewStamp Then prepared = False: Err.Raise vbObjectError + 7070, "modRUADImport.RUADApply", "The directory changed. Preview again."
    If previewOwner <> ActiveContributorID() Then prepared = False: Err.Raise vbObjectError + 7070, "modRUADImport.RUADApply", "Preview the roster changes as the current contributor before Apply."
    On Error GoTo Failed
    Set w = DBEngine.Workspaces(0): w.BeginTrans: started = True
    If RUADDirectoryStamp() <> previewStamp Then Err.Raise vbObjectError + 7070, "modRUADImport.RUADApply", "The directory changed. Preview again."
    op = BeginOperation("Import RUAD", sourcePath)
    Dim present As Object, scope As String, data As Object, member As Long
    Set present = CreateObject("Scripting.Dictionary"): scope = "|"
    For Each row In rows
        Set data = row("Data"): member = 0
        If RUADHeld(row) Then
            'Skipped for a choice; its possible members are counted below.
        ElseIf row("Action") <> "Skip" Then
            id = SaveDirectoryMember(CLng(row("MemberID")), CLng(row("Version")), CStr(row("Name")), CStr(row("ReportName")), CStr(row("Rank")), CStr(row("SSN")), CStr(row("SourceKind")), row("Values"), CStr(row("SourceXML")))
            RUADApply = RUADApply + 1: member = id
            'No rank on the roster (MNA officers): use the latest report, else it is entered by hand.
            If Len(CStr(row("Rank"))) = 0 Then Call FillRankFromLatestReport(id)
        ElseIf Not row("Vacant") Then
            'A skipped row for a known member still shows they are on the roster.
            member = CLng(row("Suggested"))
        End If
        If Len(Trim$(CStr(data("UIC")))) > 0 And InStr(scope, "|" & Trim$(CStr(data("UIC"))) & "|") = 0 Then scope = scope & Trim$(CStr(data("UIC"))) & "|"
        If member > 0 And Not present.Exists(CStr(member)) Then present.Add CStr(member), Array(Trim$(CStr(data("UIC"))), Trim$(CStr(data("PRD"))), RUADRosterRank(data))
    Next
    'A member a skipped row could be is not flagged as missing. No PRD or rank is recorded
    'for them: the row may be someone else.
    Dim candidate As Variant
    For Each row In rows
        If RUADHeld(row) Then
            For Each candidate In RUADHeldCandidates(row)
                If Not present.Exists(CStr(candidate)) Then present.Add CStr(candidate), Array(Trim$(CStr(row("Data")("UIC"))), "", "")
            Next
        End If
    Next
    Call RecordRosterImport(CurrentDb, sourceFormat, Mid$(sourcePath, InStrRev(sourcePath, "\") + 1), SourceFileHash(sourcePath), scope, rosterComplete, rows.Count, present, rosterAsOf)
    FinishOperation op, "Completed", RUADApply & " reviewed roster profiles applied atomically; reports and prior history unchanged." & IIf(sourceFormat = "MNA", " " & RUADSourceSummary(), "")
    w.CommitTrans: started = False: prepared = False: Exit Function
Failed:
    Dim swiftPrimary As Object
    Set swiftPrimary = SwiftFailure("modRUADImport", "RUADApply", "Execute", Err.Number, Err.Description, Err.Source, "Unknown")
    failure = CLng(swiftPrimary("Number")): message = CStr(swiftPrimary("Description"))
    If started Then SwiftRollback w, swiftPrimary
    prepared = False
    On Error GoTo 0
    SwiftRaise swiftPrimary
End Function

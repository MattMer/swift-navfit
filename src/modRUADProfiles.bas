Attribute VB_Name = "modRUADProfiles"
Option Explicit
Public Function RUADKeys() As Variant
    RUADKeys = Split("CUI|RUIC|RESERVE UNIT|RESERVE ACTIVITY AND LOC|ST|UIC|NRC|NRA|RPC|RATE/RANK|NAME|RFAS Asgmt|E/O|SELRES TYPE|BIN|RFAS|REQ DESG/REQ RTING|PNOBC/PNEC|DESG|NOBC/NEC|AUIC|TRUIC|UMUIC|MOB ACTIVITY|MOB BILLET|PRD|IMS|MAS (A)|MAS (M)|MAS (T)|ABSC|RBSC|ADDRESS|PHONE|NROWS Email", "|")
End Function
Public Function RUADPages() As Variant
    RUADPages = Split("0|0|0|0|0|0|0|0|0|1|1|2|1|1|2|2|2|2|1|1|2|2|2|3|3|2|3|3|3|3|3|3|4|4|4", "|")
End Function
Public Function RUADDecode(ByVal xml As Variant) As Object
    Dim d As Object, doc As Object, n As Object, key As Variant
    Set d = CreateObject("Scripting.Dictionary")
    For Each key In RUADKeys(): d.Add CStr(key), Null: Next
    If Len(Nz(xml, "")) > 0 Then
        Set doc = CreateObject("MSXML2.DOMDocument.6.0"): doc.async = False: doc.resolveExternals = False: doc.setProperty "ProhibitDTD", True
        If Not doc.LoadXML(CStr(xml)) Then Err.Raise vbObjectError + 7060, "modRUADProfiles.RUADDecode", "RUAD profile data could not be read. No changes saved."
        For Each n In doc.SelectNodes("/RUAD/Field")
            key = n.getAttribute("key")
            If d.Exists(CStr(key)) Then
                If n.getAttribute("null") = "1" Then d(CStr(key)) = Null Else d(CStr(key)) = n.Text
            End If
        Next
    End If
    Set RUADDecode = d
End Function
'Cross-assigned out (CAO): the roster names this unit as the member's TRUIC but
'their billet (UMUIC) is another unit, whose reporting senior writes their reports.
'IAP members (no UMUIC) and cross-assigned in members (UMUIC is this unit) are not.
Public Function RUADCrossAssignedOut(ByVal xml As Variant) As Boolean
    Dim v As Object, umuic As String, truic As String, unit As Variant, ours As String
    If Len(Nz(xml, "")) = 0 Then Exit Function
    On Error GoTo Unreadable
    Set v = RUADDecode(xml)
    umuic = UCase$(Trim$(Nz(v("UMUIC"), ""))): truic = UCase$(Trim$(Nz(v("TRUIC"), "")))
    If Len(umuic) = 0 Or Len(truic) = 0 Or umuic = truic Then Exit Function
    ours = "|"
    For Each unit In Array(v("UIC"), v("RUIC"))
        If Len(Trim$(Nz(unit, ""))) > 0 Then ours = ours & UCase$(Trim$(unit)) & "|"
    Next
    RUADCrossAssignedOut = InStr(ours, "|" & truic & "|") > 0 And InStr(ours, "|" & umuic & "|") = 0
Unreadable:
End Function
Public Function RUADEncode(ByVal values As Object, ByVal memberName As String, Optional ByVal provenance As Variant) As String
    Dim doc As Object, parent As Object, n As Object, key As Variant, v As Variant, supported As Object
    Set doc = CreateObject("MSXML2.DOMDocument.6.0")
    Set parent = doc.createElement("RUAD"): doc.appendChild parent
    Set supported = RUADDecode(Null)
    For Each key In values.Keys
        If Not supported.Exists(CStr(key)) Then Err.Raise vbObjectError + 7060, "modRUADProfiles.RUADEncode", "Unsupported RUAD field: " & CStr(key)
    Next
    For Each key In RUADKeys()
        v = Null
        If values.Exists(CStr(key)) Then v = values(CStr(key))
        If key = "NAME" Then v = memberName
        If Not IsNull(v) Then
            If Len(CStr(v)) > 4000 Then Err.Raise vbObjectError + 7060, "modRUADProfiles.RUADEncode", CStr(key) & ": use no more than 4,000 characters. No value is truncated."
        End If
        Set n = doc.createElement("Field"): n.setAttribute "key", CStr(key)
        If IsNull(v) Then n.setAttribute "null", "1" Else n.Text = CStr(v)
        parent.appendChild n
    Next
    If Not IsMissing(provenance) Then
        If Len(Nz(provenance, "")) > 0 Then
            Dim sourceDoc As Object, sourceNode As Object
            Set sourceDoc = CreateObject("MSXML2.DOMDocument.6.0"): sourceDoc.async = False: sourceDoc.resolveExternals = False: sourceDoc.setProperty "ProhibitDTD", True
            If Not sourceDoc.LoadXML(CStr(provenance)) Then Err.Raise vbObjectError + 7060, "modRUADProfiles.RUADEncode", "Existing RUAD provenance cannot be read."
            Set sourceNode = sourceDoc.SelectSingleNode("/RUAD/Source")
            If Not sourceNode Is Nothing Then parent.appendChild sourceNode.cloneNode(True)
        End If
    End If
    RUADEncode = doc.xml
End Function
Public Function UXRUADPage(ByVal page As Long) As Boolean
    Dim f As Access.Form, keys As Variant, pages As Variant, i As Long
    Set f = Forms!frmUXMemberEditor: keys = RUADKeys(): pages = RUADPages()
    f.Controls("ruadPage" & page).SetFocus
    For i = 0 To UBound(keys)
        If keys(i) <> "NAME" Then
            f.Controls("ruad" & i).Visible = (CLng(pages(i)) = page)
            f.Controls("ruadLabel" & i).Visible = (CLng(pages(i)) = page)
        End If
    Next
    For i = 0 To 4: f.Controls("ruadPage" & i).FontBold = (i = page): Next
    UXRUADPage = True
End Function
'Drop-down choices in the member profile. Each group pools the values already in the
'directory for its RUAD fields, plus a fixed list where the values are known. The boxes
'do not limit entries, so a value that is not listed can still be typed.
Private Function MemberChoiceGroups() As Variant
    MemberChoiceGroups = Array(Array("RUIC|UIC|AUIC|TRUIC|UMUIC", ""), Array("RESERVE UNIT", ""), Array("RESERVE ACTIVITY AND LOC", ""), _
        Array("ST", "states"), Array("NRC", ""), Array("NRA", ""), Array("RPC", ""), Array("RATE/RANK", "ranks"), Array("E/O", "eo"), _
        Array("SELRES TYPE", ""), Array("MOB ACTIVITY", ""), Array("MAS (A)|MAS (M)|MAS (T)", ""), Array("ABSC|RBSC", ""))
End Function
Public Function MemberFixedChoices(ByVal listName As String) As Variant
    Dim result As Collection, rate As Variant, grade As Variant, item As Variant
    Set result = New Collection
    Select Case listName
    Case "eo"
        For Each item In Array("Enlisted", "Officer"): result.Add item: Next
    Case "states"
        For Each item In Split("AL AK AZ AR CA CO CT DE DC FL GA HI ID IL IN IA KS KY LA ME MD MA MI MN MS MO MT NE NV NH NJ NM NY NC ND OH OK OR PA RI SC SD TN TX UT VT VA WA WV WI WY AS GU MP PR VI AA AE AP", " "): result.Add item: Next
    Case "ranks"
        For Each item In Split("ENS LTJG LT LCDR CDR CAPT WO1 CWO2 CWO3 CWO4 CWO5 SR SA SN FR FA FN AR AA AN CR CA CN HR HA HN", " "): result.Add item: Next
        For Each rate In NavyWriterRates()
            For Each grade In Array("3", "2", "1", "C"): result.Add rate & grade: Next
        Next
    End Select
    Set MemberFixedChoices = result
End Function
Private Function ChoiceRowSource(ByVal values As Object) As String
    Dim items() As String, i As Long, j As Long, t As String, key As Variant, s As String
    If values.Count = 0 Then Exit Function
    ReDim items(values.Count - 1)
    For Each key In values.Keys: items(i) = CStr(key): i = i + 1: Next
    For i = 1 To UBound(items)
        t = items(i): j = i - 1
        Do While j >= 0
            If StrComp(items(j), t, vbTextCompare) <= 0 Then Exit Do
            items(j + 1) = items(j): j = j - 1
        Loop
        items(j + 1) = t
    Next
    For i = 0 To UBound(items)
        t = """" & Replace(items(i), """", """""") & """"
        If Len(s) + Len(t) + 1 > 32000 Then Exit For
        s = s & IIf(Len(s) > 0, ";", "") & t
    Next
    ChoiceRowSource = s
End Function
Private Sub AddChoice(ByVal values As Object, ByVal v As Variant)
    v = Trim$(Nz(v, ""))
    If Len(v) > 0 And Len(v) <= 255 Then If Not values.Exists(v) Then values.Add v, True
End Sub
Public Sub UXMemberListsFill()
    Dim f As Access.Form, keys As Variant, groups As Variant, pools() As Object, g As Long, key As Variant, item As Variant
    Dim r As DAO.Recordset, data As Object, i As Long, ranks As Object
    Set f = Forms!frmUXMemberEditor: keys = RUADKeys(): groups = MemberChoiceGroups()
    ReDim pools(UBound(groups))
    For g = 0 To UBound(groups)
        Set pools(g) = CreateObject("Scripting.Dictionary"): pools(g).CompareMode = vbTextCompare
        For Each item In MemberFixedChoices(CStr(groups(g)(1))): AddChoice pools(g), item: Next
        If groups(g)(1) = "ranks" Then Set ranks = pools(g)
    Next
    Set r = CurrentDb.OpenRecordset("SELECT RankRate,RUADData FROM CommandMember", dbOpenSnapshot)
    Do Until r.EOF
        AddChoice ranks, r!RankRate
        Set data = Nothing
        If Len(Nz(r!RUADData, "")) > 0 Then
            On Error Resume Next
            Set data = RUADDecode(r!RUADData)
            On Error GoTo 0
        End If
        If Not data Is Nothing Then
            For g = 0 To UBound(groups)
                For Each key In Split(groups(g)(0), "|"): AddChoice pools(g), data(CStr(key)): Next
            Next
        End If
        r.MoveNext
    Loop
    r.Close
    For g = 0 To UBound(groups)
        For Each key In Split(groups(g)(0), "|")
            For i = 0 To UBound(keys)
                If keys(i) = key Then f.Controls("ruad" & i).RowSource = ChoiceRowSource(pools(g))
            Next
        Next
    Next
    f!txtRank.RowSource = f!ruad9.RowSource
End Sub
Public Sub UXRUADLoad(ByVal xml As Variant)
    Dim values As Object, keys As Variant, i As Long
    Set values = RUADDecode(xml): keys = RUADKeys()
    For i = 0 To UBound(keys)
        If keys(i) <> "NAME" Then Forms!frmUXMemberEditor.Controls("ruad" & i) = values(keys(i))
    Next
    UXRUADPage 0
End Sub
Public Function UXRUADValues() As Object
    Dim d As Object, keys As Variant, i As Long
    Set d = CreateObject("Scripting.Dictionary"): keys = RUADKeys()
    For i = 0 To UBound(keys)
        If keys(i) = "NAME" Then d.Add CStr(keys(i)), Forms!frmUXMemberEditor!txtName Else d.Add CStr(keys(i)), Forms!frmUXMemberEditor.Controls("ruad" & i).Value
    Next
    Set UXRUADValues = d
End Function

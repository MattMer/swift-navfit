Attribute VB_Name = "modUXGroupNotes"
Option Compare Database
Option Explicit
' Group notes: a window beside a summary group's Members grid that shows the report notes
' (Report tools messages) for the member selected in the grid, newest first. It is read
' only; Add a note opens the report at Report tools, where notes are posted. The grid's
' row change (UXGridCurrent) calls UXGroupNotesFollow, so the window follows the
' selection without taking focus from the grid.
Private shownReport As Long
Private Const NOTES As String = "frmUXGroupNotes"
Public Const GROUP_NOTES_NONE As String = "No notes for this report."

Private Function NotesOpen() As Boolean
    NotesOpen = CurrentProject.AllForms(NOTES).IsLoaded
End Function

Private Function GridOpen() As Boolean
    GridOpen = CurrentProject.AllForms("frmUXComparison").IsLoaded
End Function

' Every note and reply on a report, newest first, each with its author and time.
Public Function GroupNotesText(ByVal reportID As Long) As String
    Dim rows As DAO.Recordset, text As String
    Set rows = CurrentDb.OpenRecordset("SELECT ContributorName,CreatedAt,MessageBody,ParentMessageID FROM ReportMessage WHERE ReportID=" & reportID & " ORDER BY CreatedAt DESC,MessageID DESC", dbOpenSnapshot)
    Do While Not rows.EOF
        text = text & Nz(rows!ContributorName, "Unknown contributor") & IIf(IsNull(rows!ParentMessageID), "", " (reply)") & "  " & Nz(Format(rows!CreatedAt, "yyyy-mm-dd hh:nn"), "") & vbCrLf & Nz(rows!MessageBody, "") & vbCrLf & vbCrLf
        rows.MoveNext
    Loop
    rows.Close
    GroupNotesText = text
End Function

' Open the window at the member selected in the grid. Focus stays in the grid.
Public Function UXOpenGroupNotes() As Boolean
    If Not GridOpen() Then Exit Function
    If Not NotesOpen() Then DoCmd.OpenForm NOTES
    shownReport = -1
    Call ShowSelected
    On Error Resume Next
    Forms!frmUXComparison.SetFocus
    On Error GoTo 0
    UXOpenGroupNotes = True
End Function

Public Function UXLoadGroupNotes() As Boolean
    shownReport = -1
    Forms(NOTES).Caption = "Group notes"
    Call UXGroupNotesLayout
    UXLoadGroupNotes = True
End Function

' The grid's row-change hook. Errors are ignored: a repaint must never interrupt moving
' between members.
Public Function UXGroupNotesFollow() As Boolean
    If Not NotesOpen() Then Exit Function
    On Error Resume Next
    Call ShowSelected
    UXGroupNotesFollow = True
End Function

' Show the notes again, for example after the grid reloaded its counts.
Public Function UXGroupNotesRefresh() As Boolean
    If Not NotesOpen() Then Exit Function
    On Error Resume Next
    shownReport = -1
    Call ShowSelected
    UXGroupNotesRefresh = True
End Function

Private Sub ShowSelected()
    Dim rows As Access.Form, id As Long, member As String
    If GridOpen() Then
        Set rows = Forms!frmUXComparison!uxTraitGrid.Form
        If Not rows.Recordset Is Nothing Then
            If Not (rows.Recordset.EOF Or rows.Recordset.BOF) Then id = Nz(rows!ReportID, 0): member = Nz(rows!Member, "")
        End If
    End If
    If id = shownReport Then Exit Sub
    Call ShowReport(id, member)
End Sub

Private Sub ShowReport(ByVal id As Long, ByVal member As String)
    Dim f As Access.Form, text As String, count As Long
    Set f = Forms(NOTES)
    shownReport = id
    If id = 0 Then
        f!lblMember.Caption = IIf(GridOpen(), "Select a member in the group", "Open a summary group to read its notes")
        f!lblCount.Caption = ""
        f!txtNotes = Null
        UXEnable f!cmdAddNote, False
        Exit Sub
    End If
    count = DCount("*", "ReportMessage", "ReportID=" & id)
    f!lblMember.Caption = IIf(Len(member) > 0, member, "Report " & id)
    f!lblCount.Caption = Nz(DLookup("FormKind", "Report", "ReportID=" & id), "") & " | " & count & IIf(count = 1, " note", " notes") & ", newest first"
    text = GroupNotesText(id)
    If Len(text) = 0 Then f!txtNotes = GROUP_NOTES_NONE Else f!txtNotes = text
    UXEnable f!cmdAddNote, True
End Sub

' The grid closed (its unload): the window has nothing left to follow.
Public Function UXGroupNotesGridClosed() As Boolean
    If Not NotesOpen() Then Exit Function
    On Error Resume Next
    DoCmd.Close acForm, NOTES, acSaveNo
    UXGroupNotesGridClosed = True
End Function

' Notes are written in the report: open it at Report tools.
Public Function UXGroupNotesAdd() As Boolean
    If shownReport <= 0 Or Not GridOpen() Then Exit Function
    If Nz(Forms!frmUXComparison!uxTraitGrid.Form!ReportID, 0) <> shownReport Then Exit Function
    'The Members action saves pending cells before the report opens.
    If Not UXMemberAction("Open") Then Exit Function
    UXGroupNotesAdd = UXToolsChoose("Notes")
End Function

' The report shown, for tests.
Public Function UXGroupNotesShown() As Long
    UXGroupNotesShown = shownReport
End Function

' Controls stretch with the window; the notes take the height that is left.
Public Function UXGroupNotesLayout() As Boolean
    Dim f As Access.Form, w As Long, h As Long, c As Variant
    If Not NotesOpen() Then Exit Function
    On Error Resume Next
    Set f = Forms(NOTES)
    w = f.InsideWidth - 400: If w < 4800 Then w = 4800
    h = f.InsideHeight: If h < 5000 Then h = 5000
    For Each c In Array("lblMember", "lblCount", "txtNotes", "lblHint")
        If f.Controls(c).Width <> w Then f.Controls(c).Width = w
    Next
    f!lblHint.Top = h - 250 - f!lblHint.Height
    f!cmdClose.Top = f!lblHint.Top - 80 - f!cmdClose.Height
    f!cmdAddNote.Top = f!cmdClose.Top
    f!cmdClose.Left = 200 + w - f!cmdClose.Width
    f!txtNotes.Height = f!cmdClose.Top - 120 - f!txtNotes.Top
    f.Section(acDetail).Height = h
    UXGroupNotesLayout = True
End Function

Attribute VB_Name = "modUXHeaderReview"
Option Compare Binary
Option Explicit
Private Type ToolsPoint
 x As Long
 y As Long
End Type
Private Declare PtrSafe Function ToolsClientToScreen Lib "user32" Alias "ClientToScreen" (ByVal hwnd As LongPtr, ByRef point As ToolsPoint) As Long
Private Declare PtrSafe Function ToolsGetDC Lib "user32" Alias "GetDC" (ByVal hwnd As LongPtr) As LongPtr
Private Declare PtrSafe Function ToolsReleaseDC Lib "user32" Alias "ReleaseDC" (ByVal hwnd As LongPtr, ByVal dc As LongPtr) As Long
Private Declare PtrSafe Function ToolsDeviceCaps Lib "gdi32" Alias "GetDeviceCaps" (ByVal dc As LongPtr, ByVal index As Long) As Long
'The header button that is the report's next step ("" when Save draft is, or none).
Private headerPrimary As String
'Report commands in the editor's Tools menu, in menu order.
Private Const TOOL_NAMES As String = "uxPrintPreview|uxCreatePDF|uxMarkSigned|uxReviewSetup|uxPageReview|uxPageHistory|cmdBlockGuide|cmdEvalman"
Public Function UXHeaderReview(ByVal action As String, Optional ByVal decisionNote As Variant) As Boolean
 Dim f As Access.Form, choice As String, id As Long
 On Error GoTo Failed
 UXFlushSurface
 If Not IsMissing(decisionNote) And EditorHasPending() Then
  choice = UXAsk("Review")
  If choice = "Save" Then
   If Not UXSaveEditor() Then Exit Function
  ElseIf choice <> "Discard" Then
   Exit Function
  End If
 End If
 If Not UXToolsChoose("Review") Then Exit Function
 'Header buttons reflect the newest route; act on that route, not an older panel selection.
 id = Nz(Forms!frmEditor!txtReportID, 0)
 Call UXLoadReview(id, -1, Nz(MajorScalar("SELECT Max(RunID) FROM RouteRun WHERE ReportID=" & id), 0))
 Set f = UXReviewForm()
 If IsMissing(decisionNote) Then
  f!txtNote.SetFocus: UXHeaderReview = True: Exit Function
 End If
 If action = "Approval" Then
  If f!cmdReopen.Enabled Then action = "Reopen" Else action = "Approve"
 End If
 f!txtNote = CStr(decisionNote)
 UXHeaderReview = UXReviewAction(action)
 Exit Function
Failed:
 Forms!frmEditor!uxError.Caption = SwiftErrorText()
End Function
Public Function UXHeaderReviewLayout(ByVal compact As Boolean, ByVal width As Long) As Boolean
    Dim f As Access.Form, names As Variant, i As Long, x As Long, span As Long
    Set f = Forms!frmEditor
    names = Array("uxReviewSetup", "uxReviewAccept", "uxReviewReturn", "uxReviewApproval")
    If compact Then x = 250: span = width - 600 Else x = 5900: span = width - 6250
    For i = 0 To 3
        With f.Controls(names(i))
            .Visible = True: .Left = x + i * (span \ 4): .Top = 2650: .Width = span \ 4 - 80: .Height = 420
            If compact Then .Top = 2470
        End With
    Next
    Call UXHeaderReviewState
    UXHeaderReviewLayout = True
End Function
Public Function UXHeaderReviewState() As Boolean
    Dim f As Access.Form, id As Long, run As Long, editable As Boolean, current As Boolean, author As Long, state As String, r As DAO.Recordset, reason As String, primary As String, nextAction As String, action As Variant, routeState As String
    On Error GoTo Failed
    Set f = Forms!frmEditor: id = Nz(f!txtReportID, 0): author = MajorAuthor()
    UXEnable f!uxReviewAccept, False: UXEnable f!uxReviewReturn, False: UXEnable f!uxReviewApproval, False
    UXEnable f!uxReviewSetup, id > 0
    reason = "Save this new report before reviewing a saved revision."
    If id > 0 Then
        editable = Not Nz(DLookup("IsArchived", "Report", "ReportID=" & id), True)
        state = Nz(DLookup("WorkflowState", "Report", "ReportID=" & id), "Draft")
        If state = "Approved" Then
            f!uxReviewApproval.Caption = "Reopen approval": UXEnable f!uxReviewApproval, editable
        Else
            f!uxReviewApproval.Caption = "Local approval"
        End If
        editable = editable And state = "Draft"
        reason = "Review steps starts a route. The contributor holding the report can edit it, then forward it or send it back; local approval requires the final reviewer."
        Set r = CurrentDb.OpenRecordset("SELECT TOP 1 * FROM RouteRun WHERE ReportID=" & id & " ORDER BY RunID DESC", dbOpenSnapshot)
        If Not r.EOF Then
            run = r!RunID: current = RouteIsCurrent(run): routeState = r!RunState
            If Not current And (r!RunState = "Pending" Or r!RunState = "Accepted") Then
                reason = "The group's membership changed: open Review steps and restart the route. Only its requester can restart it."
            ElseIf r!RunState = "Pending" Then
                UXEnable f!uxReviewAccept, editable And current And RouteHolder(run) = author
                UXEnable f!uxReviewReturn, f!uxReviewAccept.Enabled And r!CurrentStep > 0
                reason = "With " & Nz(DLookup("DisplayName", "UserProfile", "UserProfileID=" & RouteHolder(run)), "Unknown contributor") & ". Decisions apply to saved values."
            ElseIf r!RunState = "Accepted" And state <> "Approved" Then
                UXEnable f!uxReviewApproval, editable And current And Nz(r!ApprovedBy, 0) = author
                reason = "All steps accepted. Local approval requires the final reviewer and a decision note."
            End If
        End If
        r.Close
        If state = "Approved" Then reason = "Locally approved: reopen approval with a reason before editing. Official submission is separate."
        If state = "Signed" Then reason = "Marked signed outside Swift: the first edit asks whether to reopen it for correction."
        If Nz(DLookup("IsArchived", "Report", "ReportID=" & id), True) Then reason = "Recover this archived report before reviewing or reopening approval."
    End If
    If UXHasControl(f, "uxMarkSigned") Then UXEnable f!uxMarkSigned, id > 0 And (state = "Draft" Or state = "Approved") And Not Nz(DLookup("IsArchived", "Report", "ReportID=" & id), True) And Not EditorHasPending()
    If id > 0 And Nz(DLookup("IsArchived", "Report", "ReportID=" & id), True) Then
        nextAction = "Archived report. Recover it from Reports to continue."
    ElseIf state = "Signed" Then
        nextAction = SignedReportCaption(id)
    ElseIf id = 0 Or (EditorHasPending() And f!cmdSave.Enabled) Then
        primary = "cmdSave": nextAction = "Next: Save draft; review uses saved values."
    ElseIf f!uxReviewApproval.Enabled Then
        primary = "uxReviewApproval"
        If state = "Approved" Then nextAction = "Local approval recorded. Reopen to edit; this is not official submission." Else nextAction = "Next: Record local approval as the final reviewer."
    ElseIf f!uxReviewAccept.Enabled Then
        primary = "uxReviewAccept": nextAction = "Next: You hold this report. Edit if needed, then Forward, or Send back with a note."
    ElseIf run > 0 And Not current And (routeState = "Pending" Or routeState = "Accepted") Then
        primary = "uxReviewSetup": nextAction = "Next: Open Review steps; the group's membership changed, so the requester must restart this review."
    ElseIf routeState = "Pending" Then
        primary = "uxReviewSetup": nextAction = "Under review " & Mid$(ReviewHolderText(id), 1) & ". Only they can save changes; Review steps can pull it back."
    ElseIf routeState = "Accepted" Then
        primary = "uxReviewSetup": nextAction = "Waiting for the final reviewer to record local approval."
    Else
        'Review routes are optional: a report with no route points at signing instead.
        If f!uxMarkSigned.Enabled Then primary = "uxMarkSigned"
        nextAction = "Next: Mark signed once the report is signed. A review route is optional (Tools, Review steps)."
    End If
    f!uxLocked.Caption = nextAction: f!uxLocked.ControlTipText = reason
    For Each action In Array("cmdSave", "uxReviewSetup", "uxReviewAccept", "uxReviewReturn", "uxReviewApproval", "uxMarkSigned")
        With f.Controls(action)
            .FontBold = (.Name = primary And .Enabled)
            ' Semantic colors are owned by UXApplyVisual below.
            If Not .Enabled Then .ControlTipText = "Unavailable: " & reason Else .ControlTipText = reason
        End With
    Next
    If Not f!uxReviewApproval.Enabled Then
        If routeState = "Accepted" And current Then f!uxReviewApproval.ControlTipText = "Unavailable: only the final reviewer can record local approval." Else f!uxReviewApproval.ControlTipText = Left$("Unavailable: complete all steps on a current route before local approval. " & reason, 255)
    End If
    If Not f!uxReviewAccept.Enabled And routeState <> "Pending" Then
        f!uxReviewAccept.ControlTipText = Left$("Unavailable: only the contributor holding the report can forward it or send it back. " & reason, 255)
        f!uxReviewReturn.ControlTipText = f!uxReviewAccept.ControlTipText
    End If
    'The header shows the next step's button alone (Send back beside Forward); the
    'other commands are in Tools.
    headerPrimary = primary
    UXHeaderActionsShown f
    If Not UXEditorStarting() Then UXApplyVisual f
    UXHeaderReviewState = True: Exit Function
Failed:
    'Report the failure instead of leaving review actions silently disabled.
    Dim failure As Object
    Set failure = SwiftFailure("modUXHeaderReview", "UXHeaderReviewState", "Refresh review actions", Err.Number, Err.Description, Err.Source)
    On Error Resume Next
    If Not r Is Nothing Then r.Close
    f!uxError.Caption = Left$("Review actions unavailable: " & SwiftRedact(CStr(failure("Description"))), 255)
    f!uxError.ControlTipText = Left$(SwiftFailureText(failure), 255)
End Function
Public Sub UXHeaderDecisionsShown(ByVal f As Access.Form)
    UXHeaderActionsShown f
End Sub
'The header buttons that can be the report's next step; they share one place.
Public Function UXHeaderActions(ByVal f As Access.Form) As Collection
    Dim name As Variant, result As New Collection
    For Each name In Array("uxMarkSigned", "uxReviewSetup", "uxReviewAccept", "uxReviewApproval", "uxReviewReturn")
        If UXHasControl(f, CStr(name)) Then result.Add f.Controls(name)
    Next
    Set UXHeaderActions = result
End Function
'The next step's button shows (Review steps or Mark signed), and Forward, Send back
'or local approval whenever usable; the rest are in Tools.
Public Sub UXHeaderActionsShown(ByVal f As Access.Form)
    Dim c As Variant, shown As Boolean, active As String, name As Variant
    On Error Resume Next
    active = Screen.ActiveControl.Name
    For Each c In UXHeaderActions(f)
        'Forward, Send back and local approval are never in Tools, so they show whenever usable.
        shown = c.Enabled And (c.Name = headerPrimary Or c.Name = "uxReviewAccept" Or c.Name = "uxReviewReturn" Or c.Name = "uxReviewApproval")
        'The Review steps panel has its own Forward, Send back and approval buttons.
        If c.Name <> "uxMarkSigned" And UXFixedSheet() = 8 And UXToolsView() = "Review" Then shown = False
        If Not shown And active = c.Name Then f!cmdClose.SetFocus
        If c.Visible <> shown Then c.Visible = shown
        If c.TabStop <> shown Then c.TabStop = shown
    Next
    For Each name In Array("uxPrintPreview", "uxCreatePDF", "uxPageReview", "uxPageHistory", "cmdBlockGuide", "cmdEvalman")
        If UXHasControl(f, CStr(name)) Then
            If active = name Then f!cmdClose.SetFocus
            If f.Controls(name).Visible Then f.Controls(name).Visible = False
        End If
    Next
End Sub
'The Tools menu's commands as "name|caption|shortcut|enabled": the report commands that
'are not the header's main action. Tests read this; UXEditorTools shows it.
Public Function UXEditorToolItems() As Collection
    Dim f As Access.Form, name As Variant, c As Access.Control, result As New Collection, keys As String
    Set f = Forms!frmEditor
    For Each name In Split(TOOL_NAMES, "|")
        If UXHasControl(f, CStr(name)) Then
            Set c = f.Controls(name)
            If Not c.Visible Then
                keys = ""
                If c.Name = "cmdBlockGuide" Then keys = "Shift+F1"
                If c.Name = "cmdEvalman" Then keys = "F1"
                result.Add c.Name & "|" & c.Caption & "|" & keys & "|" & IIf(c.Enabled, "1", "0")
            End If
        End If
    Next
    Set UXEditorToolItems = result
End Function
'Run a Tools command as its own button would.
Public Function UXEditorTool(ByVal name As String) As Boolean
    Dim c As Access.Control
    Set c = Forms!frmEditor.Controls(name)
    If Not c.Enabled Then Exit Function
    If Left$(c.OnClick, 1) = "=" Then Eval Mid$(c.OnClick, 2)
    UXEditorTool = True
End Function
'The Tools button opens a native pop-up menu below itself: keyboard, screen readers
'and high contrast work as in any Windows menu.
Public Function UXEditorTools() As Boolean
    Dim bar As Object, f As Access.Form, point As ToolsPoint, dc As LongPtr, dpi As Long
    On Error GoTo Failed
    Set f = Forms!frmEditor
    Set bar = UXEditorToolsBar()
    dc = ToolsGetDC(0): dpi = ToolsDeviceCaps(dc, 88): ToolsReleaseDC 0, dc
    If dpi <= 0 Then dpi = 96
    point.x = f!cmdTools.Left * dpi \ 1440: point.y = (f!cmdTools.Top + f!cmdTools.Height) * dpi \ 1440
    ToolsClientToScreen f.hwnd, point
    bar.ShowPopup point.x, point.y
    UXEditorTools = True
    Exit Function
Failed:
    f!uxError.Caption = "Tools menu: " & Err.Description
End Function
'The Tools pop-up menu for the editor's current state, built fresh each time.
Public Function UXEditorToolsBar() As Object
    Dim bar As Object, item As Variant, parts As Variant, entry As Object, caption As String
    On Error Resume Next
    Application.CommandBars("SwiftEditorTools").Delete
    On Error GoTo 0
    Set bar = Application.CommandBars.Add("SwiftEditorTools", 5, False, True)
    For Each item In UXEditorToolItems()
        parts = Split(item, "|")
        caption = Replace(parts(1), "&&", "&")
        Set entry = bar.Controls.Add(1)
        entry.Caption = UXToolsAccess(parts(0), caption)
        entry.OnAction = "=UXEditorTool(""" & parts(0) & """)"
        entry.ShortcutText = parts(2)
        CallByName entry, "Enabled", VbLet, (parts(3) = "1") 'a menu item, not a form button
        entry.BeginGroup = (parts(0) = "uxPageReview" Or parts(0) = "cmdBlockGuide")
    Next
    Set UXEditorToolsBar = bar
End Function
'Each Tools command's access key: the first letter of its name, or T in Report tools.
Private Function UXToolsAccess(ByVal name As String, ByVal caption As String) As String
    Dim at As Long
    at = 1
    If name = "uxPageReview" Then at = InStr(caption, "tools")
    If at < 1 Then at = 1
    UXToolsAccess = Left$(caption, at - 1) & "&" & Mid$(caption, at)
End Function

Attribute VB_Name = "modReportPages"
Option Explicit
Private sheet As Long, renders As Long, arranging As Boolean
'Field keys whose page layout is already applied in this editor session, for placedKind.
Private placedKeys As Object, placedKind As String
Private Const ReportLeft As Long = 2600
'Forget applied field layouts: the editor reopened or another layout moved the fields.
Public Sub UXFixedForgetLayout()
 Set placedKeys = Nothing
End Sub
Public Function UXFixedEnabled() As Boolean
 UXFixedEnabled = CurrentProject.AllForms("frmEditor").IsLoaded
End Function
Public Function UXFixedRenderCount() As Long
 UXFixedRenderCount = renders
End Function
Private Sub Place(ByVal f As Access.Form, ByVal name As String, ByVal x As Long, ByVal y As Long, ByVal width As Long, ByVal height As Long)
 If f.Name = "frmEditor" Then x = x + ReportLeft
 With f.Controls(name)
  If .Left <> x Then .Left = x
  If .Top <> y Then .Top = y
  If .Width <> width Then .Width = width
  If .Height <> height Then .Height = height
  If Not .Visible Then .Visible = True
 End With
End Sub
'Like Place, but leaves Visible to the caller.
Private Sub Slot(ByVal f As Access.Form, ByVal name As String, ByVal x As Long, ByVal y As Long, ByVal width As Long, ByVal height As Long)
 x = x + ReportLeft
 With f.Controls(name)
  If .Left <> x Then .Left = x
  If .Top <> y Then .Top = y
  If .Width <> width Then .Width = width
  If .Height <> height Then .Height = height
 End With
End Sub
'The page showing: 0 Front Page, 1 Back Page, 8 Report tools, 9 History.
Public Function UXFixedSheet() As Long
 UXFixedSheet = sheet
End Function
'Fixed sheet geometry never depends on the window. Only the scroll viewport and
'action bar change height; resizing does not rebuild fields or refresh data.
Public Function UXFixedResize(Optional ByVal height As Long = 0, Optional ByVal viewportWidth As Long = 0) As Boolean
 Dim f As Access.Form, body As Long, i As Long, names As Variant, c As Access.Control, width As Long, viewingWidth As Long, row As Long
 If arranging Then Exit Function
 arranging = True
 On Error GoTo Failed
 Set f = Forms!frmEditor
 If height = 0 Then height = f.InsideHeight
 If height < 7000 Then height = 7000
 width = f.InsideWidth
 If viewportWidth > 0 Then width = viewportWidth
 viewingWidth = width - (250 + ReportLeft) - 400
 If viewingWidth < 12600 Then viewingWidth = 12600
 'Rewriting ScrollBars makes Access recheck the window's scroll bars and inside height.
 f.ScrollBars = 3
 If f.Width <> viewingWidth + ReportLeft + 650 Then f.Width = viewingWidth + ReportLeft + 650
 'The fixed paper canvas lives beside the application rail, never over it.
 UXNavigationLayout f, False, f.Width
 'Two short lines (workspace, then contributor) fit left of the report buttons.
 Place f, "uxContext", 250, 40, 4700, 500
 If f!uxContext.FontSize <> 9 Then f!uxContext.FontSize = 9
 'Previous and next report step through the summary group, so they sit under its
 'drop-down.
 Place f, "uxPreviousReport", 8600, 1255, 1700, 350
 Place f, "uxNextReport", 10350, 1255, 1700, 350
 UXEditorSiblingState
 Place f, "uxReport", 250, 550, 5650, 650
 'The top row holds the one main action for the report's next step and the Tools
 'menu; every other report command is in Tools. UXHeaderActionsShown decides which
 'action shows, so these are moved without being shown.
 For Each c In UXHeaderActions(f)
  Slot f, c.Name, IIf(c.Name = "uxReviewReturn", 6100, 8300), 100, 2100, 400
 Next
 If UXHasControl(f, "cmdTools") Then Place f, "cmdTools", 10500, 100, 1550, 400
 'Report type and summary group sit beside the member's name.
 Place f, "uxTypeCaption", 6000, 550, 1950, 300
 Place f, "cboKind", 6000, 850, 1950, 350
 Place f, "lblSummaryGroup", 8100, 550, 3950, 300
 Place f, "uxGroup", 8100, 850, 3950, 350
 Place f, "uxITA", 250, 1250, 4350, 350
 Place f, "uxSGA", 4700, 1250, 3800, 350
 Place f, "uxLocked", 250, 1620, 11800, 350
 'The local name takes a row only when it differs from the printed name.
 Place f, "uxAlias", 250, 1970, 11800, 300
 row = IIf(Len(f!uxAlias.Caption) > 0, 2290, 1990)
 UXHeaderActionsShown f
 'Front Page and Back Page are the page tabs; Report tools and History open from Tools.
 Place f, "uxFrontPage", 250, row, 1900, 400
 Place f, "uxBackPage", 2250, row, 1900, 400
 'The page tabs name the page, and the reporting senior picker shares their row;
 'Report tools and History have no tab, so they show a heading.
 'Block guide and EVALMAN are in Tools (Shift+F1 and F1 do the same from a field).
 Slot f, "uxSection", 250, row + 450, 11800, 410
 If f!uxSection.Visible <> (sheet >= 2) Then f!uxSection.Visible = (sheet >= 2)
 If sheet = 0 Then
  Place f, "lblSeniorRecord", 4400, row + 60, 2300, 300
  Place f, "uxSeniorRecord", 6750, row + 20, 2700, 360
  Place f, "uxUseSenior", 9550, row, 2500, 400
 End If
 For Each names In Array("lblSeniorRecord", "uxSeniorRecord", "uxUseSenior")
  If f.Controls(names).Visible <> (sheet = 0) Then f.Controls(names).Visible = (sheet = 0)
 Next
 row = row + IIf(sheet >= 2, 860, 430)
 Place f, "uxError", 250, row, 11800, 330
 row = row + 350
 'The error list keeps its own visibility; Place would show it.
 With f!uxErrorList
  If .Left <> 250 + ReportLeft Then .Left = 250 + ReportLeft
  If .Top <> row Then .Top = row
  If .Width <> 11800 Then .Width = 11800
  If .Height <> 500 Then .Height = 500
 End With
 'The report page takes the height left after the rows above it and the action rows
 'below it (1210 to the end of the detail section), so the editor itself never scrolls.
 If f!uxErrorList.Visible Then row = row + 560
 body = height - row - 1210
 If body < 1500 Then body = 1500
 Place f, "uxFieldSurface", 250, row, viewingWidth, body
 If f!uxFieldSurface.Visible <> (sheet < 8) Then f!uxFieldSurface.Visible = (sheet < 8)
 Dim footer As Long
 footer = f!uxFieldSurface.Top + body + 120
 'One status bar: save state, recovery checkpoint, then pending edits and issues.
 'Each part has room for a second line of 9-point text (a failure or a checkpoint time).
 Place f, "lblSaved", 250, footer, 4400, 480
 Place f, "lblRecovery", 4750, footer, 3900, 480
 Place f, "uxDirty", 8750, footer, 3300, 480
 UXVisualSet f!lblSaved, "FontSize", 9: UXVisualSet f!lblRecovery, "FontSize", 9: UXVisualSet f!uxDirty, "FontSize", 9
 'Discard sits alone at the far left, away from Back and Save; Save draft ends the row.
 Place f, "uxUndoPending", 250, footer + 550, 3300, 450
 Place f, "uxPageValidation", 5200, footer + 550, 2700, 450
 Place f, "cmdClose", 8000, footer + 550, 1950, 450
 Place f, "cmdSave", 10050, footer + 550, 2000, 450
 If UXHasControl(f, "uxToolsSurface") Then
  With f!uxToolsSurface
   If .Left <> 250 + ReportLeft Then .Left = 250 + ReportLeft
   If .Top <> row + 740 Then .Top = row + 740
   If .Width <> viewingWidth Then .Width = viewingWidth
   If .Height <> IIf(body - 740 < 2400, 2400, body - 740) Then .Height = IIf(body - 740 < 2400, 2400, body - 740)
   If .Visible <> (sheet = 8) Then .Visible = (sheet = 8)
  End With
 End If
 If sheet = 8 Then
  names = Array("cmdComments", "cmdRoute", "cmdChecklist", "cmdCalculations")
  For i = 0 To 3: Place f, CStr(names(i)), 250 + i * 3000, row + 90, 2850, 450: Next
  If f!uxReviewCommentGuide.Visible Then f!uxReviewCommentGuide.Visible = False
 ElseIf sheet = 9 Then
  Place f, "cmdCompare", 250, row + 90, 2800, 450: Place f, "cmdRestore", 3250, row + 90, 2800, 450
  If UXHasControl(f, "cmdDisposeDrafts") Then Place f, "cmdDisposeDrafts", 8750, row + 90, 3300, 450
  Place f, "lstRevisions", 250, row + 690, 11800, body - 700
 End If
 If f.Section(acDetail).Height <> footer + 1090 Then f.Section(acDetail).Height = footer + 1090
 If f!uxRail.Height <> f.Section(acDetail).Height Then f!uxRail.Height = f.Section(acDetail).Height
 arranging = False: UXFixedResize = True: Exit Function
Failed:
 arranging = False: f!uxError.Caption = "Layout: " & Err.Description
End Function
Public Function UXFixedSelect(ByVal section As Long) As Boolean
 Dim f As Access.Form, surface As Access.Form, c As Access.Control, r As DAO.Recordset, db As DAO.Database, locked As Boolean, signed As Boolean, id As Long, parentPaint As Boolean, surfacePaint As Boolean, paintHeld As Boolean
 Dim stage As String, failure As Object
 On Error GoTo Failed
 stage = "Save report tools"
 If Not UXToolsCheckpoint() Then Exit Function
 stage = "Flush pending fields": UXFlushSurface
 stage = "Find editor"
 Set f = Forms!frmEditor: Set surface = f!uxFieldSurface.Form
 parentPaint = f.Painting: surfacePaint = surface.Painting
 f!cmdClose.SetFocus
 If section <= 4 Then
  sheet = 0
 ElseIf section <= 6 Then
  sheet = 1
 ElseIf section = 7 Then
  UXToolsSetNotes
  sheet = 8
 Else
  sheet = section
 End If
 'Hide the native child window before suspending parent painting. Otherwise
 'Access can leave its last notes page covering the parent's Review actions.
 If sheet >= 8 Then
  stage = "Hide field surface"
  surface!uxFocusAnchor.SetFocus
  f!cmdClose.SetFocus
  For Each c In surface.Controls
   If c.Name <> "uxFocusAnchor" Then c.Visible = False
  Next
  f!uxFieldSurface.Visible = False
 End If
 f.Painting = False: surface.Painting = False: paintHeld = True
 stage = "Read report state"
 id = Nz(f!txtReportID, 0): Set db = CurrentDb
 If id > 0 Then
  Set r = db.OpenRecordset("SELECT IsArchived,WorkflowState FROM Report WHERE ReportID=" & id, dbOpenSnapshot)
  'A signed report keeps its fields open: the first edit asks to reopen it.
  locked = r!IsArchived Or (r!WorkflowState <> "Draft" And r!WorkflowState <> "Signed")
  signed = (r!WorkflowState = "Signed"): r.Close
 End If
 stage = "Show page controls"
 For Each c In f.Controls
  If Left$(c.Tag, 6) = "LOCAL:" Then
   If c.Visible <> (CLng(Mid$(c.Tag, 7)) = sheet) Then c.Visible = (CLng(Mid$(c.Tag, 7)) = sheet)
  End If
 Next
 UXEnable f!cmdSave, Not locked And Not signed: UXVisualSet f!cboKind, "Locked", locked Or signed
 If UXHasControl(f, "cmdDisposeDrafts") Then UXEnable f!cmdDisposeDrafts, signed
 UXVisualSet f!uxLocked, "Caption", IIf(locked, "Read only. Reopen local approval or recover the report to edit.", IIf(signed, SignedReportCaption(id), ""))
 Select Case sheet
  Case 0: f!uxSection.Caption = "Front Page"
  Case 1: f!uxSection.Caption = "Back Page"
  Case 7: f!uxSection.Caption = "Report notes (local)"
  Case 8: f!uxSection.Caption = "Report tools"
  Case 9: f!uxSection.Caption = "History (local)"
 End Select
 If sheet < 2 Then
  stage = "Render page fields": UXRenderFixedSheet sheet, locked
 ElseIf sheet = 7 Then
  stage = "Render notes": UXSurfaceSection 7, locked
 End If
 UXVisualSet f!uxFrontPage, "FontBold", (sheet = 0): UXVisualSet f!uxBackPage, "FontBold", (sheet = 1)
 stage = "Arrange layout"
 If Not UXFixedResize() Then GoTo Finished
 stage = "Refresh page"
 If sheet = 9 Then f!lstRevisions.Requery
 If sheet = 8 Then UXToolsRefresh
 If sheet = 7 Then UXSortHeaders Forms!frmEditor!uxFieldSurface.Form
 stage = "Refresh editor"
 If Not UXRefreshEditor() Then GoTo Finished
 stage = "Refresh review actions"
 If Not UXHeaderReviewState() Then GoTo Finished
 f!uxFieldSurface.Visible = (sheet < 8)
 If Not UXEditorStarting() Then UXPaintButtons f
 UXFixedSelect = True
Finished:
 If paintHeld Then
  surface.Painting = surfacePaint: f.Painting = parentPaint
  If parentPaint Then f.Repaint
 End If
 Exit Function
Failed:
 'Capture first: On Error and cleanup calls reset Err.
 Set failure = SwiftFailure("modReportPages", "UXFixedSelect", stage, Err.Number, Err.Description, Err.Source)
 On Error Resume Next
 f!uxError.Caption = Left$("Unable to open report page (" & stage & "): " & SwiftRedact(CStr(failure("Description"))), 255)
 f!uxError.ControlTipText = Left$(SwiftFailureText(failure), 255)
 UXFixedSelect = False
 Resume Finished
End Function
'Outline grouped blocks as the printed form does: component (5), occasion (10-13)
'and report type (16-19). Each box surrounds the visible fields and their labels.
Private Sub UXFixedGroupBoxes(ByVal f As Access.Form)
 Dim groups As Variant, keys As Variant, key As Variant, i As Long, c As Access.Control, l As Access.Control, x1 As Long, y1 As Long, x2 As Long, y2 As Long, found As Boolean
 groups = Array("ComponentActive,ComponentTAR,ComponentInactive,ComponentATADSW", "OccasionPeriodic,OccasionDetachment,OccasionFrocking,OccasionSpecial", "ObservationStatus,ReportRegular,ReportConcurrent,ReportOperationalCommander")
 For i = 0 To UBound(groups)
  If UXHasControl(f, "uxGroupBox" & i) Then
   found = False: x1 = 0: y1 = 0: x2 = 0: y2 = 0
   For Each key In Split(groups(i), ",")
    If Len(UXFieldControl(CStr(key))) > 0 Then
     Set c = f.Controls(UXFieldControl(CStr(key))): Set l = f.Controls("label" & key)
     If c.Visible Then
      If Not found Then x1 = c.Left: y1 = c.Top: x2 = c.Left + c.Width: y2 = c.Top + c.Height: found = True
      If l.Left < x1 Then x1 = l.Left
      If c.Left < x1 Then x1 = c.Left
      If l.Top < y1 Then y1 = l.Top
      If c.Top < y1 Then y1 = c.Top
      If l.Left + l.Width > x2 Then x2 = l.Left + l.Width
      If c.Left + c.Width > x2 Then x2 = c.Left + c.Width
      If c.Top + c.Height > y2 Then y2 = c.Top + c.Height
      If l.Top + l.Height > y2 Then y2 = l.Top + l.Height
     End If
    End If
   Next
   If found Then Place f, "uxGroupBox" & i, x1 - 70, y1 - 60, x2 - x1 + 140, y2 - y1 + 120 Else f.Controls("uxGroupBox" & i).Visible = False
  End If
 Next
End Sub
'A locked field reads as plain text on the page color rather than a dimmed control.
'Its value stays in normal ink and can still be selected and read aloud.
Private Sub UXFixedReadOnly(ByVal c As Access.Control, ByVal readOnly As Boolean)
 UXVisualSet c, "Locked", readOnly
 If c.ControlType = acCheckBox Then Exit Sub
 'An editable field keeps its linked-record color; only the read-only color is undone.
 If readOnly Then
  UXVisualSet c, "BackColor", UXColor("Canvas")
 ElseIf c.BackColor = UXColor("Canvas") Then
  UXVisualSet c, "BackColor", UXColor("WhiteInput")
 End If
End Sub
Private Sub UXRenderFixedSheet(ByVal page As Long, ByVal locked As Boolean)
 Dim f As Access.Form, row As Variant, parts As Variant, key As String, kind As String, c As Access.Control, l As Access.Control, y As Long, bottom As Long, trait As Boolean, flag As Boolean, comment As Boolean, order As Long
 Dim caption As String, x As Long, w As Long, h As Long, heads As Long, labelSize As Long, labelGap As Long, charWidth As Long
 Set f = Forms!frmEditor!uxFieldSurface.Form: kind = Nz(Forms!frmEditor!cboKind, "EVAL")
 'The Back Page reads in sections like the paper blocks, with 9-point captions.
 labelSize = IIf(page = 1, 9, 8): labelGap = IIf(page = 1, 250, 230): charWidth = IIf(page = 1, 80, 72)
 f!uxFocusAnchor.SetFocus
 For Each c In f.Controls
  If c.Name <> "uxFocusAnchor" And c.Visible Then c.Visible = False
 Next
 renders = renders + 1
 'A field's geometry and fonts depend only on report type and key, so a page
 'shown again in this session only needs its fields reshown, locked and validated.
 'Access charges for every property write, even an unchanged value, so each control
 'gets its final geometry once and other properties are written only when they differ.
 If placedKeys Is Nothing Or placedKind <> kind Then Set placedKeys = CreateObject("Scripting.Dictionary"): placedKind = kind
 For Each row In ReportPageRows(kind, page)
  parts = Split(CStr(row), "|"): key = parts(0): y = CLng(parts(2))
  If key = "@guidance" Then
   If f.Section(acDetail).Height < y + CLng(parts(4)) + 200 Then f.Section(acDetail).Height = y + CLng(parts(4)) + 200
   Place f, "uxTraitGuidance", CLng(parts(1)), y, CLng(parts(3)), CLng(parts(4))
  ElseIf key = "@section" Then
   If UXHasControl(f, "uxSectionHead" & heads) Then
    UXVisualSet f.Controls("uxSectionHead" & heads), "Caption", parts(5)
    Place f, "uxSectionHead" & heads, CLng(parts(1)), y, CLng(parts(3)), CLng(parts(4))
    Place f, "uxSectionRule" & heads, CLng(parts(1)), y + CLng(parts(4)) + 20, CLng(parts(3)), 0
   End If
   heads = heads + 1
  ElseIf placedKeys.Exists(key) Then
   Set c = f.Controls(UXFieldControl(key))
   f.Controls("label" & key).Visible = True: c.Visible = True
   UXFixedReadOnly c, locked Or Not UXFieldApplies(key, kind)
   If kind = "CHIEFEVAL" And IsTraitKey(key) Then
    Set l = f.Controls("uxChiefGuidance" & Mid$(key, 6))
    UXVisualSet l, "Caption", CatalogueTraitDescription(kind, CLng(Mid$(key, 6)), Nz(Forms!frmEditor.Controls("cbo" & key), "")): l.Visible = True
   End If
   If key = "OfficialComments" Then f!uxNarrativeCount.Visible = True: f!cmdSnippets.Visible = True: UXEnable f!cmdSnippets, Not locked: f!cmdSpelling.Visible = True: UXEnable f!cmdSpelling, Not locked
   UXSurfaceValidate key
   bottom = y + CLng(parts(4)) + IIf(key = "OfficialComments", 1450, 650)
   If f.Section(acDetail).Height < bottom Then f.Section(acDetail).Height = bottom
  Else
   trait = IsTraitKey(key): flag = UXFieldFlag(key): comment = (key Like "Trait##Comment#")
   x = CLng(parts(1)): w = CLng(parts(3)): h = CLng(parts(4)): caption = UXFieldCaption(key, kind)
   Set l = f.Controls("label" & key): Set c = f.Controls(UXFieldControl(key))
   'Compact rows like the printed form: an 8-point caption line, then the field.
   UXVisualSet l, "Caption", IIf(comment, "Comment " & Right$(key, 1), Replace(caption, "&", "&&")): UXVisualSet l, "FontSize", labelSize
   If flag Then
    Place f, l.Name, x + 350, y, w - 350, 430
    Place f, c.Name, x, y + 40, 280, 280
   Else
    'A caption too long for one line takes two, rising into the gap above its field.
    Place f, l.Name, x, IIf(w < Len(caption) * charWidth, y + labelGap - 410 - 30 * (labelSize - 8), y), IIf(trait, IIf(kind = "CHIEFEVAL", 3300, 4000), w), IIf(comment, 190, IIf(w < Len(caption) * charWidth, 400 + 40 * (labelSize - 8), labelGap - 10))
    If trait Then
     Place f, c.Name, IIf(kind = "CHIEFEVAL", 3600, 4400), y, 1000, h
    Else
     Place f, c.Name, x, y + IIf(comment, 200, labelGap), w, h
    End If
   End If
   If c.TabIndex <> order Then c.TabIndex = order
   order = order + 1
   UXFixedReadOnly c, locked Or Not UXFieldApplies(key, kind)
   If c.ControlType <> acCheckBox Then UXVisualSet c, "FontName", IIf(comment, "Times New Roman", "Segoe UI"): UXVisualSet c, "FontSize", IIf(comment, 12, 10)
   If trait And kind = "CHIEFEVAL" Then
    Set l = f.Controls("uxChiefGuidance" & Mid$(key, 6))
    Place f, l.Name, 180, y + 430, 4400, 1900
    UXVisualSet l, "Caption", CatalogueTraitDescription(kind, CLng(Mid$(key, 6)), Nz(Forms!frmEditor.Controls("cbo" & key), ""))
    UXVisualSet l, "FontName", "Times New Roman": UXVisualSet l, "FontSize", 8
   End If
   If comment Then
    UXVisualSet c, "LeftMargin", 0: UXVisualSet c, "RightMargin", 0: UXVisualSet c, "TopMargin", 0: UXVisualSet c, "BottomMargin", 0
    UXVisualSet c, "EnterKeyBehavior", True: UXVisualSet c, "ScrollBars", 2
    UXVisualSet c, "ControlTipText", UXFieldCaption("Trait" & Mid$(key, 6, 2), kind) & " / authored performance comment " & Right$(key, 1)
   End If
   'Comments and block 44 wrap as Swift's PDF prints them: its font, size, width and height.
   If key = "Qualifications" And UXFieldApplies(key, kind) Then UXNarrativeLayout c, kind, 0, key
   If key = "OfficialComments" Then
    UXNarrativeLayout c, kind, 0
    Place f, "uxNarrativeCount", c.Left, c.Top + c.Height + 260, 11400, 400
    Place f, "cmdSnippets", 180, c.Top + c.Height + 700, 3200, 400: UXEnable f!cmdSnippets, Not locked
    Place f, "cmdSpelling", 3500, c.Top + c.Height + 700, 2400, 400: UXEnable f!cmdSpelling, Not locked
   End If
   Place f, "err" & key, x, y + IIf(trait, 390, IIf(flag, 430, h + labelGap + 10)), w, 190
   UXVisualSet f.Controls("err" & key), "FontSize", 8
   UXSurfaceValidate key
   bottom = y + h + IIf(key = "OfficialComments", 1450, 650)
   If f.Section(acDetail).Height < bottom Then f.Section(acDetail).Height = bottom
   placedKeys(key) = True
  End If
 Next
 If f.Width <> 12200 Then f.Width = 12200
 'The page is always narrower than its viewport, so it only scrolls down.
 f.ScrollBars = 2
 'Pages shown again keep their geometry: the date fields start from the caption width.
 If f!txtCounselingDate.Visible Then
  Set c = f!txtCounselingDate: w = f!labelCounselingDate.Width
  Place f, "uxCounselingCalendar", c.Left + w - 1150, c.Top, 1150, c.Height
  If c.Width <> w - 1250 Then c.Width = w - 1250
  UXEnable f!uxCounselingCalendar, Not locked
 End If
 If f!txtReadinessDate.Visible Then
  Set c = f!txtReadinessDate: w = f!labelReadinessDate.Width
  Place f, "uxReadinessCalendar", c.Left + w - 800, c.Top, 800, c.Height
  If c.Width <> w - 860 Then c.Width = w - 860
  UXEnable f!uxReadinessCalendar, Not locked
 End If
 If f!txtCounselorName.Visible Then
  Set c = f!labelCounselorName
  Place f, "uxCounselorPicker", c.Left, c.Top - 40, c.Width, 280
  UXVisualSet f!uxCounselorPicker, "FontSize", 8: UXEnable f!uxCounselorPicker, Not locked
  c.Visible = False
 End If
 UXFixedGroupBoxes f
 If f!uxTraitGuidance.Visible Then
  For Each row In ReportPageRows(kind, page)
   key = Split(CStr(row), "|")(0)
   If IsTraitKey(key) Then UXSurfaceTrait CLng(Mid$(key, 6)): Exit For
  Next
 End If
End Sub
'Used by validation findings and legacy detail actions to select the actual page.
Public Function UXFixedOpenField(ByVal key As String) As Boolean
 Dim page As Long
 page = ReportPageForField(Nz(Forms!frmEditor!cboKind, "EVAL"), key)
 UXFixedOpenField = UXSelectSection(IIf(page = 0, 0, 5))
End Function

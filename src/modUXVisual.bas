Attribute VB_Name = "modUXVisual"
Option Explicit
Private painting As Boolean
' Section 508 503.2: under a Windows high-contrast theme every role maps to a
' system color, so the user's theme decides color and contrast.
Private Declare PtrSafe Function SystemParametersInfoW Lib "user32" (ByVal action As Long, ByVal param As Long, ByRef value As Any, ByVal winIni As Long) As Long
Private Type HighContrastInfo
 size As Long
 flags As Long
 scheme As LongPtr
End Type
Private contrastKnown As Boolean, contrastOn As Boolean, contrastTest As Variant
' The main action of each window, by control name. Mark signed is the last step,
' not the main one, so it is not here.
Private Const UX_MAIN_BUTTONS As String = "|cmdsave|cmdapply|cmdcreate|cmdimport|cmdexport|cmdopen|cmdsetup|cmdcontinue|cmdgenerate|cmdexportgroup|cmdbackup|cmdswitch|cmdinsert|"
Public Function UXHighContrast() As Boolean
 Dim info As HighContrastInfo
 If Not IsEmpty(contrastTest) Then UXHighContrast = contrastTest: Exit Function
 info.size = LenB(info)
 If SystemParametersInfoW(&H42, info.size, info, 0) <> 0 Then UXHighContrast = ((info.flags And 1) = 1)
End Function
' Test hook: True or False forces the theme; no argument asks Windows again.
Public Function UXHighContrastTestMode(Optional ByVal value As Variant) As Boolean
 If IsMissing(value) Then contrastTest = Empty Else contrastTest = CBool(value)
 contrastOn = UXHighContrast(): contrastKnown = True
 UXHighContrastTestMode = contrastOn
End Function
Public Function UXColor(ByVal role As String) As Long
 ' Generated from src/ux-palette.json by scripts/sync-ux-palette.ps1: edit the palette, not this function.
 If Not contrastKnown Then contrastOn = UXHighContrast(): contrastKnown = True
 If contrastOn Then
  Select Case role
   Case "Rail", "Primary", "Active": UXColor = &H8000000D  ' Highlight
   Case "White": UXColor = &H8000000E  ' HighlightText
   Case "Ink", "Border", "WarningInk", "ErrorInk", "SuccessInk", "HelpInk", "Muted", "GroupBoxBorder": UXColor = &H80000008  ' WindowText
   Case Else: UXColor = &H80000005  ' Window
  End Select
  Exit Function
 End If
 Select Case role
  Case "Canvas": UXColor = RGB(244, 247, 251)
  Case "Ink": UXColor = RGB(30, 45, 64)
  Case "Rail": UXColor = RGB(20, 45, 78)
  Case "Primary": UXColor = RGB(36, 91, 143)
  Case "Active": UXColor = RGB(14, 112, 107)
  Case "Neutral": UXColor = RGB(229, 236, 243)
  Case "Inherited": UXColor = RGB(232, 232, 232)
  Case "Border": UXColor = RGB(167, 184, 202)
  Case "Warning": UXColor = RGB(255, 240, 207)
  Case "WarningInk": UXColor = RGB(122, 71, 0)
  Case "Error": UXColor = RGB(252, 232, 232)
  Case "ErrorInk": UXColor = RGB(161, 38, 38)
  Case "Success": UXColor = RGB(226, 242, 233)
  Case "SuccessInk": UXColor = RGB(31, 101, 68)
  Case "Help": UXColor = RGB(238, 232, 250)
  Case "HelpInk": UXColor = RGB(99, 61, 136)
  Case "Muted": UXColor = RGB(86, 100, 116)
  Case "White": UXColor = RGB(255, 255, 255)
  Case "Field": UXColor = RGB(255, 255, 255)
  Case "WhiteInput": UXColor = RGB(255, 255, 255)
  Case "GroupBoxBorder": UXColor = RGB(160, 160, 160)
  Case "AltRow": UXColor = RGB(242, 242, 242)
  Case Else: UXColor = RGB(255, 255, 255)
 End Select
End Function
Public Function UXVisualEvent(ByVal formName As String, ByVal original As String) As Boolean
 If Len(original) > 0 Then Eval original
 UXVisualEvent = UXApplyVisual(Forms(formName))
End Function
Public Function UXApplyVisual(ByVal f As Access.Form) As Boolean
 Dim c As Access.Control, active As Long, key As String, text As String, role As String, tone As String
 If painting Then Exit Function
 painting = True
 On Error GoTo Finished
 contrastOn = UXHighContrast(): contrastKnown = True
 UXVisualSet f.Section(acDetail), "BackColor", UXColor("Canvas")
 If contrastOn Then UXVisualSections f
 active = UXActiveNav(f.Name)
 For Each c In f.Controls
  key = LCase$(c.Name)
  Select Case c.ControlType
   Case acCommandButton
    UXButtonPaint f, c, active
   Case acSubform
    UXPaintSubform c
   Case acLabel
    UXVisualSet c, "ForeColor", UXColor("Ink")
    If key = "uxbrand" Or key = "uxnavcaption" Then UXVisualSet c, "ForeColor", UXColor("White")
    If key = "uxerror" Or key Like "err*" Or key = "uxdirty" Or key = "lblsaved" Or key = "lblrecovery" Or key Like "*status" Or key = "uxscope" Or key = "uxlocked" Then
     role = UXStatusRole(c.Caption, key): tone = "Ink"
     If Len(role) > 0 Then tone = role & "Ink"
     UXVisualSet c, "BackStyle", IIf(Len(role) > 0, 1, 0)
     If Len(role) > 0 Then UXVisualSet c, "BackColor", UXColor(role)
     UXVisualSet c, "ForeColor", UXColor(tone)
    ElseIf key = "uxworkspacewarning" Then
     UXVisualSet c, "BackStyle", IIf(Len(c.Caption) > 0, 1, 0)
     If Len(c.Caption) > 0 Then UXVisualSet c, "BackColor", UXColor("Warning"): UXVisualSet c, "ForeColor", UXColor("WarningInk")
    ElseIf key = "uxnarrativecount" Then
     role = UXNarrativeRole(): UXVisualSet c, "BackStyle", IIf(Len(role) > 0, 1, 0)
     If Len(role) > 0 Then UXVisualSet c, "BackColor", UXColor(role): UXVisualSet c, "ForeColor", UXColor(role & "Ink")
    End If
   Case acRectangle
    If key = "uxrail" Then
     UXVisualSet c, "BackStyle", 1: UXVisualSet c, "BackColor", UXColor("Rail"): UXVisualSet c, "BorderColor", UXColor("Rail")
    ElseIf contrastOn Then
     UXVisualSet c, "BorderColor", UXColor("Border"): UXVisualSet c, "BackColor", UXColor("Canvas")
    End If
   Case acTextBox, acComboBox, acListBox
    If f.Name = "frmUXTraitRows" And (key = "priorita" Or key = "priorpromotion") Then
     UXVisualSet c, "BackColor", UXColor("Neutral"): UXVisualSet c, "ForeColor", UXColor("Muted"): UXVisualSet c, "BorderColor", UXColor("Border")
    ElseIf f.CurrentView = 0 Or c.ControlType = acListBox Or contrastOn Then
     'A locked report field reads as text on the page color (UXFixedReadOnly).
     UXVisualSet c, "BackColor", UXColor(IIf(f.Name = "frmUXEditorFields" And c.Locked, "Canvas", "Field")): UXVisualSet c, "ForeColor", UXColor("Ink"): UXVisualSet c, "BorderColor", UXColor("Border")
    End If
   Case acCheckBox, acOptionGroup, acLine
    If contrastOn Then UXVisualSet c, "BorderColor", UXColor("Border")
  End Select
 Next
 If f.Name = "frmEditor" Then
  If Left$(f!uxITA.Caption, 14) = "ITA (pending):" Then
   f!uxITA.ControlTipText = Left$(f!uxITA.Caption, 255)
   f!uxITA.Caption = Replace(Split(f!uxITA.Caption, ";")(0), "ITA (pending): Numeric average:", "ITA (pending):")
  End If
  If Left$(f!uxSGA.Caption, Len("Summary Group Average (saved values):")) = "Summary Group Average (saved values):" Then
   f!uxSGA.ControlTipText = Left$(f!uxSGA.Caption, 255)
   f!uxSGA.Caption = "Group average (saved): " & Split(Trim$(Mid$(f!uxSGA.Caption, Len("Summary Group Average (saved values):") + 1)), " (")(0)
  End If
 End If
 If f.Name = "frmUXEditorFields" Then UXDirectorySourceStyle
 UXApplyVisual = True
Finished:
 painting = False
End Function

' The main-navigation button that is current on each form (0 = none).
Public Function UXActiveNav(ByVal formName As String) As Long
 Select Case formName
  Case "frmLibrary", "frmEditor", "frmUXImportChoose", "frmPDFImport", "frmUXNativeGroups", "frmRevisionCompare", "frmPDFOutput": UXActiveNav = 1
  Case "frmUXGroups", "frmMajorWorkbench", "frmUXComparison", "frmUXBulk", "frmUXGroupRSCA", "frmUXNewGroup", "frmUXDueGroup", "frmUXGroupReport", "frmUXMembers", "frmUXGroupPolicy", "frmNAVFITExchange": UXActiveNav = 2
  Case "frmMyWork", "frmUXReview", "frmReviewComments", "frmUXNoteRecovery": UXActiveNav = 3
  Case "frmUXResources", "frmUXSeniors", "frmUXSeniorEditor", "frmUXDirectory", "frmUXDirectoryBatch", "frmUXMemberHistory", "frmUXNavyWriter", "frmSnippets", "frmUXRouteTemplates", "frmUXEvalman": UXActiveNav = 4
  Case "frmUXSettings", "frmBackup", "frmRecovery", "frmOperations", "frmSupport": UXActiveNav = 5
 End Select
End Function
' A button's color role and text tone. An unavailable button is always Neutral with
' muted text, so the colors follow Enabled whenever the button is repainted.
' Buttons that lose work or end something for good: red, at the end of their row.
Private Function UXDangerButton(ByVal f As Access.Form, ByVal key As String, ByVal caption As String) As Boolean
 '"Use saved version" keeps the edits, so it is not a loss (frmUXDecision, Review).
 If caption = "Use saved version" Then Exit Function
 If key Like "*archive*" Or key Like "*discard*" Or key Like "*delete*" Then UXDangerButton = True: Exit Function
 Select Case key
  Case "uxundopending", "cmddisposedrafts", "cmdunlink", "cmdundo", "cmdundobatch": UXDangerButton = True
  Case "cmdcancel": UXDangerButton = (f.Name = "frmReportReviewPanel")
 End Select
End Function
Private Sub UXButtonRole(ByVal f As Access.Form, ByVal c As Access.Control, ByVal active As Long, ByRef role As String, ByRef tone As String)
 Dim key As String
 key = LCase$(c.Name)
 role = "Neutral": tone = "Ink"
 If key Like "uxnav#" Then
  role = "Rail": tone = "White"
  If Val(Right$(key, 1)) = active Then role = "Active"
 ElseIf key = "cmdwindowhelp" Or InStr(key, "help") > 0 Or key = "cmdworkspaceguide" Then
  role = "Help": tone = "HelpInk"
 ElseIf c.FontBold And (InStr(key, "tab") > 0 Or InStr(key, "page") > 0 Or key Like "uxsection#" Or InStr("|cmdcomments|cmdroute|cmdchecklist|cmdcalculations|", "|" & key & "|") > 0) Then
  role = "Active": tone = "White"
 ElseIf UXDangerButton(f, key, c.Caption) And c.Caption <> "Unarchive" Then
  'Red marks loss or a large effect, named explicitly, never by a word in the name.
  role = "Error": tone = "ErrorInk"
 ElseIf (c.FontBold Or InStr(1, UX_MAIN_BUTTONS, "|" & key & "|", vbBinaryCompare) > 0) And Not (key = "cmdsave" And (f.Name = "frmSnippets" Or (f.Name = "frmEditor" And Not c.FontBold))) Then
  role = "Primary": tone = "White"
 ElseIf key = "cmdnew" Then
  'One main action per screen: New leads only where there is no available Open, or no Save.
  If Not UXHasControl(f, "cmdSave") Then
   role = "Primary": tone = "White"
   If UXHasControl(f, "cmdOpen") Then
    If f!cmdOpen.Enabled Then role = "Neutral": tone = "Ink"
   End If
  End If
 End If
 If key = "uxdirty" Then
  role = UXStatusRole(c.Caption, key)
  If Len(role) = 0 Then role = "Neutral"
  tone = IIf(role = "Neutral", "Ink", role & "Ink")
 End If
 If Not c.Enabled Then role = "Neutral": tone = "Muted"
End Sub
Private Sub UXButtonPaint(ByVal f As Access.Form, ByVal c As Access.Control, ByVal active As Long)
 Dim role As String, tone As String, key As String
 key = LCase$(c.Name)
 UXVisualSet c, "UseTheme", True: UXVisualSet c, "BorderColor", UXColor("Border")
 If key Like "uxnav#" Then UXVisualSet c, "FontBold", (Val(Right$(key, 1)) = active)
 If key = "uxmarksigned" Or key = "uxmarksignedmember" Or key = "uxmarkgroupsigned" Then UXVisualSet c, "BackStyle", 1
 UXButtonRole f, c, active, role, tone
 UXVisualSet c, "BackColor", UXColor(role): UXVisualSet c, "ForeColor", UXColor(tone)
 UXVisualSet c, "HoverColor", UXColor(role): UXVisualSet c, "PressedColor", UXColor(role)
 UXVisualSet c, "HoverForeColor", UXColor(tone): UXVisualSet c, "PressedForeColor", UXColor(tone)
End Sub
' The form a control is on, through tab pages and option groups.
Private Function UXOwningForm(ByVal c As Object) As Access.Form
 Dim p As Object
 Set p = c.Parent
 Do Until TypeOf p Is Access.Form
  Set p = p.Parent
 Loop
 Set UXOwningForm = p
End Function
' Every button on a form and in its subforms in the colors its state calls for.
Public Sub UXPaintButtons(ByVal f As Access.Form)
 Dim c As Access.Control, active As Long
 On Error Resume Next
 active = UXActiveNav(f.Name)
 For Each c In f.Controls
  If c.ControlType = acCommandButton Then
   UXButtonPaint f, c, active
  ElseIf c.ControlType = acSubform Then
   UXPaintSubform c
  End If
 Next
End Sub
Private Sub UXPaintSubform(ByVal c As Access.Control)
 Dim inner As Access.Form
 On Error Resume Next
 Set inner = c.Form
 If Not inner Is Nothing Then UXPaintButtons inner
End Sub
' Set Enabled through this, never directly: a button is repainted at once, so an
' available button never keeps the unavailable colors, or the reverse. New takes
' its role from Open, so Open's change repaints it too.
Public Sub UXEnable(ByVal c As Access.Control, ByVal value As Variant)
 Dim f As Access.Form
 If c.Enabled <> value Then c.Enabled = value
 If c.ControlType <> acCommandButton Then Exit Sub
 On Error GoTo Finished
 Set f = UXOwningForm(c)
 UXButtonPaint f, c, UXActiveNav(f.Name)
 If LCase$(c.Name) = "cmdopen" And UXHasControl(f, "cmdNew") Then UXButtonPaint f, f!cmdNew, UXActiveNav(f.Name)
Finished:
End Sub
' Buttons whose colors do not match their current state, for tests: "" when all match.
Public Function UXStaleButtons(ByVal f As Access.Form) As String
 Dim c As Access.Control, role As String, tone As String
 For Each c In f.Controls
  If c.ControlType = acCommandButton Then
   UXButtonRole f, c, UXActiveNav(f.Name), role, tone
   If c.BackColor <> UXColor(role) Or c.ForeColor <> UXColor(tone) Then UXStaleButtons = UXStaleButtons & IIf(Len(UXStaleButtons) > 0, ", ", "") & c.Name
  End If
 Next
End Function

Public Function UXVisualRailBack(ByVal formName As String) As Boolean
 Dim f As Access.Form, c As Access.Control
 Set f = Forms(formName)
 If Not UXHasControl(f, "uxRail") Then UXVisualRailBack = True: Exit Function
 For Each c In f.Controls: c.InSelection = False: Next
 f!uxRail.InSelection = True
 DoCmd.RunCommand acCmdSendToBack
 f!uxRail.InSelection = False
 UXVisualRailBack = True
End Function
Public Function UXStatusRole(ByVal caption As String, ByVal key As String) As String
 Dim text As String
 text = LCase$(caption)
 If Len(text) = 0 Then Exit Function
 If InStr(text, "no unsaved edits") > 0 Or Left$(text, 15) = "review updated:" Then
  UXStatusRole = "Success"
 ElseIf key = "uxerror" Or key Like "err*" Or InStr(text, "failed") > 0 Or InStr(text, "not saved") > 0 Or InStr(text, "unavailable") > 0 Then
  UXStatusRole = "Error"
 ElseIf InStr(text, "unsaved") > 0 Or InStr(text, "pending edits") > 0 Or InStr(text, " 1 issue") > 0 Or (InStr(text, "issues") > 0 And InStr(" " & text, " 0 issues") = 0) Or InStr(text, "scope:") > 0 Or InStr(text, "stale") > 0 Then
  UXStatusRole = "Warning"
 ElseIf InStr(text, "saved") > 0 Or InStr(text, "no pending") > 0 Or InStr(text, "approved") > 0 Then
  UXStatusRole = "Success"
 End If
End Function

' Header and footer sections are optional; only high contrast repaints them.
Private Sub UXVisualSections(ByVal f As Access.Form)
 Dim part As Long
 On Error Resume Next
 For part = acHeader To acFooter
  UXVisualSet f.Section(part), "BackColor", UXColor("Canvas")
 Next
End Sub
' Avoid redundant Access property writes and their invalidation/repaint cost.
' Layout code (viewport, sort headers, help button) uses it for geometry too.
Public Sub UXVisualSet(ByVal target As Object, ByVal property As String, ByVal value As Variant)
 If target.Properties(property).Value <> value Then target.Properties(property).Value = value
End Sub

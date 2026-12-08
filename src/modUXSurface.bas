Attribute VB_Name = "modUXSurface"
Option Compare Binary
Option Explicit
Private caretReport As Long, caretKey As String, caretStart As Long
Private surfaceBusy As Boolean
Private surfaceSection As Long
Private layoutBusy As Boolean
Private narrativeFit As Object, narrativePrint As Object, narrativeKey As String
Private block44Print As Object, block44Key As String, printHint As String
Private narrativeHeights As Object
Private nobReplaced As Object, nobReport As Long
Private calendarKey As String

' The editor box matches Swift's PDF: the print box's font, its width and height in
' twips, and the size the PDF prints the current text at (12 pt, or 10 pt when the text
' does not fit at 12). Margins and the vertical scroll bar sit outside the text area.
Private Const UX_PRINT_FRAME As Long = 465 'left and right margins 180, scroll bar 255, borders 30
Private Function UXPrintBox(ByVal kind As String, ByVal key As String) As Variant
    Dim number As Long, row As Variant, parts As Variant
    For number = 1 To 2
        For Each row In PDFPrintRows(kind, number)
            parts = Split(CStr(row), "|")
            If parts(0) = key And parts(9) <> "1" Then UXPrintBox = parts: Exit Function
        Next
    Next
    Err.Raise vbObjectError + 9120, "modUXSurface.UXPrintBox", "No print box for " & kind & " " & key & "."
End Function
Public Function UXNarrativeFont(ByVal kind As String, Optional ByVal key As String = "OfficialComments") As String
    UXNarrativeFont = CStr(UXPrintBox(kind, key)(7))
End Function
Public Function UXNarrativeWidth(ByVal kind As String, Optional ByVal key As String = "OfficialComments") As Long
    UXNarrativeWidth = CLng(Val(UXPrintBox(kind, key)(5)) * 20) + UX_PRINT_FRAME
End Function
'Tall enough to show every line the PDF holds, at 12 pt and at the 10 pt fallback, without
'scrolling: screen lines are taller than printed ones. Never shorter than the print box.
Public Function UXNarrativeHeight(ByVal kind As String, Optional ByVal key As String = "OfficialComments") As Long
    Dim parts As Variant, size As Variant, fit As Object, line As Long, lines As Long, need As Long
    parts = UXPrintBox(kind, key)
    UXNarrativeHeight = CLng(Val(parts(6)) * 20) + 180
    If Not narrativeHeights Is Nothing Then
        If narrativeHeights.Exists(kind & "|" & key) Then UXNarrativeHeight = narrativeHeights(kind & "|" & key): Exit Function
    Else
        Set narrativeHeights = CreateObject("Scripting.Dictionary")
    End If
    On Error GoTo Done
    For Each size In Array(Val(parts(8)), IIf(UBound(parts) >= 14, Val(parts(14)), 0))
        If size > 0 Then
            Set fit = PDFFieldFit(kind, key, "W", CDbl(size))
            line = PDFScreenLineTwips(CStr(parts(7)), CDbl(size))
            If fit("Status") = "Measured" And line > 0 Then
                lines = fit("Capacity"): need = lines * line + 180 + line \ 2
                If need > UXNarrativeHeight Then UXNarrativeHeight = need
            End If
        End If
    Next
    narrativeHeights(kind & "|" & key) = UXNarrativeHeight
Done:
End Function
' The size Swift's PDF prints this text at; the box's own size when it cannot be measured.
Public Function UXNarrativeFontSize(ByVal kind As String, Optional ByVal key As String = "OfficialComments", Optional ByVal text As String = "") As Long
    Dim fit As Object
    UXNarrativeFontSize = CLng(Val(UXPrintBox(kind, key)(8)))
    Set fit = PDFFieldFit(kind, key, text)
    If fit("Status") = "Measured" And fit("Size") > 0 Then UXNarrativeFontSize = CLng(fit("Size"))
End Function
' Keep narrative typography and geometry independent of the general field grid.
' Smaller viewports retain every value and explicitly disclose changed wrapping.
Public Sub UXNarrativeLayout(ByVal c As Access.Control, ByVal kind As String, ByVal available As Long, Optional ByVal key As String = "OfficialComments")
    With c
        .FontName = UXNarrativeFont(kind, key): .FontSize = UXNarrativeFontSize(kind, key, Nz(UXSurfacePending(.Name, Forms!frmEditor.Controls(.Name)), ""))
        .FontBold = False: .FontItalic = False: .FontUnderline = False
        .TextFormat = 0: .TextAlign = 1: .LineSpacing = 0
        .LeftMargin = 90: .RightMargin = 90: .TopMargin = 90: .BottomMargin = 90
        .Width = UXNarrativeWidth(kind, key)
        If available > 0 And .Width > available Then .Width = available
        .Height = UXNarrativeHeight(kind, key)
        .ScrollBars = 2: .EnterKeyBehavior = True
        .ControlTipText = "Plain text in the PDF's font, size and width: it wraps here as it prints."
    End With
End Sub
' Room left in Swift's PDF: lines, and about how many characters, before the text drops
' from 12 to 10 pt, or before it continues on an added page. "" when unmeasured.
Public Function UXPrintHint(ByVal kind As String, ByVal key As String, ByVal text As String) As String
    Dim parts As Variant, size As Double, fallback As Double, fit As Object, smaller As Object, sample As String, average As Double, perLine As Long, room As Long, stage As String
    On Error GoTo Unavailable
    parts = UXPrintBox(kind, key): size = Val(parts(8))
    If UBound(parts) >= 14 Then fallback = Val(parts(14))
    Set fit = PDFFieldFit(kind, key, text, size)
    If fit("Status") <> "Measured" Then Exit Function
    If fit("Overflow") = 0 Then
        room = fit("Capacity") - fit("Lines"): stage = IIf(fallback > 0, " before 10 pt", " before an added page")
    ElseIf fallback > 0 Then
        size = fallback: Set smaller = PDFFieldFit(kind, key, text, size)
        If smaller("Status") <> "Measured" Then Exit Function
        If smaller("Overflow") > 0 Then UXPrintHint = "PDF " & size & " pt: " & smaller("Overflow") & IIf(smaller("Overflow") = 1, " line continues", " lines continue") & " on an added page": Exit Function
        room = smaller("Capacity") - smaller("Lines"): stage = " before an added page"
    Else
        UXPrintHint = "PDF " & size & " pt: " & fit("Overflow") & IIf(fit("Overflow") = 1, " line continues", " lines continue") & " on an added page": Exit Function
    End If
    'Characters per line from this text's own average width (exact for Courier New).
    sample = Replace(Replace(text, vbCr, ""), vbLf, " ")
    If Len(sample) < 40 Then sample = "Led a team of twelve Sailors through a demanding inspection cycle."
    average = PDFOutputTextWidth(sample, CStr(parts(7)), size) / Len(sample)
    If average > 0 Then perLine = Fix((Val(parts(5)) - 1) / average)
    UXPrintHint = "PDF " & size & " pt: " & room & IIf(room = 1, " line", " lines") & " room (about " & room * perLine & " characters)" & stage
    Exit Function
Unavailable:
    UXPrintHint = ""
End Function
' Match the font size to what the PDF prints for the pending text (12 or 10 pt).
Private Sub UXNarrativeSize(ByVal c As Access.Control, ByVal kind As String, ByVal key As String, ByVal fit As Object)
    If fit Is Nothing Then Exit Sub
    If fit("Status") <> "Measured" Or fit("Size") <= 0 Then Exit Sub
    If c.FontSize <> fit("Size") Then c.FontSize = fit("Size")
End Sub
'Line fit text, e.g. "14 of 18 lines in NAVFIT98A" (NAVFITFieldFit) or "14 of 17 lines"
'(PDFFieldFit, Swift's PDF); "" when the field has no print box.
Public Function UXNarrativeFitText(ByVal fit As Object, Optional ByVal navfit As Boolean = True) As String
    Select Case fit("Status")
        Case "Unavailable": UXNarrativeFitText = "Line count unavailable (no printer)"
        Case "Measured"
            UXNarrativeFitText = fit("Lines") & " of " & fit("Capacity") & " lines" & IIf(navfit, " in NAVFIT98A", "")
            'Swift's PDF prints comments at 12 pt, or 10 pt when they do not fit at 12.
            If Not navfit And fit.Exists("Size") Then
                If fit("Size") > 0 Then UXNarrativeFitText = UXNarrativeFitText & " at " & fit("Size") & " pt"
            End If
            If fit("Overflow") > 0 Then
                If navfit Then
                    UXNarrativeFitText = UXNarrativeFitText & ": " & fit("Overflow") & IIf(fit("Overflow") = 1, " line", " lines") & " over its limit"
                Else
                    UXNarrativeFitText = UXNarrativeFitText & ": " & fit("Overflow") & IIf(fit("Overflow") = 1, " line continues", " lines continue") & " on an added page"
                End If
            ElseIf fit("Lines") = fit("Capacity") Then
                UXNarrativeFitText = UXNarrativeFitText & ": last line"
            End If
            If fit("OneWordLast") Then UXNarrativeFitText = UXNarrativeFitText & "; last line holds one word"
    End Select
End Function
'Status colour for the meter: Error past NAVFIT98A's limit, Warning on its last line.
Public Function UXNarrativeRole() As String
    If narrativeFit Is Nothing Then Exit Function
    If narrativeFit("Status") <> "Measured" Then Exit Function
    If narrativeFit("Overflow") > 0 Then
        UXNarrativeRole = "Error"
    ElseIf narrativeFit("Lines") = narrativeFit("Capacity") And narrativeFit("Capacity") > 0 Then
        UXNarrativeRole = "Warning"
    End If
End Function
' Refresh only the narrative caption, including active text not yet posted to Value.
' Lines are NAVFIT98A's (default pitch), with Swift's PDF in the tip; measured once per
' type and text. The dirty timer drives refreshes.
Public Function UXNarrativeStatus() As Boolean
    If Not UXSurfaceAvailable() Then Exit Function
    Dim f As Access.Form, kind As String, caption As String, text As String, role As String
    Set f = Surface(): kind = Nz(Forms!frmEditor!cboKind, "EVAL")
    text = Nz(UXSurfacePending("txtOfficialComments", Forms!frmEditor!txtOfficialComments), "")
    If narrativeFit Is Nothing Or narrativeKey <> kind & "|" & text Then
        Set narrativeFit = NAVFITFieldFit(kind, "OfficialComments", text)
        Set narrativePrint = PDFFieldFit(kind, "OfficialComments", text): narrativeKey = kind & "|" & text
        printHint = UXPrintHint(kind, "OfficialComments", text)
    End If
    UXNarrativeSize f!txtOfficialComments, kind, "OfficialComments", narrativePrint
    'Block 44 follows the same 12 or 10 pt print size on an EVAL.
    If kind = "EVAL" And f!txtQualifications.Visible Then
        Dim block44 As String
        block44 = Nz(UXSurfacePending("txtQualifications", Forms!frmEditor!txtQualifications), "")
        If block44Print Is Nothing Or block44Key <> block44 Then Set block44Print = PDFFieldFit(kind, "Qualifications", block44): block44Key = block44
        UXNarrativeSize f!txtQualifications, kind, "Qualifications", block44Print
    End If
    caption = UXNarrativeFitText(narrativeFit)
    If caption <> "" Then caption = caption & " | "
    caption = caption & Len(text) & " characters"
    If printHint <> "" Then caption = caption & " | " & printHint
    If f!txtOfficialComments.Width < UXNarrativeWidth(kind) Then caption = caption & " | Narrow view: wrapping differs"
    With f!uxNarrativeCount
        If .Caption <> caption Then .Caption = caption
        .ControlTipText = Left$("NAVFIT98A default-pitch print; it warns that text past " & narrativeFit("Capacity") & " lines will be truncated. Swift PDF: " & UXNarrativeFitText(narrativePrint, False) & ". Overflow is retained." & IIf(narrativeFit("Reason") <> "", " " & narrativeFit("Reason"), ""), 255)
        role = UXNarrativeRole()
        UXVisualSet f!uxNarrativeCount, "BackStyle", IIf(role <> "", 1, 0)
        If role <> "" Then UXVisualSet f!uxNarrativeCount, "BackColor", UXColor(role)
        UXVisualSet f!uxNarrativeCount, "ForeColor", UXColor(IIf(role = "", "Ink", role & "Ink"))
    End With
    UXNarrativeStatus = True
End Function

' F1 or the EVALMAN button: EVALMAN at the block of the field with focus (F1) or the
' field last used on the page (the button), otherwise at paragraph 1-2.
Public Function UXEditorEvalman(Optional ByVal fromKey As Boolean = False) As Boolean
    Dim c As Access.Control, key As String, section As Long
    On Error Resume Next
    If fromKey Then Set c = Screen.ActiveControl Else Set c = Forms!frmEditor!uxFieldSurface.Form.ActiveControl
    If Not c Is Nothing Then
        If c.Parent.Name = "frmUXEditorFields" And Left$(c.Tag, 5) = "SURF:" Then key = Mid$(c.Tag, 6)
    End If
    On Error GoTo 0
    section = EvalmanSectionForField(key)
    If section < 0 Then section = EvalmanBlocksSection()
    UXEditorEvalman = UXOpenEvalmanSection(section)
End Function
' Office spelling (local proofing tools only) for one narrative block: the field with focus
' for F7, otherwise the block last used before the button, otherwise the comments. A signed
' report asks to reopen first, as typing does. Corrections go through UXSpellApply.
Public Function UXSpellCheck(Optional ByVal fromKey As Boolean = False) As Boolean
    Dim f As Access.Form, c As Access.Control, key As String, before As String, failure As String, number As Long, kept As Boolean, upper As Variant
    If Not UXSurfaceAvailable() Then Exit Function
    Set f = Surface()
    On Error Resume Next
    If fromKey Then Set c = Screen.ActiveControl Else Set c = Screen.PreviousControl
    key = UXSpellKey(c)
    On Error GoTo Failed
    If key = "" Then key = "OfficialComments": Set c = f.Controls(UXFieldControl(key))
    If Not c.Visible Then Forms!frmEditor!uxError.Caption = "Open the page that shows " & UXFieldCaption(key, Nz(Forms!frmEditor!cboKind, "")) & " to check its spelling.": Exit Function
    If c.Locked Then Exit Function
    If Not UXSignedEditGuard() Then Exit Function
    before = Nz(UXSurfacePending(c.Name, c.Value), "")
    If Len(before) = 0 Then Exit Function
    'SelLength is an Integer; longer text is checked from the start without a selection.
    c.SetFocus: c.SelStart = 0: If Len(before) <= 32767 Then c.SelLength = Len(before)
    'Navy writing uses many all-capital words, which Office skips by default. Check
    'them for this run only, then put back the user's own Access setting.
    upper = UXSpellUppercase(Null)
    DoCmd.RunCommand acCmdSpelling
    Call UXSpellUppercase(upper)
    UXSpellCheck = UXSpellApply(key, before)
    Exit Function
Failed:
    number = Err.Number: failure = Err.Description
    On Error Resume Next
    If Not IsEmpty(upper) Then Call UXSpellUppercase(upper)
    If Len(before) > 0 Then
        Call UXSpellApply(key, before)
        kept = (Nz(UXSurfacePending(c.Name, c.Value), "") <> before)
    End If
    If number = 2501 And Not kept Then Exit Function
    Forms!frmEditor!uxError.Caption = Left$(IIf(number = 2501, "Spell check stopped.", "Spell check is unavailable: Office proofing tools may be missing on this computer.") & IIf(kept, " Corrections you accepted are kept as pending edits.", " Your text is unchanged.") & IIf(number = 2501, "", " " & failure), 255)
End Function
'Sets "Ignore words in UPPERCASE" (False when restore is Null) and returns the
'previous value, or Empty when this Access version has no such option.
Private Function UXSpellUppercase(ByVal restore As Variant) As Variant
    On Error GoTo Unavailable
    UXSpellUppercase = Application.GetOption("Spelling ignore words in UPPERCASE")
    Application.SetOption "Spelling ignore words in UPPERCASE", IIf(IsNull(restore), False, restore)
    Exit Function
Unavailable:
    UXSpellUppercase = Empty
End Function
' The narrative block and cursor last used in the open report, so a snippet chosen in
' its own window goes where the contributor was writing (P03).
Public Function UXNarrativeCaret(ByVal key As String) As Boolean
    On Error GoTo Unavailable
    Dim c As Access.Control
    Set c = Surface().Controls(UXFieldControl(key))
    caretStart = c.SelStart: caretKey = key: caretReport = Nz(Forms!frmEditor!txtReportID, 0)
    UXNarrativeCaret = True
Unavailable:
End Function
' The recorded block and cursor for this report: False when none was recorded.
Public Function UXNarrativeTarget(ByRef key As String, ByRef start As Long) As Boolean
    If Len(caretKey) = 0 Or Not UXSurfaceAvailable() Then Exit Function
    If caretReport <> Nz(Forms!frmEditor!txtReportID, 0) Then Exit Function
    key = caretKey: start = caretStart: UXNarrativeTarget = True
End Function
Public Sub UXNarrativeMoveCaret(ByVal key As String, ByVal start As Long)
    caretKey = key: caretStart = start: caretReport = Nz(Forms!frmEditor!txtReportID, 0)
End Sub
' The narrative key a spell check covers for this control, or "".
Public Function UXSpellKey(ByVal c As Access.Control) As String
    Dim key As String
    If c Is Nothing Then Exit Function
    If c.Parent.Name <> "frmUXEditorFields" Or Left$(c.Tag, 5) <> "SURF:" Then Exit Function
    key = Mid$(c.Tag, 6)
    If key = "OfficialComments" Or key = "CommandEmployment" Or key = "DutyDescription" Or key = "Qualifications" Or key Like "Trait3#Comment#" Then UXSpellKey = key
End Function
' Enter the text the spelling dialog left in the field as if typed: pending buffer, inline
' validation and recovery follow UXSurfaceSetValue. Unchanged text changes nothing.
Public Function UXSpellApply(ByVal key As String, ByVal before As String) As Boolean
    Dim c As Access.Control, after As String
    Set c = Surface().Controls(UXFieldControl(key))
    after = Nz(UXSurfacePending(c.Name, c.Value), "")
    If after = before Then UXSpellApply = True: Exit Function
    UXSpellApply = UXSurfaceSetValue(key, after)
    Call UXEditorChanged()
End Function
Private Function Surface() As Access.Form
    Set Surface = Forms!frmEditor!uxFieldSurface.Form
End Function
'Enter a value as if typed into its visible field: the pending buffer, inline
'validation and recovery checkpoint follow the normal edit path. Nothing is saved.
Public Function UXSurfaceSetValue(ByVal key As String, ByVal value As Variant) As Boolean
    Surface().Controls(UXFieldControl(key)).Value = value
    UXSurfaceSetValue = UXSurfaceEdited(key)
End Function
Public Function UXSurfaceAvailable() As Boolean
    On Error GoTo Missing
    If Not CurrentProject.AllForms("frmEditor").IsLoaded Then Exit Function
    Dim f As Access.Form: Set f = Surface()
    UXSurfaceAvailable = True
Missing:
End Function
Public Function UXDateEntry(ByVal value As Variant) As Variant
    'Calendar choices become invariant strings; incomplete typed entries remain intact.
    If VarType(value) = vbDate Then UXDateEntry = Format$(value, "yyyy-mm-dd") Else UXDateEntry = value
End Function
'Block 20's PFA date is a month: any date in it, MM/YY or M/YY, stores as the first
'of that month (YYYY-MM-01) and shows as MM/YY. Other text stays raw for correction.
Public Function UXReadinessDateEntry(ByVal value As Variant) As Variant
    Dim text As String, parts As Variant, monthNumber As Long, yearNumber As Long
    If VarType(value) = vbDate Then UXReadinessDateEntry = Format$(DateSerial(Year(value), Month(value), 1), "yyyy-mm-dd"): Exit Function
    If IsNull(value) Then UXReadinessDateEntry = Null: Exit Function
    text = Trim$(CStr(value)): UXReadinessDateEntry = value
    If Len(text) = 0 Then UXReadinessDateEntry = Null: Exit Function
    If IsValidIsoDate(text) Then UXReadinessDateEntry = Left$(text, 8) & "01": Exit Function
    If text Like "#/##" Or text Like "##/##" Then
        parts = Split(text, "/"): monthNumber = CLng(parts(0)): yearNumber = 2000 + CLng(parts(1))
        If monthNumber >= 1 And monthNumber <= 12 Then UXReadinessDateEntry = Format$(DateSerial(yearNumber, monthNumber, 1), "yyyy-mm-dd")
    End If
End Function
'The surface's view of a buffer value.
Public Function UXSurfaceShown(ByVal key As String, ByVal value As Variant) As Variant
    UXSurfaceShown = value
    If key = "ReadinessDate" Then
        If IsValidIsoDate(Nz(value, "")) Then UXSurfaceShown = Mid$(value, 6, 2) & "/" & Mid$(value, 3, 2)
    End If
End Function
Public Function UXSurfaceCanonical(ByVal key As String, ByVal value As Variant) As Variant
    If UXFieldFlag(key) Then
        If IsNull(value) Then
            UXSurfaceCanonical = Null
        ElseIf key = "ObservationStatus" Then
            UXSurfaceCanonical = IIf(value, "NOB", "Observed")
        Else
            UXSurfaceCanonical = IIf(value, "Yes", "No")
        End If
    ElseIf key = "ReadinessDate" Then
        UXSurfaceCanonical = UXReadinessDateEntry(value)
    ElseIf UXFieldDate(key) Then
        UXSurfaceCanonical = UXDateEntry(value)
    ElseIf key = "SummaryRank" And InStr(Nz(value, ""), " of ") > 0 Then
        'The block 42 drop-down shows "3 of 12"; its typed text is the rank before " of ".
        UXSurfaceCanonical = Left$(value, InStr(value, " of ") - 1)
    Else
        UXSurfaceCanonical = value
    End If
End Function
Public Function UXSurfacePending(ByVal controlName As String, ByVal fallback As Variant) As Variant
    Dim c As Access.Control, value As Variant, key As String
    UXSurfacePending = fallback
    On Error GoTo Finished
    If Not UXSurfaceAvailable() Then Exit Function
    Set c = Screen.ActiveControl
    If c.Parent.Name <> "frmUXEditorFields" Or c.Name <> controlName Or Left$(c.Tag, 5) <> "SURF:" Then Exit Function
    key = Mid$(c.Tag, 6): value = c.Value
    If c.ControlType = acTextBox Or c.ControlType = acComboBox Then value = c.Text
    UXSurfacePending = UXSurfaceCanonical(key, value)
Finished:
End Function
Public Function UXFlushSurface() As Boolean
    Dim c As Access.Control, key As String, value As Variant
    UXFlushSurface = True
    On Error GoTo Finished
    If Not UXSurfaceAvailable() Then Exit Function
    Set c = Screen.ActiveControl
    If c.Parent.Name <> "frmUXEditorFields" Or Left$(c.Tag, 5) <> "SURF:" Then Exit Function
    key = Mid$(c.Tag, 6): value = UXSurfacePending(c.Name, Forms!frmEditor.Controls(c.Name).Value)
    Forms!frmEditor.Controls(c.Name) = value
Finished:
End Function
' Copy one visible field into the canonical buffer, validate it inline and invalidate
' event-driven checks. Resize only when error visibility changes; preserve field focus.
Public Function UXSurfaceEdited(ByVal key As String) As Boolean
    If surfaceBusy Then Exit Function
    Dim f As Access.Form, name As String, hadError As Boolean
    Set f = Surface(): name = UXFieldControl(key)
    'A signed report asks before the first change; No puts the field back.
    If Not UXSignedEditGuard() Then UXSurfaceRestoreField key: Exit Function
    'Names, grades and titles are formatted at Save (UXFormatTypedFields), not here:
    'Access also raises this event when a resize briefly moves focus mid-typing.
    Forms!frmEditor.Controls(name) = UXSurfaceCanonical(key, f.Controls(name).Value)
    If key = "ObservationStatus" Then
        If Nz(Forms!frmEditor!cboObservationStatus, "") = "NOB" Then UXSetWholeNOB Else UXClearWholeNOB
    End If
    'The printed Yes/No boxes edit one response. Preserve an imported conflict until
    'the contributor deliberately selects a box, then clear its opposite atomically.
    If key = "RetentionYes" Or key = "RetentionNo" Or key = "StatementYes" Or key = "StatementNo" Then
        If Nz(Forms!frmEditor.Controls(name).Value, "") = "Yes" Then
            Dim opposite As String
            If Right$(key, 3) = "Yes" Then opposite = Left$(key, Len(key) - 3) & "No" Else opposite = Left$(key, Len(key) - 2) & "Yes"
            Forms!frmEditor.Controls(UXFieldControl(opposite)) = "No"
        End If
    End If
    hadError = Len(f.Controls("err" & key).Caption) > 0
    Call UXSurfaceValidate(key)
    If hadError <> (Len(f.Controls("err" & key).Caption) > 0) Then
        UXResizeEditor
        f.Controls(name).SetFocus
    End If
    If IsTraitKey(key) Then UXSurfaceTrait CLng(Mid$(key, 6))
    Call UXEditorChanged(): UXRefreshEditor key
    UXSurfaceEdited = True
End Function
Public Function UXSurfaceTrait(ByVal block As Long) As Boolean
    If Not UXSurfaceAvailable() Then Exit Function
    Call ShowTraitGuidance(block)
    If Nz(Forms!frmEditor!cboKind, "") = "CHIEFEVAL" And UXFixedEnabled() Then
        Surface().Controls("uxChiefGuidance" & block).Caption = CatalogueTraitDescription("CHIEFEVAL", block, Nz(Forms!frmEditor.Controls("cboTrait" & block), ""))
        UXSurfaceTrait = True: Exit Function
    End If
    Surface()!uxTraitGuidance = Forms!frmEditor!txtTraitGuidance
    If UXFixedEnabled() Then UXSurfaceTrait = True: Exit Function
    With Surface()!uxTraitGuidance
        If Surface().Width < 7000 Then
            .Left = 200: .Width = Surface().Width - 500
            .Top = Surface().Controls("cboTrait39").Top + 700
        Else
            .Left = Surface().Controls("cboTrait" & block).Left + 1450
            .Width = Surface().Width - .Left - 300: .Top = 200
        End If
        .Height = Surface().Controls("cboTrait39").Top + Surface().Controls("cboTrait39").Height - Surface().Controls("cboTrait33").Top
    End With
    UXSurfaceTrait = True
End Function
Public Function UXSurfaceValidate(ByVal key As String) As Boolean
    Dim value As Variant, message As String, text As String, digitCount As Long, options As String, item As Variant, allowed As Boolean
    value = UXSurfacePending(UXFieldControl(key), Forms!frmEditor.Controls(UXFieldControl(key)).Value)
    text = Nz(value, "")
    If Len(text) > 0 Then
        If UXFieldLimit(key) > 0 And Len(text) > UXFieldLimit(key) Then message = "Use " & UXFieldLimit(key) & " characters or fewer."
        digitCount = UXFieldDigits(key)
        If key = "UnitUIC" Or key = "ReportingSeniorUIC" Then digitCount = 0
        If digitCount > 0 And (Len(text) <> digitCount Or text Like "*[!0-9]*") Then message = "Enter exactly " & digitCount & " digits."
        If key = "SummaryRank" And (text Like "*[!0-9]*" Or Not text Like "*[1-9]*") Then message = "Enter a whole number, 1 for the top."
        If UXFieldDate(key) Then
            If key = "ReadinessDate" Then
                If Not IsValidIsoDate(text) Then message = "Enter the month and year as MM/YY."
            ElseIf Not IsDate(text) And Not (key = "CounselingDate" And IsCounselingStatus(text)) Then
                message = "Enter a valid date."
            End If
        End If
        If (key = "UnitUIC" Or key = "ReportingSeniorUIC") And Not IsValidPolicyUIC(text) Then message = "Enter four digits followed by one letter or digit."
        options = UXFieldOptions(key)
        If Len(options) > 0 Then
            For Each item In Split(options, ";"): If CStr(item) = text Then allowed = True
            Next
            If Not allowed Then message = "Choose a listed value or clear this entry."
        End If
    End If
    If UXSurfaceAvailable() And UXHasControl(Surface(), "err" & key) Then
        With Surface().Controls("err" & key)
            .Caption = message: .Visible = (Len(message) > 0 And Surface().Controls(UXFieldControl(key)).Visible)
        End With
    End If
    UXSurfaceValidate = (Len(message) = 0)
End Function
Public Function UXSurfaceCheckAll() As Boolean
    Dim key As Variant, errors As String, label As String, valid As Boolean
    Call UXFlushSurface: valid = True
    For Each key In DraftFieldKeys()
        If UXFieldControl(CStr(key)) <> "" And Not UXFieldLegacy(CStr(key)) Then
            If Not UXSurfaceValidate(CStr(key)) Then
                valid = False: label = UXFieldCaption(CStr(key), Nz(Forms!frmEditor!cboKind, "EVAL"))
                If Len(errors) > 0 Then errors = errors & ";"
                errors = errors & CStr(key) & ";" & Replace(label, ";", ",")
            End If
        End If
    Next
    Forms!frmEditor!uxErrorList.RowSourceType = "Value List"
    Forms!frmEditor!uxErrorList.RowSource = errors
    Forms!frmEditor!uxErrorList.Visible = Not valid
    If Not valid Then Forms!frmEditor!uxError.Caption = "Correct these entries before saving; your pending values are kept."
    UXResizeEditor
    UXSurfaceCheckAll = valid
End Function
Public Function UXSurfaceErrorSelected() As Boolean
    Dim key As String
    key = Nz(Forms!frmEditor!uxErrorList, ""): If Len(key) = 0 Then Exit Function
    If UXFixedEnabled() Then UXFixedOpenField key Else UXSelectSection UXFieldSection(key)
    Forms!frmEditor!uxFieldSurface.SetFocus
    Surface().Controls(UXFieldControl(key)).SetFocus
    UXSurfaceErrorSelected = True
End Function
' Synchronize the visible section from the unbound buffer while preserving active
' typed text; the busy flag prevents recursive surface updates.
'Show one field's buffer value again, including the active control.
Public Sub UXSurfaceRestoreField(ByVal key As String)
    Dim c As Access.Control, value As Variant, failure As Object
    On Error GoTo Failed
    Set c = Surface().Controls(UXFieldControl(key)): value = Forms!frmEditor.Controls(c.Name).Value
    surfaceBusy = True
    If UXFieldFlag(key) Then
        If IsNull(value) Or Len(Nz(value, "")) = 0 Then c.Value = False Else If key = "ObservationStatus" Then c.Value = (value = "NOB") Else c.Value = (value = "Yes")
    Else
        c.Value = UXSurfaceShown(key, value)
    End If
    surfaceBusy = False
    Exit Sub
Failed:
    Set failure = SwiftFailure("modUXSurface", "UXSurfaceRestoreField", "Restore field " & key, Err.Number, Err.Description, Err.Source)
    surfaceBusy = False
    On Error Resume Next
    Forms!frmEditor!uxError.Caption = Left$("Could not restore field " & key & ". Buffer values are retained. " & SwiftRedact(CStr(failure("Description"))), 255)
    Forms!frmEditor!uxError.ControlTipText = Left$(SwiftFailureText(failure), 255)
    On Error GoTo 0
End Sub
Public Function UXSurfaceRefresh() As Boolean
    Dim f As Access.Form, c As Access.Control, key As String, value As Variant, active As String, stage As String, failure As Object, choices As String
    If surfaceBusy Then UXSurfaceRefresh = True: Exit Function
    If Not UXSurfaceAvailable() Then Exit Function
    On Error GoTo Failed
    stage = "Find field surface"
    Set f = Surface(): surfaceBusy = True
    'No active control is normal while a form is opening. Only this probe is optional.
    On Error Resume Next
    If Screen.ActiveControl.Parent.Name = f.Name Then active = Screen.ActiveControl.Name
    On Error GoTo Failed
    For Each c In f.Controls
        If Left$(c.Tag, 5) = "SURF:" And c.Name <> active Then
            key = Mid$(c.Tag, 6): stage = "Refresh field " & key
            value = Forms!frmEditor.Controls(c.Name).Value
            If UXFieldFlag(key) Then
                If IsNull(value) Or Len(Nz(value, "")) = 0 Then c.Value = False Else If key = "ObservationStatus" Then c.Value = (value = "NOB") Else c.Value = (value = "Yes")
            Else
                If key = "SummaryRank" Then
                    choices = UXRankChoices(Nz(Forms!frmEditor!txtReportID, 0), value)
                    If c.RowSource <> choices Then c.RowSource = choices
                End If
                value = UXSurfaceShown(key, value)
                If Not SameFieldValue(c.Value, value) Then c.Value = value
            End If
        End If
    Next
    UXDirectorySourceStyle
    stage = "Refresh narrative status"
    If UXHasControl(f, "uxNarrativeCount") Then Call UXNarrativeStatus()
    UXSurfaceRefresh = True
Finished:
    surfaceBusy = False
    Exit Function
Failed:
    Set failure = SwiftFailure("modUXSurface", "UXSurfaceRefresh", stage, Err.Number, Err.Description, Err.Source)
    On Error Resume Next
    Forms!frmEditor!uxError.Caption = Left$("Display refresh failed (" & stage & "). Pending values are retained. " & SwiftRedact(CStr(failure("Description"))), 255)
    Forms!frmEditor!uxError.ControlTipText = Left$(SwiftFailureText(failure), 255)
    Resume Finished
End Function
Public Function UXLayoutBand(ByVal key As String) As String
    Select Case key
        Case "MemberFirstName", "MemberLastName", "MemberMiddleInitial", "MemberSuffix": UXLayoutBand = "name-parts"
        Case "OfficialName", "RankRate", "Designator", "MemberSSN": UXLayoutBand = "member"
        Case "ComponentActive", "ComponentTAR", "ComponentInactive", "ComponentATADSW": UXLayoutBand = "component"
        Case "UnitUIC", "ShipStation", "PromotionStatus", "DateReported": UXLayoutBand = "command"
        Case "OccasionPeriodic", "OccasionDetachment", "OccasionFrocking", "OccasionSpecial": UXLayoutBand = "occasion"
        Case "PeriodStart", "PeriodEnd": UXLayoutBand = "period"
        Case "ObservationStatus", "ReportRegular", "ReportConcurrent", "ReportOperationalCommander": UXLayoutBand = "report-kind"
        Case "ReadinessDate", "ReadinessSummary", "ReadinessDetail", "BilletSubcategory": UXLayoutBand = "readiness"
        Case "RetentionYes", "RetentionNo": UXLayoutBand = "retention"
        Case "StatementYes", "StatementNo": UXLayoutBand = "statement"
        Case Else: UXLayoutBand = "details"
    End Select
End Function
Public Function UXLayoutKeys(ByVal section As Long, ByVal kind As String) As Variant
    UXLayoutKeys = UXSectionKeys(IIf(section = 1, 0, section), kind)
End Function
Public Function UXLayoutWidth(ByVal key As String, ByVal available As Long, Optional ByVal kind As String = "") As Long
    Dim result As Long
    If Len(kind) = 0 Then kind = Nz(Forms!frmEditor!cboKind, "EVAL")
    If UXFieldFlag(key) Then
        result = 550 + Len(UXFieldCaption(key, kind)) * 100
    Else
        Select Case key
            Case "OfficialName", "ReportingSeniorName", "CounselorName", "ShipStation": result = available \ 2
            Case "MemberMiddleInitial", "MemberSuffix", "RankRate", "UnitUIC", "ReportingSeniorGrade", "ReportingSeniorUIC", "ReportingSeniorState": result = 1600
            Case Else
                If UXFieldDate(key) Then
                    result = 2300
                ElseIf UXFieldLimit(key) > 0 And UXFieldLimit(key) <= 12 Then
                    result = 2200
                Else
                    result = 3500
                End If
        End Select
    End If
    If Not UXFieldMultiline(key) And Not IsTraitKey(key) Then
        If result < Len(UXFieldCaption(key, kind)) * 100 Then result = Len(UXFieldCaption(key, kind)) * 100
    End If
    If result > available Then result = available
    UXLayoutWidth = result
End Function
' Show and lay out applicable fields for one official/local section without discarding
' pending buffer values; report type determines labels and available blocks.
' Block 42 choices in the editor: 1 to the size of the report's summary group, each
' shown as "N of size". A saved rank above the size widens the list so it still shows.
Public Function UXRankChoices(ByVal reportID As Long, ByVal current As Variant) As String
    Dim size As Long, i As Long
    If reportID > 0 Then size = Nz(MajorScalar("SELECT Count(*) FROM GroupMember WHERE GroupID In (SELECT TOP 1 m.GroupID FROM GroupMember AS m INNER JOIN SummaryGroup AS g ON m.GroupID=g.GroupID WHERE m.ReportID=" & reportID & " AND Not g.IsArchived ORDER BY m.GroupID DESC)"), 0)
    If Len(Nz(current, "")) > 0 And Len(Nz(current, "")) <= 4 And Not Nz(current, "") Like "*[!0-9]*" Then
        If CLng(current) > size Then size = CLng(current)
    End If
    If size < 1 Then size = 1
    For i = 1 To size: UXRankChoices = UXRankChoices & IIf(i > 1, ";", "") & i & ";" & i & " of " & size: Next
End Function
Public Function UXSurfaceSection(ByVal section As Long, ByVal locked As Boolean) As Boolean
    On Error GoTo Failed
    Dim f As Access.Form, c As Access.Control, key As Variant, kind As String, row As Long, slot As Long, top As Long, x As Long, multi As Boolean, applicable As Boolean, tabOrder As Long, columns As Long, cellWidth As Long, usableWidth As Long, band As String, priorBand As String, rowHeight As Long, fieldWidth As Long, flag As Boolean
    Set f = Surface(): surfaceSection = section: kind = Nz(Forms!frmEditor!cboKind, "EVAL")
    UXFixedForgetLayout
    'Access keeps a subform's last focused field even when focus leaves the
    'parent. Move to a permanent anchor before hiding any section controls.
    usableWidth = Forms!frmEditor!uxFieldSurface.Width - 800
    columns = IIf(usableWidth >= 14000, 3, 2)
    If section = 4 Then columns = 2
    cellWidth = (usableWidth - 300) \ 2
    If section = 4 And usableWidth < 6500 Then cellWidth = usableWidth
    If cellWidth > 6500 Then cellWidth = 6500
    f!uxFocusAnchor.SetFocus
    For Each c In f.Controls
        If c.Name <> "uxFocusAnchor" Then
            c.Visible = False: c.Left = 200: c.Top = 200: c.Width = 200
        End If
    Next
    If section = 7 Then
        Forms!frmEditor!uxFieldSurface.Visible = True
        UXSurfaceSection = UXNotesSection(f, usableWidth): Exit Function
    End If
    top = 200: x = 200
    For Each key In UXLayoutKeys(section, kind)
        If Not UXFieldLegacy(key) And key <> "FormKind" Then
            multi = UXFieldMultiline(key): applicable = UXFieldApplies(key, kind): flag = UXFieldFlag(key)
            band = UXLayoutBand(CStr(key))
            fieldWidth = UXLayoutWidth(CStr(key), usableWidth)
            If section = 4 Then fieldWidth = cellWidth: band = CStr(key)
            If multi Then fieldWidth = usableWidth: band = CStr(key)
            If x > 200 And (band <> priorBand Or x + fieldWidth > usableWidth + 200) Then
                top = top + rowHeight: x = 200: rowHeight = 0
            End If
            Set c = f.Controls("label" & key): c.Caption = Replace(UXFieldCaption(key, kind), "&", "&&"): c.Left = x: c.Top = top: c.Width = fieldWidth: c.Height = 300: c.Visible = True
            Set c = f.Controls(UXFieldControl(key)): c.Left = x: c.Top = top + 320: c.Width = fieldWidth: c.Height = 360: c.Visible = True: c.Locked = locked Or Not applicable
            c.TabIndex = tabOrder: tabOrder = tabOrder + 1
            If flag Then
                c.Top = top: c.Width = 280: c.Height = 280
                With f.Controls("label" & key)
                    .Left = x + 360: .Width = fieldWidth - 360
                End With
            End If
            If multi Then c.Height = 2600
            If key = "OfficialComments" Or (key = "Qualifications" And applicable) Then UXNarrativeLayout c, kind, usableWidth, CStr(key)
            Set c = f.Controls("err" & key): c.Left = x: c.Top = top + IIf(flag, 300, 700): c.Width = fieldWidth: c.Height = 250: c.Visible = True
            If Not applicable Then c.Caption = "Not used on this report type; stored value retained." Else UXSurfaceValidate key
            If multi Then c.Top = top + 2960
            If key = "OfficialComments" Then c.Top = f!txtOfficialComments.Top + f!txtOfficialComments.Height + 40
            If key = "Qualifications" And applicable Then c.Top = f!txtQualifications.Top + f!txtQualifications.Height + 40
            If multi Then
                rowHeight = 3240
                If key = "OfficialComments" Then rowHeight = f!txtOfficialComments.Height + 640
                If key = "Qualifications" And applicable Then rowHeight = f!txtQualifications.Height + 640
            ElseIf flag Then
                If rowHeight < 380 Then rowHeight = 380
            Else
                If rowHeight < 760 Then rowHeight = 760
            End If
            If section = 4 Then
                With f.Controls("label" & key)
                    .Width = cellWidth - 1450: .Height = 360
                End With
                With f.Controls(UXFieldControl(key))
                    .Left = x + cellWidth - 1300: .Top = top: .Width = 1000: .Height = 360
                End With
                f.Controls("err" & key).Top = top + 390
                rowHeight = 600
            End If
            If Len(f.Controls("err" & key).Caption) > 0 Then
                If rowHeight < f.Controls("err" & key).Top - top + 300 Then rowHeight = f.Controls("err" & key).Top - top + 300
            End If
            x = x + fieldWidth + 160: priorBand = band
        End If
    Next
    top = top + rowHeight + 200
    f.Width = Forms!frmEditor!uxFieldSurface.Width - 300
    If section = 4 Then
        f!uxTraitGuidance.Visible = True: f!uxTraitGuidance.TabIndex = tabOrder
        f!uxTraitGuidance.Left = 200 + cellWidth + 300
        f!uxTraitGuidance.Width = cellWidth
        UXSurfaceTrait 33
        If usableWidth < 6500 Then
            f!uxTraitGuidance.Left = 200: f!uxTraitGuidance.Top = top
            f!uxTraitGuidance.Width = usableWidth: top = top + f!uxTraitGuidance.Height + 200
        End If
    End If
    If section = 5 Then
        f!uxNarrativeCount.Top = top: f!uxNarrativeCount.Width = usableWidth: f!uxNarrativeCount.Height = 650: f!uxNarrativeCount.Visible = True
        f!cmdSnippets.Width = 3000: f!cmdSnippets.Top = top + 700: f!cmdSnippets.Visible = True: UXEnable f!cmdSnippets, Not locked
        f!cmdSpelling.Left = f!cmdSnippets.Left + 3200: f!cmdSpelling.Width = 2400: f!cmdSpelling.Top = top + 700: f!cmdSpelling.Visible = True: UXEnable f!cmdSpelling, Not locked
        top = top + 1300
    End If
    f.Section(acDetail).Height = top + 200
    Forms!frmEditor!uxFieldSurface.Visible = (section <= 7)
    If Not UXSurfaceRefresh() Then Exit Function
    UXSurfaceSection = True
    Exit Function
Failed:
    Forms!frmEditor!uxError.Caption = "Section could not open: " & Err.Number & " " & Err.Description
End Function

' Arrange the editor for its viewport while preserving focus and text selection;
' section content and action areas remain separate from saved report data.
Public Function UXResizeEditor(Optional ByVal viewportWidth As Long = 0, Optional ByVal viewportHeight As Long = 0) As Boolean
    If UXFixedEnabled() Then UXResizeEditor = UXFixedResize(viewportHeight, viewportWidth): Exit Function
    Dim f As Access.Form, width As Long, height As Long, contentLeft As Long, contentWidth As Long, footer As Long, i As Long, actions As Variant, active As Access.Control, caret As Long, selection As Long, compact As Boolean, surfaceTop As Long
    If layoutBusy Or Not UXSurfaceAvailable() Then Exit Function
    On Error GoTo Failed
    layoutBusy = True: Set f = Forms!frmEditor
    On Error Resume Next
    Set active = Screen.ActiveControl
    caret = active.SelStart: selection = active.SelLength
    On Error GoTo Failed
    UXFlushSurface
    width = f.InsideWidth: height = f.InsideHeight
    If viewportWidth > 0 Then width = viewportWidth
    If viewportHeight > 0 Then height = viewportHeight
    If width < 4000 Or height < 2000 Then GoTo Finished
    If width > UX_MAX_FORM_WIDTH Then width = UX_MAX_FORM_WIDTH
    compact = (width < UX_COMPACT_WIDTH Or height < 7500)
    If surfaceSection = 5 And width - 7050 < UXNarrativeWidth(Nz(f!cboKind, "EVAL")) Then compact = True
    UXNavigationLayout f, compact, width
    f!uxCompactSection.Visible = compact: f!uxCompactSection = surfaceSection
    If compact Then
        UXCompactEditorGeometry f, width, height
        GoTo Render
    End If
    f.ScrollBars = 0
    f!uxContext.Left = 2850: f!uxContext.Top = 300: f!uxContext.Height = 520
    f!uxReport.Left = 2850: f!uxReport.Top = 850: f!uxReport.Width = width - 5900: f!uxReport.Height = 650
    f!cboKind.Left = width - 2850: f!cboKind.Top = 1000: f!cboKind.Width = 2500
    f!uxTypeCaption.Left = width - 4650: f!uxTypeCaption.Top = 650: f!uxTypeCaption.Width = 4300
    f!uxITA.Left = 2850: f!uxITA.Top = 1800: f!uxITA.Height = 400
    f!uxSGA.Left = 2850: f!uxSGA.Top = 2200: f!uxSGA.Height = 400
    f!uxGroup.Top = 2200
    f!uxAlias.Visible = True: f!uxAlias.Left = 2850: f!uxAlias.Top = 1500: f!uxAlias.Width = width - 3200: f!uxAlias.Height = 280
    contentLeft = 5900: contentWidth = width - contentLeft - 350: footer = height - 1300
    f!uxRail.Height = height - 100
    f!uxContext.Width = width - 3200
    f!uxITA.Width = width - 3200
    f!uxSGA.Width = width - 8000
    f!uxGroup.Left = width - 4350: f!uxGroup.Width = 4000: f!uxGroup.Height = 450
    f!uxLocked.Left = contentLeft: f!uxLocked.Top = 3150: f!uxLocked.Width = contentWidth: f!uxLocked.Height = 400
    f!uxSection.Left = contentLeft: f!uxSection.Top = 3300: f!uxSection.Width = contentWidth
    If Len(f!uxLocked.Caption) > 0 Then f!uxSection.Top = 3600
    f!uxError.Left = contentLeft: f!uxError.Top = 3750: f!uxError.Width = contentWidth
    f!uxErrorList.Left = contentLeft: f!uxErrorList.Top = 4050: f!uxErrorList.Width = contentWidth
    f!uxFieldSurface.Left = contentLeft
    f!uxFieldSurface.Top = IIf(surfaceSection = 0, 4600, IIf(f!uxErrorList.Visible, 4600, 3850))
    If Len(f!uxLocked.Caption) > 0 Then f!uxFieldSurface.Top = f!uxFieldSurface.Top + 400
    f!uxFieldSurface.Width = contentWidth
    f!uxFieldSurface.Height = footer - f!uxFieldSurface.Top - 550
    f!lblSaved.Left = contentLeft: f!lblSaved.Top = footer - 400: f!lblSaved.Width = contentWidth
    f!cmdClose.Left = contentLeft: f!cmdClose.Top = footer: f!cmdClose.Height = 500
    f!cmdSave.Left = width - 2850: f!cmdSave.Top = footer: f!cmdSave.Height = 500
    f!cmdSave.Caption = "Save draft": f!cmdSave.ForeColor = UXColor("Ink")
    f!uxDirty.Left = contentLeft + 2600: f!uxDirty.Top = footer: f!uxDirty.Width = contentWidth - 5500
    f!lblRecovery.Left = contentLeft: f!lblRecovery.Top = footer + 650: f!lblRecovery.Width = contentWidth
    If surfaceSection = 8 Then
        actions = Array("cmdRoute", "cmdComments", "cmdChecklist", "cmdCalculations")
        For i = 0 To UBound(actions)
            With f.Controls(actions(i))
                .Left = contentLeft + i * (contentWidth \ 4): .Top = 3850 + IIf(Len(f!uxLocked.Caption) > 0, 400, 0): .Width = contentWidth \ 4 - 200: .Height = 420
            End With
        Next
    ElseIf surfaceSection = 9 Then
        f!cmdCompare.Left = contentLeft: f!cmdCompare.Top = 3850: f!cmdCompare.Width = 2300: f!cmdCompare.Height = 420
        f!cmdRestore.Left = contentLeft + 2500: f!cmdRestore.Top = 3850: f!cmdRestore.Width = 2300: f!cmdRestore.Height = 420
        f!lstRevisions.Left = contentLeft: f!lstRevisions.Top = 4450: f!lstRevisions.Width = contentWidth: f!lstRevisions.Height = footer - 5000
        If Len(f!uxLocked.Caption) > 0 Then
            f!cmdCompare.Top = f!cmdCompare.Top + 400: f!cmdRestore.Top = f!cmdRestore.Top + 400
            f!lstRevisions.Top = f!lstRevisions.Top + 400: f!lstRevisions.Height = f!lstRevisions.Height - 400
        End If
    End If
    f!uxSeniorRecord.Left = contentLeft: f!uxSeniorRecord.Top = 4000: f!uxSeniorRecord.Width = contentWidth - 3300
    f!uxUseSenior.Left = width - 3400: f!uxUseSenior.Top = 4000: f!uxUseSenior.Width = 3050
    f.Width = width - 100
    f.Section(acDetail).Height = height - 100
Render:
    Call UXHeaderReviewLayout(compact, width)
    f!cmdSave.Caption = "Save draft": f!cmdSave.ForeColor = UXColor("Ink")
    If Not UXSurfaceSection(surfaceSection, Not f!cmdSave.Enabled) Then GoTo Finished
    'Reflow hides controls temporarily. Restore the original field and caret,
    'including raw text still being typed, without committing a revision.
    On Error Resume Next
    If Not active Is Nothing Then
        If active.Visible And active.Enabled Then
            If active.Parent.Name = "frmUXEditorFields" Then f!uxFieldSurface.SetFocus
            active.SetFocus
            active.SelStart = caret: active.SelLength = selection
            If active.Parent.Name = "frmUXEditorFields" And surfaceSection = 4 Then UXSurfaceTrait CLng(Mid$(active.Name, 9))
        End If
    End If
    On Error GoTo Failed
    UXResizeEditor = True
Finished:
    layoutBusy = False
    Exit Function
Failed:
    f!uxError.Caption = "Layout could not resize: " & Err.Description
    Resume Finished
End Function

Private Sub UXEditorPosition(ByVal f As Access.Form, ByVal name As String, ByVal x As Long, ByVal y As Long, ByVal width As Long, ByVal height As Long)
    With f.Controls(name)
        .Left = x: .Top = y: .Width = width: .Height = height
    End With
End Sub
Private Sub UXCompactEditorGeometry(ByVal f As Access.Form, ByVal width As Long, ByVal height As Long)
    Dim i As Long, available As Long, footer As Long, top As Long, effectiveHeight As Long, actions As Variant
    available = width - 600: effectiveHeight = height
    If effectiveHeight < 6000 Then effectiveHeight = 6000
    f.ScrollBars = IIf(height < 6000, 2, 0)
    f!uxCompactNav.SetFocus
    UXEditorPosition f, "uxContext", 2950, 150, width - 3300, 500
    UXEditorPosition f, "uxReport", 250, 700, available - 2500, 650
    UXEditorPosition f, "uxTypeCaption", width - 2600, 650, 2250, 300
    UXEditorPosition f, "cboKind", width - 2600, 1000, 2250, 400
    UXEditorPosition f, "uxITA", 250, 1400, available, 400
    UXEditorPosition f, "uxSGA", 250, 1820, available - 2900, 650
    UXEditorPosition f, "uxGroup", width - 3100, 1820, 2750, 450
    UXEditorPosition f, "uxLocked", 250, 2470, available, 400
    UXEditorPosition f, "uxAlias", 250, 2880, available, 350
    UXEditorPosition f, "uxCompactSection", 250, 3250, available, 420
    UXEditorPosition f, "uxSection", 250, 3710, available, 420
    'Avoid a blank alias/lock row while retaining real status text.
    top = 2970
    If Len(f!uxLocked.Caption) > 0 Then f!uxLocked.Top = top: top = top + 420
    f!uxAlias.Top = top
    If Len(f!uxAlias.Caption) > 0 Then top = top + 350
    f!uxCompactSection.Top = top: top = top + 450
    f!uxSection.Top = top: top = top + 450
    UXEditorPosition f, "uxError", 250, top, available, 300
    If Len(f!uxError.Caption) > 0 Then top = top + 330
    UXEditorPosition f, "uxErrorList", 250, top, available, 430
    If f!uxErrorList.Visible Then top = top + 460
    If surfaceSection = 0 Then
        UXEditorPosition f, "uxSeniorRecord", 250, top, available - 2300, 420
        UXEditorPosition f, "uxUseSenior", width - 2450, top, 2100, 420
        top = top + 480
    End If
    'Grow the scrollable document when status/error rows leave too little space.
    If effectiveHeight < top + 2400 Then effectiveHeight = top + 2400: f.ScrollBars = 2
    footer = effectiveHeight - 1150
    UXEditorPosition f, "uxFieldSurface", 250, top, available, footer - top - 450
    UXEditorPosition f, "lblSaved", 250, footer - 400, available, 300
    UXEditorPosition f, "cmdClose", 250, footer, 2300, 500
    UXEditorPosition f, "cmdSave", width - 2650, footer, 2300, 500
    If available >= 5200 Then
        UXEditorPosition f, "uxDirty", 2700, footer, available - 5000, 500
    Else
        UXEditorPosition f, "cmdClose", 250, footer, available \ 2 - 100, 500
        UXEditorPosition f, "cmdSave", 350 + available \ 2, footer, available \ 2 - 100, 500
        UXEditorPosition f, "uxDirty", 250, footer + 520, available, 300
    End If
    UXEditorPosition f, "lblRecovery", 250, footer + 550, available, 500
    If UXHasControl(f, "uxUndoPending") Then
        UXEditorPosition f, "uxUndoPending", width - 2850, footer + 550, 2600, 500
        f!lblRecovery.Width = available - 2800
    End If
    If available < 5200 Then
        UXEditorPosition f, "lblRecovery", 250, footer + 860, available, 500
        effectiveHeight = effectiveHeight + 350
        If UXHasControl(f, "uxUndoPending") Then
            UXEditorPosition f, "uxUndoPending", 250, footer + 1400, available, 500
            effectiveHeight = effectiveHeight + 550
        End If
    End If
    If surfaceSection = 8 Or surfaceSection = 9 Then
        If surfaceSection = 8 Then actions = Array("cmdRoute", "cmdComments", "cmdChecklist", "cmdCalculations") Else actions = Array("cmdCompare", "cmdRestore")
        For i = 0 To UBound(actions)
            UXEditorPosition f, CStr(actions(i)), 250 + i * (available \ (UBound(actions) + 1)), top, available \ (UBound(actions) + 1) - 150, 500
        Next
        If surfaceSection = 9 Then UXEditorPosition f, "lstRevisions", 250, top + 600, available, footer - top - 1050
    End If
    f.Width = width - 100: f.Section(acDetail).Height = effectiveHeight - 100
End Sub
'Typed names, grades, designators and titles are uppercase, and the member and
'reporting senior names take NAVFIT98A's LAST, FIRST MI SUFFIX form.
Public Function UXTypedText(ByVal key As String, ByVal value As Variant) As Variant
    UXTypedText = value
    If IsNull(value) Then Exit Function
    If VarType(value) <> vbString Then Exit Function
    Select Case key
        Case "OfficialName": UXTypedText = NavyNameFormat(value)
        Case "ReportingSeniorName": UXTypedText = NavyNameFormat(value, True)
        Case Else
            If InStr("|" & Join(UXTypedKeys(), "|") & "|", "|" & key & "|") > 0 Then UXTypedText = UCase$(value)
    End Select
End Function
Public Function UXTypedKeys() As Variant
    UXTypedKeys = Array("OfficialName", "ReportingSeniorName", "RankRate", "Designator", "ReportingSeniorGrade", "ReportingSeniorDesignator", "ReportingSeniorTitle", "CounselorName", "RaterName", "SeniorRaterName", _
        "MemberFirstName", "MemberLastName", "MemberMiddleInitial", "MemberSuffix", "ReportingSeniorLastName", "ReportingSeniorFirstInitial", "ReportingSeniorMiddleInitial", "CounselorLastName")
End Function
'Save formats every typed name/grade/title field in the buffer, so text that was
'never left (for example, still active at Save) is formatted too.
Public Sub UXFormatTypedFields()
    Dim f As Access.Form, key As Variant, name As String, value As Variant
    Set f = Forms!frmEditor
    For Each key In UXTypedKeys()
        name = UXFieldControl(CStr(key))
        If UXHasControl(f, name) Then
            value = UXTypedText(CStr(key), f.Controls(name).Value)
            If Not SameFieldValue(value, f.Controls(name).Value) Then f.Controls(name) = value
        End If
    Next
End Sub
'LAST, FIRST MI SUFFIX: uppercase, periods dropped, middle names reduced to
'initials. Without a comma the entry is read as FIRST [MIDDLE] LAST [SUFFIX]; use
'a comma for multi-word last names. initialsOnly gives LAST, F M (reporting senior).
Public Function NavyNameFormat(ByVal text As String, Optional ByVal initialsOnly As Boolean = False) As String
    Dim t As String, lastName As String, rest As String, parts As Variant, i As Long, k As Long, token As String, count As Long
    t = UCase$(Trim$(Replace(text, ".", "")))
    Do While InStr(t, "  ") > 0: t = Replace(t, "  ", " "): Loop
    NavyNameFormat = t
    If Len(t) = 0 Then Exit Function
    If InStr(t, ",") > 0 Then
        lastName = Trim$(Left$(t, InStr(t, ",") - 1))
        rest = Trim$(Replace(Mid$(t, InStr(t, ",") + 1), ",", " "))
    Else
        parts = Split(t, " ")
        If UBound(parts) < 1 Then Exit Function
        i = UBound(parts)
        If NameSuffix(CStr(parts(i)), i) Then rest = " " & parts(i): i = i - 1
        lastName = parts(i)
        For k = i - 1 To 0 Step -1: rest = " " & parts(k) & rest: Next
        rest = Trim$(rest)
    End If
    NavyNameFormat = lastName
    If Len(rest) = 0 Then Exit Function
    NavyNameFormat = lastName & ","
    parts = Split(rest, " ")
    For i = 0 To UBound(parts)
        token = parts(i)
        If Len(token) > 0 Then
            If i = UBound(parts) And count > 0 And NameSuffix(token, count + 1) Then
                NavyNameFormat = NavyNameFormat & " " & token
            ElseIf count = 0 And Not initialsOnly Then
                NavyNameFormat = NavyNameFormat & " " & token
            Else
                NavyNameFormat = NavyNameFormat & " " & Left$(token, 1)
            End If
            count = count + 1
        End If
    Next
End Function
'JR, SR, II-IV after at least one given name; V and VI only after two, so a lone
'V stays a middle initial.
Private Function NameSuffix(ByVal token As String, ByVal position As Long) As Boolean
    Select Case token
        Case "JR", "SR", "II", "III", "IV": NameSuffix = position >= 1
        Case "V", "VI": NameSuffix = position >= 2
    End Select
End Function

'Block 16 sets the pending marks; clearing it does not invent observed grades.
'Marks that a pending whole-report NOB replaced, so clearing block 16 before a
'save puts them back. A save, another report or a later mark change forgets them.
Public Sub UXForgetWholeNOB()
    Set nobReplaced = Nothing: nobReport = 0
End Sub
Public Sub UXClearWholeNOB()
    Dim key As Variant, f As Access.Form, intact As Boolean
    If nobReplaced Is Nothing Then Exit Sub
    Set f = Forms!frmEditor
    If nobReport <> Nz(f!txtReportID, 0) Then UXForgetWholeNOB: Exit Sub
    intact = True
    For Each key In nobReplaced.Keys
        If Nz(f.Controls(UXFieldControl(CStr(key))).Value, "") <> "NOB" Then intact = False
    Next
    If intact Then
        For Each key In nobReplaced.Keys
            f.Controls(UXFieldControl(CStr(key))) = nobReplaced(key)
            If CStr(key) <> "PromotionRecommendation" And UXSurfaceAvailable() Then UXSurfaceTrait CLng(Mid$(CStr(key), 6))
        Next
    End If
    UXForgetWholeNOB
End Sub
Public Sub UXSetWholeNOB()
    Dim key As Variant
    If nobReplaced Is Nothing Then
        Set nobReplaced = CreateObject("Scripting.Dictionary"): nobReport = Nz(Forms!frmEditor!txtReportID, 0)
        For Each key In TraitKeys(): nobReplaced.Add CStr(key), Forms!frmEditor.Controls(UXFieldControl(CStr(key))).Value: Next
        nobReplaced.Add "PromotionRecommendation", Forms!frmEditor.Controls(UXFieldControl("PromotionRecommendation")).Value
    End If
    For Each key In TraitKeys()
        Forms!frmEditor.Controls(UXFieldControl(CStr(key))) = "NOB"
        If UXSurfaceAvailable() Then UXSurfaceTrait CLng(Mid$(CStr(key), 6))
    Next
    Forms!frmEditor.Controls(UXFieldControl("PromotionRecommendation")) = "NOB"
End Sub
Public Function UXReadinessCalendarOpen() As Boolean
    calendarKey = "ReadinessDate"
    UXReadinessCalendarOpen = UXCalendarOpen()
End Function
Public Function UXCounselingCalendarOpen() As Boolean
    calendarKey = "CounselingDate"
    UXCounselingCalendarOpen = UXCalendarOpen()
End Function
Private Function UXCalendarOpen() As Boolean
    On Error GoTo Failed
    If Not UXFlushSurface() Then Exit Function
    If Not UXSignedEditGuard() Then Exit Function
    If Nz(Forms!frmEditor!txtReportID, 0) > 0 Then
        If Nz(MajorScalar("SELECT IsArchived FROM Report WHERE ReportID=" & Forms!frmEditor!txtReportID), True) Then Exit Function
    End If
    DoCmd.OpenForm "frmUXCounselingDate"
    UXCalendarOpen = True: Exit Function
Failed:
    Forms!frmEditor!uxError.Caption = "Calendar: " & Err.Description
End Function
Public Function UXCounselingCalendarLoad() As Boolean
    Dim value As Variant
    UXAssertView "frmUXCounselingDate"
    If Len(calendarKey) = 0 Then calendarKey = "CounselingDate"
    value = Forms!frmEditor.Controls(UXFieldControl(calendarKey)).Value
    If IsDate(value) Then Forms!frmUXCounselingDate!txtDate = CDate(value) Else Forms!frmUXCounselingDate!txtDate = Date
    If calendarKey = "ReadinessDate" Then
        Forms!frmUXCounselingDate.Caption = "PFA date": Forms!frmUXCounselingDate!lblHeading.Caption = "20. PFA date"
        Forms!frmUXCounselingDate!lblStatus.Caption = "Choose any day in the PFA month; block 20 shows it as MM/YY."
    End If
    UXCounselingCalendarLoad = True
End Function
Public Function UXCounselingCalendarUse() As Boolean
    Dim selectedDate As String
    On Error GoTo Failed
    If Not IsDate(Forms!frmUXCounselingDate!txtDate) Then Err.Raise 5, , "Choose a valid date."
    If Not UXSignedEditGuard() Then Exit Function
    selectedDate = Format$(CDate(Forms!frmUXCounselingDate!txtDate), "yyyy-mm-dd")
    DoCmd.Close acForm, "frmUXCounselingDate", acSaveNo
    If Len(calendarKey) = 0 Then calendarKey = "CounselingDate"
    If calendarKey = "ReadinessDate" Then
        If Not UXSurfaceSetValue(calendarKey, UXSurfaceShown(calendarKey, UXReadinessDateEntry(selectedDate))) Then Exit Function
    ElseIf Not UXSurfaceSetValue(calendarKey, selectedDate) Then
        Exit Function
    End If
    UXCounselingCalendarUse = True: Exit Function
Failed:
    If CurrentProject.AllForms("frmUXCounselingDate").IsLoaded Then
        Forms!frmUXCounselingDate!lblStatus.Caption = SwiftErrorText()
    Else
        Forms!frmEditor!uxError.Caption = "Calendar: " & Err.Description
    End If
End Function

Attribute VB_Name = "modUXValidation"
Option Compare Binary
Option Explicit
Private issues As Collection
Private priorSignature As String
Private nextCheckpoint As Date
Private busy As Boolean
Private pageIndex As Long
Private liveSignature As String
Private liveResult As Collection
Private validationDirty As Boolean
Private recoveryDirty As Boolean
Private validationDate As Date
Private paintCount As Long
' Escape a value for an Access value-list cell; flatten newlines for the list display.
Private Function Cell(ByVal value As Variant) As String
    Cell = Chr$(34) & Replace(Replace(Replace(Nz(value, ""), Chr$(34), Chr$(34) & Chr$(34)), vbCr, " "), vbLf, " ") & Chr$(34)
End Function
' Validate pending editor values and paint the issue summary. Cache findings by exact
' inputs and date; dirty/save state is independent of saved report revisions.
Public Function UXLivePaint() As Boolean
    Dim result As Collection, item As Object, invalid As Long, policy As Long, incomplete As Long, review As Long, information As Long
    Dim pending As Object, key As Variant, signature As String
    If busy Or Not CurrentProject.AllForms("frmEditor").IsLoaded Then Exit Function
    On Error GoTo Failed
    paintCount = paintCount + 1
    busy = True: Set pending = EditorPendingFields()
    Call UXNarrativeStatus()
    signature = Nz(Forms!frmEditor!txtReportID, 0) & "|" & Date & "|"
    For Each key In pending.Keys
        signature = signature & IIf(IsNull(pending(key)), "N", "V") & Len(Nz(pending(key), "")) & ":" & Nz(pending(key), "")
    Next
    If liveResult Is Nothing Or signature <> liveSignature Then
        Set liveResult = ValidateLiveFields(pending, Nz(Forms!frmEditor!txtReportID, 0))
        liveSignature = signature
    End If
    Set result = liveResult
    For Each item In result
        Select Case item("Severity")
            Case "Invalid entry": invalid = invalid + 1
            Case "Policy issue": policy = policy + 1
            Case "Incomplete draft": incomplete = incomplete + 1
            Case "Needs review": review = review + 1
            Case "Information": information = information + 1
        End Select
    Next
    Forms!frmEditor!uxDirty.Caption = IIf(EditorHasPending(), "Unsaved changes", "No pending changes") & " | " & UXCountText(result.count - information, "issue", "issues")
    UXDiscardState Forms!frmEditor
    'The Validation issues button carries the count, so the issues are one click away.
    If UXHasControl(Forms!frmEditor, "uxPageValidation") Then Forms!frmEditor!uxPageValidation.Caption = "Validation issues (" & (result.count - information) & ")"
    Forms!frmEditor!uxDirty.ControlTipText = "Open validation: " & invalid & " invalid entries, " & policy & " policy issues, " & incomplete & " incomplete, " & review & " need review, " & information & " information."
    If EditorHasPending() Then recoveryDirty = True
    validationDirty = False: validationDate = Date
    'The Block guide follows a changed report type, report situation or trait mark too.
    Call UXBlockGuideRefresh()
    UXLivePaint = True
Finished:
    UXApplyVisual Forms!frmEditor
    busy = False: Exit Function
Failed:
    Forms!frmEditor!uxDirty.Caption = "Validation unavailable: open issues"
    Resume Finished
End Function
' The latest live findings for the open report (Nothing before the first paint).
Public Function UXLiveFindings() As Collection
    Set UXLiveFindings = liveResult
End Function
' Expose the validation-paint count for diagnostics without querying the database.
Public Function UXLivePaintCount() As Long
    UXLivePaintCount = paintCount
End Function
' Mark validation and recovery dirty after a local edit; defer typing checks to the timer.
Public Function UXEditorChanged() As Boolean
    validationDirty = True: recoveryDirty = True
    If CurrentProject.AllForms("frmEditor").IsLoaded Then
        Forms!frmEditor!lblRecovery.Caption = "Latest edits not checkpointed yet."
        If Forms!frmEditor!cmdSave.Enabled Then
            Forms!frmEditor!uxLocked.Caption = "Next: Save draft; review uses saved values."
            Dim action As Variant
            For Each action In Array("uxMarkSigned", "uxReviewSetup", "uxReviewAccept", "uxReviewReturn", "uxReviewApproval")
                If UXHasControl(Forms!frmEditor, CStr(action)) Then
                    Forms!frmEditor.Controls(action).FontBold = False: Forms!frmEditor.Controls(action).BackColor = UXColor("Neutral")
                End If
            Next
            Forms!frmEditor!cmdSave.FontBold = True: Forms!frmEditor!cmdSave.BackColor = UXColor("Primary")
        End If
    End If
    UXEditorChanged = True
End Function
' Reset validation and checkpoint scheduling for a new editor session.
Public Function UXLiveReset() As Boolean
    validationDirty = True: recoveryDirty = False: nextCheckpoint = DateAdd("s", 30, Now())
    liveSignature = "": Set liveResult = Nothing
    UXLiveReset = True
End Function
' Handle textbox OnChange without validating on every keystroke. Field exit and the
' dirty timer flush the checks; active text remains available to recovery.
Public Function UXLiveTyped() As Boolean
    'First keystroke in a signed report: ask to reopen, or undo the keystroke.
    If Not UXSignedEditGuard() Then
        On Error Resume Next
        Screen.ActiveControl.Undo
        Exit Function
    End If
    Call UXEditorChanged()
    UXLiveTyped = True
End Function
' Process dirty validation and due recovery work only. Failed checkpoints retain the
' dirty flag so a later tick retries; an unchanged editor does not scan its fields.
'The next recovery checkpoint time. A schedule more than one interval ahead means
'the clock went back (time zone change, daylight saving, manual correction);
'restart the interval instead of waiting out the difference with no checkpoints.
Public Function CheckpointSchedule(ByVal scheduled As Date, ByVal nowValue As Date) As Date
    If scheduled = 0 Or scheduled > DateAdd("s", 30, nowValue) Then CheckpointSchedule = DateAdd("s", 30, nowValue) Else CheckpointSchedule = scheduled
End Function
Public Function UXLiveTimer() As Boolean
    PresenceTouch
    If validationDirty Or validationDate <> Date Then Call UXLivePaint()
    nextCheckpoint = CheckpointSchedule(nextCheckpoint, Now())
    If Now() >= nextCheckpoint Then
        If recoveryDirty Then
            If CheckpointEditor() Then recoveryDirty = False
        End If
        nextCheckpoint = DateAdd("s", 30, Now())
    End If
    UXToolsTimer
    UXBlockGuideTick
    UXLiveTimer = True
End Function
' Open report or group findings using an explicit context; reset paging and selection.
Public Function UXOpenValidation(Optional ByVal groupMode As Boolean = False, Optional ByVal groupID As Long = 0) As Boolean
    Dim context As String
    If groupMode Then
        If groupID = 0 Then groupID = Nz(Forms!frmMajorWorkbench!cboGroup, 0)
        context = "G:" & groupID
    Else
        context = "R:" & Nz(Forms!frmEditor!txtReportID, 0)
    End If
    If CurrentProject.AllForms("frmUXValidation").IsLoaded Then DoCmd.Close acForm, "frmUXValidation", acSaveNo
    priorSignature = "": pageIndex = 0: Set issues = Nothing
    DoCmd.OpenForm "frmUXValidation", , , , , , context
    UXOpenValidation = True
End Function
' Evaluate current findings, including open pending values, and show 50 per page.
' The display signature suppresses redundant list repainting, not the underlying checks.
Public Function UXLoadValidation() As Boolean
    Dim f As Access.Form, item As Object, result As Collection, id As Long, signature As String, rows As String, i As Long, selection As String, identity As String, selected As Long
    On Error GoTo Failed
    Set f = Forms!frmUXValidation
    id = CLng(Mid$(Nz(f.OpenArgs, "R:0"), 3))
    If Left$(Nz(f.OpenArgs, "R:0"), 2) = "G:" Then
        Set result = ValidateLiveGroup(id)
        f!lblBasis.Caption = "Saved values, plus the open member's pending edits."
    Else
        If CurrentProject.AllForms("frmEditor").IsLoaded Then
            If Nz(Forms!frmEditor!txtReportID, 0) = id Then Set result = ValidateLiveFields(EditorPendingFields(), id)
        End If
        If result Is Nothing And id > 0 Then Set result = ValidateLiveFields(SavedFields(id), id)
        If result Is Nothing Then Set result = New Collection
        f!lblBasis.Caption = "Includes pending edits. Drafts with findings can still be saved."
    End If
    selection = ""
    If Not issues Is Nothing And Nz(f!lstIssues, 0) > 0 Then
        If CLng(f!lstIssues) <= issues.count Then
            Set item = issues(CLng(f!lstIssues)): selection = item("ReportID") & "|" & item("Key") & "|" & item("Code")
        End If
    End If
    For Each item In result
        i = i + 1: identity = item("ReportID") & "|" & item("Key") & "|" & item("Code")
        signature = signature & identity & item("Severity") & item("Message") & vbLf
        If identity = selection Then selected = i
        If i > pageIndex * 50 And i <= (pageIndex + 1) * 50 Then rows = rows & i & ";" & Cell(item("Member")) & ";" & Cell(item("Label")) & ";" & Cell(item("Severity")) & ";" & Cell(Left$(item("Message"), 180)) & ";"
    Next
    If pageIndex > 0 And i <= pageIndex * 50 Then pageIndex = 0: priorSignature = "": UXLoadValidation: Exit Function
    signature = Nz(f.OpenArgs, "") & "|" & pageIndex & "|" & signature
    If signature <> priorSignature Then
        Set issues = result: priorSignature = signature
        f!lstIssues.RowSourceType = "Value List": f!lstIssues.RowSource = "0;Member;Report block;Finding;Issue;" & rows
        If (selected <= pageIndex * 50 Or selected > (pageIndex + 1) * 50) And i > 0 Then selected = pageIndex * 50 + 1
        If selected > 0 Then f!lstIssues = selected Else f!lstIssues = Null
        UXValidationSelection
    End If
    f!lblCount.Caption = UXCountText(i, "finding", "findings") & ". Checks are limited; zero findings does not mean Navy-ready." & IIf(RestrictedChecksOffCount() > 0, " Content checks: " & RestrictedChecksOffCount() & " of " & RestrictedCheckCount() & " turned off.", "")
    UXEnable f!cmdPrevious, pageIndex > 0: UXEnable f!cmdNext, i > (pageIndex + 1) * 50
    f!cmdNext.ControlTipText = "Page " & (pageIndex + 1) & "; 50 findings per page. Full finding and citation appear below."
    UXLoadValidation = True: Exit Function
Failed:
    f!lblCount.Caption = "Validation failed: " & Err.Description
    UXEnable f!cmdOpen, False
End Function
' Show the selected finding and its policy citation; enable its field-navigation action.
Public Function UXValidationSelection() As Boolean
    
    Dim item As Object
    With Forms!frmUXValidation
        UXEnable .cmdOpen, False: .txtEvidence = "No findings from implemented checks."
        If UXHasControl(Forms!frmUXValidation, "cmdEvalman") Then UXEnable .cmdEvalman, False
        If UXHasControl(Forms!frmUXValidation, "cmdDismissFinding") Then UXEnable .cmdDismissFinding, False: UXEnable .cmdAllowPhrase, False
        If issues Is Nothing Or Nz(.lstIssues, 0) = 0 Then Exit Function
        Set item = issues(CLng(.lstIssues))
        .txtEvidence = item("Severity") & ": " & item("Message") & vbCrLf & vbCrLf & item("Reference")
        UXEnable .cmdOpen, True
        If UXHasControl(Forms!frmUXValidation, "cmdEvalman") Then UXEnable .cmdEvalman, (EvalmanSectionForFinding(CStr(item("Code")), CStr(item("Key"))) >= 0)
        'Content findings can be dismissed for this report or their words allowed.
        If UXHasControl(Forms!frmUXValidation, "cmdDismissFinding") And item.Exists("Match") Then
            UXEnable .cmdDismissFinding, (item("ReportID") > 0): UXEnable .cmdAllowPhrase, True
        End If
    End With
    UXValidationSelection = True
End Function
'The selected content finding, or Nothing with a note in the evidence box.
Private Function UXSelectedContentFinding() As Object
    Dim item As Object
    With Forms!frmUXValidation
        If issues Is Nothing Or Nz(.lstIssues, 0) = 0 Then .txtEvidence = "Select a content finding first.": Exit Function
        Set item = issues(CLng(.lstIssues))
        If Not item.Exists("Match") Then .txtEvidence = "Only content findings can be dismissed or allowed.": Exit Function
    End With
    Set UXSelectedContentFinding = item
End Function
Private Sub UXValidationContentChanged(ByVal note As String)
    Forms!frmUXValidation!txtFindingReason = Null
    priorSignature = "": UXLoadValidation
    Forms!frmUXValidation!txtEvidence = note & vbCrLf & vbCrLf & Forms!frmUXValidation!txtEvidence
End Sub
'Dismiss the selected content finding for its report only. Recorded and reversible.
Public Function UXValidationDismiss() As Boolean
    Dim item As Object
    On Error GoTo Failed
    Set item = UXSelectedContentFinding(): If item Is Nothing Then Exit Function
    Call RestrictedDismiss(CLng(item("ReportID")), CStr(item("Code")), CStr(item("Key")), CStr(item("Match")), Nz(Forms!frmUXValidation!txtFindingReason, ""))
    UXValidationContentChanged "Dismissed " & Chr$(34) & item("Match") & Chr$(34) & " for this report. Restore it under Allowed phrases."
    UXValidationDismiss = True: Exit Function
Failed:
    Forms!frmUXValidation!txtEvidence = "Could not dismiss: " & Err.Description
End Function
'Allow the selected finding's words for its rule on every report.
Public Function UXValidationAllow() As Boolean
    Dim item As Object
    On Error GoTo Failed
    Set item = UXSelectedContentFinding(): If item Is Nothing Then Exit Function
    Call RestrictedAllow(CStr(item("Match")), CStr(item("Code")), Nz(Forms!frmUXValidation!txtFindingReason, ""))
    UXValidationContentChanged "Allowed " & Chr$(34) & item("Match") & Chr$(34) & " on every report. Remove it under Allowed phrases."
    UXValidationAllow = True: Exit Function
Failed:
    Forms!frmUXValidation!txtEvidence = "Could not allow: " & Err.Description
End Function
Public Function UXValidationAllowedList() As Boolean
    DoCmd.OpenForm "frmUXRestrictedList"
    UXValidationAllowedList = True
End Function
'--- Allowed phrases window -----------------------------------------------------------------
Public Function UXRestrictedListLoad() As Boolean
    Dim rows As String, count As Long
    rows = RestrictedListRows()
    count = Nz(MajorScalar("SELECT Count(*) FROM RestrictedException WHERE RemovedAt Is Null"), 0) + Nz(MajorScalar("SELECT Count(*) FROM RestrictedDismissal WHERE UndoneAt Is Null"), 0)
    With Forms!frmUXRestrictedList
        !lstItems.RowSourceType = "Value List": !lstItems.RowSource = "0;Type;Phrase or words;Rule, who and why" & IIf(Len(rows) > 0, ";" & rows, "")
        !lblCount.Caption = count & IIf(count = 1, " entry", " entries") & ". Select one to remove an allowed phrase or restore a dismissed finding."
        UXEnable !cmdRemoveItem, False
    End With
    UXRestrictedListLoad = True
End Function
'Two pages in one window: allowed phrases and dismissed findings, or the checks themselves.
Public Function UXRestrictedListPage(ByVal page As Long) As Boolean
    Dim name As Variant
    With Forms!frmUXRestrictedList
        'Access cannot hide the control that has the focus: move it to this page's button.
        On Error Resume Next
        If page = 1 Then .cmdPageChecks.SetFocus Else .cmdPageAllowed.SetFocus
        On Error GoTo 0
        For Each name In Array("lstItems", "txtPhrase", "txtListReason", "cmdAddPhrase", "cmdRemoveItem")
            .Controls(name).Visible = (page = 0)
        Next
        For Each name In Array("lstChecks", "txtCheckDetail", "cmdToggleCheck", "cmdAllChecksOff", "cmdAllChecksOn")
            .Controls(name).Visible = (page = 1)
        Next
        .cmdPageAllowed.FontBold = (page = 0): .cmdPageChecks.FontBold = (page = 1)
        If page = 1 Then
            .lblBasis.Caption = "A check turned off finds nothing on any report."
            Call UXChecksLoad
        Else
            .lblBasis.Caption = "Allowed phrases are skipped. A dismissed finding stays hidden until its words change."
            Call UXRestrictedListLoad
        End If
    End With
    UXRestrictedListPage = True
End Function
Public Function UXChecksLoad() As Boolean
    Dim selected As String, total As Long, off As Long
    With Forms!frmUXRestrictedList
        selected = Nz(!lstChecks, "")
        !lstChecks.RowSourceType = "Value List"
        !lstChecks.RowSource = "0;On;Check;Pattern;Why" & ";" & RestrictedCheckRows()
        If selected <> "" Then !lstChecks = selected
        total = RestrictedCheckCount(): off = RestrictedChecksOffCount()
        !lblCount.Caption = total - off & " of " & total & " checks on."
    End With
    UXChecksSelect
    UXChecksLoad = True
End Function
Public Function UXChecksSelect() As Boolean
    With Forms!frmUXRestrictedList
        UXEnable .cmdToggleCheck, (Nz(!lstChecks, "") <> "")
        If Nz(!lstChecks, "") = "" Then .txtCheckDetail = "Select a check to see its full pattern, why it exists and its source." Else .txtCheckDetail = RestrictedCheckDetail(CStr(!lstChecks))
    End With
    UXChecksSelect = True
End Function
Public Function UXChecksToggle() As Boolean
    Dim id As String
    On Error GoTo Failed
    id = Nz(Forms!frmUXRestrictedList!lstChecks, "")
    If id = "" Then Forms!frmUXRestrictedList!lblCount.Caption = "Select a check first.": Exit Function
    RestrictedSetCheck id, Not RestrictedCheckIsOn(id)
    Call UXChecksLoad: UXRestrictedRefreshValidation
    UXChecksToggle = True: Exit Function
Failed:
    Forms!frmUXRestrictedList!lblCount.Caption = "Could not change it: " & Err.Description
End Function
Public Function UXChecksAll(ByVal turnOn As Boolean) As Boolean
    On Error GoTo Failed
    RestrictedSetAllChecks turnOn
    Call UXChecksLoad: UXRestrictedRefreshValidation
    UXChecksAll = True: Exit Function
Failed:
    Forms!frmUXRestrictedList!lblCount.Caption = "Could not change them: " & Err.Description
End Function
Public Function UXRestrictedListSelect() As Boolean
    Dim key As String
    key = Nz(Forms!frmUXRestrictedList!lstItems, "")
    UXEnable Forms!frmUXRestrictedList!cmdRemoveItem, (Left$(key, 2) = "E:" Or Left$(key, 2) = "D:")
    UXRestrictedListSelect = True
End Function
Public Function UXRestrictedListAdd() As Boolean
    On Error GoTo Failed
    Call RestrictedAllow(Nz(Forms!frmUXRestrictedList!txtPhrase, ""), "", Nz(Forms!frmUXRestrictedList!txtListReason, ""))
    Forms!frmUXRestrictedList!txtPhrase = Null: Forms!frmUXRestrictedList!txtListReason = Null
    Call UXRestrictedListLoad: UXRestrictedRefreshValidation
    UXRestrictedListAdd = True: Exit Function
Failed:
    Forms!frmUXRestrictedList!lblCount.Caption = "Could not allow: " & Err.Description
End Function
Public Function UXRestrictedListRemove() As Boolean
    Dim key As String
    On Error GoTo Failed
    key = Nz(Forms!frmUXRestrictedList!lstItems, "")
    If Left$(key, 2) = "E:" Then
        RestrictedRemoveException CLng(Mid$(key, 3))
    ElseIf Left$(key, 2) = "D:" Then
        RestrictedRestoreDismissal CLng(Mid$(key, 3))
    Else
        Forms!frmUXRestrictedList!lblCount.Caption = "Select an allowed phrase or dismissed finding first.": Exit Function
    End If
    Call UXRestrictedListLoad: UXRestrictedRefreshValidation
    UXRestrictedListRemove = True: Exit Function
Failed:
    Forms!frmUXRestrictedList!lblCount.Caption = "Could not change it: " & Err.Description
End Function
Public Function UXRestrictedListClose() As Boolean
    DoCmd.Close acForm, "frmUXRestrictedList", acSaveNo
    UXRestrictedListClose = True
End Function
Private Sub UXRestrictedRefreshValidation()
    If CurrentProject.AllForms("frmUXValidation").IsLoaded Then priorSignature = "": UXLoadValidation
End Sub
' Move the findings page and rebuild its visible rows, keeping page indices nonnegative.
Public Function UXValidationPage(ByVal offset As Long) As Boolean
    pageIndex = pageIndex + offset: If pageIndex < 0 Then pageIndex = 0
    UXValidationPage = UXLoadValidation()
End Function
' Open EVALMAN at the paragraph the selected finding cites, or its field's block.
Public Function UXValidationEvalman() As Boolean
    Dim item As Object
    If issues Is Nothing Or Nz(Forms!frmUXValidation!lstIssues, 0) = 0 Then Exit Function
    Set item = issues(CLng(Forms!frmUXValidation!lstIssues))
    UXValidationEvalman = UXOpenEvalmanSection(EvalmanSectionForFinding(CStr(item("Code")), CStr(item("Key"))))
End Function
' Navigate to the finding's report section and focus its field without losing another
' report's pending edits; failed navigation leaves the finding available.
Public Function UXValidationOpenField() As Boolean
    Dim item As Object, id As Long
    On Error GoTo Failed
    Set item = issues(CLng(Forms!frmUXValidation!lstIssues)): id = item("ReportID")
    If CurrentProject.AllForms("frmEditor").IsLoaded Then
        If Nz(Forms!frmEditor!txtReportID, 0) <> id Then
            If Not UXLeaveEditor() Then Exit Function
        End If
    End If
    If Not CurrentProject.AllForms("frmEditor").IsLoaded Then DoCmd.OpenForm "frmEditor", , , , , , CStr(id)
    If UXFixedEnabled() Then UXFixedOpenField CStr(item("Key")) Else UXSelectSection UXFieldSection(item("Key"))
    Forms!frmEditor.SetFocus
    If UXSurfaceAvailable() Then
        If UXHasControl(Forms!frmEditor!uxFieldSurface.Form, UXFieldControl(item("Key"))) Then
            Forms!frmEditor!uxFieldSurface.SetFocus
            Forms!frmEditor!uxFieldSurface.Form.Controls(UXFieldControl(item("Key"))).SetFocus
        Else
            Forms!frmEditor.Controls(UXFieldControl(item("Key"))).SetFocus
        End If
    End If
    UXValidationOpenField = True: Exit Function
Failed:
    Forms!frmUXValidation!txtEvidence = Err.Description
End Function
' Release the findings cache and close its window.
Public Function UXValidationClose() As Boolean
    priorSignature = "": Set issues = Nothing
    DoCmd.Close acForm, "frmUXValidation", acSaveNo
    UXValidationClose = True
End Function
' Size the findings list and evidence panel for the available native form viewport.
Public Function UXValidationLayout() As Boolean
    Dim f As Access.Form, width As Long, height As Long
    On Error GoTo Finished
    Set f = Forms!frmUXValidation: width = f.InsideWidth - 800: height = f.InsideHeight
    If width > UX_MAX_FORM_WIDTH - 1000 Then width = UX_MAX_FORM_WIDTH - 1000
    If width < 4500 Then Exit Function
    f!lblHeading.Width = width - 750: f!lblBasis.Width = width: f!lblCount.Width = width - 2700
    f!cmdWindowHelp.Left = width - 100
    f!cmdPrevious.Left = width - 2200: f!cmdNext.Left = width - 850
    f!lstIssues.Width = width: f!txtEvidence.Width = width
    f!lblIssues.Width = width: f!lblEvidence.Width = width
    f!lstIssues.ColumnWidths = "0;" & CLng(width * 0.18) & ";" & CLng(width * 0.2) & ";" & CLng(width * 0.12) & ";" & CLng(width * 0.48)
    If height < 9000 Then height = 9000
    'Content-finding actions sit in a row above Open and Close.
    'The findings list takes most of the spare height; the evidence box scrolls.
    f!lstIssues.Height = (height - 4400) * 0.62
    f!lblEvidence.Top = f!lstIssues.Top + f!lstIssues.Height + 100: f!txtEvidence.Top = f!lblEvidence.Top + 250
    f!txtEvidence.Height = height - 1650 - f!txtEvidence.Top
    f!lblFindingReason.Top = height - 1550: f!txtFindingReason.Top = height - 1300
    f!txtFindingReason.Width = width * 0.36
    f!cmdDismissFinding.Top = height - 1300: f!cmdDismissFinding.Left = 550 + width * 0.36: f!cmdDismissFinding.Width = width * 0.2
    f!cmdAllowPhrase.Top = height - 1300: f!cmdAllowPhrase.Left = 650 + width * 0.56: f!cmdAllowPhrase.Width = width * 0.19
    f!cmdAllowedList.Top = height - 1300: f!cmdAllowedList.Left = 750 + width * 0.75: f!cmdAllowedList.Width = width * 0.25 - 350
    If width >= 9500 Then
        'Wide enough for standard buttons at the right; the reason box takes the rest.
        f!cmdAllowedList.Width = 2300: f!cmdAllowedList.Left = 400 + width - 2300
        f!cmdAllowPhrase.Width = 2200: f!cmdAllowPhrase.Left = f!cmdAllowedList.Left - 2300
        f!cmdDismissFinding.Width = 2600: f!cmdDismissFinding.Left = f!cmdAllowPhrase.Left - 2700
        f!txtFindingReason.Width = f!cmdDismissFinding.Left - 500
    End If
    'Open and EVALMAN start the bottom row; Close ends it.
    f!cmdOpen.Top = height - 650: f!cmdBack.Top = height - 650
    f!cmdOpen.Width = IIf(width < 7500, width \ 2 - 1900, 3300): f!cmdBack.Width = IIf(width < 7500, width \ 2 - 100, 2300): f!cmdBack.Left = 400 + width - f!cmdBack.Width
    If UXHasControl(f, "cmdEvalman") Then
        f!cmdEvalman.Top = height - 650: f!cmdEvalman.Height = f!cmdOpen.Height
        f!cmdEvalman.Left = f!cmdOpen.Left + f!cmdOpen.Width + 100: f!cmdEvalman.Width = 1700
    End If
    f.Width = width + 800: f.Section(acDetail).Height = height: f.ScrollBars = 2
    UXValidationLayout = True
Finished:
End Function
'Live diagnostics never commit fields, revisions, validation runs or rule packs.

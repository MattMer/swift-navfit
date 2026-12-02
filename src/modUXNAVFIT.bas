Attribute VB_Name = "modUXNAVFIT"
Option Compare Binary
Option Explicit
Private Type NativeImportPreviewContext
    SourceID As Long
    Hash As String
    Century As Long
    Created As Long
    Member As String
    OwnerProfileID As Long
End Type
Private nativePreview As NativeImportPreviewContext
Private exportTemplate As String
Private groupExportToken As String
Private Function NativeExportTemplate() As String
    Dim dom As Object, node As Object, stream As Object
    On Error GoTo Failed
    exportTemplate = Environ$("TEMP") & "\SwiftNAVFIT-template-" & NewIdentity() & ".accdb"
    Set dom = CreateObject("MSXML2.DOMDocument.6.0"): Set node = dom.createElement("template")
    node.DataType = "bin.base64": node.Text = NAVFITTemplateData()
    Set stream = CreateObject("ADODB.Stream"): stream.Type = 1: stream.Open
    stream.Write node.nodeTypedValue: stream.SaveToFile exportTemplate, 1: stream.Close
    If SourceFileHash(exportTemplate) <> NAVFITTemplateHash() Then Err.Raise 5, "NativeExportTemplate", "The internal NAVFIT template could not be verified."
    NativeExportTemplate = exportTemplate: Exit Function
Failed:
    Dim primary As Object
    Set primary = SwiftFailure("modUXNAVFIT", "NativeExportTemplate", "Prepare internal template", Err.Number, Err.Description, Err.Source)
    If Not stream Is Nothing Then SwiftClose stream, primary, "template stream"
    On Error GoTo 0
    SwiftRaise primary
End Function
Public Function UXCloseNAVFITExport() As Boolean
    On Error GoTo Finished
    groupExportToken = ""
    NAVFITClearReturned False
    If Len(exportTemplate) > 0 Then If Len(Dir$(exportTemplate)) > 0 Then Kill exportTemplate
Finished:
    exportTemplate = "": UXCloseNAVFITExport = True
End Function
Public Function UXChooseNAVFITGroupFolder() As Boolean
    With Application.FileDialog(4)
        .Title = "Choose the NAVFIT98A export directory"
        If .Show <> -1 Then Exit Function
        Forms!frmNAVFITExchange!txtExportPath = .SelectedItems(1)
    End With
    UXChooseNAVFITGroupFolder = UXPreviewNAVFITGroup()
End Function
Public Function UXExportSelectedGroup() As Boolean
    Dim id As Long
    id = Nz(Forms!frmUXGroups!lstGroups, 0)
    If id = 0 Then Forms!frmUXGroups!lblInfo.Caption = "Select a summary group to export.": Exit Function
    UXExportSelectedGroup = UXOpenNAVFITGroupExport(id)
End Function





Public Function UXOpenNAVFITGroupExport(Optional ByVal groupID As Long = 0) As Boolean
    Dim id As Long
    id = groupID: If id = 0 Then id = Nz(Forms!frmMajorWorkbench!cboGroup, 0)
    If id = 0 Then Exit Function
    Call UXOpenNAVFITExchange
    Forms!frmNAVFITExchange!cboGroup = id
    Forms!frmNAVFITExchange!lblGroup.Caption = "Summary group: " & Nz(DLookup("Title", "SummaryGroup", "GroupID=" & id), "")
    Forms!frmNAVFITExchange!chkPSG = True
    'Optional: the ISIC goes into the NAVFIT98A file as a summary letter profile.
    Forms!frmNAVFITExchange!cboISIC.RowSource = "SELECT ISICID,Title FROM ISIC WHERE IsArchived=False ORDER BY Title"
    Forms!frmNAVFITExchange!cboISIC = IIf(GroupISIC(id) > 0, GroupISIC(id), Null)
    UXOpenNAVFITGroupExport = UXPreviewNAVFITGroup()
End Function
Public Function UXPreviewNAVFITGroup() As Boolean
    Dim preview As Object
    On Error GoTo Failed
    groupExportToken = "": UXEnable Forms!frmNAVFITExchange!cmdExportGroup, False
    Set preview = NAVFITGroupPreview(Nz(Forms!frmNAVFITExchange!cboGroup, 0), Nz(Forms!frmNAVFITExchange!chkPSG, False), Nz(Forms!frmNAVFITExchange!cboISIC, 0))
    groupExportToken = preview("Token")
    Forms!frmNAVFITExchange!txtStatus = DCount("*", "GroupMember", "GroupID=" & Nz(Forms!frmNAVFITExchange!cboGroup, 0)) & " saved reports will be exported. Choose a folder, then Export."
    If Len(preview("ISICProfile")("Note")) > 0 Then Forms!frmNAVFITExchange!txtStatus = Forms!frmNAVFITExchange!txtStatus & vbCrLf & preview("ISICProfile")("Note")
    UXEnable Forms!frmNAVFITExchange!cmdExportGroup, True: UXPreviewNAVFITGroup = True: Exit Function
Failed:
    Forms!frmNAVFITExchange!txtStatus = "Group preview failed: " & Err.Description
End Function
Public Function UXExportNAVFITGroup() As Boolean
    Dim findings As Collection
    On Error GoTo Failed
    If Not UXPreviewNAVFITGroup() Then Exit Function
    With Forms!frmNAVFITExchange
        !txtExportPath = UXExportDestination(Nz(!txtExportPath, ""), Nz(!cboGroup, 0), 0)
        Call NAVFITExportGroup(Nz(!cboGroup, 0), Nz(!txtExportPath, ""), Nz(!txtTemplate, ""), groupExportToken, Nz(!chkPSG, False), Nz(!cboISIC, 0))
        'The group remembers its ISIC, as it does for the summary letter PDF.
        SetGroupISIC Nz(!cboGroup, 0), Nz(!cboISIC, 0)
        Set findings = NAVFITLastGroupReadiness()
        !txtStatus = "Export complete: " & !txtExportPath & vbCrLf & "Open the .accdb file in NAVFIT98A. Pending edits were not included."
        If Not IsNull(!cboISIC) Then !txtStatus = !txtStatus & vbCrLf & "Summary letter profile added: " & !cboISIC.Column(1) & ". Choose it under Select Profile on NAVFIT98A's summary letter; answer Submitted on time there."
        !txtStatus = !txtStatus & vbCrLf & vbCrLf & ReadinessSummary(findings)
        If Len(NAVFITBlankBoxText()) > 0 Then !txtStatus = !txtStatus & vbCrLf & vbCrLf & NAVFITBlankBoxText()
        UXEnable !cmdExportGroup, False
    End With
    groupExportToken = "": UXExportNAVFITGroup = True: Exit Function
Failed:
    Forms!frmNAVFITExchange!txtStatus = "Group export failed: " & Err.Description
End Function
Public Function UXPreviewFullNAVFIT() As Boolean
    Dim values As Object, key As Variant, text As String, century As Long, id As Long
    On Error GoTo Failed
    nativePreview.SourceID = 0: nativePreview.Hash = "": nativePreview.Created = 0
    century = 2000: id = Nz(Forms!frmImportReview!lstImportReports, 0)
    nativePreview.Member = Nz(Forms!frmImportReview!txtImportMember, "")
    Set values = FullNAVFITImportValues(id, century)
    text = "NEW " & values("FormKind") & " REPORT" & vbCrLf & "" & NAVFITMapRows(values("FormKind")).Count & " saved official fields are mapped. All 128 native report columns, folder defaults and summary values are retained in provenance. Native-only values are preserved for export; they are not editable in Swift's current editor. Native validation is not a local approval." & vbCrLf
    text = text & vbCrLf & "Native dates use their calendar date; original timestamps are retained in provenance." & vbCrLf
    text = text & vbCrLf & "Local display name: " & IIf(nativePreview.Member = "", NAVFITDisplay(values("OfficialName")), nativePreview.Member) & vbCrLf
    For Each key In values.Keys
        If key <> "SourceHash" And key <> "FormKind" Then text = text & vbCrLf & UXFieldCaption(CStr(key), values("FormKind")) & vbCrLf & "Before: [new report]" & vbCrLf & "After: " & NAVFITDisplay(values(key)) & vbCrLf
    Next
    With Forms!frmImportReview
        !cmdPreview.SetFocus: !uxPreview.Visible = True: !uxPreview = text
        !lstImportFields.Visible = False: !txtFieldValue.Visible = False: !lblFieldColumns.Visible = False
        UXEnable !cmdImport, True: !uxState.Caption = "3. Apply: review all mapped values before creating a report."
    End With
    nativePreview.SourceID = id: nativePreview.Hash = values("SourceHash"): nativePreview.Century = century
    nativePreview.OwnerProfileID = ActiveContributorID()
    UXPreviewFullNAVFIT = True: Exit Function
Failed:
    UXEnable Forms!frmImportReview!cmdImport, False: Forms!frmImportReview!uxState.Caption = "2. Preview: " & Err.Description
End Function
Public Function UXApplyFullNAVFIT() As Boolean
    On Error GoTo Failed
    If nativePreview.OwnerProfileID <> ActiveContributorID() Then Err.Raise vbObjectError + 9203, "modUXNAVFIT.UXApplyFullNAVFIT", "Preview this import as the current contributor before Apply."
    If nativePreview.Member <> Nz(Forms!frmImportReview!txtImportMember, "") Then Err.Raise vbObjectError + 5500, "modUXNAVFIT.UXApplyFullNAVFIT", "Display name changed. Preview again."
    If nativePreview.SourceID = 0 Or nativePreview.SourceID <> Nz(Forms!frmImportReview!lstImportReports, 0) Then Err.Raise vbObjectError + 5500, "modUXNAVFIT.UXApplyFullNAVFIT", "Preview the current source before Apply."
    nativePreview.Created = ImportReviewedReport(nativePreview.SourceID, nativePreview.Hash, nativePreview.Century, nativePreview.Member): nativePreview.SourceID = 0: nativePreview.Hash = ""
    With Forms!frmImportReview
        !cmdPreview.SetFocus: UXEnable !cmdImport, False: UXEnable !cmdOpenResult, True
        !uxState.Caption = "4. Results: created " & UXMemberLabel(nativePreview.Created) & "."
    End With
    UXApplyFullNAVFIT = True: Exit Function
Failed:
    nativePreview.SourceID = 0: nativePreview.Hash = "": UXEnable Forms!frmImportReview!cmdImport, False
    Forms!frmImportReview!uxState.Caption = SwiftErrorText() & " Preview again before retrying."
End Function
Public Function UXOpenFullNAVFITResult() As Boolean
    If nativePreview.Created = 0 Then Exit Function
    If Not UXLeaveEditor() Then Exit Function
    DoCmd.OpenForm "frmEditor", , , , , , CStr(nativePreview.Created)
    UXOpenFullNAVFITResult = True
End Function
Public Function UXOpenNAVFITExchange() As Boolean
    'The exchange dialog exports saved values and must not save/discard an editor.
    If CurrentProject.AllForms("frmNAVFITExchange").IsLoaded Then DoCmd.Close acForm, "frmNAVFITExchange", acSaveNo
    DoCmd.OpenForm "frmNAVFITExchange"
    Forms!frmNAVFITExchange!txtTemplate = NativeExportTemplate()
    Forms!frmNAVFITExchange!cboGroup.RowSource = "SELECT GroupID,Title & ' | ' & FormKind & ' | ' & Paygrade & IIf(IsArchived,' | Archived','') FROM SummaryGroup ORDER BY Title"
    UXOpenNAVFITExchange = True
End Function



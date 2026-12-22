Attribute VB_Name = "modUXHelp"
Option Compare Database
Option Explicit
Public Function UXHelpText(ByVal topic As Long) As String
    Select Case topic
        Case 0: UXHelpText = "Practice in the Demo, which holds made-up data; never put real data in it.{P}Setup makes your data file, Swift NAVFIT data.accdb, beside this application (Change folder picks another). The application file holds no data, so a newer version can replace it. Open an existing data file uses one you already have; given a whole workspace from an earlier version, it brings it into a new data file beside it and only reads the old one.{P}To restore a backup or carry an older workspace forward, open a new copy of the application and choose Restore a backup or import on the setup screen (Settings & Help has the same import). If the data file cannot be o" & _
            "pened at startup, a window says why and offers Find the data file, Create a new data file and Close Swift NAVFIT.{P}Setup asks for the command name and, optionally, the command UIC (up to 5 letters or digits); new reports start with that UIC. To change either later, use Settings & Help > Command name and UIC; reports already written keep their UIC, and each change is logged in Operation history. Your contributor name records who did what; it is not a login.{P}Reports, Summary groups and My Work are the main destinations. Resources holds People and organizations (member directory, reporting seniors, ISICs, contributors), Writing and Review."
        Case 1: UXHelpText = "Reports > New report: choose EVAL, CHIEFEVAL or FITREP. Front Page and Back Page follow the official block order. All seven traits are on Front Page here; the printed form is unchanged. Check boxes start blank, and SSNs keep leading zeros.{P}Switching pages keeps your changes without saving. Save draft saves the report, and leaving a changed report saves it. If a save fails, your entries go to a recovery checkpoint so you can leave; Settings & Help > Recover pending edits brings them back.{P}Tools holds Preview, Create PDF, Mark signed, Review steps, Report tools (Notes and replies), History, Block guide and EVALMAN.{P}The comments box uses t" & _
            "he printed font and width. The line meter under it counts lines as NAVFIT98A prints them, for example 14 of 18 lines in NAVFIT98A. Comments allow 18 lines on EVAL and FITREP and 6 on CHIEFEVAL; blocks 28 and 29 allow 3 and 4; each CHIEFEVAL performance comment allows 2. The meter turns amber on the last line and red past the limit, and notes a last line that holds one word. An Information finding lists each narrative past its limit; it never blocks saving, PDFs or NAVFIT98A export. Check the final print in NAVFIT98A.{P}Check spelling, or F7 in a narrative block, uses Office's spelling checker; a signed report asks to reopen first. To stop Nav" & _
            "y terms being flagged, save the list from Resources > Save Navy word list file and add it under File > Options > Proofing > Custom Dictionaries.{P}F1 opens EVALMAN at the block you are in. Block guide, or Shift+F1, opens a window that follows the field you are in: the block number for this report type, its current findings, sample entries, the EVALMAN instruction with its rules for Concurrent, Operational Commander, NOB and Inactive reports, and the block in other chapters."
        Case 2: UXHelpText = "Reports has search, report-type, summary-group, review and archive filters, saved filter sets and actions on the selected report. Click a column heading to sort; click again to reverse.{P}History keeps the first save, review, return, approval and signing steps, imports, and saves that change the comments, blocks 28 and 29 or CHIEFEVAL trait comments. Other saves replace the working copy. Restore as new revision brings back earlier values without erasing History.{P}Duplicate makes a separate draft. Archived reports can be unarchived; a locally approved report must be reopened before editing."
        Case 3: UXHelpText = "Summary groups lists groups with their report counts. Open a group for Members, Defaults, Review and History. New summary group takes an optional reporting senior.{P}Choose members lists command members of the group's paygrade (Show all command members lists every paygrade); select the Sailors who should have a report and save. Newly selected Sailors get a draft for the New reports from/to period, or join with their draft ending on that date; a cleared Sailor's report leaves the group and is kept. Reports due > Create drafts and a group fills in the group name, report type, paygrade and reporting senior, and lists the drafts it will create.{P" & _
            "}Defaults cover blocks 5-21 and 28; the reporting senior record supplies blocks 22-27 and 48; block 29 is per Sailor. A group default replaces that block in every active report in the group, including typed values, and in new reports; a global default does it in every active group. The confirmation lists the reports that change and any local approvals that return to In-Work.{P}Each change saves when you leave the field or choose Save; Cancel restores the field, and a failed save changes nothing. Entering the default again resets reports that differ from it. Archived groups and reports are skipped.{P}In the Members table, edit trait cells in p" & _
            "lace, or stage proposed marks and preview them; preview again if membership or a report changes. Validation issues on the Members page shows member findings, grouping differences and EP/MP limits.{P}When creating reports from command members, filter by paygrade (such as E6) or rank/rate (such as YN1); changing the filter clears the selection and the batch preview.{P}Closeout date is the reports' ending date: Mixed means different dates, Incomplete means some are missing. Ending year shows groups with a report ending in that year; an empty group uses its default ending date.{P}The Notes column counts each member's report notes. Notes opens a r" & _
            "ead-only window beside the group with the selected member's notes, newest first; Add a note opens the report at Report tools.{P}The summary letter is always an even number of pages, so double-sided reports start on their own sheet. A long group title is cut to fit the letter's filename box."
        Case 4: UXHelpText = "Resources > Reporting seniors and RSCA history keeps each senior's details. RSCA history has a row for each paygrade, E1-E9, W1-W5 and O1-O10: enter the RSCA, the number of previous graded traits (traits, not reports) and the date you pulled it from BOL.{P}Leave unused rows blank. Save RSCA table saves the edited rows together; earlier values are kept. A BOL RSCA is rounded, so totals worked out from it are estimates.{P}In a group, Reporting senior... picks the senior and their latest RSCA history for the paygrade; confirm that the history excludes this group. These choices save automatically; changing the senior or history clears that confir" & _
            "mation. A projection counts later local completions from the chosen history, but not this group's own earlier contribution. Reconcile a newer BOL value yourself.{P}For a senior's first group at a paygrade, First group at this paygrade... records that there are no earlier traits. The group page shows the Current RSCA (before this group), the PSG RSCA (after it) and the change, from saved traits.{P}Changing a senior record does not change saved reports; Apply reporting senior details to reports copies them in. Report tools > Trait calculations shows unsaved and saved values side by side. Export RSCA history, on a senior's RSCA history page, sav" & _
            "es an Excel workbook: for each paygrade the BOL baseline, every report counted through a completed group with name, rank/rate and ITA, reports in groups not yet completed (listed, not counted), and the calculation.{P}Completing a group adds its graded traits (not NOB) to the senior's totals. Completing it again adds only the difference; reopening or archiving keeps the recorded totals until it is completed again. Local totals are not a new BOL value."
        Case 5: UXHelpText = "My Work lists reviews assigned to you, your current route steps and local approvals waiting. Report notes is a separate tab. Each row shows the member, period, contributor, status and next action; assignments show a due date if one was set. Future route steps are not listed until they are yours, and requesters see routes that need a restart.{P}Select a row and choose Open review step, or Open report to edit. Accept and Return are unavailable on a stale or locked step. Tick the history filter for completed work and all contributors.{P}To route a report: save it, fix findings, choose a route in Tools > Review steps and choose Start review. Each" & _
            " reviewer forwards or sends back. After the last step, the final reviewer records Local approval, which locks the report; Reopen approval, with a reason, unlocks it.{P}Local approval does not complete the summary group. If the group's members change, the requester restarts the route.{P}Report tools holds Notes and replies, Review steps, Validation checks and Trait calculations. Notes never change the report or its review; an unposted note stays private and can be resumed. Validation issues can also open in its own window beside the report.{P}Signing and submission happen outside Swift NAVFIT."
        Case 6: UXHelpText = "Validation checks, in Report tools or the report's action area, check unsaved values as you type. A summary group's Validation issues covers all its members.{P}Select a finding to see the rule it cites, then go to the block or open EVALMAN. Findings are Invalid entry, Incomplete draft, Policy issue, Needs review or Information.{P}EP/MP limits are provisional until the group's membership is final. Some cases are left to you, including LDO/CWO categories, UIC exceptions and which version of the instruction applies. New checks cover counseling, PFA, duties, retention, senior details, rater relationships, periodic schedules (including the 2027 ch" & _
            "ange) and Regular report continuity.{P}Resources > EVALMAN (BUPERSINST 1610.10H) holds the whole instruction through CH-4: browse its contents, or search words or a ""phrase in quotes"". Resources > Narrative snippets and the NavyWriter examples catalog both filter by rate; older snippets with no rate are Unassigned.{P}Reports > Import reports... takes a NAVFIT98A database or a filled PDF form: Choose, Preview, Apply. PDF import maps 41 EVAL, 52 CHIEFEVAL and 37 FITREP fields, needs no Acrobat or internet, and matches on SSN by default; legacy DoD ID matching must be chosen. Leave the target blank for a new draft, or pick a draft and choose Fil" & _
            "l empty fields or Replace mapped values. A blank PDF field never clears a value.{P}Close the target report and resolve any pending recovery first, and preview again if the file, the mapping choices or the report changes. Check PDF extraction on this computer helps when a PDF will not read. NAVFIT98A import maps 75 to 96 values, depending on the report type, and keeps all 128 native report columns, folders and summary values for export; two-digit years are read as 20xx.{P}To undo an import, restore the Before import version in the report's History before saving anything else, or archive the draft it made.{P}Export to NAVFIT98A... writes every " & _
            "saved report in the group. Optionally choose an ISIC: the file then has a NAVFIT98A summary letter profile with its address and the senior's e-mail and phone; answer Submitted on time in NAVFIT98A. The group remembers the ISIC. Findings and report status do not stop export.{P}The PSG RSCA is written only when the traits are complete and Swift has an exact total; otherwise the NAVFIT98A values stay. Keep the extra files written beside the export. Validate and print in NAVFIT98A.{P}Counseling blocks take a date, NOT REQ or NOT PERF; NOT PERF needs a reason."
        Case 7: UXHelpText = "Overview or Settings & Help > Recover pending edits lists recovery checkpoints, which are unsaved work and not revisions. If the report has been saved since, recover as a new draft. Undo a saved change, including an import, from the report's History.{P}Settings & Help has backup and restore, and the operation history. Backups are checked row by row. If others save during the copy, it tries again; if it still cannot check the copy, it deletes it and asks you to try later.{P}To bring in a workspace from an older single-file release, close it, open the new release and choose Restore a backup or import... on the setup screen or in Settings & Help" & _
            ". Pick its .accdb, check the preview and choose Import all workspace data, then close and reopen. Everything comes across: reports, revisions, reviews, notes, defaults, members, prior evaluations, reporting seniors, RSCA, recovery and import history. The old file is only read, and its forms and code are not copied. Import only fills an empty workspace, replacing its first-run setup; it does not merge two workspaces, and it refuses a newer or unrecognized source. scripts/upgrade-workspace.ps1 does the same from the command line.{P}To upgrade, open the new release; if it does not find your data file, choose Open an existing data file. It copies" & _
            " the data file beside itself (""before schema N"") and upgrades it, and puts it back from that copy if anything fails. A data file from a newer version, or one open elsewhere, is refused and not changed. Settings & Help shows the data file's size against the 2 GB Access limit and warns from 1.5 GB.{P}Up to 10 people can share one data file on a mapped network drive, each with their own copy of the application and their own contributor name; Swift warns if your name is in use on another computer. Overview names who else has the file open, and the editor says who else has the same report open. If someone saved first, your save is refused and your" & _
            " entries are kept; reopen the report and make your change again. Saves at the same moment are retried for a few seconds.{P}To upgrade a shared file, everyone closes Swift NAVFIT; the first person to open the new version upgrades it, and everyone then uses that version. The coordinator makes backups and, once a month when nobody else is connected, chooses Settings & Help > Compact data file.{P}A OneDrive, SharePoint, Teams or other synced folder does not work for sharing: each computer edits its own copy, and the sync service saves conflicts under a new name. Startup names such a copy when it finds one beside the data file."
        Case 8: UXHelpText = "This is version {APP_VERSION}, schema {SCHEMA_VERSION}, a development release. It needs desktop Access; Access Runtime is not supported, and 32-bit Access is untested.{P}Screen-reader and display-scaling testing is not finished. Swift NAVFIT connects to nothing, has no login, and does not sign or submit reports.{P}Settings & Help > Support and limitations has diagnostics for reporting a problem."
        Case Else: UXHelpText = "Choose a topic."
    End Select
    UXHelpText = Replace(Replace(UXHelpText, "{APP_VERSION}", APP_VERSION), "{SCHEMA_VERSION}", CStr(SCHEMA_VERSION))
    UXHelpText = Replace(UXHelpText, "{P}", vbCrLf & vbCrLf)
End Function
Public Function UXLoadHelp() As Boolean
    Dim i As Long
    Forms!frmUXHelp!lstTopics.RowSourceType = "Value List"
    Forms!frmUXHelp!lstTopics.RowSource = ""
    Forms!frmUXHelp!lstTopics.AddItem "0;Start here"
    Forms!frmUXHelp!lstTopics.AddItem "1;Create and save reports"
    Forms!frmUXHelp!lstTopics.AddItem "2;Find reports and history"
    Forms!frmUXHelp!lstTopics.AddItem "3;Summary groups and comparisons"
    Forms!frmUXHelp!lstTopics.AddItem "4;Reporting seniors and averages"
    Forms!frmUXHelp!lstTopics.AddItem "5;My Work and local review"
    Forms!frmUXHelp!lstTopics.AddItem "6;Checks and imports"
    Forms!frmUXHelp!lstTopics.AddItem "7;Recovery and backups"
    Forms!frmUXHelp!lstTopics.AddItem "8;Preview limits and diagnostics"
    Forms!frmUXHelp!lstTopics = 0
    Call UXHelpSelected
    UXLoadHelp = True
End Function
Public Function UXHelpSelected() As Boolean
    Forms!frmUXHelp!txtGuide = UXHelpText(Nz(Forms!frmUXHelp!lstTopics, -1))
    UXHelpSelected = True
End Function

' Context help never navigates away, flushes buffers or commits work.
Public Function UXWindowHelp(ByVal formName As String) As Boolean
    Dim topic As Long
    topic = UXWindowHelpTopic(formName)
    DoCmd.OpenForm "frmUXHelp"
    Forms!frmUXHelp!lstTopics = topic
    UXHelpSelected
    Forms!frmUXHelp!txtGuide = UXWindowHelpIntro(formName) & vbCrLf & vbCrLf & UXHelpText(topic)
    Forms!frmUXHelp!lblGuide.Caption = "Help for " & Forms(formName).Caption
    Forms!frmUXHelp.SetFocus
    UXWindowHelp = True
End Function
Public Function UXWindowHelpTopic(ByVal formName As String) As Long
    Select Case formName
        Case "frmEditor", "frmRevisionCompare", "frmUXSignoff": UXWindowHelpTopic = 1
        Case "frmLibrary", "frmProvenance": UXWindowHelpTopic = 2
        Case "frmUXGroups", "frmMajorWorkbench", "frmUXBulk", "frmUXComparison", "frmUXSharedFields", "frmUXNewGroup", "frmUXDueGroup", "frmUXMoveGroup", "frmUXRenameGroup", "frmUXGroupPolicy", "frmUXMembers", "frmUXGroupReport", "frmUXNewReport": UXWindowHelpTopic = 3
        Case "frmUXSeniors", "frmUXSeniorEditor", "frmUXGroupRSCA", "frmUXSeniorHistory", "frmUXSeniorPicker", "frmUXISICs": UXWindowHelpTopic = 4
        Case "frmMyWork", "frmUXReview", "frmReviewComments", "frmUXRouteTemplates", "frmUXContributors": UXWindowHelpTopic = 5
        Case "frmRecovery", "frmBackup", "frmOperations", "frmUXWorkspaceImport", "frmUXSettings": UXWindowHelpTopic = 7
        Case "frmSupport": UXWindowHelpTopic = 8
        Case "frmHome", "frmSetup": UXWindowHelpTopic = 0
        Case Else: UXWindowHelpTopic = 6
    End Select
End Function
Public Function UXWindowHelpLayout(ByVal formName As String, Optional ByVal viewportWidth As Long = 0) As Boolean
    Dim f As Access.Form, width As Long, c As Access.Control
    Set f = Forms(formName)
    If Not UXHasControl(f, "cmdWindowHelp") Then Exit Function
    'Match the width the workspace was just laid out for; a window resize passes none.
    width = viewportWidth
    If width = 0 Then width = f.InsideWidth
    If width < 1500 Then width = f.Width
    If width > UX_MAX_FORM_WIDTH Then width = UX_MAX_FORM_WIDTH
    UXVisualSet f!cmdWindowHelp, "Left", width - 800: UXVisualSet f!cmdWindowHelp, "Top", 150
    UXVisualSet f!cmdWindowHelp, "Width", 500: UXVisualSet f!cmdWindowHelp, "Height", 400
    If UXHasControl(f, "uxContext") Then
        'The editor lays out its own context line beside the header action and Tools.
        If UXHasControl(f, "cmdTools") Then
        ElseIf UXHasControl(f, "uxPrintPreview") Then
            UXVisualSet f!uxContext, "Width", f!uxPrintPreview.Left - f!uxContext.Left - 150
        ElseIf UXHasControl(f, "uxCreatePDF") Then
            UXVisualSet f!uxContext, "Width", f!uxCreatePDF.Left - f!uxContext.Left - 150
        Else
            UXVisualSet f!uxContext, "Width", f!cmdWindowHelp.Left - f!uxContext.Left - 150
        End If
    End If
    For Each c In f.Controls
        If c.ControlType = acLabel And c.Top < 550 And c.Left < f!cmdWindowHelp.Left And c.Left + c.Width > f!cmdWindowHelp.Left Then
            UXVisualSet c, "Width", f!cmdWindowHelp.Left - c.Left - 150
        End If
    Next
    UXWindowHelpLayout = True
End Function
Public Function UXHelpResize(ByVal formName As String, ByVal original As String) As Boolean
    If Len(original) > 0 Then Eval original
    UXHelpResize = UXWindowHelpLayout(formName)
    UXApplyVisual Forms(formName)
End Function

Public Function UXWindowHelpIntro(ByVal formName As String) As String
    Select Case formName
        Case "frmUXDirectoryMerge"
            UXWindowHelpIntro = "Duplicate Sailor review: pairs of active profiles that may be the same Sailor, strongest first: Likely (same SSN or DoD ID), Probable (same name), Possible (same surname and first initial). Profiles with different SSNs or DoD IDs are never listed. Select a pair to fill both members; the suggested survivor is on the right. For a changed name, choose any two members. Preview, enter a reason without SSNs or DoD IDs, then Apply, or choose Not the same Sailor to stop listing the pair (Show pairs marked as different Sailors and List again reverses that). Apply moves report, prior evaluation, counseling and roster links to the survivor and archives the original; nothing is deleted, and Merge history can undo it. Close open editors first."
        Case "frmUXRUADImport"
            UXWindowHelpIntro = "Roster import: rows are matched to members when the file loads. Result says what each row will do; select a row to see how it was matched and what changes. Preview, then Apply. Apply skips rows that need your choice. No one is deleted or archived because of a roster."
        Case "frmUXDirectory", "frmUXMemberEditor", "frmUXDirectoryBatch", "frmUXConfirmIdentity"
            UXWindowHelpIntro = "Command directory: keep member details current before creating reports. Batch creation and roster imports show a preview before anything changes; changing a filter clears the selection. Changing a profile does not change signed, approved or under-review reports."
        Case "frmUXMemberHistory", "frmUXPriorEditor", "frmUXCounselingEditor"
            UXWindowHelpIntro = "Member history: prior evaluations and counseling, separate from the current report. Check dates, grade and source before saving a prior evaluation. Counseling records follow the chapter 18 schedule; a recorded session is offered for blocks 30-31 of the member's next Regular report, and goes into the report only when you accept it. A Possible gap row is a break between reports; check it against Continuity in BOL."
        Case "frmUXBulk"
            UXWindowHelpIntro = "Shared fields and defaults: the banner shows which reports a change reaches. Each change asks to confirm and then saves at once; Cancel restores the previous value. Local approvals return to In-Work only after you confirm."
        Case "frmUXComparison"
            UXWindowHelpIntro = "Members: edit trait cells in place; each cell saves when you leave it. A cell that fails stays pending until you retry or discard it. Resolve pending cells before leaving the group."
        Case "frmUXNoteComposer", "frmUXNoteRecovery"
            UXWindowHelpIntro = "Draft notes: local notes, separate from the report's comments. Unposted text is kept until you post or discard it. Recovery checkpoints are not saved revisions."
        Case "frmUXNavyWriter", "frmSnippets"
            UXWindowHelpIntro = "Narrative resources: filter by rate. Each excerpt shows its source. Check that the wording fits this member; a source collection is not policy approval."
        Case "frmNAVFITExchange"
            UXWindowHelpIntro = "Export this summary group: choose a folder; every saved report in the group is exported. Findings do not stop export, and unsaved changes are not included."
        Case "frmUXImportChoose", "frmPDFImport", "frmImportReview", "frmReconcile", "frmUXNativeGroups"
            UXWindowHelpIntro = "Import: choose the file, check the before-and-after preview, then apply. Preview again if the file or the target report changes. Keep the files written beside an export."
        Case "frmUXReview", "frmReviewComments"
            UXWindowHelpIntro = "Review: decisions use the saved report and need the assigned contributor. Enter a decision note. The requester restarts a stale route. Local approval is not group status or submission."
        Case "frmUXSignoff"
            UXWindowHelpIntro = "Mark signed: record the date the official report was signed outside Swift. The saved version becomes the signed copy and the report turns read only; editing a field later asks whether to reopen it for correction. Disposing of drafts removes superseded draft versions, recovery checkpoints, unposted note drafts and imported source values; the signed version and every conversation stay."
        Case "frmEditor"
            UXWindowHelpIntro = "Report editor: Front Page and Back Page keep your changes without saving. Save draft saves a revision; a recovery checkpoint only holds unsaved work."
        Case "frmUXSettings"
            UXWindowHelpIntro = "Settings and help: the full guide is here; the ? at the top right of any window opens help for that window."
        Case Else
            UXWindowHelpIntro = "Choose another topic on the left for related tasks."
    End Select
End Function

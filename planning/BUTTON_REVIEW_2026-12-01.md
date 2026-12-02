# Button and layout review (1 December 2026)

This review reads every window's buttons as a first-time user would meet them. It
ranks the problems by how much fixing them would help a new user. Every finding
gives the window, the control, the problem and the proposed change. Each change is
also tagged with the kind of work it needs:

- **caption**: new wording only;
- **position**: a move or resize in the form text or the layout code;
- **color rule**: a change to how `UXButtonRole` (modUXVisual) picks a button's color;
- **behavior**: a small code change.

Before/after drawings of 13 windows and one pattern are in
[BUTTON_REVIEW_MOCKUPS_2026-12-01.html](BUTTON_REVIEW_MOCKUPS_2026-12-01.html). The
changes to make first are in
[BUTTON_REVIEW_FIRST_CHANGES.md](BUTTON_REVIEW_FIRST_CHANGES.md).

## How the review was done

- **Sources.** All 80 form files in `src/forms` were read (controls, captions,
  positions, tab order, tags and click handlers), plus the VBA behind any button
  whose effect was not clear from its caption.
- **Where buttons really are.** The workspace windows keep their authored rows and
  only stretch sideways (`modUXViewport.UXResizeWorkspace`), so their form-text
  positions are what the user sees.
  - The report editor is laid out in code (`modReportPages.UXFixedResize`); its
    mockups use those coordinates.
  - Mode-dependent buttons were resolved from their tags and the code that reads
    them: `WBX:` (summary group workbench), `MWX:` (My Work), `ROUTE`/`ASSIGNMENT`
    (review panel) and `LOCAL:` (editor pages).
- **Button colors.** The colors come from `UXButtonRole`, which picks a color from
  the control's name, not by eye: names containing archive, discard, delete or return
  are red; `cmdSave`, `cmdApply`, `cmdCreate`, `cmdImport`, `cmdExport`, `cmdOpen`
  and bold buttons are dark blue.
- **"Below the first screen".** This means below the layout audit's small window:
  15000 x 8500 twips, about 1000 x 567 px at 100% display scaling, which is a
  laptop with the taskbar showing. The audit allows workspace windows to scroll, so
  none of these is a test failure. They are buttons a user has to scroll to find.
- **Screenshots.** No new screenshots were taken. The project has no tracked
  PrintWindow capture script, and building one was out of scope. The user guide's
  images (3 and 10 November) were used only as a cross-check; some are older than
  the current form text.
- **Not reachable.** Windows and buttons that no code shows are listed apart, at
  the end, and are not ranked.

## Findings, ranked

### 1. "Undo pending changes" throws away all unsaved work without asking

- **Where.** Report editor (`frmEditor`), `uxUndoPending`, bottom row, between
  **Back to reports** and **Validation issues**.
- **Problem.**
  - It calls `UXLeaveEditor("Discard")` and reloads the report: every unsaved
    change is gone, with no question asked. The user guide itself warns that it
    "cannot be undone".
  - It is grey like the buttons beside it.
  - "Undo" suggests stepping back one edit, as Ctrl+Z does.
- **Change.**
  - Caption **Discard unsaved changes...** (behavior).
  - It asks first, through the existing *Keep your changes?* window or a Yes/No
    whose default is No (behavior).
  - Red (color rule: renaming the control to `uxDiscardPending` is enough).
  - It moves to the far left of the row, away from Back and Save (position).
  - Update guide 3.3, 8.5 and 16.x, which name the button.

### 2. Buttons that are not the main action are painted as if they were

- **Where.**
  - Report editor, `uxMarkSigned`, top right, dark blue.
  - Summary group Members page (`frmUXComparison`), `uxMarkSignedMember` and
    `uxMarkGroupSigned`: two dark-blue buttons side by side.
  - Reports (`frmLibrary`), `uxImport`: bold, so it is dark blue, as well as
    **Open report**.
- **Problem.**
  - In the editor, the dark-blue button a new user sees first is **Mark signed**.
    It records that the paper report was signed, which is the last step, weeks
    after drafting. The real main action, **Save draft**, is the second dark-blue
    button.
  - On the group page, the only two dark-blue buttons are the two sign-off actions.
  - On Reports, importing is occasional, while opening a report is daily.
- **Change.**
  - Remove the three Mark signed names from the dark-blue list in `UXButtonRole`
    (color rule).
  - Give `uxImport` normal weight (position/caption).
  - On each of these windows, one dark-blue button: **Save draft**, nothing on the
    group grid, **Open report**.
  - Mark signed gets an ellipsis, because it opens a window (caption).

### 3. "Recover" means two unrelated things

- **Where.**
  - Means take out of the archive: Reports `cmdRecover` (**Recover**) and Summary
    groups `uxRecover` (**Recover summary group**). The guide also says "recover the
    report" (16.4).
  - Means restore unsaved edits from a checkpoint: Overview `cmdRecovery` (**Recover
    pending edits (n)**), Settings & Help `cmdTool3`, and the Recovery window
    (**Recover pending edits**, **Recover as new draft**).
- **Problem.**
  - A user who has just been told "a recovery checkpoint is available" will press
    **Recover** on Reports and nothing related happens.
  - Archive and Recover also sit side by side as two buttons, though only one can
    apply to the selected row.
- **Change.**
  - Replace the archive pair with one button whose caption follows the selected
    row: **Archive** or **Unarchive** (caption, behavior).
  - Keep "Recover" only for checkpoints.
  - Update guide 16.4 and the summary group sections.

### 4. Exit buttons have about 20 names, and some go to the wrong place

- **Where.** See the table under "Exit buttons" below.
- **Problem.**
  - The same action is called Home, Return home, Back to Overview, Back to Reports,
    Back to reports, Back to Resources, Back to group, Back to summary group, Back to
    summary groups, Back to members, Back to directory, Back to member directory,
    Back to import choices, Back to reporting seniors, Return to editor, Return to
    operations, Close, Close guide, Close snippets, Close validation window, and
    Keep Swift value / close.
  - **Wrong destination:**
    - Backup, Operation history, Recovery and Support open from Settings & Help,
      but their exit goes to Overview.
    - The Review steps panel inside the editor has **Back to My Work**. It closes
      the editor, which already has **Back to reports**.
    - The group pages have **Back to summary groups** while the left rail and the
      group tabs are on screen.
- **Change.** One rule, stated in CONTRIBUTING:
  - A window with the left rail needs no exit button; the rail is the way out.
    Remove Home on Recovery and Back to summary groups on Members and Defaults
    (position).
  - A page without the rail, opened from another page, says where it returns:
    **Back to Settings & Help** on Backup, Operation history and Support; **Back
    to Resources**; **Back to member directory**. It goes there, not to Overview
    (caption, behavior).
  - A pop-up says **Close**, or **Cancel** when closing discards input (caption).
  - Remove **Back to My Work** from the Review steps panel (position).
  - The exit is always the last button in tab order.

### 5. Destructive buttons sit beside everyday ones, and the red color is chosen by name

- **Where.** Permanent or large-effect actions with no red, or right beside a
  common action:

  | Window | Control | Next to |
  | --- | --- | --- |
  | Editor, History page | `cmdDisposeDrafts` **Dispose of drafts** (deletes superseded revisions, checkpoints, unposted notes and imported source values; cannot be undone): grey | Restore as new revision |
  | Contributors | `cmdDeleteContributor`: directly under | **Switch contributor**, the most common action there |
  | Review steps | `cmdCancel` **Cancel route**: grey | **Local approval** |
  | Recovery | `cmdDiscard` **Discard checkpoint** | **Recover as new draft**, same row, no gap |
  | ISICs | `cmdISICDelete` | New ISIC and Close |
  | Summary groups | `uxArchive` | Recover summary group |
  | Reports | `cmdArchive` | Duplicate and Recover |
  | Route templates | `cmdDelete` **Delete selected template** | template list, first button |

- **Problem.**
  - The name rule also catches a button by accident: **Return to operations**
    (`frmProvenance.cmdReturn`) is a navigation button, but its name contains
    "return", so it is painted red.
  - **Send back** (`uxReviewReturn`, `cmdReturn`) and **Return assignment**
    (`cmdAssignmentReturn`) are red on purpose. Sending a report back is an
    ordinary review outcome and can be redone, though, so red overstates it, and
    it puts red next to the main review action on three windows.
  - **Unlink** (senior editor) and **Undo selected merge** get no red.
- **Change.**
  - Mark danger explicitly: a `Tag` token such as `ROLE:Danger`, or a short list of
    control names, instead of name fragments. Navigation stays neutral. Whether
    Send back keeps its red is a separate choice; this review suggests neutral
    (color rule).
  - Put danger buttons at the far end of their row with a gap, or on their own row
    (position).
  - Every permanent one asks first, as Discard checkpoint and Dispose of drafts
    already do (behavior where missing).

### 6. Overview: duplicate destinations, bare counts and hidden due actions

- **Where.** `frmHome`.
- **Problem.**
  - **Reports / Summary groups / My Work** (`cmdLibrary`, `cmdMajor`, `cmdMyWork`)
    repeat the rail. The numbers under them (`uxReportCount` and so on) have no
    words.
  - All four Reports due actions (`cmdDueCreate` **Create draft**,
    `cmdDueCreateGroup` **Drafts + group**, `cmdDueDepartures`, `cmdDueDismiss`)
    are below the first screen.
  - "Drafts + group" does not say it creates a summary group.
  - **Dismiss** refuses without a reason (`DismissDue`: "Say why this report is
    not required."). The reason goes in a separate box (`txtDueReason`) on the row
    below, which the button does not point to.
  - **Departures (n)** opens My Work and ignores the selected row, but sits among
    the row actions.
- **Change.**
  - Put the counts into the three buttons: **12 reports**, **5 summary groups**,
    **4 work items for you** (caption, position).
  - Recovery status and its two buttons on one line.
  - Both lists start shorter and grow with spare window height, as the group grid
    does through `UXTallControl`/`UXTallGrowth`. The due actions are then on the
    first screen at the small size, and the lists are no shorter than today on a
    large monitor (position, behavior).
  - **Create drafts and a group**.
  - **Dismiss...** asks for the reason in a small window (behavior).
  - **Departures to confirm (n)** beside the Reports due heading (position).

### 7. Reports: the main buttons need scrolling, and two captions are vague

- **Where.** `frmLibrary`.
- **Problem.**
  - The whole action row (New, Open, Duplicate, Archive, Recover, Validation) and
    **Move report** are below the first screen: the report list is 3700 twips tall.
  - **Validation** does not say it opens the selected report's validation issues.
  - **Move report** does not say where to.
  - **New report** is grey whenever Open is available, which is correct, but
    Import is dark blue (finding 2).
- **Change.**
  - The list's design height drops to 2700 twips, and it becomes an elastic
    control that grows with the window. This keeps the taller list from the 10
    November fix on large monitors.
  - One action row: **Open report** (dark blue), **New report**, **Duplicate**,
    **Move to group...**, **Validation issues** (position, caption).
  - Archive/Unarchive alone at the right end below it (finding 3).
  - **Import reports...** neutral at top right.

### 8. The same group tool has different names on different pages

- **Where.** Summary groups list, Members, Defaults (`frmUXBulk`), group RSCA,
  the editor, the workbench Review/History pages.
- **Problem.**

  | Action | Names in use |
  | --- | --- |
  | Senior and RSCA window | "Reporting senior / PSG RSCA" (group footer), "Reporting senior and PSG RSCA" (`frmMajorWorkbench.uxRSCA`) |
  | NAVFIT98A export | "Export group to NAVFIT98A", "Export selected group to NAVFIT98A", "Export summary group to NAVFIT98A" (window title and its button) |
  | PDFs | "Preview / create PDFs", "Preview / create selected group PDFs", editor "Create PDF" and "Preview", PDF window "Create print-ready PDFs" |
  | Group validation | "All summary-group validation issues", editor "Validation issues", Reports "Validation" |
  | Add to a group | "Add report" (creates a new report in the group), "Choose group members" (picks existing reports) |

- **Change.**
  - Use one name per action wherever it appears: **PSG RSCA...**, **Export to
    NAVFIT98A...**, **Create PDFs...**, **Validation issues** (caption).
  - Rename "Add report" to **New report in this group**, so it is not mistaken for
    adding an existing report.

### 9. The summary group Members page has 13 buttons under the grid

- **Where.** `frmUXComparison`, Members page.
- **Problem.**
  - Under the trait grid are four rows of buttons, then the group footer: three
    tools and **Update reports from member / senior records**.
  - **Mixed purposes:**
    - buttons for the selected member (**Open selected report**, **Mark selected
      report signed**);
    - group work (**Choose group members**, **Change blocks on existing
      reports**, **Grouping policy and roster review**, validation);
    - finishing (**Mark all reports signed**, RSCA, export, PDFs);
    - navigation (**Back to summary groups**).
  - At the small window, every one is below the first screen.
- **Change.**
  - The selected-member buttons move up beside the Trait marks / Preview tabs.
  - One row for group work.
  - One row for finishing: **PSG RSCA...**, **Create PDFs...**, **Export to
    NAVFIT98A...**, **Mark all signed...**.
  - Remove Back.
  - The grid's design height drops from 6150 to 3000 twips. It already grows with
    spare height in whole rows, up to 6450 twips (`TALL_MAX_GROWTH`). So all rows
    fit at the small size, and on a large monitor the grid is as tall as today
    (position).

### 10. Summary groups list: one status control below the fold, mixed rows

- **Where.** `frmUXGroups`.
- **Problem.**
  - **Below the first screen:** **Set group status** (`uxSaveState`, with its
    combo `uxGroupState`) and the export and PDF buttons.
  - **Mixed rows:**
    - row 2 mixes Archive, Recover and **Edit selected group defaults**;
    - row 3 holds only **Edit global defaults**.
  - "Global" is not a word the rest of the app uses.
- **Change.**
  - Row 1: **Open summary group** (dark blue), **Create summary group**,
    **Rename...**.
  - Row 2: **Create PDFs...**, **Export to NAVFIT98A...**, the group status combo
    and **Set**.
  - Row 3: **Edit group defaults**, **Edit defaults for all groups**, then
    Archive/Unarchive alone at the right (position, caption).

### 11. Settings & Help: a stale button and no grouping

- **Where.** `frmUXSettings`.
- **Problem.**
  - **Contributors and My Work** (`cmdTool0`) opens My Work. My Work keeps only
    the Active contributor picker. Adding and deleting contributors moved to
    Resources > Contributors (guide 3.1), so the caption promises a window it does
    not open.
  - Switching contributor is now in three places: the Overview picker, the My
    Work picker and Resources > Contributors.
  - The nine buttons are one flat list, while Resources groups its buttons under
    headings.
  - **Compact data file** (`cmdCompactData`) and the previous-version import are
    below the first screen.
- **Change.**
  - Remove `cmdTool0`, since the rail reaches My Work. Alternatively, point it at
    the Contributors window and caption it **Contributors**.
  - Add headings: This workspace (Command name and UIC; Compact data file beside
    the size line), Protect your work (Backup and restore, Recover pending edits,
    Operation history), Earlier versions, Help (position, caption).

### 12. The real main action is grey on several windows

- **Where.**
  - Setup `cmdSetup` **Create workspace**.
  - Contributor start `cmdContinue` **Continue as selected contributor**.
  - PDF window `cmdGenerate` **Create print-ready PDFs**.
  - NAVFIT98A export `cmdExportGroup`.
  - Backup `cmdBackup`.
  - Data file missing: three equal buttons.
- **Problem.** None of these control names is on the dark-blue list, so the step
  a first-time user must take looks the same as Exit.
- **Change.** Add these names to the dark-blue list, or use the explicit role tag
  from finding 5 (color rule).

### 13. One restore action, three names; backup captions in internal terms

- **Where.**
  - Settings & Help `cmdImportSwift` **Import data from a previous Swift NAVFIT
    version** and Backup `cmdRestore` **Restore a backup into this blank
    workspace**: both run `UXChooseSwiftWorkspace`.
  - Setup `cmdImportSwift` **Restore a backup or import from a previous version**.
  - Backup `cmdBackup` **Checkpoint and write a verified backup** and `cmdStatus`
    **Read a backup verification result**.
- **Change.**
  - Backup: **Back up now**, **Restore a backup...**, **Check a backup...**.
  - Settings and Setup: one caption, **Restore a backup or import from an earlier
    version...** (caption).

### 14. Small windows put the main button and Cancel in different orders

- **Where.**

  | Order | Windows |
  | --- | --- |
  | Cancel first, main action second, and Tab reaches the main action first (right to left) | `frmUXNewGroup`, `frmUXRenameGroup`, `frmUXCounselingDate` |
  | Main action first, Cancel second | `frmUXGroupReport`, `frmUXMemberEditor`, `frmUXPriorEditor`, `frmUXCounselingEditor`, `frmUXSignoff`, `frmUXConfirmIdentity`, `frmUXMembers`, `frmUXSeniorPicker`, `frmUXMoveGroup` |
  | Keep editing, Discard changes, Save and continue | `frmUXDecision` |

- **Change.**
  - Main action, then Cancel, at the right end, the usual Windows order. A
    destructive choice (Discard changes) goes at the far left.
  - TabIndex runs left to right with no gaps (position).

### 15. Preview-then-apply buttons use many patterns

- **Where.**

  | Window | Preview | Apply |
  | --- | --- | --- |
  | Choose group members | Preview membership consequences | Apply previewed membership |
  | Move report | Preview move | Apply previewed move |
  | NAVFIT import review | Preview full report mapping | Apply reviewed import |
  | PDF import | Preview mapping and merge | Apply reviewed import |
  | Roster import | Preview selected changes | Apply reviewed changes |
  | Duplicate Sailors | Preview merge | Apply reviewed merge |
  | Create reports from members | Preview new reports | Create previewed drafts |
  | NAVFIT groups | Preview selected groups and reports | Apply selected groups |
  | Group grid, preview page | (Preview staged changes tab) | Apply reviewed selected proposals |
  | Group History page | Preview batch undo | Apply reviewed batch |

- **Change.** **Preview** + noun, then **Apply** + the same noun, for example
  **Preview membership changes / Apply membership changes** and **Preview undo /
  Apply undo**. Keep **Create** where new records result (caption).

### 16. Validation has four entry points in the editor and five names in the app

- **Where.**
  - In the editor:
    - the status bar `uxDirty` ("No pending changes | 6 issues") is itself a
      button that opens validation;
    - footer `uxPageValidation` **Validation issues**;
    - Report tools > **Validation checks**, with **Pop out validation issues**.
  - Elsewhere: Reports **Validation**; group **All summary-group validation
    issues**.
- **Change.**
  - In the editor, one button: **Validation issues (6)**. It is colored by the
    issue state, and the status line becomes plain text (position, caption).
  - Report tools keeps its embedded list.
  - Same caption on Reports and the group page.

### 17. Editor "Previous" / "Next" are ambiguous and sit with the output buttons

- **Where.** `uxPreviousReport`, `uxNextReport`, top row beside Preview, Create PDF
  and Mark signed.
- **Problem.**
  - They step to the previous or next report in the summary group, but read like
    page or field navigation.
  - The editor also has hidden **Previous page** / **Next page** controls.
- **Change.**
  - **Previous report** / **Next report** under the summary group combo they step
    through (caption, position).
  - The top row keeps only Preview, Create PDF and Mark signed.

### 18. The editor's review row takes a full row for mostly disabled buttons

- **Where.** `uxReviewSetup`, `uxReviewAccept` (Forward), `uxReviewReturn` (Send
  back), `uxReviewApproval` (Local approval / Reopen approval). This row is
  directly above the page buttons.
- **Problem.**
  - For a draft with no route, three of the four buttons are disabled. The row
    looks like a second row of page buttons.
  - The same actions are repeated in Report tools > Review steps.
- **Change.**
  - The row becomes a status line ("Review: no route started (optional)") and a
    **Review steps...** button.
  - **Forward** and **Send back** appear there only while the active contributor
    holds the report (position, behavior).

### 19. "Use record in pending draft" does not say what it does

- **Where.** Editor Front Page heading row, `uxUseSenior`, beside an unlabeled
  reporting senior combo (`uxSeniorRecord`).
- **What it does.** `RSUseSeniorInEditor` copies the selected senior record
  into the report as pending changes: blocks 22 to 27, plus the senior's
  address, phone and name parts.
- **Change.**
  - Caption **Fill from senior record**.
  - The combo gets a visible label or the placeholder text "Reporting senior"
    (caption).

### 20. Resources: a file-saving action listed among windows; EVALMAN below the fold

- **Where.** `frmUXResources`.
- **Problem.**
  - **Save Navy word list for spell check** (`cmdNavyWords`) opens a folder
    picker and writes a dictionary file (`UXSaveNavyWords`). The user must then
    add that file in Access's proofing options. Every other button on the page
    opens a Swift window, and the caption does not say a file is written.
  - **EVALMAN** is below the first screen.
- **Change.**
  - Caption **Save Navy word list file...**. Its existing message already explains
    how to add the file to spell check.
  - Lay the buttons out in two columns under each heading, so EVALMAN fits on the
    first screen (caption, position).

### 21. Review steps: decisions at the bottom of a tall panel, with internal terms

- **Where.** `frmReportReviewPanel`, shown inside the editor's Report tools. Its
  buttons run down to about 10,000 twips, but its window in the editor is the
  editor body less 740 twips: 2400 twips at the small size.
- **Problem.**
  - **Forward**, **Send back**, **Pull back**, **Restart stale route**, **Cancel
    route**, **Local approval** and **Reopen local approval** start at 7385
    twips. At both window sizes the layout audit uses, they need scrolling inside
    the editor: the visible height is 2400 twips at 15000 x 8500 and about 7330
    at 24000 x 13500.
  - Unclear captions: **Refresh saved review state**, **Start review of current
    saved revision**, **Restart stale route**.
- **Change.**
  - Decisions first, then the note box, then the steps.
  - **Start a route** with its template combo below.
  - One **Refresh** at top right.
  - Restart and Reopen appear only when they apply (position, caption).

### 22. PDF window: buttons not in work order

- **Where.** `frmPDFOutput`.
- **Problem.** The row reads **Refresh captured preview**, **Create print-ready
  PDFs**, **Open first PDF**, **Open output folder**, **Close**. **Preview printed
  pages** sits alone on a second row, though you look before you create.
- **Change.**
  - Row 1: **Refresh preview**, **Preview printed pages**, then **Create PDFs**
    (dark blue) at the right.
  - Row 2: **Open first PDF**, **Open output folder**, **Close** (position,
    caption).

### 23. My Work: two Open buttons that are hard to tell apart

- **Where.** `frmMyWork`, My review work tab: `cmdOpenWork` **Open selected work**
  and `cmdDraft` **Open selected report**.
- **Problem.** Both open the report: the first at its review step or note, the
  second at the Front Page. Refresh is called **Refresh** on one tab and **Refresh
  report notes** on another.
- **Change.**
  - **Open review step** and **Open report**.
  - One **Refresh** caption (caption).

### 24. Narrative snippets: every action is at the bottom

- **Where.** `frmSnippets`.
- **Problem.**
  - **New snippet**, **Save snippet**, **Append to open draft** and **Close
    snippets** sit at 11610 twips, well below the first screen.
  - **Save snippet** is dark blue, although the reason to open the window from a
    report is to append a snippet.
- **Change.**
  - Put the actions under the snippet list.
  - **Append to report** is the dark-blue button when a report is open (position,
    color rule).

### 25. Tab order jumps around on several windows

The code sets TabIndex at run time only for report fields, so these orders come
straight from the form text. Keyboard users and screen-reader users meet the
buttons in this order.

- **Overview, due row.** Create draft (20), then **Dismiss** (21, far right),
  Departures (22), and only then **Drafts + group** (23), which is second from
  the left. **Unposted notes** (16) comes after the recent-reports buttons (13,
  14).
- **Choose group members** (`frmUXMembers`). Tab reaches **Apply previewed
  membership** (2) before **Preview membership consequences** (4), the reverse of
  the work order.
- **NAVFIT groups** (`frmUXNativeGroups`). **Preview** (2) and **Apply** (3)
  come before **Assign paygrade** (7), **Select all** (9) and **Clear selection**
  (10). These sit above Preview and Apply and must be used first.
- **NAVFIT import review** (`frmImportReview`). **Apply reviewed import** (4)
  comes before **Inspect source fields** (6).
- **Reports.** **Recover** (15) comes before **Duplicate** (16) and **Archive**
  (17). **Import reports** is last (19 of the visible buttons), after the list.
- **Summary group pages.** The group tabs (25 to 28) and **Add report** (29) come
  after the grid and the buttons below it.
- **Change.** Number TabIndex in reading order (top to bottom, left to right)
  wherever a window is touched. Add a check to the layout audit that compares
  TabIndex order with position for visible buttons (position, behavior).

### Smaller points

- **Overview.** `uxNoteRecovery` **Unposted notes (0)** stays on screen, disabled,
  when there are none. Hide both recovery buttons at zero.
- **Member directory.** `frmUXDirectory` stacks five full-width buttons of equal
  weight. **Add member** and **Edit selected member** share a row with **Back to
  Resources**.
- **Validation window.** **Content checks...** opens a settings list from inside
  the findings window. It is better under Resources > Writing.

## Cross-form tables

### Exit buttons

| Window | Caption | Goes to | Proposed |
| --- | --- | --- | --- |
| Backup (`frmBackup`) | Return home | Overview | Back to Settings & Help |
| Operation history | Home | Overview | Back to Settings & Help |
| Recovery (has the rail) | Home | Overview | remove |
| Support and limitations | Home | Overview | Back to Settings & Help |
| Import provenance | Return to operations (painted red) | Operation history | Back to operation history, neutral |
| Review steps panel | Back to My Work | My Work, closing the editor | remove |
| Editor | Back to reports | Reports | keep |
| NAVFIT import review, PDF import, import chooser | Back to Reports | Reports | Back to reports (one spelling) |
| Move report | Back to reports | closes the pop-up | Close |
| Members, Defaults (group) | Back to summary groups | Summary groups | remove (rail and tabs) |
| Group RSCA | Back to summary group | group | keep |
| Group policy review | Back to group | group | Back to summary group |
| Member directory, route templates, NavyWriter | Back to Resources | Resources | keep |
| Member history | Back to members | directory | Back to member directory |
| Create reports from members | Back to directory | directory | Back to member directory |
| Unposted notes | Back to Overview | Overview | keep |
| Revision compare | Return to editor | editor | Back to report |
| Snippets | Close snippets | report or Resources | Close |
| Help guide | Close guide | | Close |
| Validation | Close validation window | | Close |
| Reconcile | Keep Swift value / close | | split: Keep Swift value, Close |

### Below the first screen at the small window

| Window | Buttons below 8500 twips |
| --- | --- |
| Overview | Create draft, Drafts + group, Departures, Dismiss |
| Reports | New report, Open report, Duplicate, Archive, Recover, Validation, Move report |
| Summary groups | Set group status, Export selected group, Preview / create selected group PDFs |
| Members | every button under the grid, and the group footer |
| Defaults (`frmUXBulk`) | Back, group footer (RSCA, export, PDFs, update) |
| Group RSCA | Open selected reporting senior record, Manage reporting seniors, Back |
| Settings & Help | Import data from a previous version, Compact data file |
| Resources | EVALMAN |
| Snippets | New, Save, Append, Close |
| Review steps (inside the editor) | every decision button |

### Every window and the findings that touch it

"Buttons" counts the buttons visible by default in the form text; modes and code
show or hide more.

| Form | Window title | Buttons | Findings |
| --- | --- | --- | --- |
| `frmBackup` | Verified workspace backup and restore | 5 | 4, 12, 13 |
| `frmContextCategories` | Report categories | 3 | unreachable (see the end) |
| `frmContextDuties` | Duty descriptions | 3 | unreachable (see the end) |
| `frmContextOccasions` | Report occasions | 3 | unreachable (see the end) |
| `frmContributorStart` | Choose your contributor | 3 | 12 |
| `frmDataFileMissing` | Swift NAVFIT data file | 3 | 12 |
| `frmDataFileNotice` | Swift NAVFIT data file | 0 | no buttons |
| `frmDecisionDetails` | Recommendations and member statement | 3 | unreachable (see the end) |
| `frmEditor` | Draft editor | 29 | 1, 2, 5, 16, 17, 18, 19 |
| `frmEnableContent` | Enable Swift NAVFIT content | 0 | no buttons |
| `frmHome` | Swift NAVFIT | 18 | 2 (none dark blue), 6, 25 |
| `frmImportReview` | NAVFIT source review | 7 | 4, 15, 25 |
| `frmLibrary` | Report workspace | 18 | 2, 3, 7, 16, 25 |
| `frmMajorWorkbench` | Groups, reviewed changes and meetings | 26 | 8 (Review and History pages); most controls unreachable |
| `frmMemberDetails` | Member details | 3 | unreachable (see the end) |
| `frmMyWork` | My Work (local review assignments) | 22 | 23; hidden decision buttons unreachable |
| `frmNAVFITExchange` | Export summary group to NAVFIT98A | 4 | 8, 12 |
| `frmOperations` | Operation history | 5 | 4 |
| `frmPDFImport` | Import structured PDF | 9 | 4, 15 |
| `frmPDFOutput` | Preview and create PDFs | 7 | 8, 12, 22 |
| `frmPartyNames` | Structured names | 3 | unreachable (see the end) |
| `frmProvenance` | Retained import provenance | 3 | 4, 5 |
| `frmReconcile` | Review incoming official narrative | 3 | 4 |
| `frmRecovery` | Recover pending edits | 11 | 3, 4, 5 |
| `frmReportPeople` | Senior contact and raters | 3 | unreachable (see the end) |
| `frmReportReviewPanel` | Report review | 13 | 4, 5, 21 |
| `frmReportTools` |  | 7 | 16 |
| `frmReportingSenior` | Reporting senior | 3 | unreachable (see the end) |
| `frmRevisionCompare` | Compare saved revisions | 2 | 4 |
| `frmServiceDetails` | Counseling, readiness and billet | 3 | unreachable (see the end) |
| `frmSessionKeeper` | Swift NAVFIT session | 0 | no buttons |
| `frmSetup` | Set up your Swift NAVFIT workspace | 6 | 12, 13 |
| `frmSnippets` | Narrative snippets | 13 | 4, 24 |
| `frmSupport` | Support and limitations | 2 | 4 |
| `frmUXBlockGuide` | Block guide | 3 | no change |
| `frmUXBulk` | Defaults and shared fields | 18 | 4, 8 |
| `frmUXCommandDetails` | Command name and UIC | 2 | no change |
| `frmUXComparison` | Summary group | 27 | 2, 4, 8, 9, 15, 25 |
| `frmUXConfirmIdentity` | Confirm saved report member identity | 3 | 14 (already main-first) |
| `frmUXContributors` | Contributors | 5 | 5 |
| `frmUXCounselingDate` | Counseling date | 2 | 14 |
| `frmUXCounselingEditor` | Record counseling | 3 | 14 (already main-first) |
| `frmUXDecision` | Keep your changes? | 3 | 14 |
| `frmUXDirectory` | Command member directory | 9 | smaller points |
| `frmUXDirectoryBatch` | Create reports from command members | 4 | 4, 15 |
| `frmUXDirectoryMerge` | Review possible duplicate Sailors | 7 | 4, 5, 15 |
| `frmUXEditorFields` | Report section | 5 | 19 |
| `frmUXEvalman` | EVALMAN | 5 | no change |
| `frmUXGroupPolicy` | Summary-group policy review | 3 | 4 |
| `frmUXGroupRSCA` | Group PSG RSCA | 11 | 8 |
| `frmUXGroupReport` | Add report to summary group | 3 | 8, 14 |
| `frmUXGroups` | Summary groups | 17 | 3, 5, 8, 10 |
| `frmUXHelp` | Swift NAVFIT workspace guide | 1 | 4 |
| `frmUXISICs` | ISICs for summary letters | 5 | 5 |
| `frmUXImportChoose` | Import reports | 10 | 4 |
| `frmUXMemberEditor` | Command member profile | 8 | 14 (already main-first) |
| `frmUXMemberHistory` | Member evaluation and counseling history | 8 | 4 |
| `frmUXMembers` | Choose group members | 4 | 14, 15, 25 |
| `frmUXMoveGroup` | Move report to summary group | 4 | 4, 15 |
| `frmUXNativeGroups` | Import NAVFIT groups | 7 | 15, 25 |
| `frmUXNavyWriter` | NavyWriter examples catalog | 5 | no change |
| `frmUXNewGroup` | New summary group | 3 | 14 |
| `frmUXNewReport` | New report | 5 | no change |
| `frmUXNoteRecovery` | My unposted notes | 3 | no change |
| `frmUXPriorEditor` | Record a prior evaluation | 3 | 14 (already main-first) |
| `frmUXRSCATable` |  | 0 | no buttons |
| `frmUXRUADImport` | Import or refresh command RUAD | 6 | 15 |
| `frmUXRenameGroup` | Rename summary group | 3 | 14 |
| `frmUXResources` | Resources | 16 | 20 |
| `frmUXRestrictedList` | Content checks | 8 | no change |
| `frmUXRouteTemplates` | Review route templates | 12 | 5 |
| `frmUXSeniorEditor` | Reporting senior record | 19 | 5 (Unlink) |
| `frmUXSeniorPicker` | New reporting senior | 5 | 14 (already main-first) |
| `frmUXSeniors` | Reporting seniors | 9 | no change |
| `frmUXSettings` | Settings & Help | 16 | 11, 13 |
| `frmUXSharedFields` | Shared blocks | 1 | no buttons |
| `frmUXSignoff` | Mark report signed | 3 | 14 (already main-first) |
| `frmUXTraitRows` | Trait comparison | 0 | no buttons |
| `frmUXValidation` | Validation issues | 9 | 4, 16, smaller points |
| `frmUXWorkspaceImport` | Import previous Swift NAVFIT workspace | 5 | 15 |

## Not reachable from the interface (not ranked)

These have buttons but no code path opens them or shows the buttons. Remove them
with the other hidden-control cleanup, renumbering TabIndex.

- **Never opened.** Nine detail panels: `frmContextCategories`,
  `frmContextDuties`, `frmContextOccasions`, `frmDecisionDetails`,
  `frmMemberDetails`, `frmPartyNames`, `frmReportPeople`, `frmServiceDetails`,
  `frmReportingSenior`. Their `Open...` functions have no caller outside their
  own module.
- **frmMajorWorkbench.** 26 `cmd...` buttons tagged `WBX:` (route, meeting,
  proposal, default and member tools) and the five `uxMode` buttons.
  `UXFocusedGroupMode` hides every `WBX:` button and then shows only the `ux...`
  controls and the History page's three batch buttons.
- **frmMyWork.** `cmdAccept`, `cmdReturn`, `cmdCancel` and `cmdHome`: no mode
  shows them, because decisions are made inside the report.
- **frmNAVFITExchange.** The single-report export, return-preview and readiness
  buttons, all at 0,0 and hidden.
- **frmEditor.** `uxSection0` to `uxSection9`, `uxPrevious` and `uxNext` (Previous
  page / Next page), `cmdSnippets`.
- **frmHome.** `cmdSnippets`, captioned "Resources".

## What any change must keep passing

- `test-layout-audit` (in test-report-pages): every moved or renamed button must
  still fit its caption, stay inside its window and not overlap. The audit plants
  a stale-color defect, so a color-rule change needs `UXStaleButtons` checks to
  follow.
- `test-workspace-presentation`: every button keeps an accessible name, and
  captions stay at 4.5:1 contrast.
- **Form text.** Removing controls means renumbering TabIndex without gaps, or
  LoadFromText fails.
- **Captions named in other places** must change in the same commit:
  - the user guide (3.3, 3.4, 7.1, 8.5, 12.x, 14.x, 16.x) and the guide PDF;
  - the native help (`sync-ux-help.py`);
  - harness assertions that check captions (for example UXValidationHarness,
    UXSurfaceHarness and the group lifecycle checks).

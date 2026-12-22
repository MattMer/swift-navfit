# Swift NAVFIT — current project state

Updated 13 November 2026. This document describes what is true **now**:
architecture, supported behavior, decisions and open gaps. Keep it short.
Per-feature implementation detail and verification receipts up to 0.44.0-dev
are in [planning/PROJECT_STATE_HISTORY.md](planning/PROJECT_STATE_HISTORY.md);
newer verification detail belongs in commit messages, not here.

## Versions

| | Version | Schema | Notes |
| --- | --- | --- | --- |
| Development source | 0.63.0-dev | 52 | Imports schema 35 onward; CHIEFEVAL block 42 summary ranking, restored from earlier NAVFIT98A imports (schema 52); possible duplicate Sailors listed across the directory, with pairs marked as different Sailors kept (schema 51); saved revisions store only fields with a value, with a row count and checksum (schema 50); Settings & Help > About this version and a 90-day Overview reminder, both offline. PDFs lay out on Microsoft Print to PDF whatever the Windows default printer is (0.55.0 split pages when the default was a physical printer). Field catalogue version 4 (CHIEFEVAL block 42; version 3 added EVAL block 44); restricted-content check (schema 47) with checks that can be turned off (schema 48). [modSwift.bas](src/modSwift.bas) owns `APP_VERSION`/`SCHEMA_VERSION`. |
| Latest verified release | 0.62.0 | 52 | The application and the Demo pair on the [GitHub release](https://github.com/MattMer/swift-navfit/releases/tag/v0.62.0), 21 Dec 2026. Full release gate passed (release schemas 35–51 plus 52). Untested: screen readers, an Acrobat-free workstation, two people on a real network share, a OneDrive conflict copy; unsigned. Previous: 0.61.0 (schema 52); 0.60.0 (schema 51); 0.59.0 (schema 51); 0.58.0 (schema 51); 0.57.0 (schema 50); 0.56.0 (schema 49), the first release with the separate data file; 0.55.0 (schema 48), the last release that imports schemas 1–34. |
| Latest source tag | `v0.62.0` | 52 | The release commit. Earlier: `v0.61.0`, `v0.60.0`, `v0.60.0-beta.2` and `v0.60.0-beta.1` (pre-releases), `v0.59.0`, `v0.58.0`, `v0.57.0`, `v0.56.0`, `v0.55.0`, `v0.54.0`, `v0.53.0`, `v0.52.0`, `v0.51.0`, `v0.50.0`, `v0.49.0`, `v0.29.0-dev` (source checkpoint only). r128 (0.27.1-dev, schema 27) is kept outside the repository. |

## Purpose and boundaries

Windows desktop Microsoft Access application for drafting EVAL, CHIEFEVAL and
FITREP reports, with command member/prior-evaluation history, summary groups and
RSCA, revision history/compare/restore, pending-edit recovery, local review
routes/approvals, report conversations, NAVFIT98A exchange, structured PDF
import and print-ready PDF output.

- Local approval is not an official signature or submission. NAVFIT98A remains
  the destination for native validation and final submission.
- One authoritative data file per command, used by up to 10 people at once on a
  mapped network drive, each with their own copy of the application and their own
  contributor. A synced Teams/SharePoint/OneDrive folder is not supported. Contributor
  profiles are attribution, not authentication (C03: every launch requires an
  explicit contributor choice).
- **C01:** protection relies on Windows file/folder
  permissions. No database password or encryption. SSNs remain readable in
  storage, revisions, recovery and import provenance; masking is display-only.
- Desktop Access only. Free Access Runtime is out of scope. Tested host:
  Access 16.0.20430.20182 x64.

## Architecture

- **Source:** [src/](src/) holds 119 static VBA modules, JSON catalogues, the
  AutoExec macro, PDF template images and the 71 forms as normalized Access text
  in [src/forms](src/forms). [build-manifest.json](scripts/build-manifest.json)
  lists the modules, forms, five generated modules (built from the
  catalogues, not stored in `src/`), fingerprinted inputs and six resource
  stages.
- **Build:** [develop.ps1](scripts/develop.ps1) → [build.ps1](scripts/build.ps1)
  creates a fresh database and schema, loads modules, runs the resource stages
  (generated modules, the PDF report, startup properties), loads the forms from
  text, compiles, reopens, and verifies installed source, bindings and view
  contracts. **Forms are source:** edit the text, or change a form in Access on a
  disposable build and re-export it with `scripts/export-form-text.ps1`; see
  [BUILD_PIPELINE.md](planning/BUILD_PIPELINE.md). A build takes about 2 minutes. `develop.ps1` and
  `release-check.ps1` run their Access sessions on a hidden Windows desktop; see
  [test desktop isolation](docs/Development_Workflow.md#test-desktop-isolation).
- **Build scratch retention:** the standard development and release workflows
  prune generated scratch after 24 hours for successful runs and seven days for
  failed/flaky/unclassified runs. Pins, active workflows, Access sessions and
  supplied input databases are protected; development/release builds, retained
  outputs and workflow receipts remain. See
  [retention commands](docs/Development_Workflow.md#build-scratch-retention).
- **Schema authority:** [major-schema.json](src/major-schema.json) defines every
  table, index and relationship: `BaseSQL` first, then `SQL`, run in order by
  `build.ps1`. The `Report` and `RecoveryDraft` field columns are filled in from
  the field catalogue, and `build.ps1` still sets five table validation rules.
  A schema change updates this file with `SCHEMA_VERSION`, metadata and migration.
- **Report fields:** [field-definitions.json](src/field-definitions.json) is the
  versioned authority for storage type, controls, recovery keys, labels,
  validation metadata, NAVFIT/PDF bindings and fixed geometry. Other JSON field
  views are generated from it. [fields.mjs](prototype/fields.mjs) is a retained
  browser reference only.
- **Persistence:**
  - Saved state lives in `ReportHead`, which owns the authoritative
    `ReportRevision`.
  - `RevisionValue` holds the snapshots; from schema 50 only fields with a value
    (`ReportRevision.ValueEncoding` 1), with a row count and checksum
    (`ValueCount`, `ValueHash`) checked when a report opens. `RevisionDate` and `RevisionChoice` hold
    typed dates and choices that keep explicit Missing/Unknown/Conflict states.
  - The `Report` value columns are a checked projection cache. Reads and saves
    stop if the cache disagrees with the revision.
  - Summary-group accounting is relational: `GroupCompletion*`, `RSCountedReport`
    and `GroupLifecycle`.
  - `AuditEvent` indexes the domain histories. `ReportMessage` holds the
    conversations, and legacy note/comment tables stay importable.
  - `WizardPreview` stages recoverable import previews.
  - `MemberCounseling` holds midterm counseling sessions per member;
    `DirectoryMergeCounseling` lets a member merge move and undo them.
  - `ReportSignoff` records each Mark signed and reopening; `DraftDisposal`
    records each draft disposal. A disposed draft keeps its `ReportRevision` row
    (`ValuesDisposed`) so every link to it stays valid.
  - `ReportingSeniorRecord.MemberID` optionally links a senior record to one
    active command member; `DirectoryMergeSenior` lets a member merge move and
    undo that link. A merge is refused when both members back a senior.
- **Report editor:**
  - Uses an unbound buffer with fixed Front/Back NAVPERS geometry.
  - All seven traits stay together on the editing Front Page, and Chief reports
    carry 21 authored performance comments.
  - The left navigation rail is retained.
  - Resizing changes the viewport, not the field layout.
  - Pending values survive page changes, failed saves, VBA reset and restart
    through recovery checkpoints.
  - A line meter under the comments counts lines as NAVFIT98A 2.2.0.332 prints them
    at default pitch (GDI+, its print rectangles and its own limits: comments 18,
    CHIEFEVAL 6; blocks 28/29 3/4; Chief performance comments 2). Longer text gets
    an Information finding that blocks nothing. Unverified against a NAVFIT98A print.
  - Check spelling (button by the comments, or F7 in a narrative block) runs Office
    spelling (acCmdSpelling, local proofing only); accepted corrections go through
    UXSurfaceSetValue as pending edits, and signed reports ask to reopen first.
  - **Mark signed** sets `WorkflowState` to `Signed`, so every save path refuses
    changes. In the editor and group grid the first edit asks whether to reopen
    the report for correction; bulk defaults skip signed reports and list them.
    Completing a summary group asks for one signed date and marks its reports
    signed; leaving Completed reopens them.
  - Report notes are one running message log per report (author and time,
    oldest first) with direct posting and no private drafts. Earlier replies and
    drafts remain stored and importable.
- **Workspace screens** (Reports, Summary groups, My Work, Resources, Settings
  and their siblings) resize through `UXResizeWorkspace`:
  - Narrower than the design, everything scales, and below `UX_COMPACT_WIDTH`
    the rail becomes a drop-down.
  - Wider than the design, only lists, subforms, wide text boxes and wide
    captions stretch, list columns keep their proportions, and content stops at
    16,500 twips. A caption directly above a control with the same left edge
    moves with that control.
  - Widths are capped at Access's 31,680-twip form limit.
  - Pop-up dialogs stay resizable.
- **Entry points:**
  - Startup runs [AutoExec.txt](src/AutoExec.txt) → `SwiftAppStartup` → setup or
    contributor choice → application shell.
  - Every build opens as a plain application window: title "Swift NAVFIT", no
    navigation pane, reduced menus (`AllowFullMenus`, `AllowSpecialKeys`,
    `AllowBuiltInToolbars`, `AllowBreakIntoCode` off), and startup hides the
    ribbon. Right-click menus stay on for Cut/Copy/Paste. This is presentation,
    not protection: holding Shift while opening (`AllowBypassKey` on, for
    support) gives full Access for development and field investigation.
  - Generated control expressions (`=Fn()`), macros and `Eval` calls are runtime
    callers too, so text search alone cannot prove code unused.
- **Navigation:**
  - Six workspace routes in [modUX.bas](src/modUX.bas) feed the rails.
  - Summary-group Members is the editable grid in `frmUXComparison`.
  - `frmMajorWorkbench` remains a hidden group-context host.
- **PDF output** ([modPDFOutput.bas](src/modPDFOutput.bas)):
  - Fills an Access report over reviewed 300-dpi official template images, using
    Windows GDI font metrics. No Acrobat, PDF.js or Python is used at runtime.
  - Group packets list the summary first, then reports sorted by last name.
  - Overflow goes to labelled additional pages. Findings never block output.
- **Runtime external calls:**
  - MSXML 6, Scripting.FileSystemObject, ADODB.Stream and Windows GDI/crypto
    `Declare`s.
  - No child processes. Backup is a data-only `.accdb` written and verified
    inside Access ([modBackupUI.bas](src/modBackupUI.bas)); restore is the
    Settings & Help import into a new blank workspace.

## Feature status

Release 0.62.0 (21 December 2026, schema 52) shows what each roster row will
change, skips rows that need a choice, and asks whether a new name is a Sailor
already in the directory. The report editor header shows the report's next step,
with the other commands in a **Tools** menu, and the Back Page is divided into
headed sections. The menu, headings and buttons are in the same place on the main
pages. LDO captains are left out of periodic Reports due and Counseling from
3 June 2026, and active CWO designators 79xx have their own summary-group
category. A blank block 16 counts as Observed when a group is completed.

Release 0.61.0 (8 December 2026, schema 52) adds CHIEFEVAL block 42, the
summary ranking, in the report editor, the summary group Members table, NAVFIT98A
import and export and PDF output; ranks imported from NAVFIT98A before schema 52
are restored when a data file upgrades. Findings that match a reason PERS-32
returns reports start with its error code, and new checks cover more of those
reasons. Group defaults save in place, the Add report window separates an
existing member from one added by hand, and the report editor opens about a
quarter faster.

Release 0.60.0 (3 December 2026, schema 51) adds the Block guide, a window that
follows the report field in use, and checks drawn from the reasons PERS-32 gives
for returning reports. Up to 10 people can work in one data file on a mapped
network drive. Buttons follow one set of names and colors. In summary groups,
**Reporting senior...** defaults to the senior's latest RSCA for the paygrade, a
senior's first group at a paygrade can be signed, members are chosen from the
command directory with drafts created for them, and each member's report notes
show beside the Members table. Reports due creates drafts and a group in one
window and leaves cross-assigned members out. Profile fields offer drop-down
lists.

Release 0.59.0 (19 November 2026, schema 51) builds EVALMAN in: the whole
instruction as searchable text, opened at a block's instructions with F1 in a
report field or from a finding. Member history marks possible gaps between a
member's reports. Summary groups show the current RSCA beside the PSG RSCA and
filter by ending year, and RSCA history exports to Excel. The report editor
fits its window, buttons change appearance when they become available, notices
are shorter, and a data file opened by mistake points to the application.

Release 0.58.0 (16 November 2026, schema 51) lists possible duplicate Sailors
across the member directory, strongest match first, and keeps pairs marked as
different Sailors. A roster refresh takes the roster's values and rank/rate by
default, and a blank roster value never clears one. PDF import reads dates in
the forms' YYMMMDD style and explains a flattened PDF. Form notices are
shorter.

Release 0.57.0 (15 November 2026, schema 50) stores only the fields that have a
value in each saved revision (about 56% less revision storage), with a row count
and checksum checked when a report opens; earlier revisions read as before. A
NAVFIT98A group export can carry the ISIC as a summary letter profile. An
unanswered check box exports unticked and is listed, CHIEFEVAL block 20 no
longer repeats on the additional text page, setup offers restoring a backup, and
the Reports archive filter starts on Active.

Release 0.56.0 (13 November 2026, schema 49) splits the application from the
workspace data: setup makes a data file beside the application, a newer
version upgrades that data file in place (after a checked copy), a missing data
file opens a window to find it or make a new one, and an earlier single-file
workspace comes into a new data file. Two people can work on different reports
in one data file from a network folder, with lock-safe saves and a list of who
else is working. Setup asks for the command UIC; Settings & Help changes the
command name and UIC. The summary letter fills an even number of pages, and
Resources is grouped. Releases ship as the application plus a Demo pair.

Release 0.55.0 (9 November 2026, schema 48) adds EVAL block 44
(Qualifications/Achievements) on the Back Page with NAVFIT98A and PDF import,
PDF output and restore from retained NAVFIT98A imports; PDF comments printed at
12 point with a 10-point fallback, and editor boxes that match the printed box;
fit hints in the line meter; the EP and EP+MP spread beside the group RSCA;
drafts and a summary group created together from Reports due; a print preview
from the editor; a restricted-content check with dismissals, allowed phrases and
checks that can be turned off; and screen polish (one font, labelled boxes, one
main action per screen).

Release 0.54.0 (7 November 2026, schema 45) added group directory refresh,
editable source-match shading, report-to-report group navigation, replaceable
working state with retained narrative and workflow checkpoints, startup warnings for
temporary, synced or read-only files, import undo from report History, and a
PFA date in block 20 on CHIEFEVAL (entered and shown as MM/YY).

R15, P01 and M05 are released in 0.53.0 (schema 44). The canonical build and
full release gate passed on the tagged 0.53.0 source.

| ID | Item | Status |
| --- | --- | --- |
| C01 | SSN protection decision | Decided: folder permissions only. |
| C02 | Reviewed duplicate-member merge with guarded undo | Released in r127. |
| C03 | Startup contributor selection | Released in r128. |
| C04 | Effective-dated validation (CH-1 calendars, CH-2 from 26 May 2026, NAVADMIN 132/26 from 3 Jun 2026) | Released. Dates without coverage produce an explicit Needs-review finding. |
| C05–C07 | Relational RSCA accounting, canonical field catalogue, `ReportHead` authority, typed dates/choices | Released (schema 28). |
| C08–C10 | Audit index, unified conversations, single navigation list | Released (schema 29). |
| H01 | Print-ready PDF output, packets, Chief comments and print fidelity | Dev (schema 33). **Not accepted:** physical print fit, Acrobat-absent workstation and the trait-34 grade-4/5 6-point fallback still need checking. |
| H02 | NAVFIT98A export without validation blocking (whole summary group) | Released (schema 31). |
| M01 | Compiled ACCDE distribution | Unsigned dev candidate only. The compiled runner covers startup, import, saves and PDF output (report PDF and group packet) under trusted automation. Normal-security launch is unresolved and there is no signing certificate. |
| M02 | Recoverable/owned import previews (Resume/Cancel) | Released (schema 30); follow-ups through 0.44. |
| M03 | Batched reads for folders, history, groups/RSCA, summary list | Dev. |
| M04–M06 | Primary-error diagnostics, required view contracts, `TraitDefinition` table | Released (schema 31). Page/refresh handlers capture errors before cleanup, retain failure stages and propagate failed Boolean refreshes. Surface refresh/field restoration expose native failures without changing saved or pending values; retry releases the busy state. Postcommit signoff refresh failures report Saved with the committed outcome. Every literal form and control name in VBA, form modules and form properties (bang references, `With` blocks, bound form variables, subforms, `Controls("…")`, probes, open/close targets, sort tags) must resolve against `src/forms`; the static `test-form-references` case in `test-source-contracts` checks this before every build. Code no longer probes for controls a named form always has. Finite computed-name families are expanded from catalogues during source and reopened native checks, with runtime assertions and mutation checks covering navigation, context/detail panels, report fields, traits, shared defaults, roster fields, RSCA rows and sort headings. New dynamic families require a contract. Broader M04 inventory remains in the backlog. |
| R15 | Archived counseling view/restore; PDF reapply after Undo | Released in 0.53.0 (schema 44). Counseling preserves versions/attribution; each PDF attempt retains its own receipt and raw provenance. |
| P01 | Flexible report search, period overlap filters and named filter sets | Released in 0.53.0 (schema 44). Contributor-scoped sets transfer by owner/group GUID; version guards reject stale updates/deletes. |
| M07 | Accessibility (target: Section 508 / WCAG 2.0 AA) | Every input control has an accessible name: its visible label, or a 15-twip `an<Control>` name label that matches the control's visibility. Text contrast meets 4.5:1. test-accessibility guards names, contrast and button captions, with no known gaps. The attended NVDA/JAWS procedure is [docs/Accessibility_Screen_Reader_Test.md](docs/Accessibility_Screen_Reader_Test.md). Under a Windows high-contrast theme, the palette switches to system colors. No screen-reader acceptance. |
| L01–L02 | Descriptive FK names, revision-ID alias queries | Released (schema 32). |
| Mark signed | Record a signature made outside Swift (per report, per group, or by completing a group); read-only signed reports with a reopen prompt on first edit; optional draft disposal (BUPERSINST 1610.10H Introduction ¶7a) that keeps signed versions and conversations | Released (schema 35). Final reports are kept: the workspace is the command's reporting senior binder. |
| Reporting seniors | Senior list shows grade, designator, title, UIC and directory link. New reporting senior starts from a member picker (or details by hand); a linked record copies name, grade, designator, UIC and SSN from the member and shows when the directory differs, with Update from directory and Unlink. The title, address and phone stay on the senior record. RSCA history per paygrade lists the entered BOL baseline and each summary group completion (and correction) posted on it, with traits added and the RSCA after; the paygrade table shows each RSCA's source | Released (schema 36). |
| Counseling | Midterm counseling tracker: chapter 18 schedule by paygrade (current and 2027 tables), records in member history, My Work tab, blocks 30–31 carry-over through Report tools, worksheet disposition after detachment | Released (schema 34). Printing a pre-filled worksheet is deferred. |

Details and completion criteria: [PRIORITY_BACKLOG.md](planning/PRIORITY_BACKLOG.md).

## Workspace import and compatibility

- Upgrade path: build a new blank, then **Settings & Help → Import data from a
  previous Swift NAVFIT version**. The source is read through read-only DAO and
  its code is never executed. Values are verified before commit, and the import
  is rejected if the target is populated, a source table is unknown, or the source
  schema is newer than the app.
- **The importer accepts source schemas 35–50.**
  Schema 35 is release 0.49.0, the first public release. Older workspaces are
  refused with advice to import them into a 0.55.0 Blank first; 0.55.0 still
  imports schemas 1–48. [modMigration.bas](src/modMigration.bas) hard-codes
  both bounds, and [modWorkspaceImport.bas](src/modWorkspaceImport.bas) checks
  the floor and `SCHEMA_VERSION`. Raise the upper literal whenever the schema
  changes.
- Test evidence (local receipts; see history file):

  | Source schemas | Last verified | Scope |
  | --- | --- | --- |
  | 1–35 | 0.46.0-dev, 25 Oct 2026 | Seeded synthetic source per schema (both schema-27 variants) and populated kept releases for 21–27; production import, independent exact comparison, guards. |
  | 21–29 | 0.29.0-dev, 22 Oct 2026 | Actual retained-schema audit/message matrix. |
  | 28–33 | 0.40.0-dev, 23 Oct 2026 | Actual retained-schema matrix; populated 30–33 major transfers. |

- **Historical-test policy:** every release runs
  [test-workspace-migration.ps1](scripts/test-workspace-migration.ps1) over every
  schema that shipped in a release (35, 36, 41, 44, 45, 48; listed in
  [release-schemas.json](tests/historical-schemas/release-schemas.json)) plus the
  current one, and release-check requires that coverage. Until 0.55.0 it covered
  every schema from 1. Old output files
  are not needed. [tests/historical-schemas](tests/historical-schemas/README.md) holds
  each older schema's DDL:
  - 8–20: exact, from git
  - 21–32: captured from real builds
  - 1–7: reconstructed, because they predate git. These cover tables and the
    documented column changes only; any undocumented column change before
    schema 8 is untested.

  r128's waiver of old-output retesting ended no schema's support.

## Known gaps and test caveats

- Attended acceptance still outstanding: a NAVFIT98A print check of the narrative
  line meter (backlog H03), physical print fit, an Acrobat-absent
  workstation, normal-security launch and signing, screen reader/keyboard/DPI,
  PDF preview popup visuals.
- No one has tested on a target (Navy-managed) workstation.
- Transient, root cause unknown:
  - one DAO 3059 during fixed-page tests
  - one Access `0xc0000005` crash with a reused fault-test controller
  - an earlier r126 closed-object build failure.
- Intermittent native test failures (backlog T05) are not diagnosed; since
  13 Nov 2026 native runs use a hidden desktop to rule out stray input.

## Superseded approaches (do not reintroduce)

- Release-specific binary assemblers and the duplicate preview builder. Use the
  manifest build and [build-ux-admin-demo.ps1](scripts/build-ux-admin-demo.ps1).
  The retired items are in git history.
- Mandatory conversation resolve/reopen. Retired standalone help/review/checklist
  screens and the Reports Folder-tools screen. Folder data and services remain.
- Treating browser prototype behavior as a production implementation.

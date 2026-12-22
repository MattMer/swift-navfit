# Swift NAVFIT technical, security and system description

This document describes Swift NAVFIT for the people who decide whether it may be
used and who maintain it: command ISSMs and cyber staff, privacy officers,
application approvers, NAVFIT system owners and developers. It covers what the
application is, what data it holds and where, how that data is protected, how
the software is built, tested and released, and what is not yet verified.

For what the application does and how to use it, see the [README](README.md)
and the [user guide](docs/Swift_NAVFIT_User_Guide.md).

**Status.** Swift NAVFIT is a personal, open-source project. It is not an
official U.S. Navy or Department of Defense system, has no authorization to
operate of its own, and is not registered in any DoD or DON inventory. Each
command that uses it decides, through its own ISSM and privacy officer, whether
and where it may run. This document gives them the facts to decide.

**Kept current.** Every change that affects anything described here updates
this document in the same commit (see [Keeping this document
current](#17-keeping-this-document-current)). Sections marked *generated* come
from a fresh build, and a test fails when they, or the data inventory in
section 5.2, no longer match the build.

## 1. Identification

| Item | Value |
| --- | --- |
| Name | Swift NAVFIT |
| Type | Desktop application: one Microsoft Access file per command workspace |
| Purpose | Prepare Navy evaluations, Chief evaluations and fitness reports locally, and track the work around them |
| Owner and maintainer | The project owner, through the public repository (the README names the contact). No government program office. |
| Operated by | The command that adopts it, on its own workstations and storage |
| Classification | Unclassified. Processes personally identifiable information (CUI, category PRVCY). |
| License | Apache License 2.0 |
| Latest release | 0.62.0, schema 52 (21 December 2026), tag `v0.62.0` |
| Security problems | Report privately as described in [SECURITY.md](SECURITY.md) |

Development source (*generated*):

<!-- generated:readme-facts -->
| Fact | Value |
| --- | --- |
| Application version | 0.63.0-dev (`APP_VERSION` in `src/modSwift.bas`) |
| Schema version | 52 |
| Imports accepted | Workspaces of schema 35 to 52, into a target of schema 35 to 52 |
| Tables / enforced relationships | 85 / 169 |
| VBA modules / forms | 134 / 73 |
| Report fields in the catalogue | 102 |
| Test suites by tier | 8 core, 19 extended, 3 helper, 2 manual, 1 release |
| Test cases / VBA test harnesses | 126 / 124 |
<!-- end generated:readme-facts -->

## 2. Purpose and use

Swift NAVFIT helps a command's administrative staff and reporting senior prepare
E1–E6 evaluations (NAVPERS 1616/26), Chief evaluations (1616/27) and officer
fitness reports (1610/2). It:

- edits reports field by field against the official form layouts and the
  BUPERSINST 1610.10H rules in effect for each report's period;
- organizes reports into summary groups and computes trait averages, ITA and
  reporting-senior cumulative average projections;
- runs local review routes and assignments among the command's contributors;
- keeps a member directory, imported from NRRM or MNA rosters, with counseling,
  departures and the reports each member is due;
- exchanges reports with NAVFIT98A and the official PDF forms.

**What it does not do.** Swift does not sign, submit or route reports outside
the command. Official signature and submission stay with the existing process
(NAVFIT98A, the official forms and BUPERS Online). Swift makes no network
calls of its own, authenticates no one, and stores no credentials. A data file
on a mapped network drive is read and written through ordinary Windows file
sharing, like any other shared Office file.

**Users.** Command administrative staff, the reporting senior, and local
reviewers (for example, division officers and department heads). Rated members
never use it. One data file serves one command, used by up to 10 people at once
from a mapped network drive, each with their own copy of the application.

## 3. Registration and approval considerations

These are the facts approvers usually ask for, with the maintainer's
assessment. The decisions belong to the command and its approvers.

| Question | Facts |
| --- | --- |
| System or application? | An application. It runs inside the workstation's existing environment (for example, NVD) with no servers, services, network connections or interfaces to other systems. DoD inventory guidance (DITPR) generally does not register applications or common user tools that lack "the comprehensive integrated characteristics of an IT system". |
| Defense business function? | Swift supports a human-resources activity (preparing performance reports) but performs no official transaction: reports are signed and submitted through the existing process. Whether this makes it subject to registration as a defense business system (10 U.S.C. § 2222) is for the command's approvers to decide. |
| Software approval | Navy-managed networks normally require software to be approved for use (for example, through DADMS / DITPR-DON). Swift runs inside Microsoft Access, which is already approved; the command decides whether a custom Access database needs its own entry. |
| Authorization (ATO) | None of its own. It relies on the authorization of the workstation and network it runs on. |
| National Security System questions | No intelligence, cryptologic, command-and-control or weapons function. No classified information. |
| Mission criticality | Mission support. If Swift is unavailable, reports can still be prepared in NAVFIT98A. |
| Interfaces to other systems | None. Data moves only through files the user chooses (section 4.3). |
| Number of users | One workspace per command; up to 10 at once on a mapped network drive. |
| Section 508 | Automated accessibility checks pass; attended screen-reader acceptance is not yet done (section 13). |
| Contingency | Verified backups and restore (section 8). NAVFIT98A remains the fallback. |
| Code signing | Not yet signed; a DoD PKI code-signing certificate is needed (section 6.7). |

## 4. Operating environment and architecture

### 4.1 Platform

| | |
| --- | --- |
| Operating system | Windows |
| Required software | Full desktop Microsoft Access 2016 or later, including Microsoft 365, 64-bit tested. The free Access Runtime is not supported. |
| Tested host | Access 16.0.20430.20182 x64 |
| Language | VBA, with Access forms, queries and one macro (`AutoExec`) |
| Installation | None. Copy the `.accdb` to approved storage and open it. No administrator rights, registry changes, services or drivers. |
| Network | No network calls of its own: no telemetry, update check, sync or web service. A data file on a mapped network drive is reached through Windows file sharing (SMB), under the share's permissions. |
| Third-party runtime code | None. Everything called at run time is part of Windows or Microsoft Office ([SBOM](docs/architecture/SBOM.md)). |

### 4.2 Architecture

Swift NAVFIT is a desktop Access application in two files: the application
`.accdb` holds the user interface and code, and a separate data file `.accdb`
holds the workspace's tables, with no code. The application works through links
to the data file, which sits beside it or on a mapped network drive shared by up
to 10 people, each with their own copy of the application.

- **Source is text.** [src/](src/) holds the VBA modules, the forms as
  normalized Access text in [src/forms](src/forms), the `AutoExec` macro, JSON
  catalogues and the PDF template images. No `.accdb` is committed.
- **Builds are fresh and reproducible from source.**
  [develop.ps1](scripts/develop.ps1) calls [build.ps1](scripts/build.ps1), which
  creates an empty database, creates the schema, loads the modules, runs the
  generated-resource stages listed in
  [build-manifest.json](scripts/build-manifest.json), loads the forms, compiles,
  reopens, and verifies the installed source, control bindings and view
  contracts. A build takes about 2 minutes and writes a `.build.json` receipt
  that fingerprints every input.
- **The schema has one authority.** [major-schema.json](src/major-schema.json)
  defines all tables and relationships; every schema change
  also bumps `SCHEMA_VERSION` and the importer's accepted range.
- **Report fields have one authority.**
  [field-definitions.json](src/field-definitions.json) defines each field's
  storage type, control, labels, limits, validation metadata, NAVFIT98A and PDF
  bindings and fixed page geometry. Other field views are generated from it.
- **Persistence is revision-based.** Each save writes a new `ReportRevision`
  with a snapshot in `RevisionValue`, typed dates and choices in
  `RevisionDate` and `RevisionChoice`, and a field-level change log. From
  schema 50 a snapshot stores only fields with a value (`ReportRevision.ValueEncoding`
  1), and a missing field reads as empty; revisions saved earlier are full copies
  and are read as before. One accessor (`RevisionStoredValue`) reads a saved field.
  Each schema-50 revision also records its row count and a SHA-256 checksum over
  its values and field version (`ValueCount`, `ValueHash`). Opening or saving a
  report checks both, and a report list checks the count, so a direct table edit
  is detected. The checksum is not a signature: anyone who can edit the tables can
  recompute it.
  Routine working states replace their unreferenced predecessor; narrative
  saves and workflow checkpoints are retained. Unique head identities still
  reject stale writes even when the preceding working snapshot is removed.
  `ReportHead` points at the authoritative revision. The `Report` value columns
  are a projection cache; reads and saves stop if the cache disagrees with the
  revision.
- **Summary-group accounting is relational:** completions, counted reports and
  lifecycle states are stored as rows with foreign keys, so averages can be
  reconciled by query.
- **Audit and history:** `AuditEvent` indexes the domain histories (revisions,
  review decisions, merges, sign-offs, draft disposals). Old audit, note and
  comment records are kept and stay importable.

The [architecture description](docs/architecture/Swift_NAVFIT_Architecture_Description.md)
and [PROJECT_STATE.md](PROJECT_STATE.md) give the full picture.

### 4.3 Data exchange (file interfaces)

Every exchange is a file the user chooses. None is automatic.

| Interface | Direction | Format | Safeguards |
| --- | --- | --- | --- |
| NAVFIT98A exchange | in and out | Access database | Read-only DAO for imports; field coverage checked; the source is never modified |
| Official PDF output | out | PDF on the NAVPERS fillable templates | File names never contain SSNs |
| Structured PDF import | in | PDF with embedded form data | Preview before anything is applied; provenance kept |
| NRRM roster import | in | CSV | Match preview; manual changes on profiles are protected |
| MNA roster import | in | Excel workbook (`.xlsx`), read as text by the Access engine | Headers checked; preview before anything is applied |
| Earlier-workspace import | in | Access database (schema 35 onward) | Read-only; its code is never run; every value verified before commit; blank target only |
| Backup and restore | out and in | Access database with a verification record | Row-by-row verification; restore only into a blank workspace |

The [SV-1 view](docs/architecture/views/SV-1.md) lists the test runner for each
interface.

### 4.4 Repository layout

| Path | Contents |
| --- | --- |
| `src/` | Application source: VBA modules, forms as text, JSON catalogues, the `AutoExec` macro, PDF template images. |
| `scripts/` | Build, verification, release and test-suite scripts (PowerShell, a few Python helpers). |
| `scripts/cases/` | One script per test case; suites run them in their own processes. |
| `tests/` | VBA test harnesses, the test-suite registry (`runners.json`) and historical schema fixtures. |
| `docs/` | User guide, task guides, accessibility procedure, architecture documents. |
| `planning/` | Backlog, design notes, findings and verification history. |
| `prototype/` | A retained browser reference for field definitions. Not production code. |

Databases, generated builds, supplied Navy files and reference forms are kept
out of Git.

## 5. Data and privacy

### 5.1 Personal data held

| Category | Elements | Source |
| --- | --- | --- |
| Rated member identity | Name, report name, rank or rate, designator, SSN, DoD ID (from MNA rosters and report fields), UIC, ship or station | Typed, NAVFIT98A, PDF, NRRM or MNA rosters |
| Assignment | Billet, PRD, NEC/NOBC, reserve unit data, date reported, departure dates and reasons | NRRM or MNA rosters; typed |
| Contact details | Address, phone and e-mail where the NRRM roster includes them | NRRM roster |
| Evaluation content | Trait grades, promotion recommendation, comments, career recommendations, qualifications, counseling dates and counselor, prior evaluation history | Typed, NAVFIT98A, PDF |
| Reporting senior and raters | Name, grade, designator, title, UIC, SSN, DoD ID, address, phone, e-mail; rater, senior rater and counselor names | Typed, directory, PDF |
| Review work | Notes, messages, review decisions and their free text | Typed by contributors |
| Contributors | Display names (optionally linked to a directory member) | Typed or from the directory |

Swift creates no new personal data beyond what the evaluation process already
uses. It does not collect data from rated members directly.

### 5.2 Data inventory by table

Every table in the workspace, by what it holds. A test fails when a table is
added or removed without updating this list.

<!-- data-inventory -->
| Area | Tables | Personal data |
| --- | --- | --- |
| Member directory and rosters | `CommandMember`, `MemberReport`, `PriorEvaluation`, `PriorEvaluationTrait`, `MemberCounseling`, `MemberDeparture`, `RosterImport`, `RosterPresence`, `ReportDueDismissal`, `MemberDuplicateDismissal` | Yes: identity, SSN, roster data (including DoD ID and contact details), prior grades, counseling, departures, and pairs marked as different Sailors with the contributor and reason |
| Reporting seniors | `ReportingSeniorRecord`, `ReportingSeniorValue`, `RSCABaseline`, `GroupRSCABaseline`, `RSCountedReport` | Yes: senior identity, SSN, contact details (including e-mail); cumulative averages |
| Directory merge history | `DirectoryMerge`, `DirectoryMergeReport`, `DirectoryMergePrior`, `DirectoryMergeCounseling`, `DirectoryMergeSenior`, `DirectoryMergeLink` | Links between member records before and after a merge |
| Reports and revisions | `Report`, `ReportHead`, `ReportRevision`, `RevisionValue`, `RevisionChange`, `RevisionDate`, `RevisionChoice`, `RevisionRetention`, `ReportEvent`, `ReportSignoff`, `DraftDisposal`, `RecoveryDraft` | Yes: current report fields, retained versions, pending recovery checkpoints, sign-off and disposal records |
| Imports | `ImportReceipt`, `ImportRawValue`, `WizardPreview` | Yes: raw values as imported (including SSNs) and import provenance |
| Bulk changes and defaults | `ChangeBatch`, `ChangeItem`, `FieldDefault`, `FieldDefaultLink`, `MeetingProposal` | Yes: field values before and after a change, shared default values |
| Validation | `ValidationRun`, `ValidationFinding`, `RulePack`, `RuleDefinition`, `TraitDefinition` | Finding messages can quote report values; rule tables hold policy only |
| Content-check decisions | `RestrictedDismissal`, `RestrictedException`, `RestrictedCheckOff` | Yes: dismissed findings keep the matched words from a report (which can name family members or medical terms) with the report, contributor and reason; allowed phrases are command wording; checks turned off are rule IDs only |
| Summary groups | `SummaryGroup`, `GroupMember`, `GroupSnapshot`, `GroupSnapshotMember`, `GroupCompletion`, `GroupCompletionReport`, `GroupCompletionCurrent`, `GroupLifecycle`, `ComparisonSet`, `ComparisonMember` | Membership and accounting links to reports |
| Review and collaboration | `ReviewTask`, `ReviewTaskEvent`, `ReviewComment`, `ReviewCommentEvent`, `ReportNote`, `ReportNoteDraft`, `ReportMessage`, `RouteTemplate`, `RouteTemplateStep`, `RouteRun`, `RouteRunStep`, `RouteRunEvent` | Free text written by contributors, which may mention members |
| Sessions | `SessionPresence` | Who has the workspace open: contributor, computer name, start and last-seen times, and the report being edited. Rows expire; no report content |
| Contributors and audit | `UserProfile`, `AuditActor`, `AuditEvent`, `OperationJournal` | Contributor names; operation descriptions (which can name members and show the last four SSN digits) |
| Summary letters | `ISIC` | ISIC names, UICs and mailing addresses (organizations, not people) |
| Saved report filters | `SavedReportFilter` | Contributor GUID, named search criteria, period bounds and group scope; search text and filter names may contain member names |

| Workspace and library | `Workspace`, `AppMetadata`, `Folder`, `FolderMove`, `FolderBatchChange`, `LibraryPreference`, `NarrativeSnippet` | Command name; reusable comment text written by users |
<!-- end data-inventory -->

Saved report-filter sets are scoped by contributor GUID for convenience, not
authentication. They transfer as workspace data, including any names in search
text. Schema 44 also adds a nullable `ImportReceipt.ReceiptAttempt`: legacy
receipts retain an unspecified attempt, and new import attempts have distinct
sequence numbers. The source/record/attempt index retains each receipt while
the PDF adapter refuses a second active import; Undo permits a fresh reviewed
attempt without rewriting the earlier receipt's source identity or provenance.

### 5.3 Where data goes

- **Inside the workspace file.** All of section 5.2.
- **Files the user creates:** report PDFs, NAVFIT98A exports, verified backups.
  They hold the same personal data as the workspace and must be kept on storage
  approved for it. Swift writes them only to the folder the user chooses.
- **Temporary working copies.** Swift writes short-lived files to the user's
  Windows temporary folder (`%TEMP%`) and deletes them when the operation
  finishes: a copy of an older NAVFIT98A database being upgraded for import, the
  NAVFIT98A export template while an export is built, and a cache for the trait
  comparison grid. The first and last can contain personal data. A crash can
  leave one behind; the user profile's temporary folder must therefore sit on
  storage approved for the same data.
- **Application icon.** At startup Swift writes its icon (no personal data) to
  `%ProgramData%\Swift NAVFIT\swift-navfit-<hash>.ico` and points the `AppIcon`
  database property at it, because Access reads the icon from a file. If the
  file cannot be written, Access keeps its own icon.
- **Nowhere else.** No network transmission and no logging to other locations.

### 5.4 Retention and disposal

Reports are archived, not deleted. A successful save replaces the superseded,
unreferenced working snapshot created under the schema-45 policy. Narrative
versions and workflow checkpoints are retained, along with existing/imported
history and snapshots needed by review, undo, signing, messages or previews.
After Mark signed, confirmed draft disposal can remove eligible draft contents;
signed versions, conversations, group/accounting history and the disposal record
remain. Disposing of the workspace file, its backups and exports follows the
command's records and PII disposal procedures.

### 5.5 Items for the command's privacy officer

- Whether the command's use is covered by its existing privacy documentation
  for performance evaluations (privacy impact assessment and system of records
  notice), or needs its own.
- Where the workspace, backups and exports may be stored, and who may have
  access (Swift's access control is the folder's permissions; section 6.1).
- CUI marking and handling for printed and exported reports.
- Whether data-at-rest encryption of the storage location is required and
  provided (Swift adds none of its own; section 6.6).

## 6. Security controls

### 6.1 Access control

Swift relies on the Windows permissions of the folder that holds the workspace.
Anyone who can open the file can read and change everything in it. There is no
database password or encryption: this is a documented decision (C01 in the
[backlog](planning/PRIORITY_BACKLOG.md)) so that the command's existing
file-share controls are the single access boundary.

### 6.2 Identification and attribution

Contributor profiles record who made each change. They are attribution, not
authentication: anyone who can open the file can choose any contributor. The
active contributor cannot be deleted. Deleted contributors keep their name on
their past work, cannot be selected, and are removed from review routes.

Startup warns, without blocking, when the workspace is open from a temporary
folder, sits in a sync-service folder (by path or cloud-file attribute), is
read-only, or beside a sync conflict copy. It lists who else has the data file
open (from the Access lock file's connected-user roster and the session presence
table), and warns when the chosen contributor is already active on another
computer. Each session keeps its own contributor, so another session choosing a
different contributor does not change yours.

### 6.3 Audit and accountability

Changed saves record the current contributor and time. Retained narrative and
checkpoint versions include field-level differences; routine working snapshots
and their temporary change rows are replaced. Review decisions, route events,
messages, sign-offs, draft disposals, merges, imports and bulk changes are
recorded. `AuditEvent` indexes retained revision and domain histories. Restoring
an older version saves its values as current without rewriting retained history.
Members-grid saves on a report under review, and the states before and after an
import into an existing draft, are retained checkpoints. Restoring the state before
an import, while the import is the latest change, also marks its receipt undone.

### 6.4 Integrity

- Saves run in a transaction; a failed save rolls back and keeps the pending
  values for retry.
- Table validation rules and relationships enforce structure even outside
  Swift.
- Signed reports refuse every save path until reopened.
- Direct table edits in Access are not cryptographically detectable (threat
  model T1); an optional integrity hash is a recommendation.

### 6.5 Untrusted input

Imports (NAVFIT98A databases, earlier Swift workspaces, PDFs, NRRM CSV, MNA
workbooks) are read as data:

- earlier workspaces and NAVFIT98A databases are opened read-only and their code
  is never run;
- every XML parser disables DTDs and external resolution, and a source check
  fails any parser that doesn't;
- the PDF reader limits file size, decoded size, nesting and object counts;
- `test-malformed-imports` and `test-external-import` run malformed and hostile
  inputs against every importer;
- imports preview before applying, and a failed import rolls back.

### 6.6 Confidentiality of stored data

- SSNs are stored readable in current values, revisions, recovery checkpoints
  and import provenance. Masking in lists and previews is display only.
- SSNs are kept out of generated file names.
- Swift adds no encryption at rest; it relies on the protection of the
  workstation and storage it runs on.

### 6.7 Software integrity and supply chain

- **No third-party runtime code.** The [SBOM](docs/architecture/SBOM.md)
  (also [CycloneDX](docs/architecture/sbom.cdx.json)) is generated from each
  build and lists every Windows API and COM class the code calls.
- **No network calls of its own.** A data file on a mapped network drive is
  opened by Access through Windows file sharing. Runtime external calls are
  limited to MSXML 6,
  `Scripting.FileSystemObject`, `ADODB.Stream` and Windows GDI and crypto API
  declarations. Swift starts no other programs itself: it opens a generated PDF
  or its folder through Access's own `Application.FollowHyperlink`, and always
  shows the folder path to copy. The source check rejects shell objects
  (`Shell.Application`, `WScript.Shell`, `Shell`, `ShellExecute`), which managed
  workstations flag as macro threats.
- **Releases** are published on GitHub with SHA-256 hashes. Builds are made
  fresh from tracked source and checked against it before release.
- **Code signing is not done yet.** Users must choose **Enable Content**, and a
  Navy-managed workstation's Office policy may block that. The
  [code-signing plan](docs/architecture/Threat_Model.md#5-code-signing-plan-m01)
  needs a DoD PKI code-signing certificate requested through the command ISSM.

### 6.8 Configuration

Builds open as a plain application window with the navigation pane, full menus
and ribbon hidden. This is presentation, not protection: holding Shift while
opening bypasses it (`AllowBypassKey` stays on for support).

Swift changes one Office setting, and only briefly: during its own spell check
it turns off Access's "Ignore words in UPPERCASE" so all-capital Navy terms are
checked, then restores the user's value.

### 6.9 Error handling

Error messages name the operation and stage; most do not include report values,
but some validation messages quote the value they reject (threat model I4,
partly mitigated). Problems are reproduced with synthetic data; the project
never accepts real personnel data in bug reports ([SECURITY.md](SECURITY.md)).

## 7. Threats and residual risk

The [threat model](docs/architecture/Threat_Model.md) applies STRIDE to Swift's
assets, trust boundaries and interfaces. The main residual risks:

| Risk | Status | Owner |
| --- | --- | --- |
| Someone with folder access reads or changes the workspace, or picks another contributor's name | Accepted by design; controlled by folder permissions | Command |
| Several sessions save to one data file, or the file sits in a temporary or synced folder | Mitigated for up to 10 people on a mapped network drive: each session keeps its own contributor, a stale or conflicting save is refused with the user's entries kept, lock conflicts retry, and backup, compact and upgrade refuse rather than risk the file. Partly mitigated for synced folders: startup warns; keeping the file off them remains a procedure | Command |
| The workspace or a backup is copied off approved storage | Command storage and handling controls | Command |
| A modified copy of the release file circulates | Partly mitigated by published hashes; code signing planned | Maintainer and ISSM |
| Direct table edits bypass Swift's rules | Partly mitigated by table rules and relationships; integrity hash optional | Maintainer |
| Enabling content runs Swift's code with the user's rights | Partly mitigated: no network calls of its own, no admin rights; signing would narrow trust to one publisher | Maintainer and ISSM |

Open recommendations: sign releases; optionally hash each saved revision.

## 8. Data integrity and recovery

- Unsaved edits are checkpointed separately from saved revisions, so they
  survive page changes, failed saves, a VBA reset and a restart. The 30-second
  checkpoint interval restarts if the workstation clock goes back.
- Restoring an earlier version writes a new revision; history is never
  rewritten.
- Draft disposal keeps the revision rows so every link stays valid.
- Backups are data-only `.accdb` copies written and verified inside Access.
  Restore is an import into a new blank workspace.

## 9. Compatibility and upgrades

- The importer accepts source workspaces from schema 35 (release 0.49.0) to the
  current one, into a target of schema 21 or later. Older workspaces are
  refused with advice to import them into a 0.55.0 Blank first, which still
  imports schemas 1–48. It refuses a populated
  target, an unknown source table, or a source newer than the application.
- Referenced ISIC organizations are copied before summary groups so their links
  remain valid during schema 42 and later imports.
- Every value is compared with the source before the import commits.
- Every release runs the workspace-migration suite over every schema that
  shipped in a release, listed in
  [release-schemas.json](tests/historical-schemas/release-schemas.json), plus the
  current one.
  [tests/historical-schemas](tests/historical-schemas/README.md) holds each
  older schema's DDL: 8–20 exact from Git, 21 onward captured from real builds,
  1–7 reconstructed (they predate Git; undocumented column changes there are
  untested).

A group directory refresh uses only confirmed member links and the selected
reporting senior record. It confirms replacements, checks source/report/group
versions and preview ownership, preserves unentered member values, applies
cleared senior fields, skips signed reports and applies eligible changes atomically.
It rechecks source versions before commit and only pulls values into reports;
it does not enrich member profiles from older report values during this action. Gray editor fields indicate a current value match
with a linked record; they remain editable and do not establish import provenance
or prevent local overrides. Previous/Next uses an explicit summary group and the
normal pending/save/cancel guards. Block 30 stores either an ISO date or the
existing NOT REQ / NOT PERF statuses; its Calendar action stages a date without
saving a revision. Selecting whole-report NOB stages seven NOB marks and an NOB
promotion recommendation. Schema 45 replaces unreferenced working snapshots after routine saves. Narrative
saves (main comments, employment, duties and Chief trait comments) and workflow
checkpoints are retained. Current heads keep unique revision identities for stale
write guards. Referenced snapshots remain protected for undo, review, signing,
conversation context and import previews; pre-policy/imported history is never
pruned. The editor history shows checkpoints and narrative saves. RevisionRetention is
linked by application checks because ReportRevision has reached the Access index
limit; migration rejects orphaned retention pointers. Comparisons reject replaced
working states and clear stale values rather than treating missing snapshots as
empty fields.
An active route also protects context when its writer changes, preserving field
ownership. Route flags use the fields actually changed in that save; higher,
grid and override contexts remain protected and hidden from checkpoint history.
An explicit clear of inherited native Block 28 records its actual prior text, even
when the older canonical snapshot was Null; later routine saves cannot revive
the native fallback. Imported provenance remains intact.

## 10. Testing and verification

- **Static checks before every build:** VBA source rules
  (`check-vba-source.ps1`), the build plan and test registry, canonical field
  definitions, and form and control references (every literal form and control
  name in the code must exist, with mutation checks proving a rename or removal
  fails).
- **Native tests** drive Access through COM against a fresh build. Each case
  runs on its own copy of the build, and any failure fails its suite. The
  build and test commands run on a separate hidden Windows desktop in the same
  sign-in session, so test windows cannot take input from the person using the
  workstation; nothing is installed and no setting is changed. Core
  tests run with every build (`develop.ps1 -Action BuildAndTest`, about 5
  minutes); the extended tier runs before a release or a risky change
  (`-Action ExtendedTest`, about an hour); the release tier runs on release
  candidates only.
- **Coverage includes** persistence and rollback, recovery after a simulated
  crash, imports of every historical schema, NAVFIT98A round trips, malformed
  imports, PDF output fixtures, validation rule packs, review routes, responsive
  layout, accessibility names and contrast, and the architecture views.
- **Generated documents are checked.** Architecture views, the SBOM, state
  lists and the generated parts of this document are regenerated from a build,
  and a test fails if they drift from it.
- **Dynamic view names are checked.** The source and reopened native build
  checks expand navigation, report-context, roster, senior and
  report-field control families from their catalogues. Native mutation tests
  exercise missing computed controls. New dynamic families need corresponding
  contracts; arbitrary computed strings are not proved safe by literal checks.
- **Receipts.** Each run writes a `verification.json` receipt under
  `build/workflow` with the build's hash. Receipts are local and not committed;
  verification results are recorded in commit messages.
- **Scratch retention.** Development and release workflows prune successful
  generated scratch artifacts after 24 hours and failed/flaky/unclassified
  scratch after seven days. Active sessions, pinned artifacts and supplied input
  databases are protected. Workflow/release receipts, development/release builds,
  historical fixtures and user workspaces are outside the cleanup scope. Local
  path/hash manifests record cleanup; deletion is not secure erasure. See
  [build scratch retention](docs/Development_Workflow.md#build-scratch-retention).

## 11. Release process

1. Build a new Blank from the tagged source, and a synthetic Demo with
   [build-ux-admin-demo.ps1](scripts/build-ux-admin-demo.ps1).
2. Run [release-check.ps1](scripts/release-check.ps1) on both files. It checks
   they match the current source, requires the Blank to be empty, and runs the
   release gates: member merge and history, every historical schema import,
   populated transfers with rejection and rollback, fixed report pages, workflow
   and recovery, engine exactness and message transfer.
3. Publish both files on a GitHub release with their SHA-256 hashes, tagged
   `vX.Y.Z`. Releases tagged `-dev` are unverified test builds.

A rebuilt `.accdb` can have a different byte hash from the published one; the
published hashes identify the released files. The Demo contains only synthetic
data and is the right file to share for evaluation.

## 12. Performance and limits

Measured on a synthetic workspace of 4,700 reports:

| Operation | Time |
| --- | --- |
| Save a report | about 43 ms |
| Create a report | about 70 ms |
| Load the Reports list | about 0.4 s |
| Load a 250-member summary group | about 1.2 s |
| Open the report editor | about 1.1 s |
| PDF packet for a 250-member group | about 46 s |

Access limits a database to 2 GB. That workspace was 272 MB after compact and
repair, about 26 KB per save, which puts the limit at roughly 78,000 saves
(about 10 years for a command writing 1,300 reports a year). Settings & Help
shows the file size and warns from 1.5 GB.

## 13. Accessibility (Section 508)

The target is the DoD Section 508 minimum (36 CFR 1194, WCAG 2.0 AA).
Automated checks pass: contrast pairs at 4.5:1 or better, every input and
button named, keyboard order complete, Windows contrast themes followed. Not yet
done: attended screen-reader testing (NVDA, JAWS), display scaling, and a formal
conformance report ([screen-reader test procedure](docs/Accessibility_Screen_Reader_Test.md)).
Some actions are pointer-only, for example double-clicking a report people
field to fill it from the directory; typing the value is the keyboard
alternative.

## 14. Known limitations and open items

- **Attended acceptance not yet done:**
  - printed fit against the official forms;
  - a NAVFIT98A print check of the narrative line meter;
  - screen readers (NVDA and JAWS), keyboard, and display scaling;
  - a workstation without Adobe Acrobat;
  - several people on one data file on a real network share;
  - a Navy-managed workstation, normal-security launch and signing.
- **Shared use.** One data file per command, up to 10 people at once on a
  mapped network drive. A synced Teams/SharePoint/OneDrive folder does not work:
  copies do not sync. Shared storage in SharePoint Lists is proposed, not built.
  Saves to one data file take turns on the revision table. In the 8-session test
  (`scripts/cases/test-shared-sessions.ps1`, data file on `\\localhost\D$`) a save
  takes 2 to 6 seconds while the others work, and up to about 11 seconds when all
  eight save in the same second. More people saving at once makes saves slower,
  not lost: each save waits in place for up to about 12 seconds per try, and a
  save that still cannot finish is refused with the entries kept. Every session
  opens the data file with record-level locking (an ADO connection opened first);
  an older copy of Swift NAVFIT that opens the file first gives page locking to
  everyone, so everyone uses the same version.
- **Validation is bounded** to the implemented rule packs. Dates outside their
  coverage produce a Needs-review finding rather than a verdict. NAVFIT98A
  validation is still required after export. Checks drawn from PERS-32's published
  reject reasons (`RJ-` codes, `modValidationRejects`) cite the built-in EVALMAN
  CH-4; [PERS-32 reject coverage](docs/PERS32_Reject_Coverage.md) maps every reject
  code to its check, or says why it cannot be checked (signatures, for example).
  Each such finding starts with its PERS-32 code and says when the reason rejects the
  whole summary group.
- **Roster formats.** NRRM and MNA are supported. MNA lists no officer rank, so
  new officer profiles from MNA start without one.
- **Intermittent test failures, root cause unknown** (backlog T05): a handful of
  tests have failed once and passed on retry. Diagnostics are captured the next
  time one recurs.

The full list is in [PROJECT_STATE.md](PROJECT_STATE.md#known-gaps-and-test-caveats)
and the [priority backlog](planning/PRIORITY_BACKLOG.md).

## 15. Architecture and compliance documents

- [Architecture description](docs/architecture/Swift_NAVFIT_Architecture_Description.md),
  aligned with DoDAF 2.02 and structured per ISO/IEC/IEEE 42010, with 14
  fit-for-purpose views in [docs/architecture/views](docs/architecture/views).
  Five views are generated from the source and a build. It is DoDAF-aligned,
  not certified conformant: formal conformance needs DoD architecture tooling
  (DM2/PES).
- [DevSecOps alignment matrix](docs/architecture/DevSecOps_Alignment.md): every
  activity in the DoD Enterprise DevSecOps Guidebook, marked done (with
  evidence), partial, command-owned or not applicable.
- [Software bill of materials](docs/architecture/SBOM.md), also as
  [CycloneDX 1.5](docs/architecture/sbom.cdx.json), generated from the build.
- [Threat model](docs/architecture/Threat_Model.md): STRIDE over the assets,
  trust boundaries and file interfaces, with mitigations, recommendations and
  the code-signing plan.
- [Screen-reader test procedure](docs/Accessibility_Screen_Reader_Test.md) for
  Section 508 acceptance.
- NAVFIT98A evidence: [package findings](planning/NAVFIT_PACKAGE_FINDINGS.md),
  [validation comparison](planning/NAVFIT_VALIDATION_COMPARISON_2026-10-14.md)
  and [print-engine findings](planning/NAVFIT_PRINT_ENGINE_FINDINGS.md).

## 16. Building from source

You need Windows, full desktop Access, and Windows PowerShell 5.1. Run from the
repository root:

```powershell
powershell.exe -NoProfile -File scripts/develop.ps1 -Action BuildAndTest
```

This builds a new blank database under `build/dev/` and runs the core tests. Use
`-Action ExtendedTest` for the extended tier. To try the build with data, create
a Demo from it:

```powershell
powershell.exe -NoProfile -File scripts/build-ux-admin-demo.ps1 -TemplatePath build/dev/<build>.accdb -OutputPath build/dev/<demo>.accdb
```

Contribution rules, change-specific checks and Access automation safety are in
[CONTRIBUTING.md](CONTRIBUTING.md). Commands and test suites are described in
[Development in VS Code](docs/Development_Workflow.md), and the build pipeline
in [BUILD_PIPELINE.md](planning/BUILD_PIPELINE.md).

## 17. Keeping this document current

Update this document in the same commit as any change to:

- the data Swift holds, imports or exports (sections 5 and 4.3);
- security behaviour: access, attribution, audit, integrity, input handling,
  encryption, signing or dependencies (section 6);
- the platform, installation or interfaces (sections 3 and 4);
- testing, release or known limitations (sections 10, 11 and 14);
- a release (section 1).

Two checks enforce part of this. `scripts/generate-architecture-views.ps1`
writes the generated facts in section 1 from a fresh build, and
`test-architecture-views` fails when they are stale or when the data inventory
in section 5.2 does not list exactly the build's tables. Add a line to the
document history below for each substantive change.

## 18. Document history

| Date | Change |
| --- | --- |
| 21 Dec 2026 | Release 0.62.0, schema 52: roster import shows each row's result and changes, skips rows that need a choice and asks about possible name changes; the report editor header with a Tools menu and a sectioned Back Page; one layout for the main pages; LDO captain and active CWO 79xx rules; EVALMAN citations at CH-4; a blank block 16 counted as Observed at group completion; window colors from one palette file (`src/ux-palette.json`), checked in the source contracts. No change to the data held or to external interfaces. |
| 21 Dec 2026 | Layout and wording pass over the forms. Policy findings and content checks cite BUPERSINST 1610.10H CH-4. The navigation rail is on the member directory, member history, import, backup, support, policy review and similar pages. The report editor header is shorter: report type and summary group are beside the name, the reporting senior record picker shares the page-button row, and Discard is available only with unsaved edits. Lists show members as LAST, FIRST (`UXIdentity`). Compare revisions lists the before and after values. The My Work report notes list, whose query used a reserved word as a column name and so was always empty, works. The layout audit covers these pages and runs the query behind every list. |
| 21 Dec 2026 | LDO captains are left out of periodic Reports due and Counseling from 3 June 2026 (NAVADMIN 132/26; EVALMAN 3-5b), as E-9 and CWO5 already were. `PeriodicExempt` holds the rule for these and the periodic finding; `MemberDesignator` reads the designator from the roster, else from the latest confirmed FITREP. A captain with no known designator stays listed. Designators 79xx map to their own active CWO summary-group category. |
| 8 Dec 2026 | Release 0.61.0, schema 52, field catalogue 4: CHIEFEVAL block 42 summary ranking in the editor, Members table, NAVFIT98A exchange and PDF output, with ranks from earlier NAVFIT98A imports restored on upgrade; PERS-32 codes on findings and checks for NOTE 2/I, NOTE 2/G and AT/ADOS periods under 90 days, and the third-PFA-failure check on CHIEFEVAL; Group defaults Save and Back; the two-column Add report window; faster editor open from a baked layout; the application icon; shorter guide (3.4) and in-app help. Release schemas 0.58.0 to 0.60.0 (schema 51) added to the migration matrix. |
| 8 Dec 2026 | Development only, not in a release: PERS-32 reject codes on findings. `Pers32Map` in modValidationRejects maps each check (and field, where one check covers several reasons) to its PERS-32 code for FITREP, EVAL and CHIEFEVAL; `VAdd` starts the message with "PERS-32 <code>: ", adds "(rejects the whole group)" and a reference line for the reasons PERS-32 says invalidate the summary group, and stores the code as the finding's `Pers32`. CAPACITY carries 43C/46C/48C only when over the limit. New checks: `RJ-FROCK-REASON` (NOTE 2/I, the reason first in the comments), `RJ-RS-GRADE` (NOTE 2/G, enlisted and GS reporting-senior limits from EVALMAN introduction 3d and 2-7; review), `RJ-AT-SHORT` (10-13F, 33-39C, a Special or graded AT/ADOS report under 90 days; review). `RJ-PFA-FAILURES` now covers CHIEFEVAL (block 20 result containing FAIL, Professionalism) and asks for the 1.0 trait, Significant Problems and, on an EVAL, retention Not Recommended, as the PERS-32 43L/46L text states. test-validation-rejects also checks that every map entry appears on its row of docs/PERS32_Reject_Coverage.md. |
| 8 Dec 2026 | Development only, not in a release: faster report editor open (Demo, median of repeated opens over two alternating runs: EVAL 1.15 to 0.85 s, FITREP 1.21 to 0.84 s, CHIEFEVAL 1.43 to 1.06 s). Access charges about 0.4 ms for each control property write, even an unchanged value, while a read costs microseconds. `UXRenderFixedSheet` now gives each field, caption and error label its final geometry in one `Place` and writes other properties only when they differ (`UXVisualSet`); `UXFixedResize` and `UXEnable` skip unchanged writes too (`ScrollBars` is still rewritten, which makes Access recheck the inside height). `UXNavigationLayout` checks a window's view contract once per open window instead of on every layout pass (about 30 ms on the editor). While the editor opens (`UXEditorStarting`), `UXHeaderReviewState` and `UXFixedSelect` leave the whole-window repaint to the Resize and Activate events. The EVAL Front Page layout, which FITREP shares, is saved in frmUXEditorFields' design by scripts/bake-editor-layout.ps1, so a new editor moves none of those fields; the run-time layout still applies every field, so an out-of-date saved layout only costs speed. test-editor-layout-bake (core report-pages) fails when the saved design no longer matches. |
| 7 Dec 2026 | Development only, not in a release: schema 52, field catalogue 4. CHIEFEVAL block 42 summary ranking (`SummaryRank`, TEXT(4)) in the editor (drop-down shown as "N of size" for the report's summary group, `UXRankChoices`), the summary group Members table (**Rank** drop-down of 1 to the group size, CHIEFEVAL groups only; a picked rank moves the members at and below it down one place until a free rank, each queued as its own cell save, and one pushed past the group size is cleared), NAVFIT98A import/export (`Reports.SummaryRank`, Long, 0 for blank; conversion `rank`) and PDF output (`Rankingposition`, with `Rankingtotal` as the group's promotion-recommendation total). Import of an earlier workspace and the data-file upgrade restore block 42 from the retained NAVFIT98A value (`MigrateSummaryRank`, shared with block 44 through `RestoreNativeField`), reseal sparse revisions and record a report event. Validation: APP-RANK for a rank that is not a whole number from 1; GROUP-RANK for a rank above the group size or shared by two members. |
| 5 Dec 2026 | Development only, not in a release: Swift NAVFIT application icon. The `resource-app-icon` build stage embeds src/swift-navfit.ico (16-48 px, about 4 KB) as `modAppIcon`; `SwiftApplyAppIcon`, first in `SwiftAppStartup`, writes it once per computer under `%ProgramData%\Swift NAVFIT` and sets `AppIcon` and `UseAppIconForFrmRpt`. A larger icon (18 KB, up to 256 px) made the built application fail to load `modAppIcon` when reopened. test-contributor-startup checks the property, the file and its hash. |
| 3 Dec 2026 | Release 0.60.0, schema 51: the Block guide, PERS-32 return-reason checks, up to 10 people on one data file on a mapped network drive, one set of button names and colors with unreachable windows removed, group notes beside the Members table, cross-assigned members left out of reports due and a departure date on the profile, profile drop-down lists, **Reporting senior...** defaulting to the latest RSCA baseline with a zero-trait baseline for a first group at a paygrade (`RSGroupFirstBaseline`), members chosen from the command directory with drafts created in one transaction, and drafts plus a summary group from Reports due (`frmUXDueGroup`, `CreateDueGroup`). |
| 22 Nov 2026 | Development only, not in a release: NAVFIT98A import reads block 8 through ImportedPromotionStatus (modPromotionStatus), in NAVFITReadFields and the folder defaults. Case and surrounding spaces are ignored; an empty value stays empty; any other value comes in blank instead of failing ValidatePromotionStatus and rolling back the whole group import. ImportRawValue keeps the original. NAVFITAdapterHarness imports a file with `regular `, `APPROVED` and `Frocked`; NAVFITExchangeHarness leaves those reports out of its unchanged-export check. |
| 20 Nov 2026 | Development only, not in a release: Block guide (frmUXBlockGuide, modUXBlockGuide), a modeless pop-up beside the report editor opened by Block guide or Shift+F1. Every report field's OnGotFocus calls UXBlockGuideFollow with its key, so the guide follows focus without reading Screen.ActiveControl and never takes focus. It shows the field's caption for the report type, the live findings for the same block (UXLiveFindings, refreshed after each UXLivePaint), sample entries from src/block-examples.json (generated into modBlockExamples by scripts/generate-block-examples-module.py; test-narratives checks the module is current), the paragraph 1-2 section from EvalmanSectionForField, and the block's sections in other chapters, matched by EVAL-numbered block references (BlockGuideTitleRefs: FITREP 41 and CHIEFEVAL 40 are EVAL 43). Sections in the chapters the report's type implies (Concurrent 4, Ops Cdr 5, NOB 6, Inactive 9) follow the main text. EvalmanTitleForField also maps the name-part, DoD ID and counselor fields. BlockGuideHarness checks the section choice, that every typed field has examples on each report type and choice fields none, that EVALMAN examples are verbatim and examples pass live validation, and the focus following. |
| 20 Nov 2026 | Development only, not in a release: layout audit (test-layout-audit in the core report-pages suite, LayoutAuditHarness): main windows, editor pages, the error list, Validation issues, EVALMAN, member history, group members, setup and the no-code screens, at two sizes; fails on controls outside the window, overlaps, captions that do not fit (DrawText), windows taller than their space and stale button colors, and must catch five planted defects. Fixes it found: buttons inside subforms now get the palette (UXPaintButtons, also after an editor page change); the setup data-file line fits; the group status line is shorter; the group reporting-senior line has two lines. The Enable Content screen loses its help button, which needs code that is blocked there. |
| 19 Nov 2026 | Development only, not in a release: UXValidationLayout places the findings window's EVALMAN button between Open affected report block and Close; in 0.59.0 the resize left it inside the evidence box. |
| 19 Nov 2026 | Release 0.59.0, schema 51: EVALMAN built in (reader, F1 and finding links), member-history continuity, Current RSCA beside PSG RSCA and the RSCA history workbook, the summary-group Ending year filter, an editor that fits its window, buttons repainted when Enabled changes, shorter notices and the data file notice. |
| 19 Nov 2026 | a data file holds a code-free notice form, frmDataFileNotice, set as its StartupForm with the navigation pane hidden, so a data file opened by mistake points to the application. CreateDataFile adds it (AddDataFileNotice); existing data files get it when used (EnsureDataFileNotice, best effort). ApplicationObjects ignores the notice, so a data file is not taken for an earlier whole workspace. The report editor's page area is sized to the window (UXFixedResize), so the editor itself no longer scrolls. |
| 19 Nov 2026 | EVALMAN links. modEvalmanLinks maps each report field to its paragraph 1-2 block section by title (EvalmanSectionForField) and a finding to the paragraph its rule cites, else its field (EvalmanSectionForFinding); UXOpenEvalmanSection opens the reader there. The editor opens it with F1 from a field (frmUXEditorFields KeyDown) or the EVALMAN button (cmdEvalman, last field used), and Validation issues with its EVALMAN button. Member history lists prior and Swift reports together by date with continuity rows (MemberContinuityRows): a possible gap between any periods, and an overlap only between Swift Regular reports; identical periods count once. |
| 18 Nov 2026 | Summary groups has an Ending year filter (uxYearFilter). UXGroupList keeps a group when any member report's PeriodEnd falls in the year, or, with no members, when its effective default PeriodEnd does (GroupDefaultEndYear), through HAVING so counts and closeout dates are unchanged; a selection the filter hides is cleared. |
| 18 Nov 2026 | the EVALMAN reader (frmUXEvalman, modUXEvalman) shows BUPERSINST 1610.10H through CH-4 as text with contents, search and match navigation, from Resources. scripts/extract-evalman.py builds src/evalman.json from the official PDF with pdftotext and the reviewed corrections and transcriptions in src/evalman-corrections.json; scripts/generate-evalman-module.py generates modEvalmanText.bas. |
| 18 Nov 2026 | summary groups show the Current RSCA (the reporting senior's RSCA before the group) beside the PSG RSCA with the change; Export RSCA history (modRSHistoryExport) writes a reporting senior's baselines, counted reports, open-group reports and RSCA calculation to an .xlsx workbook through a temporary database and TransferSpreadsheet. The Reports list fits its columns to the list width on first load. |
| 16 Nov 2026 | Release 0.58.0, schema 51: the directory-wide duplicate Sailor list, roster refresh defaults, PDF import of YYMMMDD dates and flattened-PDF guidance, and shorter form notices. |
| 16 Nov 2026 | Schema 51: `MemberDuplicateDismissal` records pairs of directory members marked as different Sailors (the pair, reason, contributor and time; restoring keeps the row with who restored it). Review possible duplicate Sailors lists every pair of active members that may be the same Sailor, from shared SSNs or DoD IDs (profile, linked reports and the roster's DoD ID), the same report-format name, or the same surname and first initial; pairs with different identifiers are not listed. Identifiers are compared in memory and never shown. |
| 16 Nov 2026 | A roster row matched to an existing member starts with both roster updates ticked, so the refresh takes the roster's fields (including ones changed by hand) and its rank/rate; clearing either box on a row keeps the profile's value. A blank roster value (an empty cell, or a column the roster format lacks) never replaces a profile value, and a blank rank/rate never replaces the profile's. Display name, report name and SSN never change from a roster. |
| 15 Nov 2026 | Release 0.57.0, schema 50: sparse revision values with a row count and checksum, the ISIC summary letter profile in NAVFIT98A group export, and the fixes from the 0.56.0 checks. |
| 15 Nov 2026 | NAVFIT98A group export can write the chosen ISIC to the exported file's `Summary` table as a summary letter profile: the ISIC name and address, and the reporting senior's e-mail and ten-digit phone (the same data the summary letter PDF prints). Nothing else new leaves the workspace. Import code for workspaces older than schema 35 is removed. |
| 14 Nov 2026 | Schema 50: revisions store only fields with a value (`ReportRevision.ValueEncoding`), with a row count and checksum checked when a report opens; earlier revisions are unchanged and read as before. A data file upgrades in place. CHIEFEVAL block 20 is no longer repeated as additional text; NAVFIT98A export writes an unanswered check box unticked and lists it; setup offers Restore a backup or import from a previous version. |
| 13 Nov 2026 | Release 0.56.0, schema 49: the front end and separate data file from S01, the two-person safeguards, command UIC and details. |
| 13 Nov 2026 | Schema 49: `SessionPresence` (who has the workspace open, their computer, and the report open in their editor; transient: never imported, copied but not checked by backup) and `Workspace.CommandUIC` (optional command UIC, asked at setup, editable in Settings & Help with an operation journal entry, prefills new reports). Each application keeps its own contributor; a save that meets another session's lock retries and then explains; startup warnings name sync conflict copies beside the data file. Two people on one data file are not supported but made safer; a synced folder cannot be shared. The summary letter is padded to an even page count and its filename box truncated. |
| 13 Nov 2026 | first-run setup now makes the data file by default, beside the application. A missing or unusable data file at startup opens a window offering to find it, create a new one or close; a data file of the same name beside the application is used without asking. A linked application keeps its blank tables (hidden, `USysBlank` prefix) so it can make a new data file; workspace-wide table loops (backup, import, retention) skip them. Release files: `Swift_NAVFIT_<version>.accdb` and the Demo as an application and data file pair, made by `scripts/package-release.ps1`. |
| 13 Nov 2026 | opening a complete workspace from an earlier version (0.49.0 to 0.55.0) on the setup screen brings it into a new data file beside it with the verified import; the earlier file is only read. |
| 13 Nov 2026 | a newer Swift NAVFIT upgrades an older separate data file in place. It first copies the file beside itself and checks the copy is identical, then applies each schema step, and puts the file back from the copy if a step fails. Newer data files, ones open in another session and complete workspaces from earlier versions are refused unchanged. CONTRIBUTING records this as the one exception to never modifying a user workspace. |
| 13 Nov 2026 | the setup screen can write the blank copy's tables to a separate data file, or open an existing one, and then works through links (`modDataLink`, backlog S01). The data file holds tables only, no code. A missing or unusable data file is reported at startup with a file picker. A backup from a linked copy is a copy of the data file, verified row by row and field by field like any backup. The import works on a linked copy and lands in the data file. Each session holds the data file open from startup, so a second session on it is warned (without the computer name; a VBA reset releases the hold until the next start). |
| 13 Nov 2026 | Internal, no change in behaviour: one module (`modDataFile`) answers where the workspace data is, and the backup source, file-size and location warnings, contributor session and table-level reads use it. First step toward a separate data file (backlog S01); the application is still a single file. The schema is defined in one file (`major-schema.json`). |
| 13 Nov 2026 | Editor Back Page: the comments and block 44 boxes have their full height in the fixed layout, so nothing overlaps them. Tests only: the import-engine suite seeds its source from the build under test instead of old release files, and the comment line capacities are asserted for the layout printer (Microsoft Print to PDF, 600 dpi). |
| 12 Nov 2026 | Development tooling only, no change to the application: build and test commands run their Access sessions on a hidden Windows desktop (section 10). |
| 10 Nov 2026 | Imports accepted from schema 35 (release 0.49.0) onward; the release gate tests release schemas only. Settings & Help > About this version and a 90-day Overview reminder, both offline. |
| 9 Nov 2026 | Release 0.55.0; full release gate and historical schemas 1-48 verified. |
| 9 Nov 2026 | Screen polish, no schema change: every form control names Segoe UI (Aptos defaults and theme fonts removed); buttons use two heights, 450 or 550 twips, except 14 where the taller size would overlap; a New button is the main (dark blue) action only when the screen has no available Open and no Save; the editor's context line takes two lines beside the report buttons; visible labels for the Reports due dismiss reason, member directory and snippet search, snippet text and My Work history; Overview recent reports show ISO dates; Summary groups buttons in sentence case. |
| 9 Nov 2026 | Schema 48: content checks can be turned off per match group (24, with stable IDs such as `RC-MEDICAL.conditions`). `RestrictedCheckOff` holds only the IDs that are off; no history is kept. The generator adds each group's label, the rule's plain-language reason and a regex-style display built from the same terms; the Content checks window has a Checks page with Turn on/off, Turn all off and Turn all on. |
| 9 Nov 2026 | Schema 47: restricted-content check. Reviewed rules in `src/restricted-content.json` (BUPERSINST 1610.10H 13-5 a-j and related paragraphs, plus application checks) generate `modRestrictedRules` via `scripts/generate-restricted-content.py`; `modRestrictedContent` matches whole words with prefixes, near and unless (directional `<`) terms, classification markings, identifiers and capitals in plain VBA, caches per block, and adds `RC-` findings to live validation. `RestrictedDismissal` (per report, rule, block and matched words) and `RestrictedException` (phrase, optional rule) hold dismissals and allowed phrases; both are journaled and reversible (Validation issues, Allowed phrases window). About 1 ms per 5,000-character pass. |
| 9 Nov 2026 | Line meter adds the PDF room left before 10 pt or an added page (`UXPrintHint`); group caption adds the EP and EP+MP spread from `PromotionCapacity` (`GroupPromotionSpread`); Reports due creates drafts and summary groups together (`CreateDueBatch`, all or nothing); the editor's Preview shows the report's PDF pages with pending edits (`UXEditorPrintPreview`). |
| 9 Nov 2026 | PDF comments (all three forms) and EVAL block 44 print at 12 pt, or at a reviewed 10 pt fallback (`fallbackSize` in `pdf-print-layout.json`, print row column 14) when the text does not fit at 12; only text that still does not fit goes to the added page. The editor's comments and block 44 boxes take the print box's font, width and height and follow the same 12/10 pt choice live. Block 44 prints below its caption (y 548.5, 30 pt). Measuring fonts are cached per size. Table sorting accepts value lists that end in a separator (Validation issues). |
| 9 Nov 2026 | Schema 46, field catalogue 3: EVAL block 44 (`Qualifications`) in the editor, NAVFIT98A import/export (`Qualifications` column), PDF import (XFA `BB`) and PDF output. Import of an earlier workspace restores block 44 on EVALs from the retained NAVFIT98A import value (`MigrateQualifications`) and records a report event. Retained NAVFIT98A values are now matched to the imported report by its native `ReportID` (`NativeReportMemo`); the legacy block 28 fallback previously read the row at the position equal to that ID. |
| 7 Nov 2026 | Release 0.54.0; full release gate and historical schemas 1-45 verified. |
| 7 Nov 2026 | Development 0.54.0: opening PDF output no longer uses `Shell.Application` (flagged by Navy macro threat detection); Access's `FollowHyperlink` opens it, the output path is shown to copy, and the source check rejects shell launches (section 6.7). |
| 6 Nov 2026 | Development 0.54.0: archiving ends open reviews; group reopen limited to completion sign-offs; operation journal forward-only transitions; revision-reference coverage test guards working-state deletion (sections 6.3 and 8). |
| 6 Nov 2026 | Development 0.54.0: one report lifecycle (`ReportLifecycle`) for group update/default guards; marking signed ends open routes and assignments with a recorded reason (section 6.3). |
| 6 Nov 2026 | Development 0.54.0: member profile saves update the member's open draft reports (skipping signed, approved, under-review, open and paygrade-conflicting ones); reporting senior fields and block 29 are no longer defaults; CHIEFEVAL-only PFA date stored as the first of its month; ISIC save is atomic. |
| 6 Nov 2026 | Development 0.54.0: startup location/session warnings and changed-contributor refusal (section 6.2), clock-safe recovery checkpoints (section 8), retained Members-grid review checkpoints and import undo from History (section 6.3). |
| 4 Nov 2026 | Schema 45: replaceable working report state, retained narrative/workflow checkpoints and a visible counselor picker. |
| 4 Nov 2026 | Development 0.54.0: senior-apply transaction ownership, NOB/date entry, source-match indication, guarded directory refresh and sibling report navigation (sections 9-10). |
| 4 Nov 2026 | Release 0.53.0; full release gate and historical schemas 1-44 verified. |
| 4 Nov 2026 | Schema 44: named report filters and import receipt attempts; counseling restore, ISIC import dependency order and dynamic view-family checks (sections 5.2, 9 and 10). |
| 4 Nov 2026 | Added automatic build/test scratch retention and local path/hash cleanup manifests (section 10). |
| 3 Nov 2026 | Schema 43: `DirectoryMergeLink` records roster history, departures and dismissals that a member merge moves, so Undo can move them back (section 5.2). |
| 3 Nov 2026 | Schema 42: ISICs and the reporting senior's e-mail, printed on summary letters (sections 5.1 and 5.2). |
| 3 Nov 2026 | Release 0.52.0. |
| 3 Nov 2026 | Spell check briefly changes Access's uppercase setting (section 6.8). |
| 2 Nov 2026 | Expanded from the technical README into a security and system description: identification, registration and approval considerations, data inventory and privacy, security controls, residual risk, accessibility, and the keep-current rule. Covers schema 41 (roster imports from NRRM and MNA, departures, reports due, member date reported, contributor deletion and directory pickers). |

## Further reading

- [Current project state](PROJECT_STATE.md) and its [history](planning/PROJECT_STATE_HISTORY.md)
- [Priority backlog](planning/PRIORITY_BACKLOG.md), [recent development](planning/RECENT_DEVELOPMENT.md) and [release history](planning/CURRENT_STATE.md)
- [Build and verification history](planning/BUILD_STATUS.md)
- [Summary groups, review routes and workflow foundations](planning/MAJOR_FOUNDATIONS_GUIDE.md)
- [Workspace guide](planning/UX_WORKSPACE_GUIDE.md)
- [Review assignments and My Work](planning/REVIEW_ROUTING_GUIDE.md)
- [Reporting seniors and averages](planning/REPORTING_SENIOR_GUIDE.md)
- [Import provenance](planning/PROVENANCE_GUIDE.md)

## License

Apache License 2.0; see [LICENSE](LICENSE) and [NOTICE](NOTICE). The SBOM records
the license in its CycloneDX metadata. Swift NAVFIT is a personal project, built
on its author's own time and equipment, and is not an official U.S. Navy or
Department of Defense system.

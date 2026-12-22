# <img src="docs/images/logo/swift-navfit-icon.svg" width="48" height="48" align="top" alt=""> Swift NAVFIT

[![Latest release](https://img.shields.io/github/v/release/MattMer/swift-navfit?label=release)](https://github.com/MattMer/swift-navfit/releases/latest) [![License: Apache 2.0](https://img.shields.io/badge/license-Apache%202.0-blue)](LICENSE) ![Platform: Windows with Microsoft Access](https://img.shields.io/badge/platform-Windows%20%7C%20Microsoft%20Access-lightgrey)

**Draft, review, and manage Navy evaluations in one local workspace.**

[User guide (PDF)](docs/Swift_NAVFIT_User_Guide.pdf) | [Read the guide online](docs/Swift_NAVFIT_User_Guide.md) | [Download the latest release](https://github.com/MattMer/swift-navfit/releases/latest)

[Pre-releases](https://github.com/MattMer/swift-navfit/releases) preview what's next. Use the latest release for real work.

Swift NAVFIT is a Windows application, built in Microsoft Access, for writing EVALs, CHIEFEVALs, and FITREPs. It keeps report drafting, summary groups, member history, review, revision tracking, and recovery together in one workspace file on your computer.

It is meant to replace the spreadsheets, emailed copies, repeated data entry, and manual tracking that usually surround report writing. Swift works alongside NAVFIT98A: you import from it and export to it, and NAVFIT98A remains the place for final native validation and submission.

The 65-page user guide covers setup, drafting, notes, validation, summary groups, RSCA, review, exchange with NAVFIT98A, recovery, and upgrades.

![Swift NAVFIT catching a mistake: a trait mark entered as 2.0 on a Must Promote EVAL raises a validation issue with PERS-32 code 46B, one click opens the block, and correcting the mark to 3.0 clears the issue](docs/images/swift-navfit-catch-the-mistake.gif)

*Screenshots use the Demo's made-up data.*

## What Swift helps with

### Know what changed, and get it back

- **Change history for every field:** see who saved a change, when, and the old and new values.
- **Compare and restore:** compare two versions of a report and restore an earlier one as a new version, without erasing history.
- **Unsaved-work recovery:** edits you haven't saved yet are checkpointed separately, so a crash or a failed save doesn't lose them.
- **Clear save status:** Swift tells you whether a change is unsaved, checkpointed, saved, or failed. A failed save keeps your values so you can fix and retry.
- **Archive and recover:** move reports out of the active lists without losing their history.

### Coordinate review without a separate tracker

- **My Work:** one list of your assigned reviews, route steps, and reports ready for local approval, with tabs for report notes, counseling and departures.
- **Review routes:** the report moves up your chain of command as one shared draft. Whoever holds it can edit it, then forward it or send it back; earlier reviewers can pull it back.
- **Report notes:** a running conversation inside each report, separate from its versions and approval.
- **Clear review history:** Swift records which version each reviewer passed on, and flags when someone lower in the chain changes what a higher reviewer edited.
- **Mark signed:** record that a report was signed outside Swift, for one report or a whole summary group. Signed reports become read-only until reopened.

### Work across a command and its summary groups

- **Command member directory:** reuse member details, filter by paygrade or rank/rate, and create reports one at a time or in batches. Profile fields offer drop-down lists of standard values and the values already in the directory. Swift lists [possible duplicate Sailors](docs/Duplicate_Sailor_Review.md) across the directory, strongest match first, to merge with history kept and a guarded undo, or to mark as different Sailors.
- **Prior evaluations:** keep each member's earlier evaluations alongside the current report for reference. Member history lists them with Swift's reports by date and marks possible gaps between reports.
- **Shared fields and defaults:** apply group or command defaults, see exactly which reports change, and confirm each replacement.
- **Rack and stack:** edit every member's trait marks, recommendations and CHIEFEVAL summary ranks (block 42) in one table, compare ITA with prior reports, see each member's report notes beside the table, and stage proposed changes for review before applying them. Choose a group's members from the command directory, at the group's paygrade, and Swift creates their drafts.<br>
  ![Rack and stack in Swift NAVFIT: raising a chief's marks updates the trait averages and PSG RSCA, changing the recommendation updates the EP and MP counts, and picking rank 1 moves the others down before the table is sorted by rank](docs/images/swift-navfit-rack-and-stack.gif)
- **Reporting seniors and RSCA:** start a senior from the member directory, see each paygrade's RSCA history with every summary group posted to it and export it to Excel, see a group's current RSCA beside its PSG RSCA, keep exact totals apart from estimates, and choose a group's baseline deliberately. A group defaults to its senior's latest RSCA for the paygrade, and a senior's first group at a paygrade starts its RSCA from that group.<br>
  ![A reporting senior's record in Swift NAVFIT: RSCA for every paygrade, the E7 history showing how each completed group moved it, and an open group's current RSCA of 3.82 beside its PSG RSCA of 3.83](docs/images/swift-navfit-reporting-senior.gif)
- **Midterm counseling:** track who is due, record sessions, and carry blocks 30–31 into the next report.
- **Rosters and departures:** import the command's NRRM or MNA roster. Each row shows what importing it will change. Rows that need your choice, such as a possible name change, are skipped until you settle them. Matched profiles take the roster's values, and a blank roster cell never clears one. Members missing from a newer complete roster, or near their PRD, are flagged as departing for you to confirm. Cross-assigned members are left out of reports due, and a departure date can be entered on the member's profile.<br>
  ![Importing a RUAD roster in Swift NAVFIT: each row is matched to a Sailor and shows its changes, a close name is matched by hand, and applying the roster flags one missing Sailor as departing](docs/images/swift-navfit-roster-import.gif)
- **Reports due:** the home screen lists members with periodic or detachment reports coming due, and clears each one once its draft exists. Select several to create their drafts and a summary group in one step, after checking its name, type, paygrade and senior.
- **People from the directory:** fill the rater, senior rater and counselor from the member directory, add contributors from it, and remove contributors who leave.

### Catch problems while drafting

- **Live findings with citations:** Swift checks values as you type, links each finding to the block it concerns, and opens the EVALMAN paragraph it cites. Findings that match a reason PERS-32 returns reports start with its error code.
- **EVALMAN built in:** the whole of BUPERSINST 1610.10H, through CH-4, as searchable text. Press F1 in a report field to read that block's instructions, or keep the Block guide open: it follows the field you are in with the instruction, sample entries and the field's findings.
- **Different kinds of finding:** invalid entries, incomplete drafts, policy issues, and matters that need human judgement are kept apart.
- **Drafts stay editable:** missing information never blocks saving a draft.
- **Familiar report pages:** fixed Front and Back pages laid out like the official forms, all seven traits together, and help for the current window.
- **Narrative tools:** a line counter that matches how NAVFIT98A prints, spell check, and rate-filtered example phrases kept apart from the official narrative.

### Bring data in and out

- **NAVFIT98A exchange:** import reports and groups, and export a whole summary group to NAVFIT98A. Incomplete drafts and findings don't block export.
- **Returned reports:** when a report comes back from NAVFIT98A, compare it with what you exported and what changed in Swift before applying anything.
- **PDF import:** read values from a filled report PDF into a new or existing draft, offline and without Acrobat.<br>
  ![Importing a filled EVAL PDF into Swift NAVFIT: the preview lists 40 values before anything is saved, and the imported report opens with its blocks and trait marks filled in](docs/images/swift-navfit-pdf-import.gif)
- **PDF output:** print-ready PDFs of single reports and whole summary-group packets on the official form layouts.
- **Upgrades and backups:** move an earlier Swift workspace into a new version with every value checked, and back up or undo supported operations.

## Swift NAVFIT compared with NAVFIT98A

NAVFIT98A already provides report editing, folders and defaults, validation, import and export, summary calculations, and printing. Swift builds on those foundations; its main additions are the history, recovery, and review tools around each report, and command tools for members, rosters, counseling, and RSCA.

| Capability | NAVFIT98A | Swift NAVFIT |
| --- | --- | --- |
| Saved-change history | - | Who changed what and when, compare versions, and restore. |
| Unsaved-work recovery | - | Checkpoints for edits not yet saved. |
| Review tracking | - | My Work, assignments, ordered steps, decision notes, and local approval. |
| Report discussion | - | A running notes log inside each report. |
| Member reuse and history | - | Command directory, batch report creation, prior evaluations with possible gaps between reports marked, and duplicate merging. |
| Rosters and reports due | - | NRRM or MNA roster import, departures to confirm, and periodic and detachment reports coming due. |
| Midterm counseling | - | Who is due by paygrade, recorded sessions, and blocks 30–31 carried into the next report. |
| Reporting-senior averages | Summary and average calculations. | Reusable senior records, dated RSCA history per paygrade with an Excel export, and each group's current RSCA beside its PSG RSCA. |
| Shared group values | Folder defaults and common values. | Shows every affected report and asks before replacing values. |
| Validation | Report and folder validation. | Live findings with citations and links to the field, plus checks for comments the instruction prohibits. |
| Instruction reference | - | EVALMAN (BUPERSINST 1610.10H through CH-4) built in and searchable; F1 opens a block's instructions. |
| Report import | Other NAVFIT98A databases. | NAVFIT98A databases and filled report PDFs, with a preview before anything changes. |
| Returned-report reconciliation | - | Compares the exported, current, and returned versions of a report. |
| Final printing | Built-in report, folder, and summary printing. | Print-ready PDFs of each report, summary letter, and group packet; printed fit checked on paper. |

The NAVFIT98A column is based on the [Navy user guide](https://www.mynavyhr.navy.mil/Portals/55/Career/PerformanceEvaluation/NAVFIT98A%20Version%2030%20user%20guide.pdf), the [v33 FAQ](https://www.mynavyhr.navy.mil/Portals/55/Career/PerformanceEvaluation/NAVFIT98A%20v2.2.0.33%20Frequently%20Asked%20Question.pdf), and the v33 Patch 2 package. A **-** means those sources show no equivalent.

## Your data stays on your computer

Swift stores reports, history, review records, and recovery checkpoints in the workspace file (`.accdb`). It does not connect to the internet: it never uploads report data, syncs with an online service, or sends usage data. No online account is needed.

Keep the workspace in your command's approved, access-controlled folder; it relies on that folder's Windows permissions. Swift adds no password or encryption of its own, contributor names are not logins, and SSNs are stored readable inside the file (on-screen masking does not encrypt them).

Reference links such as NavyWriter open a website only when you select them and never send report contents.

## Get Swift NAVFIT

**You need Windows and full desktop Microsoft Access.** The free Access Runtime is not supported.

### Current release: 0.62.0

Download from the [0.62.0 release page](https://github.com/MattMer/swift-navfit/releases/tag/v0.62.0), which lists each file's SHA-256 hash. Get the zip (or email it to your Navy account) and extract it to one folder on the workstation you'll use.

**First run:** in the application file's **Properties**, tick **Unblock**. Open it, choose **OK** on the blocked-content message, then **Enable Content**. [More in the user guide](docs/Swift_NAVFIT_User_Guide.md#22-create-a-new-workspace).

- **Swift_NAVFIT_0.62.0.zip:** everything below plus the user guide.
- **Swift_NAVFIT_0.62.0.accdb:** the application. On first use it makes your data file, `Swift NAVFIT data.accdb`, beside it. Start real work here.
- **Swift_NAVFIT_Demo_0.62.0.accdb** with **Swift_NAVFIT_Demo_data_0.62.0.accdb:** made-up members, reports, and groups for practice. Keep both in the same folder and never put real data in them.

> **Not yet tested:**
> 1. screen readers (NVDA and JAWS);
> 2. a computer without Adobe Acrobat;
> 3. several people on one data file from a mapped network drive.
>
> Printed fit has been checked on paper for the EVAL, FITREP, CHIEFEVAL and summary letter, and on a Navy-managed workstation.
>
> The files are not digitally signed yet, so Access asks you to **Enable Content**.

### First steps

1. Set up your command and your contributor name. Swift asks you to [choose your contributor every time it opens](docs/Contributor_Startup.md).
2. Import your roster or add members, then create a summary group and its reports. **My Work** tracks review.
3. The **?** at the top right of each window opens its help.

### Upgrading from an earlier version

- **From 0.56.0 or later:** open the new application; if it doesn't find your data file, choose **Open an existing data file**. It copies the data file beside itself, then upgrades it.
- **From a single-file workspace (0.49.0 to 0.55.0):** choose **Open an existing data file** on the setup screen and pick your workspace. Swift copies it into a new data file, checks every value, and leaves the old file unchanged.

Never copy a new application over an existing workspace.

## Important limits

- Swift NAVFIT is an independent project, not an official Navy system. It does not replace governing instructions or human review.
- **Local approval and Mark signed are not official submission, signature, or Navy approval.**
- Use one data file per command. Up to 10 people can work at once from a data file on a mapped network drive, each with their own copy of the application and their own contributor name. A OneDrive, SharePoint, Teams or other synced folder does not work for several people: each computer gets its own copy of the data file, and separate copies do not sync with each other.
- Validation covers the checks Swift implements, not every policy. Always run NAVFIT98A validation after export.
- An upgrade copies an old workspace into a new one; it does not merge two populated workspaces.

## Help and documentation

- [User guide (PDF)](docs/Swift_NAVFIT_User_Guide.pdf) and the [online edition](docs/Swift_NAVFIT_User_Guide.md)
- [Choosing your contributor at startup](docs/Contributor_Startup.md)
- [Reviewing duplicate Sailors](docs/Duplicate_Sailor_Review.md)
- [Which PERS-32 reject reasons Swift checks](docs/PERS32_Reject_Coverage.md)
- [Accessibility](docs/Swift_NAVFIT_User_Guide.md#36-accessibility) and the [screen-reader test procedure](docs/Accessibility_Screen_Reader_Test.md)
- Found a problem? [Open an issue](https://github.com/MattMer/swift-navfit/issues/new/choose) using made-up data only. Report security problems privately as described in [SECURITY.md](SECURITY.md).

**Reviewing Swift for your command?** The [security and system description](TECHNICAL_README.md) is for ISSMs, privacy officers and application approvers: personal data held, security controls and residual risks, testing, release process, and the DoDAF, DevSecOps, SBOM and threat-model documents.

## License

Swift NAVFIT is licensed under the [Apache License 2.0](LICENSE): you may use, copy, change and share it, including inside an organization, provided you keep the license and [NOTICE](NOTICE). It comes with no warranty.

Swift NAVFIT is a personal project, built on its author's own time and equipment. Neither the U.S. Navy nor the Department of Defense endorses it. Using it on government systems is a decision for your command and its ISSM.

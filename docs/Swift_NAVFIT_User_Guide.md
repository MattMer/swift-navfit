# Swift NAVFIT User Guide

Version 3.5 | 21 December 2026

For Swift NAVFIT 0.62.0-dev | schema 52

## Draft, review and keep Navy performance evaluations

How to write EVAL, CHIEFEVAL and FITREP reports in Swift NAVFIT, route them for review, and prepare them for signature.

It covers everyday drafting and the coordinator's jobs: setup, rosters, summary groups, backups and upgrades. Each release comes with the newest version.

---

# Contents and how to use this guide

## Contents

| Chapter | Topic | Page |
| --- | --- | --- |
| 1 | Evaluations and Swift NAVFIT in brief | 4 |
| 2 | Set up a workspace | 5 |
| 3 | Find your way around | 6 |
| 4 | Practice in the Demo | 7 |
| 5 | Set up the command's records | 8 |
| 6 | Import reports from NAVFIT98A or PDF | 9 |
| 7 | Plan reports and summary groups | 10 |
| 8 | Write and save a report | 11 |
| 9 | Check a report | 12 |
| 10 | Compare marks across a summary group | 13 |
| 11 | Discuss a report | 14 |
| 12 | Route a report for review | 15 |
| 13 | Use My Work and single reviews | 16 |
| 14 | Produce PDFs and export to NAVFIT98A | 17 |
| 15 | Record signatures and close out a group | 18 |
| 16 | Undo changes and recover work | 19 |
| 17 | Back up, upgrade and maintain | 20 |
| 18 | Troubleshooting | 21 |
| 19 | Glossary | 22 |
| 20 | Index | 23 |
| 21 | About this guide | 24 |

## Who this guide is for

You do not need to know Microsoft Access. If you have never written a Navy evaluation, start with chapter 1, which explains the terms used in the rest of the guide.

Each chapter starts with a **Who** line, so you can skip what is not your job:

| Who | Usually | Chapters |
| --- | --- | --- |
| Everyone | Anyone who uses Swift NAVFIT | 1, 3, 4, 11, 13, 16, 18 |
| Drafter | Writes reports: a division officer, LPO, chief or admin staff | 8, 9 |
| Reviewer | Checks and edits reports in the chain of command | 9, 12, 13 |
| Coordinator | Runs the workspace: the admin officer, YN or LPO who owns the data file | 2, 5, 6, 7, 10, 14, 15, 17 |

These are jobs, not permissions. Swift NAVFIT lets anyone who can open the data file do any of them.

## Before you start

> **Important:** Swift NAVFIT does not sign, approve or submit reports for the Navy. **Local approval**, **Mark signed** and a **Completed** summary group are records inside Swift NAVFIT only. Sign and submit reports through your command's official process.

> **Important:** The data file holds personal information, including SSNs. Keep it, and every backup and export, in a folder your command approves for that information. Swift NAVFIT adds no password or encryption of its own.

> **Important:** Keep one data file for the command, in a folder that is not synced (not OneDrive, SharePoint or Dropbox) and not temporary. A synced or temporary folder can damage the file or lose your work (2.3).

> **Important:** Back up before you import, upgrade or make a large change (17.2).

> **Important:** The Demo holds made-up data. Never put real reports or personal information into it.

## How to read the procedures

- **Bold text** is a button, field or window name as it appears on screen.
- **A > B** means choose A, then B.
- **Result:** what you should see when the procedure has worked.
- **Important:** a step that can lose data or cannot be undone.
- Numbers such as 8.3 point to chapter 8, section 3.

---

# 1. Evaluations and Swift NAVFIT in brief

**Who:** Everyone. Experienced report writers can skip to 1.4.

## 1.1 The three report forms

Navy enlisted members and officers are graded on a performance evaluation report. The governing instruction is BUPERSINST 1610.10H, *Navy Performance Evaluation System*. Which form a member gets depends on their paygrade:

| Form | Swift NAVFIT name | For |
| --- | --- | --- |
| NAVPERS 1616/26 | EVAL | Enlisted members, E-1 to E-6 |
| NAVPERS 1616/27 | CHIEFEVAL | Chief petty officers, E-7 to E-9 |
| NAVPERS 1610/2 | FITREP | Warrant officers and officers, W-2 to O-6 |

Each form is a set of numbered **blocks**. Swift NAVFIT shows the same blocks, with the same numbers and captions, on two pages: **Front Page** and **Back Page**.

## 1.2 What goes in a report

- **Identity and period:** the member's name, rate or rank, SSN, unit (UIC), and the dates the report covers.
- **Occasion:** why the report is written, such as **Periodic** (on the member's regular schedule) or **Detachment of Individual** (when the member leaves).
- **Performance traits:** seven graded areas, each marked 1.0 to 5.0, or **NOB** (not observed). The average of the graded traits is the **ITA**, individual trait average.
- **Comments:** the written narrative, plus command employment (block 28) and primary duties (block 29). An EVAL also has block 44 for qualifications and achievements.
- **Promotion recommendation:** Significant Problems, Progressing, Promotable, Must Promote or Early Promote.
- **Midterm counseling:** the date the member was counseled (blocks 30 and 31).
- **Signatures:** the reporting senior signs. EVALs and CHIEFEVALs also name a rater and senior rater.

## 1.3 Reporting seniors, summary groups and RSCA

The **reporting senior** is the officer who signs the report, usually the commanding officer.

A **summary group** is a set of reports with the same reporting senior, paygrade, report form and ending date (BUPERSINST 1610.10H lists the other details that must match). Reports in a summary group are ranked against each other. BUPERSINST 1610.10H limits how many members of a group can get **Early Promote** (EP) and **Must Promote** (MP).

The **RSCA**, reporting senior cumulative average, is the average of every trait mark a reporting senior has given in one paygrade over their career. Promotion boards compare a member's ITA with the senior's RSCA. The Navy keeps the official RSCA in BUPERS Online (**BOL**). Swift NAVFIT keeps a local copy you enter (5.7), and shows the **PSG RSCA**, the senior's projected RSCA after the summary group you are working on is added.

## 1.4 What Swift NAVFIT does

Swift NAVFIT is a Microsoft Access application. It keeps your command's report drafts, summary groups, members, reporting seniors, reviews, messages and history in one **data file** on your computer or network. It lets you:

- write reports with live checks against BUPERSINST 1610.10H,
- compare marks across a summary group and see the PSG RSCA,
- route reports through the chain of command for review,
- create PDFs on the official forms and export summary groups to NAVFIT98A, the Navy's report program,
- keep the signed copy and its history.

It works without the internet. It sends no data anywhere. Reference links open a web page only when you choose them, and they carry nothing from your reports.

## 1.5 What Swift NAVFIT does not do

- It does not sign or submit reports, or approve them for the Navy.
- It does not connect to BOL, NAVFIT98A, eNavFit or e-mail.
- It does not check every rule in BUPERSINST 1610.10H. A report with no findings is not a guarantee.
- It does not prove who someone is. Choosing your name as the **contributor** records who did what; it is not a login.

## 1.6 Who does what

| Job | Does in Swift NAVFIT |
| --- | --- |
| Coordinator | Owns the data file and its backups. Keeps members, reporting seniors, summary groups and contributors up to date. |
| Drafter | Writes and saves reports, fixes findings, posts messages. |
| Route requester | Starts a review route, edits reports sent back, pulls reports back, restarts or cancels routes. |
| Reviewer | Edits a report while holding it, then forwards it or sends it back. |
| Final reviewer | Records local approval after the last route step. |
| Reporting-senior administrator | Keeps reporting-senior details and RSCA history. |

One person can do several jobs.

## 1.7 Protecting the data

- The data file takes its folder's Windows permissions, unless it has its own.
- Protect backups, PDFs and NAVFIT98A exports the same way as the data file.

---

# 2. Set up a workspace

**Who:** Coordinator. Everyone else can skip to chapter 3.

## 2.1 What you need

- Windows with the full desktop version of Microsoft Access. The free Access Runtime does not work.
- Permission to run the application's code (VBA). Your organization's Access trust settings control this.
- A folder your command approves for personal information, that is not synced and that you can write to.

A release has these files:

| File | What it is |
| --- | --- |
| `Swift_NAVFIT_<version>.zip` | The three files below and this guide in one download. Save everything in it to one folder. |
| `Swift_NAVFIT_<version>.accdb` | The **application**. Open it to work. The first time, it makes your data file. |
| `Swift_NAVFIT_Demo_<version>.accdb` | The **Demo** application, for practice. |
| `Swift_NAVFIT_Demo_data_<version>.accdb` | The Demo's data file, with made-up data. Keep it in the same folder as the Demo application. |

Your workspace's **data file** holds your data, not the program. Open it through the application. Opened directly, it shows a notice pointing you to the application.

## 2.2 Create a new workspace

Windows blocks code in files downloaded or e-mailed, so steps 1 to 3 unblock it.

1. Extract the zip to your approved folder. Right-click `Swift_NAVFIT_<version>.accdb`, choose **Properties**, tick **Unblock** and choose **OK**. Do the same for the Demo files if you use them.
2. Open `Swift_NAVFIT_<version>.accdb`. If Access says the active content is blocked, choose **OK**.
3. In the yellow security bar, choose **Enable Content**. If there is no yellow bar, close Access, check that the file is unblocked, and open it again. If it is still blocked, ask IT to trust the folder.
4. The **New data file** line shows where your data goes: `Swift NAVFIT data.accdb`, in the same folder. To use another folder, choose **Change folder...**.
5. Type the command name and your name.
6. Type the command's **UIC** (unit identification code, up to 5 letters and digits), if you have it. New reports start with it in their UIC block.
7. Choose **Create workspace**.
8. Make a backup (17.2) before you enter or import much data.

**Result:** **Overview** opens with no reports. You can later replace the application with a newer version without moving the data file.

To change the command name or UIC later, choose **Settings & Help > Command name and UIC**, change it and choose **Save**. Reports already written keep their UIC.

## 2.3 Startup warnings

The setup and contributor screens show a yellow warning when the file is somewhere that puts your work at risk.

| Warning | What it means | What to do |
| --- | --- | --- |
| Open from a temporary folder | It was opened from a zip file or e-mail attachment. Windows can delete it, with your work. | Exit. Save the file to your approved folder and open it there. |
| In a folder a sync service uploads | OneDrive, SharePoint, Teams or Dropbox can damage an open Access file or make conflicting copies. Each computer gets its own copy, so people sharing a synced folder never see each other's work. | Move the application and data file to a folder that is not synced. For several people, keep the data file on a mapped network drive (2.5). |
| Read-only | Nothing can be saved. | Copy the files to a folder you can write to. |
| Your name is already in use on another computer | The contributor you chose is working on another computer. | Choose your own name, so your work and theirs stay apart (3.1). |
| Another copy of this data file is beside it | A sync service made a copy because the file changed in two places. Work saved in the copy is not in your file. | Ask whoever made the copy before you delete it. |

A mapped network drive or server folder is not flagged. When others have the data file open, startup also shows an **Also open** line with how many people, each person's name and computer. That is normal when several people share the file (2.5).

## 2.4 When Swift NAVFIT cannot find its data file

If the data file is missing, moved, renamed or on a drive that is not connected, a window titled **Swift NAVFIT data file** opens and says why. Choose one:

- **Find the data file...** to pick it (or a different one).
- **Create a new data file...** to make a new, empty one in a folder you pick and go to setup. The old file is not changed if it turns up later.
- **Close Swift NAVFIT**.

If you move the application and data file together into another folder, the application finds the data file beside it by itself.

The first-run setup screen has two more buttons, for an application that has no workspace yet:

- **Open an existing data file** links the application to a data file you pick.
- **Restore a backup or import...** makes a new data file and imports a backup or an earlier workspace into it (17.2, 17.3).

These buttons never relink an application that already has a workspace.

## 2.5 Several people on one data file

Up to 10 people can work in one data file at the same time.

1. Put the data file in a shared folder on a mapped network drive (a Windows file share, such as `S:\Admin\Evals`) that everyone can write to.
2. Each person saves their own copy of the application on their own computer, opens it and chooses **Open an existing data file** to pick the shared data file.
3. Each person chooses their own name as the contributor (3.1). If two computers use the same name, Overview says so.
4. Everyone uses the same version of Swift NAVFIT.

> **Important:** A Teams, SharePoint or OneDrive folder synced to each computer does not work. Each computer gets its own copy of the data file, the copies never meet, and the sync can damage the file. Swift NAVFIT warns about a synced folder (2.3). Keep the shared data file on a mapped network drive.

**While you share:**

- **Overview** names who else has the data file open, and their computer.
- If you open a report someone else has open, the editor says who.
- If someone else saved the same report or record after you opened it, your save is refused and your entries are kept. Reopen the report to see their change, then make yours again (16.2).
- If two saves happen at the same moment, the later one waits its turn: usually a few seconds, up to about 15 seconds when many people save at once. If it still cannot save, Swift NAVFIT says someone else was saving and keeps your entries; save again.
- When you close Swift NAVFIT, your name leaves the Overview list at once. After a crash it leaves within 3 minutes.

**Upgrade a shared data file:**

1. The coordinator makes a backup (17.2) and gives everyone the new application.
2. Everyone closes Swift NAVFIT. An upgrade is refused while anyone else has the data file open, and the message names who.
3. The first person to open the new version upgrades the data file (17.4).
4. Everyone else then opens the new version. An older copy of the application cannot open the upgraded data file; its message names the version to get from the coordinator.

**Coordinator duties:**

- Make backups on the command's schedule (17.1, 17.2). A backup can be made while others work. If they save during the copy, Swift NAVFIT tries again; if the copy still cannot be checked, it deletes the copy and asks you to try again later. No unchecked backup is left behind.
- Once a month, when nobody else is connected, choose **Settings & Help > Compact data file...** (17.7).
- Keep the contributor list current, one name per person (3.1).

## 2.6 Continue from an older Swift NAVFIT workspace

Workspaces from release 0.49.0 to 0.55.0 are a single file. To carry one forward:

1. Open a newly downloaded application. Do not overwrite the old file with it.
2. On the setup screen, choose **Open an existing data file** and pick the old workspace.
3. Choose **OK**. Swift NAVFIT makes a new data file beside the old one and brings the workspace in. The old file is only read.

**Result:** a new file named `<old file name> data.accdb` is in the same folder, every row and field has been checked, and contributor choice opens. If the import fails, the new data file stays empty and Swift NAVFIT says so; try again from **Settings & Help** (17.3).

A data file from 0.56.0 or later is upgraded in place (17.4).

---

# 3. Find your way around

**Who:** Everyone.

## 3.1 Choose who you are

Swift NAVFIT records your name as the **contributor** on everything you save, post or decide. Check it before you work.

1. Close any open report.
2. Choose **Resources > Contributors**.
3. Double-click your name, or select it and choose **Switch contributor**.

**Result:** your name is shown on **My Work** and in the message box caption.

Do not switch to someone else's name to act for them.

**Add a contributor (Coordinator).** Type a name in **New contributor name** and choose **Add contributor**. Or choose **Add from directory...** and pick a command member; the contributor is then named like *LCDR JONES, PAUL A* and linked to that member.

> **Important:** Deleting a contributor removes them from every review route template and active route, and cancels review requests assigned to them. If they held a report, the next reviewer now holds it. Their name stays on everything they already did. You cannot delete the active contributor.

To delete a contributor, select them and choose **Delete contributor...** (Swift NAVFIT asks first). Adding the same name again brings their profile back.

## 3.2 Main destinations

The buttons on the left take you to:

| Destination | Use it to |
| --- | --- |
| **Overview** | See workspace status, reports due, recent reports and work to recover. |
| **Reports** | Find, create, open, import, archive and duplicate reports. |
| **Summary groups** | Build groups, set shared values, compare marks and close out. |
| **My Work** | See reviews you hold, counseling due, departures and report messages. |
| **Resources** | Keep the member directory, reporting seniors, ISICs, contributors, writing aids and review route templates. |
| **Settings & Help** | Help, backups, imports, recovery, operation history and version information. |

The menu at the left stays on the pages opened from these sections, such as the member directory, imports and backups, with the section you are in marked.

The **?** at the top right of each window opens help for that window.

## 3.3 The report editor

| Area | What is there |
| --- | --- |
| Header | Member, report form, period, summary group, ITA, group average and review status. **Previous report** and **Next report** step through the summary group. The button for the report's next step, such as **Mark signed...** or **Forward** (with **Send back**), and **Tools**. |
| Tools | **Preview**, **Create PDF**, **Report tools**, **History**, **Block guide** (Shift+F1) and **EVALMAN** (F1), plus **Mark signed...** and **Review steps...** when they are not the header button. Alt+T opens it. |
| Page buttons | **Front Page** and **Back Page**. The Back Page is in sections that follow the printed blocks. On the Front Page, **Reporting senior record** and **Fill from senior record** are beside them. |
| Report tools | **Notes and replies**, **Review steps**, **Validation checks** and **Trait calculations**. |
| Action area | One status line (save, recovery checkpoint, pending changes and issues), then **Discard unsaved changes...** (at the left, asks first; available when something is unsaved), **Validation issues**, **Back to reports** and **Save draft**. |

## 3.4 Find reports and save filter sets

In **Reports**, type in the search box. Words can be in any order: `Jamie Taylor` finds `TAYLOR, JAMIE`. You can leave out apostrophes and hyphens.

To find reports by date, fill in **Period overlaps from** and **Through**. Reports that overlap the range are listed. Leave either box blank for an open-ended range.

To keep a set of filters:

1. Set the search, dates, group, report type, review status, rank/rate and archive filters.
2. Choose **Save filter** and type a name.
3. Later, pick it in **Saved filter**.

**Clear filters** resets the list without deleting saved sets. **Delete filter** deletes the saved set chosen in **Saved filter**. Saved sets belong to your contributor.

If a report seems to be missing, choose **Clear filters** and check the archive filter.

## 3.5 Colors and disabled buttons

Color always comes with text: read the label and status line as well. A gray field matches its member or reporting-senior record; it can still be edited. A disabled button usually means one of these: the wrong contributor is active, someone else holds the report, the report is archived or locally approved, or it has unsaved changes.

## 3.6 Accessibility

Swift NAVFIT is built to meet Section 508 (WCAG 2.0 Level AA) for desktop software.

**Keyboard.** Everything works with the standard Windows and Access keys. On report pages, Tab follows the form's block order. Swift NAVFIT adds:

| Key | Does |
| --- | --- |
| F7 | Check spelling in a narrative block. |
| F1 | Open EVALMAN at the block you are in. |
| Shift+F1 | Open the Block guide, which follows the field you are in. |

**Screen readers.** Each field announces its label: the official block caption on report pages. Fields without a visible label announce a name, such as "Trait 33" or "E5 RSCA".

**Color and contrast.** Text has at least 4.5:1 contrast. With a Windows contrast theme on (**Settings > Accessibility > Contrast themes**), Swift NAVFIT uses the theme's colors; reopen any window that was already open.

**Magnification.** Swift NAVFIT's text does not follow the Windows text-size setting. Use Windows Magnifier instead.

**Known limits.** Testing with the NVDA and JAWS screen readers is not finished. PDFs reproduce the official forms and are not tagged for screen readers.

Report accessibility problems through **Settings & Help > Support and limitations**. Say which window, which field and which assistive technology.

---

# 4. Practice in the Demo

**Who:** Everyone. Takes about 20 minutes.

The Demo is a separate application with made-up members, reports, groups and reviews. Use it to learn before you touch real reports.

1. Save the Demo application and Demo data file together in one new folder.
2. Open the Demo application and choose a contributor.
3. Choose **Summary groups** and open **DEMO - Clean reports (0 report issues)**.
4. Look at the members, their ITAs, their prior ITAs and the PSG RSCA.
5. Click a member's name to open their report.
6. Look at **Front Page** and **Back Page**.
7. Choose **Tools > Report tools > Validation checks**. Then choose **Validation issues** and move the window beside the report.
8. Choose **Tools > Report tools > Notes and replies**, type a message and choose **Post message**.
9. Choose **Back to reports**, then **Summary groups**, and open **DEMO - Practice corrections (3 report issues)**.
10. Open a report with findings. Choose a finding, choose **Go to affected report block**, fix the value and choose **Save draft**.
11. Choose **History** and look at the saved revision.
12. Choose **My Work** and look at the sample reviews.

> **Important:** Never put real data into the Demo. To start over, save a fresh copy of the two Demo files.

---

# 5. Set up the command's records

**Who:** Coordinator.

Reports draw names, rates, units and reporting-senior details from these records, so set them up before you write reports.

## 5.1 Add and edit members

1. Choose **Resources > Command member directory**.
2. Choose **Add member**, or select a member and choose **Edit selected member**.
3. Fill in the member's name, rank/rate, SSN, UIC and the other fields you have. Drop-down lists offer values already in your directory, plus the known values for rank/rate, state and E/O; you can type one that is not listed.
4. Fill in **Date reported** (block 9), the date the member reported aboard. Leave it blank if you do not know it; rosters do not carry it.
5. If the member has left the command, tick **Departed on** and fill in the detachment date. It starts at today's date.
6. Choose **Save member profile**.

The directory hides departed members once their detachment date has passed. Tick **Show departed Sailors** above the list to see them. Ticking **Departed on** confirms the member's departure, the same as **Confirm departure** in **My Work > Departures** (5.3). Clearing it dismisses the departure.

**Result:** the profile window says how many of the member's open reports it updated, and which it did not.

Saving a changed profile updates the name, rank/rate, SSN, UIC, designator and date reported in the member's draft reports. It does not change signed or locally approved reports, reports under review, a report open in the editor, or a report whose rank/rate no longer fits its summary group's paygrade. Change those in the report itself.

![A member profile, with Date reported (block 9) beside the rank/rate and SSN.](images/member-editor.png)

## 5.2 Import a roster

Swift NAVFIT reads two roster formats: an NRRM RUAD export (CSV) and an MNA roster workbook (.xlsx).

1. Choose **Resources > Command member directory > Import / refresh roster...**.
2. Choose **Choose roster file** and pick the file. Its rows are matched to members at once. For an MNA workbook, check the date, UIC and point of contact in the status line.
3. Tick **Complete roster: flag missing members as departing** only if the file is the full roster (see below).
4. Check the rows. **Show only rows that need attention** is ticked when any row does.
5. Choose **Preview roster changes**.
6. Choose **Apply roster changes**. Rows that need your choice are skipped; the status line says how many.

**Result:** profiles are added or updated, and the import is kept as a dated snapshot.

Each row's **Result**:

| Result | Meaning |
|---|---|
| Update | The matched member's profile changes. **Changes** lists the fields. |
| No change | The matched member's profile already has the roster's values. |
| New Sailor | No member has this name; a new profile is created. |
| Needs your choice | Several members could be this Sailor, the name is already used, two rows update one member, or the name is blank or too long. Pick a member under **Matched member**, or choose an action. Apply skips the row until you do. |
| Needs your choice: same Sailor? | No member has this name, but a member missing from this roster has the same surname and first initial: maybe a name change. **Matched member** lists them first. Pick them if it is the same Sailor; choose **Create new** if not. |
| Check name | The roster name differs from the matched profile's names and the match was not by DoD ID. It may be a name change or the wrong member. |
| Skipped | The row changes nothing. A skipped row for a known member still counts them as on the roster. |
| Vacant billet | No one is created. |

Select a row to see what happens to it: how it was matched, each field that changes, and below that all of the row's roster fields. To pick a different member, choose one under **Matched member**.

- **Your edits.** A value you changed on a profile is replaced by the roster's value while **Replace my edits with roster values** is ticked; clear it to keep yours. The details say which. Clear **Update rank/rate from the roster** to keep the profile's rank/rate. The display name, report name and SSN never change. A blank roster cell never clears a value.
- **Complete roster.** When ticked, anyone missing since the last complete roster for the same UICs is flagged as departing. Members a skipped row that needs your choice could be are not flagged. Leave it clear for a partial or filtered export. A roster dated before the last complete roster cannot be marked complete.
- **PRD.** A member whose PRD (projected rotation date) is within 90 days is also flagged as departing.
- **MNA rows** carry the DoD ID, so a member whose name changed is still matched. MNA does not list officer ranks; an officer's rank comes from their latest report, or enter it on the profile.
- **Match again** matches rows you have not chosen an action for, for example after adding a member.

Swift NAVFIT never deletes or archives anyone because of a roster.

![A roster just loaded: each row's result, the member it matched and what changes, with the selected row's details beside its action.](images/roster-import.png)

## 5.3 Handle departures

1. Choose **My Work > Departures**.
2. Select a member.
3. Either fill in **Detachment date** and choose **Confirm departure**, or fill in **Departure reason** and choose **Dismiss (still aboard)**.

The list shows departures waiting for a decision. Tick **Also show confirmed, dismissed and returned departures** to see the rest, for example to correct a detachment date.

A member who appears again on a later complete roster is marked returned. Flagged and confirmed departures show in **Reports due** as detachment reports (7.1); dismissed ones do not.

![My Work > Departures: members flagged by PRD or by absence from a complete roster, with Confirm and Dismiss.](images/my-work-departures.png)

## 5.4 Merge duplicate Sailors

The same Sailor can end up with two profiles, for example when a roster spells a name differently.

1. Choose **Resources > Command member directory > Possible duplicate Sailors...**.
2. Select a pair. The list is strongest match first:

| Match | Why |
| --- | --- |
| Likely | The same SSN or DoD ID |
| Probable | The same name in report format (LAST, FIRST MI) |
| Possible | The same surname and first initial |

3. Check the two members. The suggested survivor is on the right.
4. Choose **Preview identities and all affected links** and check them.
5. Type a reason. Do not include SSNs or DoD IDs.
6. Choose **Apply merge**, or **Not the same Sailor** if they are different people.

**Result:** the original's reports, prior evaluations, counseling and roster history move to the survivor, and the original is archived.

> **Note:** To undo a merge, select it in the merge history. To list a pair you marked "Not the same Sailor" again, tick **Show pairs marked as different Sailors**, select it and choose **List again**. For a Sailor whose name changed, pick the two members yourself instead of a listed pair.

Profiles with different SSNs or DoD IDs are never listed.

## 5.5 Record prior evaluations

Prior evaluations let Swift NAVFIT show each member's previous ITA and promotion recommendation beside the new marks.

1. Choose **Resources > Command member directory** and select the member.
2. Choose **Written reports and prior evaluations for selected member**.
3. Choose **Record prior evaluation**.
4. Enter the prior report's dates, form, traits and promotion recommendation exactly as on the signed report.
5. Choose **Save prior evaluation**.

If a prior value is wrong, fix the prior evaluation here.

**Continuity.** The history lists the member's reports by date. A break between one report's end and the next one's start shows as a **Possible gap** row, and the line below the list counts them. Prior evaluations do not record Regular or Concurrent, so check each gap against the member's Continuity page in BOL. Regular reports written in Swift that overlap show as **Overlap**.

## 5.6 Track midterm counseling

BUPERSINST 1610.10H chapter 18 sets a counseling month for each paygrade. A new schedule starts 1 January 2027. Swift NAVFIT uses the member's rank/rate to show who is due.

1. Choose **My Work > Counseling**. It lists members who are overdue, due this month, due within 60 days, or whose worksheet needs a final disposition. Tick **Show every active member** to see everyone.
2. Select a member and choose **Record counseling for selected member**. (Or open the member's history and choose **Record counseling**.)
3. Enter the date.
4. Choose the outcome. For **Completed**, enter the counselor exactly as block 31 will show it. For **Not performed**, pick a reason such as TEMADD or ILLNESS, or type one.
5. Choose **Save counseling record**.

**Result:** the session is in the member's history, and blocks 30 and 31 of their next report start with it.

- A session held earlier or later than the scheduled month still counts for that cycle.
- To remove a record entered in error, open the member's history (**Resources > Command member directory > Written reports and prior evaluations for selected member**), select it and choose **Archive selected counseling**. To bring it back, select **Archived counseling** there, select it and choose **Restore selected counseling**.
- The signed counseling worksheet stays on paper. After the member's Detachment of Individual report, record whether the worksheet was **Given to member** or **Destroyed**.
- Master chiefs, CWO5s and LDO captains have no Regular periodic report since 3 June 2026 (NAVADMIN 132/26), so they are never shown as due. An LDO captain is recognized by a designator starting with 6, from the roster or, without one, the latest linked FITREP.

Members without a rank/rate are not scheduled. Enter it in the member directory.

## 5.7 Add reporting seniors and RSCA history

1. Choose **Resources > Reporting seniors and RSCA history**.
2. Choose **New reporting senior**.
3. Search the member directory, select the officer and choose **Use selected member**. To type everything yourself, choose **Enter details by hand**.
4. Enter the title (for example, CO) and any address, phone and e-mail.
5. Choose **Save record details**. Nothing is saved before this.
6. Choose **RSCA history**.
7. For each paygrade the senior has graded, enter the RSCA, the number of **previous graded traits** (traits, not reports) and the **As of** date you pulled it from BOL. Leave other rows blank.
8. Choose **Save RSCA table**.

**Result:** the record is listed with its grade, designator, title and UIC, and the **Source** column shows where each RSCA came from.

- The address, phone and e-mail print on the summary letter. The e-mail is not on the report forms.
- If the senior's directory profile changes (after a promotion, for example), the **Reporting senior details** page says so. Choose **Update from directory**, then save. **Change member** links a different member; **Unlink** removes the link and keeps the typed values.
- Changing a senior record does not change saved reports. To copy the details into a group's reports, use **Apply reporting senior details to reports** (10.4).
- **Export RSCA history** saves an Excel workbook of the senior's record, to take to the next command. For each paygrade it lists the BOL baseline and its date, every report counted through a completed summary group (name, rank/rate and ITA), reports in groups not yet completed (listed but not counted), and the RSCA calculation at the bottom. It holds names and ITAs, so store it as personnel information.
- **View RSCA history** shows, for one paygrade, the BOL value you entered and each summary group completed since. Entries before the latest BOL value are marked **Earlier**. Select a group and choose **Open selected group** to go to it.
- An RSCA from BOL is rounded, so the total Swift NAVFIT works out from it is an estimate.

## 5.8 Keep the ISIC list

The summary letter is addressed through the ISIC (immediate superior in command).

1. Choose **Resources > ISICs for summary letters**.
2. Add an ISIC: a name, its UIC and its address as it should print (up to four lines). Put the command's title on the first line.

The name is only how the ISIC appears in lists. Deleting one removes it from new choices only.

## 5.9 Set up review route templates

A route template is an ordered list of reviewers, such as division officer, department head, XO.

1. Choose **Resources > Review route templates**.
2. Choose **Add reviewer** for each reviewer, in order.
3. Choose **Create route template**.

**Delete template...** removes it from future use. Reports already under review keep their reviewers.

---

# 6. Import reports from NAVFIT98A or PDF

**Who:** Coordinator or Drafter.

> **Important:** Back up before a large import (17.2).

## 6.1 Import from a NAVFIT98A database

1. Choose **Reports > Import reports...**.
2. Choose **Choose NAVFIT database - groups and reports**.
3. Pick the NAVFIT98A database file.
4. Check the reports and groups it lists. Select the ones you want, or **Select all**.
5. Check the preview, then apply it.
6. Open each imported report and check the names, periods, traits and comments.

**Result:** the reports are drafts in Swift NAVFIT. Values Swift NAVFIT does not use are kept and go back out on export.

## 6.2 Import a filled PDF form

Swift NAVFIT reads the May 2025 fillable NAVPERS EVAL, CHIEFEVAL and FITREP forms. It does not need Acrobat or the internet.

1. Close the report you want to fill, if it is open.
2. Choose **Reports > Import reports... > Choose structured PDF - supported field mappings**.
3. Choose **Choose PDF** and pick the file.
4. To make a new draft, leave the target blank. To fill an existing draft, pick it, then choose **Fill empty fields** or **Replace mapped values**.
5. Choose **Preview import** and check every before-and-after value.
6. Choose **Apply import**.
7. Choose **Open imported report** and check it, especially SSNs and leading zeros.

**Result:** the report shows the PDF's values, and its History has a **Before PDF import** checkpoint.

- A blank PDF field never clears a value.
- A scanned PDF, or one saved through **Print to PDF**, has no form data left. Fill the form in Adobe Acrobat or Reader and use **File > Save**.
- Password-protected files are refused.
- If something goes wrong on another computer, choose **Check PDF extraction on this computer**.
- To undo an import, see 16.3.

---

# 7. Plan reports and summary groups

**Who:** Coordinator.

## 7.1 See which reports are due

**Overview > Reports due** lists the reports the command owes:

- **Periodic** reports, from each active member's paygrade calendar (BUPERSINST 1610.10H tables 1 and 1A), from 90 days before until 90 days after the due date.
- **Detachment** reports, for members flagged as departing and not dismissed (5.2, 5.3): at the confirmed detachment date, or at the expected date, such as the PRD, until it is confirmed.

A row clears when a matching Regular draft exists: one ending on the due date, or within 30 days of a detachment date. A Concurrent-only report does not count. No periodic report is listed after a member's confirmed detachment date.

Members with no rank/rate are counted below the list. So are cross-assigned out (CAO) members: the roster names your unit as their TRUIC but another unit as their UMUIC, whose reporting senior writes their reports. They are left out of the list. Cross-assigned in and IAP members stay in. The list does not decide whether a report is required.

To act on rows:

- **Create draft** makes the report for one member: the right form, ending on the due date and starting the day after their last report. It opens in the editor.
- **Create drafts and a group** makes drafts for several rows (select with Ctrl+click or Shift+click) and a summary group for them. A window shows the group's name, report type, paygrade and reporting senior, filled in from the selected Sailors, and lists the drafts it will create. Change the name or pick the senior, then choose **Create group and drafts**. Rows with different report types, paygrades or due dates make one group each, and their windows open one after another. If one row cannot be made, none in that group are, and the message says which row.
- **Dismiss...** asks why the report is not required, for example when a detachment report is not needed. A reason is needed.
- **Departures to confirm (N)**, beside the **Reports due** heading, opens **My Work > Departures**.

![Overview: recent reports and the Reports due list, and its actions.](images/overview-reports-due.png)

## 7.2 Create a summary group

1. Choose **Summary groups > Create summary group**.
2. Type the **Summary group name**, and choose the **Report type** and **Member paygrade**.
3. Choose the **Reporting senior** if you know it. You can leave it blank and choose one later with **Reporting senior...** (10.4).
4. Choose **Create group**.

A group created with a reporting senior uses the senior's latest RSCA history for that paygrade, and its new drafts start with the senior's details.

**Result:** the group opens on its **Members** page with no members.

## 7.3 Add reports to a group

**Choose the Sailors in the group:**

1. In the group, choose **Choose members**. The list shows command members of the group's paygrade. Members whose report is already in the group are selected. Tick **Show all command members** to list every paygrade. Archived and departed members are not listed.
2. Select the Sailors who should have a report in this group (Ctrl+click or Shift+click for several). Clear a Sailor to take their report out of the group; the report itself is kept.
3. Check **New reports from** and **New reports to**. They start at the group's period.
4. Choose **Save group members**.

Each newly selected Sailor gets a new draft for that period, with the group's starting values. A Sailor who already has a draft of this report type ending on the **To** date, outside any group, joins with that draft instead. A member of another paygrade cannot join, and a member with no official report name needs one in their profile first (5.1).

**An existing report not linked to a member:** select it in **Reports** and choose **Move to group...**.

**A new report for one member:**

1. In the group, choose **New report in this group**.
2. Under **Existing member**, choose a member, or fill in **Add manually**.
3. Check the dates in **14. From** and **15. To**.
4. Choose **Create report**.

**New reports for many members:**

1. Choose **Resources > Command member directory > Create reports for members...**.
2. Choose the summary group and the report dates.
3. Filter by rank/rate (for example, E6 or YN1) and tick the members.
4. Choose **Preview new reports** and check names, forms, dates and group.
5. Choose **Create new reports**.

If you change the filter or selection, preview again. Creating reports in bulk does not check that each member is due a report.

**Move a report from inside it:** in the report's summary group box, choose a group marked *(move here)* and confirm. Save a new report before you move it.

![Choose group members: command members at the group's paygrade, with the members already in the group selected, and the dates for new reports.](images/choose-group-members.png)

## 7.4 Set shared values (defaults)

Defaults fill blocks that are the same for everyone in the group: blocks 5 to 21 and block 28. Blocks 22 to 27 and 48 come from the group's reporting senior. Block 29 is written for each Sailor.

> **Important:** A default does not just fill blanks. It replaces that block in every active report in the group, including values someone typed, and returns locally approved reports to editing. A **global** default does this in every active group.

1. In the group, choose **Defaults**. (For all groups, choose **Summary groups > Edit defaults for all groups**.)
2. Change one block and choose **Save**.
3. Confirm. The confirmation lists the reports that will change.

**Result:** the block is saved in every listed report and in new reports created in the group. Signed and archived reports are skipped. If anything fails, nothing changes.

To reset reports that no longer match a default, enter the default again.

**Update from records...** pulls current values from member profiles and the reporting-senior record into the group's drafts. Check the field list before you confirm. Locally approved reports return to In-Work.

## 7.5 Read the summary group list

| Column | Meaning |
| --- | --- |
| Reports | How many reports are in the group. |
| Status | Local tracking: Initialized, In-Work, Ready for Signature, Completed (15.4). |
| Closeout date | The reports' ending date. **Mixed** means different dates; **Incomplete** means some are missing. |

**Ending year** shows the groups whose reports end in that calendar year. A group with mixed ending dates shows under each of its years. An empty group shows under the year of its default ending date.

Archiving a group hides it but keeps its reports. To find it again, change the archive filter, select it and choose **Unarchive**.

---

# 8. Write and save a report

**Who:** Drafter.

## 8.1 Create a draft

1. Choose **Reports > New report**.
2. Choose **E1-E6 EVAL**, **Chief EVAL** or **FITREP**.
3. Choose the member from the directory, or type their details.
4. Check the member, form, period and summary group in the header.
5. Fill in **Front Page**, then **Back Page**.
6. Choose **Save draft**.

**Result:** the status says the revision was saved.

You can save an incomplete draft. Saving does not validate the report (chapter 9).

![An EVAL Front Page: blocks 1 to 31 in the printed form's rows, with the ITA, group average and next action above and the save status below.](images/report-editor.png)

## 8.2 Fill in the Front Page

Fields are laid out in the printed form's rows: blocks 5 to 9, 10 to 15 and 16 to 21 each share a row. All seven traits are on the Front Page here, though some print on the back.

- **Gray fields** match the member or reporting-senior record. Hover for the source. You can still change them.
- **Block 16, Not Observed (NOB):** ticking it sets all seven traits and the promotion recommendation to NOB. Clearing it before you save puts the marks back.
- **Block 20:** on an EVAL or FITREP, the physical readiness code only. On a CHIEFEVAL, the PFA month and result. Type the month as MM/YY, or choose **Pick...** and any day in that month.
- **Block 21** (billet subcategory) is a list.
- **Check boxes** start blank. A box never clicked is saved as not answered; a cleared box is saved as No.
- **Blocks 30 and 31 (counseling):** type a date as YYYY-MM-DD, **NOT REQ** or **NOT PERF**, or choose **Calendar**. NOT PERF needs a reason in block 31. If a counseling session is recorded (5.6), these start filled in.
- **Rater, senior rater, counselor:** choose **31. Counselor...**, or double-click the field, to pick from the member directory. The rater and senior rater become **LAST, F M, RANK** (28 characters at most) and the counselor **LAST, F M** (20 at most). A name too long is cut to the last name; if that still does not fit, type it yourself.
- **Counseling record differs:** if blocks 30 and 31 do not match the recorded session, **Validation checks** shows a finding. Select it and choose **Use recorded counseling in blocks 30-31**.

When you save, names and rates are put in NAVFIT98A's format: capitals, and the member's name as **LAST, FIRST MI SUFFIX** (*john q smith jr* becomes *SMITH, JOHN Q JR*). The reporting senior's name becomes **LAST, F M**. For a last name of more than one word, type a comma after it: *VAN DER BERG, ANNA*.

![Filling the rater from the member directory.](images/member-picker.png)

![A CHIEFEVAL Front Page held for review: Forward and Send back are available, block 20 is the date and result, and each trait has three comment boxes.](images/report-editor-chief.png)

## 8.3 Write the comments

The comments box uses the same font, size and width as the PDF, so text wraps on screen where it will on paper: Courier New on an EVAL, Times New Roman on a FITREP or CHIEFEVAL. Text is 12 point and changes to 10 point when it no longer fits.

The line meter under the box shows how many lines NAVFIT98A will print, for example **14 of 18 lines in NAVFIT98A**, and the room left in Swift NAVFIT's PDF.

| Block | EVAL and FITREP | CHIEFEVAL |
| --- | --- | --- |
| Comments | 18 lines | 6 lines |
| Block 28, command employment | 3 lines | 3 lines |
| Block 29, primary duties | 4 lines | 4 lines |
| Each performance comment | not used | 2 lines |

| Meter shows | Meaning |
| --- | --- |
| *N* of *M* lines | The comments fit. |
| Amber, "last line" | The block is full. |
| Red, "2 lines over its limit" | NAVFIT98A will cut off the extra text when it prints. Shorten it. |
| "last line holds one word" | Cutting a few words would save a line. |
| "Line count unavailable (no printer)" | Microsoft Print to PDF is turned off on this computer. Ask IT to turn it on (18.1). |

In Swift NAVFIT's PDF, text that does not fit continues on an added **additional text** page. Hover over the meter to see the comments measured on that PDF. Check the final print in NAVFIT98A.

**Block 44 (EVAL only)** lists courses, degrees, qualifications, awards and community involvement during the period. It prints in two lines; longer text goes on an added page. FITREPs and CHIEFEVALs have no block 44; put qualifications in the comments. NAVFIT98A imports and exports carry block 44. A report whose block 44 was brought back from an earlier NAVFIT98A import shows **Block 44 restored from NAVFIT98A** in its History.

**Block 42 (CHIEFEVAL only)** is the member's summary ranking in the summary group: 1 for the top. Pick it in the editor, which shows each rank as *N* of the group size, or in the **Rank** column of the group's **Members** table. Picking a rank another member holds moves that member, and each one below, down one place. The PDF prints it as *N* of the group total. NAVFIT98A imports and exports carry block 42. Two members with the same rank, or a rank above the group size, show a finding. A report whose block 42 was brought back from an earlier NAVFIT98A import shows **Block 42 restored from NAVFIT98A** in its History.

## 8.4 Use writing aids

**Snippets.** Click in the narrative block where the text belongs, choose **Insert narrative snippet**, select a snippet and choose **Append to open draft**. Replace any bracketed capitals, such as `[MEASURABLE RESULT]`; until you do, the report shows an Information finding.

**NavyWriter examples.** **Resources > NavyWriter examples catalog** opens examples from an outside site when you choose them.

**EVALMAN.** **Resources > EVALMAN (BUPERSINST 1610.10H)** holds the whole instruction as text, through CH-4 (22 Oct 2026), offline: the change transmittals, the basic instruction, both enclosures, all 19 chapters with every block, and the exhibits and tables. Choose a section under **Contents**, or type words or a "phrase in quotes" and choose **Find**. Results list each section with its number of matches; **Next match** and **Previous match** step through them, highlighted. The official PDF remains the authoritative copy.

In a report, press **F1** in a field, or choose **Tools > EVALMAN**, to open the instructions for that block. In **Validation issues**, select a finding and choose **EVALMAN** to open the paragraph it cites.

**Block guide.** Choose **Tools > Block guide**, or press **Shift+F1** in a field, to open a small window you can leave open beside the report. As you click or tab into a field, it shows:

- the block's name and number on this report type, such as block 41 for FITREP comments
- the field's current findings, as they change
- one or two sample entries, for fields you type into. Check boxes and fixed lists have none. Sample names, units and numbers are invented; an entry marked *EVALMAN's example* is quoted from the instruction
- the block's EVALMAN instruction, followed by its rules for this kind of report: Concurrent, Operational Commander, Not Observed or Inactive duty. On a trait, the trait's description and the meaning of the mark you chose come first
- the block in other chapters. Choose one to read it; moving to another field shows that field again

**Open in EVALMAN** opens the full reader at the section shown, and **Sample wording** opens the NavyWriter examples. The guide never takes the cursor out of the report.

**Spelling.** Choose **Check spelling**, or press **F7** in any narrative block. It uses Microsoft Office's spelling checker, and checks words in all capitals too. It needs Office's proofing tools.

**Add the Navy word list (once per computer).** Office flags many Navy terms such as ITCS, LCDR, RSCA and watchbill. Swift NAVFIT includes about 800 of them:

1. Choose **Resources > Save Navy word list file...** and save it in a folder you keep, such as Documents.
2. In Access, choose **File > Options > Proofing > Custom Dictionaries**.
3. Choose **Add**, pick *Swift NAVFIT Navy words.dic* and choose **OK**.

**Result:** Access, Word and Outlook accept those terms.

## 8.5 Save, leave and move between reports

| Status | Meaning | What to do |
| --- | --- | --- |
| Pending changes | What you see is not saved yet. | Choose **Save draft** when ready. |
| Saved revision | Your changes are saved. | |
| Recovery checkpoint | Unsaved work was kept aside because it could not be saved. | Recover it (16.2). |
| Save failed | Nothing was saved. Your entries are still on screen. | Fix the entry named and save again. |

- Switching between **Front Page** and **Back Page** keeps your changes without saving.
- Leaving a report saves it. If it cannot be saved, your entries go to a recovery checkpoint and you can leave once that works.
- In a summary group, **Previous report** and **Next report**, under the summary group box, move between the group's reports in the order of its **Members** page.
- Locally approved and archived reports are read-only. Reopen approval (12.6) or unarchive the report (16.4) to edit.

> **Important:** **Discard unsaved changes...** throws away every unsaved change in the report. It cannot be undone.

---

# 9. Check a report

**Who:** Drafter and Reviewer.

## 9.1 Review findings

Swift NAVFIT checks the report against BUPERSINST 1610.10H as you type, including unsaved values.

1. Choose **Tools > Report tools > Validation checks**.
2. Select a finding. It shows the message, the block and the rule it cites.
3. Choose **Go to affected report block** and fix the value.
4. Choose **Refresh checks**, then **Save draft**.

**Result:** the finding is gone from the list.

To keep findings in view while you work, choose **Validation issues** or **Pop out validation issues** and move the window beside the report.

An empty list does not mean the report meets every rule (1.5).

Many checks follow the reasons PERS-32 gives for sending reports back, such as a blank billet subcategory (block 21), a Special report whose comments do not start with its reason, a Promotion/Frocking report without SELECTED in block 8, and a date reported after the end of the period. Such a finding starts with the PERS-32 error code for the form, for example "PERS-32 46B (rejects the whole group):". "Rejects the whole group" means PERS-32 sends back every report in the summary group for that reason. The reference names the reason, and **EVALMAN** opens the paragraph behind it. Signatures cannot be checked: before mailing, make sure the reporting senior and the member have signed. On an adverse report the member must sign, and "Certified Copy Provided" is not allowed.

## 9.2 Kinds of finding

| Finding | What to do |
| --- | --- |
| Invalid entry | Fix the format or range. |
| Incomplete draft | Fill it in when you have it. You can keep drafting. |
| Policy issue | Read the cited rule. Fix the report, or be ready to justify it. |
| Needs review | A person must decide whether it applies. |
| Information | A note only, such as comments longer than NAVFIT98A's block. It never blocks saving or output. |

A summary group also has group findings, such as grouping and promotion-limit reminders. They do not mean a member's report has an error.

## 9.3 Wording that should not be in a report

Swift NAVFIT checks the comments and blocks 28, 29 and 44 for wording BUPERSINST 1610.10H says to leave out (enclosure 2, 13-5). Examples: a failure of selection, proceedings that are not concluded, a non-punitive letter of caution, marital or medical matters, an award not yet received, civilian employment, classification markings, and in block 44, achievements not yet complete. As Information only, it also notes protected characteristics, political activity and SSNs.

Each finding quotes the words it matched. Swift NAVFIT matches words, not meaning, so it can be wrong. When a finding is acceptable, type a reason, then:

- **Dismiss for this report** hides it on this report. If the words change, it comes back.
- **Allow this phrase** stops that check flagging those words on every report.

**Content checks...** (in the Validation issues window, or **Resources > Content checks...**) has two pages:

- **Allowed and dismissed** lists every allowed phrase and dismissed finding, with who added it, when and why. Select one and choose **Remove or restore selected** to bring its findings back.
- **Checks** lists the 23 checks, each with its pattern and why it exists. Select one and choose **Turn on/off**, or use **Turn all off** and **Turn all on**. A check that is off finds nothing in any report, and **Validation issues** says how many are off.

Dismissing or allowing never changes the report, and both are logged. Turning checks on or off is not logged.

## 9.4 See how the ITA was worked out

Choose **Tools > Report tools > Trait calculations**. It shows unsaved values, saved values and the summary group's figures side by side. NOB and blank traits are left out of the average, not counted as zero.

---

# 10. Compare marks across a summary group

**Who:** Coordinator and the reporting senior's staff.

## 10.1 Edit marks in the group table

1. Open the summary group and choose **Members**, then **Trait marks**.
2. Click a trait or promotion-recommendation cell and type the new mark.
3. Move out of the cell to save it.

A red bold name means a cell did not save; choose **Retry pending cells** or **Discard pending cells**.

Click a member's name to open their report. Click a column heading to sort. The **Notes** column shows how many report notes each member has; **Notes** below the table shows them (11).

![A summary group's trait table: each member on one row, with ITA, recommendation and prior values for comparison.](images/summary-group-members.png)

## 10.2 Read the colors

| You see | Meaning |
| --- | --- |
| Green ITA | Higher than this Sailor's prior ITA. |
| Yellow ITA | Lower than this Sailor's prior ITA. |
| No color | The same, or no prior ITA. |
| Gray prior cells | Earlier reports. Read-only; fix them in the member's history (5.5). |
| Gray italic name | The report is locked here. Select the row to see why. |
| Red bold name | A cell did not save. |

## 10.3 ITA, group average and PSG RSCA

| Figure | Is the average of |
| --- | --- |
| ITA | One report's graded traits. |
| Group average | All saved, graded traits in the group. |
| Current RSCA | The reporting senior's past traits for this paygrade, before this group. |
| PSG RSCA | The reporting senior's past traits for this paygrade plus this group's. |

They use different counts, so they can differ. The group shows the current RSCA beside the PSG RSCA with the change this group makes, for example **Current RSCA: 4.20 | PSG RSCA: 4.19 (-0.01)**.

Next to the PSG RSCA, the group shows promotion recommendations against the limits in BUPERSINST 1610.10H table 1-2, for example **EP 1 of 2 | EP+MP 3 of 5 (8 observed)**. **Over limit** means the group is past one of them. O-1 and O-2 groups, other than LDO, show that none are allowed. Only saved marks count.

## 10.4 Set up the PSG RSCA

1. In the group, choose **Reporting senior...**.
2. Choose the reporting senior. Swift picks the senior's latest RSCA history for the group's paygrade; choose another if you need to.
3. Confirm whether that history excludes this group's contribution. Swift ticks this for you when the history has no earlier traits or was recorded by Swift when it completed other groups.

**A senior's first group at a paygrade:** when BOL shows no earlier reports at this paygrade, choose **First group at this paygrade...** and then **Yes**. Swift records that there are no earlier traits, and the PSG RSCA comes from this group's marks alone. If the senior does have earlier reports, choose **No** and enter their totals with **Manage reporting seniors** instead. In a senior's record, an RSCA history with 0 traits has no RSCA: leave the RSCA blank or enter 0.

If the PSG RSCA is unavailable, check the senior, the paygrade's history, the question in step 3, and that every report's traits are saved. **Apply reporting senior details to reports** copies the senior's name and details into the group's reports.

## 10.5 Try changes before applying them

1. In the group, select a member and change their **Proposed marks**.
2. Choose **Stage selected member changes**. Repeat for other members.
3. Choose **Preview staged changes** and check the before-and-after values.
4. Choose **Apply selected changes**.

If membership or a report changes in between, preview again.

---

# 11. Discuss a report

**Who:** Everyone.

Each report has one message log that everyone in the workspace can read and add to. Messages stay with the report for good. Posting a message never changes the report or its status, and messages are never part of the official report.

1. Open the report and choose **Tools > Report tools > Notes and replies**. The log is oldest first.
2. Type in the message box. Its caption shows who you are posting as.
3. Choose **Post message**.

If you start a message and then leave the report, Swift NAVFIT asks you to post or clear it.

To read messages on all reports, choose **My Work > Report notes**, select a report and choose **Open selected report conversation**.

To read notes while working a summary group, open the group's **Members** page and choose **Notes**. A window opens beside the group with the selected member's notes, newest first. Select another member and the window follows. It is read-only: **Add a note...** opens that report at **Report tools > Notes and replies**. The window stays closed until someone opens it, so notes don't show on a shared screen.

> **Note:** Unposted notes from earlier versions can still be recovered from **Unposted notes** on the Overview.

---

# 12. Route a report for review

**Who:** Route requester and Reviewer.

## 12.1 How a route works

A route passes one shared draft up the chain of command:

**Save draft > Start review > Each reviewer edits and forwards > Final reviewer gives local approval > Sign outside Swift NAVFIT > Mark signed**

At any moment one person **holds** the report: the current reviewer, or the requester if it was sent back. The holder can edit and save it.

- A reviewer later in the chain can also edit at any time; the holder is told.
- Earlier reviewers and the requester can read it, but must **Pull back** before editing.
- If someone lower changes a field a higher reviewer changed, the higher reviewer is told when it reaches them.

A route is optional. A report can be signed without one. For a single reviewer, see 13.2.

## 12.2 Start a route

1. Save the report and fix the findings your command expects fixed first.
2. Choose **Tools > Review steps...** (or **Tools > Report tools > Review steps**). Forward, Send back and the other decisions are at the top of the Review steps page; starting a route is below them.
3. Choose a route template (5.9).
4. Choose **Start review of current saved revision**.

**Result:** the first reviewer holds the report, and it is in their **My Work**.

Starting a route sends no e-mail.

To change reviewers on a running route, choose another template and **Replace current route with this template**. The new route starts at its first step.

## 12.3 Forward or send back (reviewer)

1. Open the report from **My Work**. The status line says who holds it and lists any flagged changes.
2. Edit and save the report if needed.
3. Choose **Forward** to pass it on, with an optional note. Or choose **Send back** with a reason.

When sending back, select a step to choose where it goes; otherwise it goes back one step. From step 1 it goes to the requester, who edits it and chooses **Forward** to send it to step 1 again.

To compare what changed, choose **History > Compare revisions**.

## 12.4 Pull back

The requester, or a reviewer who already forwarded, can choose **Pull back** with a reason. The report comes back to them and goes up the chain again from there.

## 12.5 Changes from the group table

A coordinator can change marks in the group's **Members** table at any time, even during review. Each change is flagged to the holder and kept in History.

## 12.6 Local approval

When the last reviewer forwards, the final reviewer chooses **Local approval**, or sends the report back. Local approval locks the report.

To edit it again, choose **Reopen approval** in the report header (or **Reopen local approval** in **Review steps**) and give a reason.

If a summary group's membership changes, its route needs a restart: the requester chooses **Restart stale route**. **Cancel route** ends the route; its history is kept.

---

# 13. Use My Work and single reviews

**Who:** Everyone.

## 13.1 See your work

1. Choose **My Work**. Each row shows the member, period, status and next action.
2. Select a row and choose **Open review step** to go to that report's review, or **Open report** to edit it.

**My review work** lists reports you hold: single reviews assigned to you, your current route steps, reports sent back to you, local approvals waiting, and routes to restart. Future route steps are not listed until they are yours. Tick **Show all contributors and completed history** to see older work.

![My Work: assigned reviews and route steps, with due dates, status and the next action for each.](images/my-work.png)

## 13.2 Ask one person to review (assignment)

1. In **My Work**, choose a report in **Choose a saved report**.
2. Choose the reviewer in **Assign to reviewer**.
3. Enter a **Due date (optional)** and any instructions.
4. Choose **Assign saved revision**.

**Result:** the reviewer holds the report until they finish.

The reviewer opens it, edits and saves if needed, then chooses **Accept assignment**, or **Return assignment** with a reason. Others cannot save the report until then, unless the requester chooses **Cancel assignment**. Each report can have one assignment at a time.

---

# 14. Produce PDFs and export to NAVFIT98A

**Who:** Coordinator.

Final processing happens outside Swift NAVFIT. You can give the reporting senior Swift NAVFIT's PDFs, or export the group to NAVFIT98A and print and validate it there. Save all reports first; unsaved changes are not included.

## 14.1 Preview one report

In a report, choose **Tools > Preview**. It shows the printed pages, unsaved changes included, and creates no file. The first time, it asks for a PDF output folder.

## 14.2 Create PDFs and the summary letter

1. In a report, choose **Tools > Create PDF**. For a whole group, choose **Create PDFs...**.
2. For a group, leave **Summary letter first** ticked to put the summary letter (NAVPERS 1610/1) at the front.
3. Choose the **ISIC (summary letter)** and whether the reports were **Submitted on time**.
4. Choose **Choose folder** and pick where the PDFs go.
5. Choose **Preview printed pages (close preview to return)** to check, then **Create PDFs**.
6. Read **Findings and output information** for the folder and file names. Choose **Open first PDF** or **Open output folder**, or open the path shown if your workstation blocks those.

**Result:** one PDF per report, and the summary letter, in the folder you chose.

- Your default printer does not matter: Swift NAVFIT lays pages out on Microsoft Print to PDF.
- Dates print as YYMMMDD, such as 26NOV07 for 7 November 2026. The CHIEFEVAL PFA date prints as MM/YY.
- Text that does not fit its block prints on an added page after the report.
- The summary letter is always an even number of pages, so double-sided reports start on their own sheet.
- Block 48 prints the reporting senior's address; the phone number is on the summary letter.

## 14.3 Export a group to NAVFIT98A

1. Select the group in **Summary groups**, or open it.
2. Choose **Export to NAVFIT98A...** (on the summary group list or inside the group).
3. Check the group shown and choose a folder.
4. Optionally choose an **ISIC**. NAVFIT98A then has a summary letter profile with its address and the senior's e-mail and phone.
5. Choose **Export to NAVFIT98A**.
6. Open the file in NAVFIT98A, validate it and print from there. In NAVFIT98A, pick the profile under **Select Profile** and answer **Submitted on time?**.

**Result:** a NAVFIT98A database with every saved report in the group.

- Findings and report status do not stop export. Fix findings first.
- An e-mail over 50 characters, or a phone that is not ten digits, is left out; the window says so.
- The PSG RSCA is written only when Swift NAVFIT has an exact total, not an estimate from a rounded BOL value.
- Keep the extra files Swift NAVFIT writes beside the export. Send only the NAVFIT98A database.
- Swift NAVFIT cannot read a returned NAVFIT98A file back into the same reports.

---

# 15. Record signatures and close out a group

**Who:** Coordinator.

## 15.1 Mark a report signed

When the report has been signed on paper or in the official system, record it so Swift NAVFIT keeps the signed copy.

> **Important:** Marking a report signed ends any review: an open route or assignment is cancelled, with a history entry. Reopening the report later does not restart it.

1. Save any changes. Mark signed records the saved version.
2. Choose **Mark signed...** in the report header (or **Tools > Mark signed...**). In a group's **Members** page, choose **Mark signed...** beside the grid for the selected member, or **Mark all signed...** for the group.
3. Enter the date it was signed.
4. Choose **Mark signed**.

**Result:** the report is read-only and its status is **Signed**. To list signed reports, choose **Signed** in **Reports > Local review status**.

## 15.2 Correct a signed report

1. Start typing in any field.
2. Swift NAVFIT asks whether to reopen the report for correction. Choose **Yes** and type a reason (optional).
3. Make the correction and save.
4. When the corrected report is signed, mark it signed again.

**Result:** both signed versions are in the report's History.

Choosing **No** leaves the field unchanged. Group defaults and shared changes skip signed reports and say how many.

## 15.3 Dispose of drafts

BUPERSINST 1610.10H says drafts should be destroyed once the report is signed.

> **Important:** Disposal cannot be undone. It deletes the contents of earlier draft versions, recovery checkpoints, unposted note drafts and imported source values. Backups and exports made earlier still contain the drafts.

1. Open the signed report and choose **History**.
2. Choose **Dispose of drafts...** (at the right of the History page) and confirm. (Or tick **Dispose of drafts now** when you mark it signed.)

**Result:** draft versions show **[Draft contents disposed]**. Every signed version, message, review and RSCA total is kept.

Keep signed reports: FITREPs and CHIEFEVALs for at least 5 years, EVALs for at least 2 years after the report's end date.

## 15.4 Close out a summary group

A group's status is for local tracking:

| Status | Means |
| --- | --- |
| Initialized | Created; reports are being added. |
| In-Work | Reports are being written. |
| Ready for Signature | Ready for the command's signature process. |
| Completed | Closed out: reports are signed and the group's marks are added to the reporting senior's RSCA history. |

> **Important:** Setting a group to **Completed** asks for the signing date and marks every draft and locally approved report in it signed on that date, cancelling their reviews. It also adds the group's traits to the senior's RSCA totals.

1. Check the group's members, forms, paygrades, dates and reporting senior.
2. Check report and group findings. Check that the group is complete and within promotion limits yourself.
3. Check that reviews and approvals are done on the saved reports.
4. Check the PSG RSCA and its explanation.
5. In **Summary groups**, select the group, choose **Completed** in **Group status** and choose **Set status**.
6. Choose **Resources > Reporting seniors and RSCA history > View RSCA history** and check the totals.

**Result:** the group is Completed, its reports are signed, and the senior's RSCA history lists it.

- NOB traits are not counted.
- Completing the same group again adds only the difference, never the same traits twice. Do not add the group to the RSCA history by hand.
- Setting a Completed group back to another status, after you confirm, reopens the reports completion signed. Reports you signed one by one stay signed.
- Local totals are not a new BOL value. When you pull a newer RSCA from BOL, enter it (5.7).

---

# 16. Undo changes and recover work

**Who:** Everyone.

## 16.1 Which tool to use

| To undo | Use |
| --- | --- |
| Changes you have not saved | **Discard unsaved changes...** in the report. |
| A saved change to one report, or an import into it | The report's **History** (16.3). |
| An import that made a new draft | Archive the draft in **Reports** before changing it. |
| Everything since a backup | Restore the backup into a new workspace (17.2). |

Three things protect your work, and they are different:

- A **revision** is a saved version of a report.
- A **recovery checkpoint** is unsaved work kept aside.
- A **backup** is a copy of the whole data file.

## 16.2 Recover unsaved edits

1. Choose **Overview > Recovery** (or **Settings & Help > Recover pending edits**).
2. Select the checkpoint. Check its member and time.
3. Choose **Recover into the report**. If the saved report has changed since, choose **Recover as a new draft** so newer work is not overwritten.
4. Check the report and choose **Save draft**.

**Discard checkpoint...** deletes the checkpoint. A checkpoint is not a backup.

## 16.3 Go back to an earlier version

1. Open the report and choose **History**.
2. Select a version.
3. Choose **Compare revisions** to see what changed and who changed it.
4. Choose **Restore as new revision** and confirm.
5. Check the restored values.

**Result:** the earlier values are the current report, saved as a new revision. Nothing in History is erased.

History keeps: the first save, review and signing steps, changes from the group table during review, before-and-after copies around imports, and saves that change the comments, blocks 28 and 29 or CHIEFEVAL trait comments. Other routine saves replace the working copy and are not listed. Older versions may lack fields added later; check before restoring.

**Undo an import:** restore the **Before PDF import** or **Before NAVFIT98A import** version, as long as nothing was saved after it. You can then import the file again into the right report.

## 16.4 Archive, recover and duplicate

In **Reports**, select a report, then:

- **Archive** hides it from active lists and keeps its history. If it is under review, the review ends (Swift NAVFIT asks first).
- **Unarchive** brings an archived report back. Change the archive filter to find it; when the selected report is archived, **Unarchive** takes the place of **Archive**. Its review does not restart.
- **Duplicate** makes a separate new report. It is not a revision of the first.

## 16.5 Operation history

**Settings & Help > Operation history and import undo** is a log of imports, exports and other operations. An entry left **Started**, or an export left **Prepared**, can be acknowledged once you have checked the result.

---

# 17. Back up, upgrade and maintain

**Who:** Coordinator.

## 17.1 How often to back up

Back up before every import, upgrade or large change, and on a schedule your command sets.

## 17.2 Back up and restore

**Back up:**

1. Choose **Settings & Help > Backup and restore**.
2. Choose **Back up now**.
3. Pick a folder.

**Result:** a backup file, checked row by row against the open workspace, and a `.verification.json` record beside it. **Check a backup...** shows the record. Access stays open.

A backup holds the data, not the application.

**Restore:**

1. Open a new copy of the Swift NAVFIT application.
2. On setup, under **Other ways to start**, choose **Restore a backup or import...**. (In a workspace that is set up but empty, choose **Settings & Help > Backup and restore > Restore a backup...**.)
3. Pick the backup.

**Result:** the workspace holds the backup's data, every value checked. Restore only fills an empty workspace.

Check the restored workspace before you use it in place of the old one, and keep older backups until then. To get back one report version, use its History instead (16.3).

## 17.3 Import a whole earlier workspace

Use this for a single-file workspace from release 0.49.0 to 0.55.0 (or follow 2.6).

1. Close the old workspace and keep a backup of it.
2. Open a new, unused copy of the application. Not the Demo, and not a workspace with data.
3. Choose **Settings & Help > Restore a backup or import from an earlier version** (or the setup button).
4. Pick the old `.accdb` and check the version and record counts.
5. Choose **Import all workspace data**.
6. Wait for the success message. A large workspace takes time; do not start a second import.
7. Close and reopen the new workspace.
8. Check some reports, groups, messages, reviews, members and reporting seniors before you use it.

The old file is only read. Workspaces from before 0.49.0 must first be imported into a 0.55.0 application. If the import fails, read the log and keep both files.

## 17.4 Upgrade to a new version

From 0.56.0 on, the data file is separate, so an upgrade is a new application file:

1. Back up (17.2).
2. Save the new `Swift_NAVFIT_<version>.accdb` in place of the old application, or beside it.
3. Open it. If it does not find the data file, choose **Open an existing data file** and pick it.
4. The message names the schema before and after, and where the copy of the old data file is.

**Result:** the data file is upgraded, and a copy named `<data file name> before schema <N> <date-time>.accdb` is beside it. Keep the copy until the upgraded file has been used and backed up.

If anything fails part way, Swift NAVFIT puts the data file back as it was. It refuses, and changes nothing, if the data file is from a newer version, too old to upgrade, or open in another session. When several people share the data file, everyone closes Swift NAVFIT first; the first person to open the new version upgrades it, and everyone else then uses that version (2.5).

## 17.5 Check for a newer version

**Settings & Help > About this version** shows your version, its release date and where new releases are published. Once your version is 90 days old, **Overview** shows a reminder. Swift NAVFIT never checks the internet itself.

## 17.6 Watch the file size

An Access file cannot grow past 2 GB. **Settings & Help** shows the data file's size, and warns in bold from 1.5 GB. A command at a normal pace has years of room: a test workspace with 4,700 reports was about 272 MB.

When the warning appears, back up and start a new workspace for new reports. Keep the old one as the record. Members, reporting seniors and RSCA history are not copied into the new workspace; re-enter or import those you need.

## 17.7 Compact the data file

An Access data file grows as records are saved and deleted. The space is given back only when the file is compacted. Compact once a month.

1. Ask everyone else to close Swift NAVFIT.
2. Choose **Settings & Help > Compact data file...** and confirm.

**Result:** Swift NAVFIT makes a verified backup beside the data file, closes your other windows, compacts the data file and checks that every table has the same number of rows. If the check fails, the original file is put back. If anyone else is connected, it refuses, names who, and changes nothing.

---

# 18. Troubleshooting

**Who:** Everyone.

## 18.1 Problems and what to do

| Problem | What to do |
| --- | --- |
| Buttons do nothing at startup | Use desktop Access, not Runtime, and enable content. Read any message on screen. |
| Yellow warning at startup | Move the files out of a temporary, synced or read-only folder (2.3). For several people, keep the data file on a mapped network drive (2.5). |
| "Swift NAVFIT cannot open its data file" | Choose **Find the data file...**, **Create a new data file...** or **Close Swift NAVFIT** (2.4). |
| Your name is already in use on another computer | Each computer keeps its own contributor. Choose your own name, not one someone else is using (3.1). |
| Others do not see my work, or I do not see theirs | The data file is in a synced Teams, SharePoint or OneDrive folder, so each computer has its own copy. Move it to a mapped network drive (2.5). |
| Save failed | Fix the entry the message names and save again. Your entries are still there. |
| Save refused because the report changed | Someone else saved it after you opened it. Your entries are in recovery. Reopen the report, then make your change again (16.2). |
| "Someone else was saving to the same records" | Try again in a moment. Nothing was lost (2.5). |
| Backup stopped because others are saving | No backup file was left behind. Try again later, or when fewer people are working (17.2). |
| Compact refused | Someone else is connected. Ask everyone to close Swift NAVFIT, then try again (17.7). |
| A field is read-only | The report is archived, locally approved or signed, or the cell is a prior value. |
| Forward, Send back or Accept is disabled | Check the active contributor, who holds the report, and whether it is saved, archived or approved. |
| Route needs a restart | The group's members changed. The requester chooses **Restart stale route**. |
| PSG RSCA unavailable | Check the senior, the paygrade's RSCA history and that all traits are saved (10.4). |
| Prior ITA missing | Check the member's prior evaluations (5.5). |
| Cannot leave a report | A save or checkpoint failed, or a review note is unfinished. Fix or clear it. Do not force-close Access. |
| Report or group missing | Choose **Clear filters** and check the archive filter. |
| "Line count unavailable (no printer)" or "The section width is greater than the page width" | Microsoft Print to PDF is turned off. Ask IT to turn it on in Windows features. |
| Import seems stuck | Read the progress log. Wait for success or failure; do not start another. |
| Workspace import refused | Use a new, unused application. Check the old file's version. Keep the old file. |
| Data file is from a newer version | Nothing changed. Use the newer Swift NAVFIT (17.4). |
| Upgrade refused: file open elsewhere | Nothing changed. Everyone else closes Swift NAVFIT, then try again (2.5). |
| "This data file was upgraded by Swift NAVFIT..." | Someone opened the data file with a newer version. Get that version from your coordinator (2.5). |
| Messages not in the review list | Messages are separate. Use **My Work > Report notes**. |

## 18.2 Report a problem

Note the version, what you did, the report or group, and the full message. Use **Settings & Help > Support and limitations** for diagnostics. Do not send real member data if made-up data shows the problem.

---

# 19. Glossary

**Who:** Everyone.

| Term | Meaning |
| --- | --- |
| Active contributor | The name Swift NAVFIT records on what you save, post or decide. |
| Archive | Hide a report or group from active lists while keeping it. It can be recovered. |
| Assignment | A request for one person to review a saved report, with an optional due date. |
| Backup | A checked copy of the whole data file. |
| Block | A numbered box on the official form. |
| BOL | BUPERS Online, where the official RSCA is kept. |
| BUPERSINST 1610.10H | The Navy instruction that governs evaluations. |
| CHIEFEVAL | The evaluation form for E-7 to E-9 (NAVPERS 1616/27). |
| Data file | The file that holds your workspace's data. Opened through the application. |
| Demo | A practice application and data file with made-up data. |
| EP / MP | Early Promote / Must Promote, the two highest promotion recommendations. Limited per summary group. |
| EVAL | The evaluation form for E-1 to E-6 (NAVPERS 1616/26). |
| FITREP | The fitness report form for W-2 to O-6 (NAVPERS 1610/2). |
| Holder | The one person who can edit a report under review at that moment. |
| ISIC | Immediate superior in command; the summary letter goes through it. |
| ITA | Individual trait average: the average of one report's graded traits. |
| Local approval | A reviewer's lock on a report in Swift NAVFIT. Not Navy approval. |
| Mark signed | Recording in Swift NAVFIT that a report was signed outside it. Not a signature. |
| MNA | A roster workbook format Swift NAVFIT can import. |
| NAVFIT98A | The Navy's program for preparing and printing evaluations. |
| NOB | Not observed. Left out of averages. |
| Prior evaluation | A member's earlier report, entered for comparison. |
| PRD | Projected rotation date: when a member is expected to leave. |
| PSG RSCA | The reporting senior's projected RSCA once this summary group is added. The **Current RSCA** is the same figure before the group. |
| Recovery checkpoint | Unsaved work kept aside so it is not lost. Not a saved revision. |
| Reporting senior | The officer who signs the report. |
| Revision | A saved version of a report. |
| Route | An ordered set of reviewers a report passes through. |
| RSCA | Reporting senior cumulative average: the average of all marks a senior has given in one paygrade. |
| RUAD | An NRRM roster export (CSV) Swift NAVFIT can import. |
| Schema | The version of the data file's structure. |
| Stale | A review that no longer matches the saved report or group, so it needs restarting. |
| Summary group | Reports with the same reporting senior, paygrade, form and ending date, ranked against each other. |
| Trait | One of the seven graded areas on a report, marked 1.0 to 5.0 or NOB. |
| UIC | Unit identification code. |
| Workspace | Your command's data in Swift NAVFIT: one data file, opened through the application. |

---

# 20. Index

| Topic | Section |
| --- | --- |
| Accessibility | 3.6 |
| Archive and recover | 16.4 |
| Assignment (single review) | 13.2 |
| Back up | 17.2 |
| Block 16, NOB | 8.2 |
| Block 20, physical readiness | 8.2 |
| Block 42, summary ranking | 8.3 |
| Block 44 | 8.3 |
| Comments, line meter | 8.3 |
| Compact the data file | 17.7 |
| Content checks | 9.3 |
| Contributors | 3.1 |
| Counseling | 5.6, 8.2 |
| Data file cannot be opened | 2.4 |
| Defaults | 7.4 |
| Demo | 4 |
| Departures | 5.3 |
| Dispose of drafts | 15.3 |
| Duplicate a report | 16.4 |
| Duplicate Sailors | 5.4 |
| EP and MP limits | 10.3 |
| Export to NAVFIT98A | 14.3 |
| Filters | 3.4 |
| Findings | 9.1, 9.2 |
| History | 16.3 |
| Import, NAVFIT98A | 6.1 |
| Import, PDF | 6.2 |
| Import, earlier workspace | 2.6, 17.3 |
| ISIC | 5.8 |
| Keyboard | 3.6 |
| Local approval | 12.6 |
| Mark signed | 15.1 |
| Members | 5.1 |
| Messages | 11 |
| My Work | 13.1 |
| Navy word list | 8.4 |
| PDFs | 14.2 |
| Prior evaluations | 5.5 |
| PSG RSCA | 10.3, 10.4 |
| Recovery checkpoints | 16.2 |
| Reporting seniors | 5.7 |
| Reports due | 7.1 |
| Restore a backup | 17.2 |
| Roster import | 5.2 |
| Route templates | 5.9 |
| Routes | 12 |
| RSCA history | 5.7, 15.4 |
| Save states | 8.5 |
| Setup | 2.2 |
| Several people, one data file | 2.5 |
| Shared data file | 2.5 |
| Snippets | 8.4 |
| Spelling | 8.4 |
| Startup warnings | 2.3 |
| Summary groups | 7.2, 7.3 |
| Summary letter | 14.2 |
| Trait table | 10.1 |
| Troubleshooting | 18 |
| Undo | 16.1 |
| Upgrade | 17.4 |
| Workspace size | 17.6, 17.7 |

---

# 21. About this guide

## 21.1 Scope

This guide describes Swift NAVFIT 0.62.0-dev, schema 52. Screenshots show the Demo's made-up data.

This guide is not a Navy instruction. Use BUPERSINST 1610.10H and your command's procedures for who gets a report, what it must say, signatures and submission.

Swift NAVFIT is an independent development application. Its automated tests cover its defined workflows, every released data file version, accessible names and contrast, and bad import files. They do not cover screen-reader acceptance, every display, every policy case, every NAVFIT98A round trip or final printed fit.

## 21.2 References

| Reference | Used for |
| --- | --- |
| BUPERSINST 1610.10H, Navy Performance Evaluation System | Report rules, schedules, limits and retention. |
| NAVADMIN 132/26 | E-9, CWO5 and LDO captain periodic reports. |
| eNavFit User Guide, Version 1.0, 10 December 2021 | A model for a training manual's parts. Its online roles and submission are not Swift NAVFIT features. |
| U.S. Consumer Product Safety Commission, *Manufacturer's Guide to Developing Consumer Product Instructions*, October 2003 | Plain language, numbered steps, notices, layout and structure. |
| Swift NAVFIT 0.62.0-dev source | Button captions, messages and behavior. |
| [Architecture description](architecture/Swift_NAVFIT_Architecture_Description.md) | Interfaces, data and limits. |

## 21.3 Document history

| Version | Date | Application | Changes |
| --- | --- | --- | --- |
| 1.0 | 20 October 2026 | r126 | First edition. |
| 1.3 to 1.8 | 26 October to 7 November 2026 | 0.49.0 to 0.54.0 | Feature updates for each release. |
| 1.9 | 9 November 2026 | 0.55.0 | EVAL block 44, comments at 12 or 10 point, EP and EP+MP spread, Reports due drafts and groups, print preview, content checks. |
| 2.0 | 13 November 2026 | 0.56.0 | Separate data file, automatic upgrades, two people on one data file, command UIC. |
| 2.1 | 15 November 2026 | 0.57.0 | ISIC summary letter profile in NAVFIT98A export. |
| 2.2 | 16 November 2026 | 0.58.0 | Possible duplicate Sailors, roster refresh defaults, PDF import of YYMMMDD dates. |
| 3.0 | 16 November 2026 | 0.58.0 | Reorganized by task; written for readers new to evaluations; plain-language procedures with results; Important and Note notices; glossary and index; larger type. |
| 3.1 | 19 November 2026 | 0.59.0 | EVALMAN reader and F1 block instructions, member-history continuity, Current RSCA and the RSCA history workbook, the Ending year filter, the data file notice. |
| 3.2 | 3 December 2026 | 0.60.0 | Block guide, several people on one data file, new button names, group notes, departures and cross-assigned members, profile drop-down lists, Reporting senior and a first group at a paygrade, Choose group members from the directory, drafts and a group from Reports due. |
| 3.3 | 5 December 2026 | 0.60.0 | Cut repeated caveats, steps that state the obvious, and descriptions of what is already on screen. |
| 3.4 | 8 December 2026 | 0.61.0 | CHIEFEVAL block 42 summary ranking, Group defaults with Save, the two-column Add report window, PERS-32 codes on findings. |
| 3.5 | 21 December 2026 | 0.62.0-dev | Roster import rows and choices, report editor header and Tools menu, layout changes across the windows, new pictures. |

The PDF is built from this file by `scripts/build_user_guide.py`. When controls or behavior change, update the procedure, rebuild the PDF and look at it.

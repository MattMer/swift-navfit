# Review duplicate Sailors

Merging since r127 (schema 27); the directory-wide list since 0.58.0 (schema 51). The user guide (section 5.4) has the short version.

1. Close any open report, member profile or prior evaluation, after saving or keeping its pending work.
2. Open **Resources > Command member directory > Review possible duplicate Sailors**. It lists pairs of active profiles that may be the same Sailor, strongest match first: **Likely** (the same SSN or DoD ID on their reports or the roster), **Probable** (the same name in report format) or **Possible** (the same surname and first initial). Profiles with different SSNs or DoD IDs are never listed.
3. Select a pair. The **original member** (whose links move) and the **surviving member** (whose profile stays active) fill in. The suggested survivor is the profile with the SSN, or else the one with more reports and history; you can change either. For a Sailor whose name changed, choose the two members yourself.
4. If they are two different people, enter a reason and choose **Not the same Sailor**. The pair stops being listed, and who decided and why is kept. To list it again, tick **Show pairs marked as different Sailors**, select it and choose **List again**.
5. Choose **Preview identities and all affected links** and compare names, rank/rate, masked identifiers, report IDs and prior-evaluation IDs. A shared surname is not proof of identity.
6. Enter why you confirmed the match, without SSNs or DoD IDs, and choose **Apply reviewed merge**.

The original profile is archived, not deleted. Its report and prior-evaluation links, roster history, departures and dismissed report-due items move to the survivor. Where the survivor already has the same entry (on the same roster, an open departure, or the same dismissed due date), the original keeps its own. The survivor's profile fields are not changed. Report content, revisions, notes, approvals, prior traits and their IDs are not changed, and links marked provisional or Needs review keep that state. Where prior evaluations overlap, the history can still flag them as ambiguous.

The merge stops if the two profiles, or their linked reports, have different SSNs or linked-report DoD IDs. Fix those first, then preview again. Apply also refuses a preview that is out of date. A member in an active merge cannot be merged again until that merge is undone.

To reverse a merge, select it in **Merge history** and choose **Undo selected merge**. Undo restores the original links and profile, and keeps the merge record. It is blocked if either profile, a linked report, a link, a prior evaluation or a trait changed after the merge, so those changes are not lost. Do not edit the tables to get around it.

Nothing is merged automatically. The review window masks SSNs and DoD IDs and keeps them out of the merge log; it does not encrypt the data file or remove them from stored history.

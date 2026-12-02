# Button review: changes to make first

From [BUTTON_REVIEW_2026-12-01.md](BUTTON_REVIEW_2026-12-01.md); drawings in
[BUTTON_REVIEW_MOCKUPS_2026-12-01.html](BUTTON_REVIEW_MOCKUPS_2026-12-01.html).

These are ordered by how much they protect or help a new user for the work
involved. Items 1 to 5 are small and independent, so each can be its own commit.

1. **Editor: Discard unsaved changes asks first** (finding 1).
   - Rename **Undo pending changes** to **Discard unsaved changes...**.
   - Confirm before discarding; the confirmation's default answer keeps the
     changes.
   - Paint it red and move it to the far left of the footer row.
   - Update guide 3.3, 8.5 and 16.x.
2. **One dark-blue main action per window** (findings 2 and 12).
   - Remove the three Mark signed names from the dark-blue list in
     `UXButtonRole`.
   - Make **Import reports** normal weight.
   - Add **Create workspace**, **Continue as selected contributor**, **Create
     print-ready PDFs**, **Export summary group to NAVFIT98A** and the backup
     button to the dark-blue list.
3. **Archive and Unarchive replace Recover** (finding 3).
   - On Reports and Summary groups, one button whose caption follows the
     selected row.
   - "Recover" is then used only for checkpoints.
   - Update guide 16.4 and the summary group sections.
4. **Red only for danger, by an explicit role** (finding 5).
   - Mark danger buttons with a `ROLE:Danger` tag or a short name list, instead
     of name fragments.
   - **Dispose of drafts**, **Cancel route**, **Delete contributor**, **Unlink**
     and **Undo selected merge** become red.
   - **Send back**, **Return assignment** and **Return to operations** become
     neutral.
   - Danger buttons go at the far end of their row.
5. **Exit buttons by one rule** (finding 4).
   - Remove **Back to My Work** from Review steps.
   - Remove Home from Recovery and Back to summary groups from the group pages.
   - Backup, Operation history and Support return to Settings & Help, and say so.
   - Pop-ups say **Close** or **Cancel**.
6. **Bring the daily buttons onto the first screen** (findings 6, 7, 9).
   - On Overview and Reports, lists that start shorter and grow with the
     window.
   - The summary group Members page regrouped into a member row beside the grid
     tabs, a group-work row and a finishing row.
   - Check each one with the layout audit at 15000 x 8500.
7. **One name per group tool** (finding 8): **PSG RSCA...**, **Create
   PDFs...**, **Export to NAVFIT98A...**, **Validation issues**, **New report in
   this group**.

Leave until these land: the preview/apply caption family (15), the dialog button
order (14) and the Review steps reorder (21). Each touches many harness caption
checks, so batch them in one pass with the guide and help updates.

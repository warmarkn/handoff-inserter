# Handoff Inserter

An offline iPhone web app that adds dated entries (`10/16D Extubated, tolerating RA.`) to the right bed's block in the handoff .docx. Design: [handoff-app-spec.md](handoff-app-spec.md).

Everything runs on the phone. The only network calls are to Microsoft, and only when you use **Open from OneDrive**: sign-in (login.microsoftonline.com) and Microsoft Graph to read and replace your own OneDrive file. The CSP allows Microsoft's hosts and nothing else. No analytics, no LLM, and the page itself holds no patient data. Without OneDrive the app works fully offline as before.

## Daily use
1. **Keep the handoff in OneDrive.** Sign in to **OneDrive** (below) once. Without it, set up the Send to Handoff shortcut instead.
2. **Get the document into Handoff**:
   - **Open from OneDrive** (best): the first time, sign in and pick the folder and the handoff; after that the button opens the same file in one tap. **Choose another OneDrive file** changes it.
   - From **Word**: tap Share → **Send a Copy** → **Send to Handoff**. Then open **Handoff** and tap **Paste from Word** (and **Paste** when iOS asks).
   - From **Files**: open Handoff, tap **Open handoff .docx** and pick the file.
3. **Tap a bed.** The keyboard comes up; tap its mic to dictate. The preview shows the block's last line and your new line under it. Tap **Insert**.
   - If the bed already has a line from this shift (same tag), new text is added to the end of that line instead of starting another one; the preview shows the line with the addition. A full stop goes between them if the line doesn't end in punctuation.
   - At the top, **Summary** shows the first paragraph under the bed line (usually the patient summary; tap it to see all of it). **Edit** next to it changes the summary: Save shows the old and new text and asks first. Undo puts it back. Editing the summary doesn't count as this shift's note, so the bed stays amber until you add one. **Since last shift** lists what was written last shift and this shift, so overnight events are the first thing you see on day rounds. An untagged line under a tagged one counts as part of that entry.
   - Beside the patient line, **Admit day** shows the day of admission and hospital day (`Adm 12/18 · HD3`, HD1 is the day of admission); tap it to pick the date. Admitting a patient in the app sets it to today. **Downgrade team** is the primary team on downgrade: tap it and pick ISG, Trauma, None or Other (type the team).
   - **Problems**, under the summary, lists every line under the bed that starts with `//` (a shift tag before the `//` is fine), without the slashes. **Edit** changes or deletes one (deleting asks first), and **Add problem** adds one. In the Word document they stay `//` lines: an edit changes only the words you changed and keeps the line's formatting, and a new problem goes under the bed's other problems (after the last one's own lines, before the dated notes) and looks like them. If the bed has none, it goes after the summary and copies the look of the nearest bed's problems. Like a summary edit, it doesn't count as this shift's note. Undo, Refresh from Word and QR sync work as for notes.
   - **Imaging**, under Problems, copies every sentence under the bed that mentions CT, MRI or MRA (also CTA, CTP, CTV, CTH and MRV), with the shift tag of the note it was written in (`12/19D MRI brain: no new infarct.`), oldest first, so imaging dates and results are in one place. It reads the document, so it updates as notes are added; nothing extra is stored.
   - **Acuity** (beside the bed number at the top): pick High, Medium or Low. The grid shows it as a red, orange or grey stripe on the right of the bed. It can also be set from the hold menu.
   - **Floor orders** and **Night team note** (under Mark seen, and in the hold menu). Tap **Floor orders** when the patient's orders to go to the floor are in: the grid shows a FLOOR tag under the bed number until you clear it or a new patient is admitted. Tap **Night team note** when the night team already wrote the patient's note: the grid shows 🌙. It is for the day team, so it is only offered and shown while you are on a day shift, and it goes with the other shift marks (6 hours after the shift ends). The home screen counts both. They stay on the phone, never go into the document, and don't change whether a bed counts as updated or earn a candy.
   - **Tasks** (under Mark seen): a to-do list for the patient. Type a task and tap **Add**. A task stays, on every shift, until you tick it; a ticked task stays struck through until 6 hours after that shift ends. The grid shows open tasks as ☐2 and the home screen counts them.
   - **Move to another bed** (at the bottom, or in the hold menu) moves the patient to a bed with no patient: the bed line gets the new number and goes to its place in order, the lines under it go with it (formatting kept), and the old bed shows as open. Marks, floor orders, checklist, exam, drains, admit day, team, acuity, tasks and reminders go with the patient. Undo moves them back. Refresh from Word replays a move only if the old bed still has the same patient and the new bed is still free; otherwise it is listed to redo.
   - **Exam & drains** (under Tasks): tap **EVD** or **Lumbar drain** to mark a drain; a box for the drain's level, open or clamped and output appears. The grid shows a purple stripe and an EVD, LD or EVD+LD tag, and the home screen counts beds with a drain. **Physical exam** holds the latest exam with when it was saved; **Edit** changes it and **Add exam to note** puts it into the note box (`Exam: ...`) so it can go into the document with Insert. Admit day, team, exam and drains stay on the phone, never go into the document unless you add them to a note, and are kept until a new patient is admitted to the bed (not cleared at shift change). If someone else puts a different patient in the bed in Word, the old patient's are not shown.
   - **Daily checklist** (under Exam & drains, folded: tap its title to open or close it, and the phone remembers which): tick SAT/SBT, sedation, lines, prophylaxis, glucose, antibiotics, code status and family update as you go. **Edit list** changes the items. Ticks stay on the phone, never go into the document and are kept until 6 hours after the shift ends (midnight after a day shift, noon after a night); the grid shows progress such as 5/8.
   - **Reminders** (above the checklist): type what and pick a time, then tap **Add**. A time already past today means tomorrow. Due reminders are listed at the top of the home screen with **Done**, the bed shows ⏰ on the grid, and a message pops up when one comes due while the app is open. They stay on the phone, never go into the document, and are dropped when a new patient is admitted to the bed. A web app can't alert you while it's closed, so tick **Also add to iOS Reminders** to send each one to the Reminders app as well (set up the Handoff Reminder shortcut below). That copy goes into Reminders, and to iCloud if you sync it, so write the task and bed only, never a name.
   - A note only goes into the document when you tap **Insert**. Text left in the box is kept as a draft: the bed shows ✎ on the grid, and the review screen lists it with a button to insert it, so an export can't leave it out unnoticed. Leaving a bed with an unsaved problem, summary or line edit asks first.
   - Under **All text for this bed** you see every line of that patient's block.
   - Lines from this shift have a teal bar and an **Edit** button. Tap it to change the text after the tag, or to delete the line. Older lines are read-only.
   - "This shift" means lines added or edited in this session, plus any line starting with the current shift's tag (or the override tag while backfilling). So if you open the document again later in the shift, the lines you wrote earlier can be edited, and those beds already show as done.
   - **Insert & next** inserts and opens the next bed that still needs an entry. **‹ ›** at the top, or a swipe left or right, moves between beds.
   - **Quick phrases** under the text box add a phrase you use often. **Edit phrases** changes the list (one per line, kept on the phone).
4. **Candy bar.** Above the grid, 🍬 counts one candy for each bed marked seen and one for each note signed this shift, towards 16. It follows the seen and signed marks, so it stays on the phone and resets with them.
5. **Check the grid.** Amber beds are not updated and green ✓ beds are done. Beds missing from the document are listed in red. Beds 32, 33, 35, 49, 51, 55, 65, 67, 69 and 71 don't exist on the unit, so they are never listed as missing.
   - **Order: Bed # / Acuity / My order** sorts the grid by bed number, by acuity (High first, beds without one last), or in your rounding order. The first time you pick My order, or with **Edit order**, a list opens: drag a bed by ≡ or use ↑ ↓; **Sort by acuity** and **Bed order** start the list from those. Insert & next and ‹ › follow the chosen order. The order is kept on the phone by bed number.
   - **Side 1 / Side 2 / Consults / Nights** above the grid picks which beds you see: Side 1 is beds 31–52, Side 2 is 53–72, Consults is every bed outside 31–72, and Nights is all of them. The counts, missing list, Insert & next, ‹ › and the review's "not updated" list follow the choice. The phone remembers it.
   - **Hold a bed** for its menu: **Seen**, **Note pended**, **Note signed**, **Floor orders**, **Night team note** (day shifts), **Empty this shift**, acuity (High, Medium, Low), **Move to another bed** and **Discharge patient**. Seen shows a blue outline, notes show a P or S badge, and an empty bed turns grey and no longer counts as not updated. These marks stay on the phone (they are never written into the document) and, except floor orders and acuity, are kept until 6 hours after the shift ends (midnight after a day shift, noon after a night), or until you tap Clear all.
   - **Discharge patient** (in the hold menu, or at the bottom of the bed screen) removes the patient's whole block from the document: the bed line and every line under it. It asks first and lists the lines that will go; for the last bed in the document it warns that everything after it goes too, so check that no other section is caught. A bed in a table loses its row, and a bed in a text box loses the text box. The bed then shows as **open** (dashed) in the grid. Undo puts the patient back.
   - **Admit**: tap an open bed, or tap **+ Admit patient**, and type the patient line. It goes in as a bed line in bed-number order, formatted like the other bed lines, with a dividing line between the new patient and the one below: where patients are table rows the new patient gets its own row, otherwise the blank or ruled lines the document uses between patients are copied (or, if it has none, a ruled line is added). Undo removes the divider too. The bed's seen, note, night team note, floor orders and empty marks are cleared for the new patient. To admit into a bed that still has a patient, discharge them first. Tap a red missing bed to fill that number. Numbers outside 31–72 work too; the phone remembers them so they are found again next time.
   - Refresh from Word replays discharges and admissions too. If the newer copy already has that bed empty, or already has the patient you admitted, it counts as done. If someone else put a different patient in the bed, it is listed for you to sort out by hand.
   - **Refresh from Word**: if anyone else edits the handoff, share the newest copy to **Send to Handoff** and tap Refresh from Word before exporting. It loads that copy and puts your changes back on top, so theirs aren't overwritten. Anything that no longer fits (for example a line you edited that they changed) is listed for you to redo. Your lines are only put back under the same patient: if a bed's patient line is different in the newer copy (someone discharged and admitted, or changed the bed line), your lines for that bed are listed instead, never added under the new patient. It asks first if the copy has a different file name from the one you opened, or was last saved before it. The list stays until you tap Dismiss, even if iOS closes the app. Opening or pasting a newer copy of the same file offers the same thing.
6. **Opened from OneDrive: tap Export, then Save to OneDrive.** The review screen lists every change, bed by bed. **Save to OneDrive** replaces the handoff in OneDrive with your version in one tap.
   - If someone else saved the file in OneDrive after you opened it, Save stops and offers to load their version and put your changes back on top (as Refresh does), so their changes are kept. Check, then tap Save again.
   - If someone has the file open in a way that locks it, OneDrive won't let anything replace it. Handoff then saves your version beside it, named for the shift (`sign out (Handoff 12-10N).docx`), and says so. Tap Save again later to replace the original once it's closed, or open the copy in Word, Select All, Copy, then open the original and Paste over everything.
   - **Refresh from OneDrive** on the home screen loads the newest version at any time and keeps your changes on top.
   - Sign-in lasts about a day; when it runs out, tapping a OneDrive button signs you in again and comes back to Handoff (tap Save again if you were saving).
   **Otherwise: tap Export**. The review screen lists every line you added, edited or deleted, bed by bed, and the beds still not updated. It also shows when your copy of the handoff was last saved: Export replaces the whole file, so if anyone may have edited it since, go back and Refresh from Word first. Tap **Export** there, then save it over the original through Word:
   - On a computer (Chrome or Edge) there is no share sheet: Export opens a Save window. Pick the handoff file itself and answer Yes to replace it, with the file closed in Word. Other browsers download a separate copy, which does not change the original.
   - In the share sheet choose **Word**.
   - In Word tap **⋯** → **Save a Copy**, pick the folder the handoff lives in (OneDrive › Handoff Updates), keep the name and tap **Replace** when Word asks. The export already has the same name as the file you opened, so this keeps one up-to-date document.
   - Don't use **Save to Files**: iOS never replaces there, it saves a second file named `... 2.docx`. Just opening the export in Word without Save a Copy also leaves a separate copy.
7. **Open the document and check it** before relying on it. Then tap **Clear all**. It asks first while the session has changes, because an export only opens the share sheet and can't tell whether the file was saved.

## Sync with phone or laptop (QR codes)
Moves your work between the phone and a laptop (or another phone) with no internet and no server: one device shows QR codes, the other reads them with its camera.
1. Open the **same handoff** on both devices (OneDrive, Files or Paste from Word).
2. On the device that has the work, tap **Sync with phone or laptop** (bottom of the home screen) → **Send from this device**. It shows a code like `KH8R-ZS6A` and a QR code; with more data, several QR codes play in a loop.
3. On the other device tap **Sync with phone or laptop** → **Receive on this device**, allow the camera, and hold it 20–40 cm from the first screen (brightness up) until it says all codes are read. **Pause** and **Next code ›** on the sender step through them by hand if one is slow to read.
4. Type the code shown on the sender and tap **Merge into this device**.

What goes across: your document changes this session (notes, edits, deletions, admits, discharges, moves, summary edits) and the phone-only data: seen, pended, signed and night team note marks, floor orders, empty beds, checklist ticks and items, exam and drains (with exam history), admit day, team, acuity, tasks, reminders, rounding order, quick phrases, extra bed numbers and unsent drafts. Device settings (side, sort, folded checklist) stay on each device.

How it merges: document changes go on top of the receiver's own, as Refresh from Word does. Changes the receiver already has are skipped, so syncing twice adds nothing twice; changes that no longer fit (another patient in that bed, an edited line that changed) are listed to redo. Undo takes merged changes back one at a time. For phone-only data each bed (and each reminder) is merged on its own and the device that changed it last wins, so clearing a mark on one device clears it on the other. Each change is timed by the device's clock.

Privacy: the QR codes hold patient information (the same as the handoff), so they are encrypted (AES-256-GCM, key from PBKDF2-SHA-512 with 210,000 rounds) with the random 8-character code shown on the sender. The code is never in the QR codes, so a photo of the screen is useless without it. Nothing is uploaded, and there is deliberately no copy-as-text fallback, since that would send patient information off the device.

## OneDrive (set up once)
Handoff signs in with its own Microsoft app registration, so there is no app to register. Tap **Open from OneDrive**, sign in with your **work or school** account (personal Microsoft accounts are not accepted), accept, then pick the folder and the handoff.

The registration is multi-tenant (any organisation's work or school accounts), signs in through `login.microsoftonline.com/organizations`, has the single-page-app redirect URI `https://warmarkn.github.io/handoff-inserter/` and asks for the delegated Microsoft Graph permissions **Files.ReadWrite** and **User.Read**. The app ID is `f0a3db64-fae5-4c57-a52f-ae7377c319bd`.

A hospital or university may require an admin to approve **Files.ReadWrite** for an outside app before anyone can use it (USF may); Microsoft's sign-in says "Need admin approval" if so. Then ask IT to grant admin consent for the Handoff app. **Sign out of Microsoft** (in OneDrive setup) removes the sign-in from the phone.

To use a different app registration instead, register a single-page app with the redirect URI shown in **OneDrive setup** and the two permissions above, then paste its **Application (client) ID** there. Clearing the box goes back to the built-in app.

## iOS Shortcuts (set up once)
A web app on iPhone can't appear in Word's share sheet, so a shortcut made in the **Shortcuts** app brings the document over. (Saving goes through Word, above. The Shortcuts app can't write into OneDrive folders, so a save shortcut only works if the handoff is in iCloud Drive.)

**Send to Handoff** (brings a document over from Word)
1. New shortcut, named `Send to Handoff`. Tap ⓘ → turn on **Show in Share Sheet**, types **Files** only.
2. Add **Base64 Encode** on the Shortcut Input. Set **Line Breaks** to **None**.
3. Add **Text**. On the first line insert **Shortcut Input**, tap it and choose **Name**. On the second line insert **Base64 Encoded**.
4. Add **Copy to Clipboard** with that Text. Under its options turn on **Local Only** and set **Expire At** to `In 5 minutes`, so the document doesn't sit on the clipboard or go to your Mac.
5. Optional: add **Show Notification** saying `Open Handoff and tap Paste from Word`.

Try it with a test document first.

**If Paste from Word says there's no Word document**, the message says what it found instead:
- *Clipboard is empty*: the shortcut didn't run to the end, or the clipboard expired. Check that **Expire At** really reads `In 5 minutes` (an empty or past date clears it at once); if unsure, turn Expire At off.
- *Ordinary text*: Copy to Clipboard is copying the wrong thing. It must copy the **Text** from step 3, and that Text must contain **Base64 Encoded** (not Shortcut Input itself).
- *Encoded data, but not a Word document*: Base64 Encode is encoding something other than the shared file. Its input must be **Shortcut Input**.
- *A PDF* or *a link*: in Word use **Send a Copy** with the **Word Document** format.
To check the shortcut with a test document, run it from Word, then paste into a new note: the note should show the file name followed by text starting `UEsDB`. Name and code on the same line is fine.

**Handoff Reminder** (optional: puts a reminder into iOS Reminders with an alert)
1. New shortcut, named exactly `Handoff Reminder`. Don't turn on Show in Share Sheet.
2. Add **Split Text**: Shortcut Input, by **New Lines**.
3. Add **Get Item from List**: **First Item** of Split Text. Then **Get Item from List**: **Last Item** of Split Text, and after it **Get Dates from Input** on that item.
4. Add **Add New Reminder**: the title is the First Item, tap **Show More**, turn on **Remind Me** at the **Dates** from step 3, and pick the list you want.
5. In Handoff, tick **Also add to iOS Reminders** under a bed's reminders. Adding one opens Shortcuts, which runs this and leaves the reminder in Reminders. Swipe back to Handoff.

A **Changes not saved** line on the home screen says since when, with **Save to OneDrive** (or **Review & export**) next to it. It turns orange after 30 minutes, and in the last half hour before 18:00 and 06:00.

**Tag.** The tag comes from the clock:
- 06:00–17:59 → D
- 18:00–23:59 → N
- 00:00–05:59 → N, dated the previous day

**Shift change.** After 18:00 (or 06:00) the app keeps tagging notes with the shift you were working, so a late note for the day still gets the day's tag. A banner on the home and bed screens asks once: **Keep** that shift, or **Switch** to the new one. Six hours after your shift ended it goes back to the clock on its own. The tag shows in orange whenever it differs from the clock.

To backfill, tap **Change** next to the tag. The override stays on (shown in orange) until you tap **Use clock**.

**Resume.** The loaded document, your entries and edits, and any unsent drafts are saved on the phone. If iOS closes the app, reopen it and tap **Resume**. iOS may clear this storage if the app sits unused, so export promptly. Saved data contains PHI; follow your institution's policy.

**Undo.** Reverses the most recent change: an insertion, an edit or a delete. You can repeat it.

## Install on iPhone (once)
1. Open the GitHub Pages URL in **Safari**.
2. Tap Share → **Add to Home Screen**.
3. Launch it once while online. After that it works offline. To check, turn on airplane mode and relaunch.

## Develop
```
npm install
npm test          # unit tests: detection, insertion, tags, python-docx round trip
CHROME_PATH=... npm run e2e   # headless Chrome (iPhone emulation) full flow against docs/
CHROME_PATH=... npm run e2e:sync   # QR sync: phone shows codes, a laptop reads them through a fake camera (needs Pillow)
npm run build     # src/* + JSZip -> docs/index.html, stamps docs/sw.js version
npm run fixture   # regenerate fixtures/synthetic-handoff.docx (fake data)
python3 tools/make_icons.py
```
- `src/core.js`: finds beds (31–72, longest ascending run, so a stray "40 mg" is ignored), inserts entries that copy the paragraph and run formatting, and replaces or deletes a paragraph with exact undo.
- `src/tag.js`: shift tag logic.
- `src/app.js`: UI, IndexedDB resume, export.
- `src/sync.js`: QR sync: base45 framing, encryption, and the per-bed merge of phone-only data. QR codes are drawn with qrcode-generator (MIT) and read with jsQR (Apache-2.0), or the browser's BarcodeDetector where it has one; both are inlined by the build.
- `src/onedrive.js`: Microsoft sign-in (authorization code + PKCE, redirect flow, no library) and the Graph calls: list folders, download, replace with an If-Match check, save a copy when locked.
- `docs/` is the deployable site and is what GitHub Pages serves. Run `npm run build` before committing. The service worker version changes automatically, so phones pick up the new build on their next launch or the one after.

`.gitignore` excludes every `.docx` except the synthetic fixture, so a real handoff can't be committed by accident.

## Before clinical use
Test with a **blank copy of the real template** on the phone. Check that every bed is detected and that inserted lines land in the right place with matching formatting. Two things are less reliable: documents with tracked changes, and documents with complex nested tables.

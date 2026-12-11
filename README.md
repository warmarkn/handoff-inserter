# Handoff Inserter

An offline iPhone web app that adds dated entries (`10/16D Extubated, tolerating RA.`) to the right bed's block in the handoff .docx. Design: [handoff-app-spec.md](handoff-app-spec.md).

Everything runs on the phone. There are no network calls (a CSP `connect-src 'none'` enforces it), no analytics and no LLM. The page holds no patient data.

## Daily use
1. **Keep the handoff in OneDrive or iCloud** so it shows up in the Files app. Set up the two shortcuts below once.
2. **Get the document into Handoff**, either way:
   - From **Word**: tap Share → **Send a Copy** → **Send to Handoff**. Then open **Handoff** and tap **Paste from Word** (and **Paste** when iOS asks).
   - From **Files**: open Handoff, tap **Open handoff .docx** and pick the file.
3. **Tap a bed.** The keyboard comes up; tap its mic to dictate. The preview shows the block's last line and your new line under it. Tap **Insert**.
   - At the top, **Summary** shows the first paragraph under the bed line (usually the patient summary; tap it to see all of it). **Since last shift** lists what was written last shift and this shift, so overnight events are the first thing you see on day rounds. An untagged line under a tagged one counts as part of that entry.
   - **Daily checklist** (under Mark seen): tick SAT/SBT, sedation, lines, prophylaxis, glucose, antibiotics, code status and family update as you go. **Edit list** changes the items. Ticks stay on the phone, never go into the document and reset at shift change; the grid shows progress such as 5/8.
   - Under **All text for this bed** you see every line of that patient's block.
   - Lines from this shift have a teal bar and an **Edit** button. Tap it to change the text after the tag, or to delete the line. Older lines are read-only.
   - "This shift" means lines added or edited in this session, plus any line starting with the current shift's tag (or the override tag while backfilling). So if you open the document again later in the shift, the lines you wrote earlier can be edited, and those beds already show as done.
   - **Insert & next** inserts and opens the next bed that still needs an entry. **‹ ›** at the top, or a swipe left or right, moves between beds.
   - **Quick phrases** under the text box add a phrase you use often. **Edit phrases** changes the list (one per line, kept on the phone).
4. **Check the grid.** Amber beds are not updated and green ✓ beds are done. Beds missing from the document are listed in red.
   - **Hold a bed** for its menu: **Seen**, **Note pended**, **Note signed**, **Empty this shift** and **Discharge patient**. Seen shows a blue outline, notes show a P or S badge, and an empty bed turns grey and no longer counts as not updated. These marks stay on the phone (they are never written into the document) and reset when the shift changes or you tap Clear all.
   - **Discharge patient** (in the hold menu, or at the bottom of the bed screen) removes the patient's whole block from the document: the bed line and every line under it. It asks first and lists the lines that will go; for the last bed in the document it warns that everything after it goes too, so check that no other section is caught. A bed in a table loses its row, and a bed in a text box loses the text box. The bed then shows as **open** (dashed) in the grid. Undo puts the patient back.
   - **Admit**: tap an open bed, or tap **+ Admit patient**, and type the patient line. It goes in as a bed line in bed-number order, formatted like the other bed lines, and the bed's seen, note and empty marks are cleared for the new patient. To admit into a bed that still has a patient, discharge them first. Tap a red missing bed to fill that number. Numbers outside 31–72 work too; the phone remembers them so they are found again next time.
   - Refresh from Word replays discharges and admissions too. If the newer copy already has that bed empty, or already has the patient you admitted, it counts as done. If someone else put a different patient in the bed, it is listed for you to sort out by hand.
   - **Refresh from Word**: if anyone else edits the handoff, share the newest copy to **Send to Handoff** and tap Refresh from Word before exporting. It loads that copy and puts your changes back on top, so theirs aren't overwritten. Anything that no longer fits (for example a line you edited that they changed) is listed for you to redo. Your lines are only put back under the same patient: if a bed's patient line is different in the newer copy (someone discharged and admitted, or changed the bed line), your lines for that bed are listed instead, never added under the new patient. It asks first if the copy has a different file name from the one you opened, or was last saved before it. The list stays until you tap Dismiss, even if iOS closes the app. Opening or pasting a newer copy of the same file offers the same thing.
5. **Tap Export**. The review screen lists every line you added, edited or deleted, bed by bed, and the beds still not updated. It also shows when your copy of the handoff was last saved: Export replaces the whole file, so if anyone may have edited it since, go back and Refresh from Word first. Tap **Export** there, then choose **Save Handoff** in the share sheet. The export has the same name as the file you opened, and the shortcut writes it over that file, so you keep one up-to-date document.
   - Don't use **Save to Files** for this: iOS never replaces there, it saves a second file named `... 2.docx`. Choosing **Word** in the share sheet also makes a new copy each time.
6. **Open the document and check it** before relying on it. Then tap **Clear all**. It asks first while the session has changes, because an export only opens the share sheet and can't tell whether the file was saved.

## iOS Shortcuts (set up once)
A web app on iPhone can't write over a file in Files and can't appear in Word's share sheet. These two shortcuts, made in the **Shortcuts** app, do those two jobs.

**Save Handoff** (replaces the file when you export)
1. New shortcut, named `Save Handoff`. Tap ⓘ → turn on **Show in Share Sheet**. Under Share Sheet types, keep only **Files**.
2. Add **Save File**. It saves the Shortcut Input.
3. Turn off **Ask Where to Save**, tap the folder and pick the folder the handoff lives in (the OneDrive or iCloud folder).
4. Turn on **Overwrite If File Exists**.

**Send to Handoff** (brings a document over from Word)
1. New shortcut, named `Send to Handoff`. Tap ⓘ → turn on **Show in Share Sheet**, types **Files** only.
2. Add **Base64 Encode** on the Shortcut Input. Set **Line Breaks** to **None**.
3. Add **Text**. On the first line insert **Shortcut Input**, tap it and choose **Name**. On the second line insert **Base64 Encoded**.
4. Add **Copy to Clipboard** with that Text. Under its options turn on **Local Only** and set **Expire At** to `In 5 minutes`, so the document doesn't sit on the clipboard or go to your Mac.
5. Optional: add **Show Notification** saying `Open Handoff and tap Paste from Word`.

Try both with a test document first. If the OneDrive folder can't be picked in Save File, keep the handoff in iCloud Drive instead.

**If Paste from Word says there's no Word document**, the message says what it found instead:
- *Clipboard is empty*: the shortcut didn't run to the end, or the clipboard expired. Check that **Expire At** really reads `In 5 minutes` (an empty or past date clears it at once); if unsure, turn Expire At off.
- *Ordinary text*: Copy to Clipboard is copying the wrong thing. It must copy the **Text** from step 3, and that Text must contain **Base64 Encoded** (not Shortcut Input itself).
- *Encoded data, but not a Word document*: Base64 Encode is encoding something other than the shared file. Its input must be **Shortcut Input**.
- *A PDF* or *a link*: in Word use **Send a Copy** with the **Word Document** format.
To check the shortcut with a test document, run it from Word, then paste into a new note: the note should show the file name followed by text starting `UEsDB`. Name and code on the same line is fine.

**Tag.** The tag comes from the clock:
- 06:00–17:59 → D
- 18:00–23:59 → N
- 00:00–05:59 → N, dated the previous day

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
npm run build     # src/* + JSZip -> docs/index.html, stamps docs/sw.js version
npm run fixture   # regenerate fixtures/synthetic-handoff.docx (fake data)
python3 tools/make_icons.py
```
- `src/core.js`: finds beds (31–72, longest ascending run, so a stray "40 mg" is ignored), inserts entries that copy the paragraph and run formatting, and replaces or deletes a paragraph with exact undo.
- `src/tag.js`: shift tag logic.
- `src/app.js`: UI, IndexedDB resume, export.
- `docs/` is the deployable site and is what GitHub Pages serves. Run `npm run build` before committing. The service worker version changes automatically, so phones pick up the new build on their next launch or the one after.

`.gitignore` excludes every `.docx` except the synthetic fixture, so a real handoff can't be committed by accident.

## Before clinical use
Test with a **blank copy of the real template** on the phone. Check that every bed is detected and that inserted lines land in the right place with matching formatting. Two things are less reliable: documents with tracked changes, and documents with complex nested tables.

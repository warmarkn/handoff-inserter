# Handoff Inserter: Design Spec

Status: planning only, not built.

## Purpose
An iPhone app-like tool (PWA) that inserts hospital course text into the correct patient block of an existing handoff Word document (.docx). No LLM, no scrubbing. Everything runs on the phone; the only network calls are to Microsoft sign-in and Graph when the user opens and saves the handoff in OneDrive.

## Platform
- Progressive web app: a single HTML file added to the iPhone home screen from Safari.
- Launches full-screen, works offline, no App Store or developer account.
- Libraries bundled into the file (no CDN calls at runtime): JSZip for reading/editing the .docx.
- The page contains no patient data. Host it somewhere you control, not a shared link.

## Workflow
1. Open the app and pick the handoff .docx from Files, or share it from Word to the "Send to Handoff" shortcut and tap Paste from Word.
2. The app scans the document and lists the beds it finds.
3. Tap a bed, type or dictate the entry (iOS keyboard mic).
4. Preview shows the tag and where the text will land. Tag can be overridden.
5. Tap Insert. Repeat for other beds.
6. Tap Export. The share sheet gets the edited document under the opened file's name. Open it in Word and Save a Copy over the original (Word offers Replace for OneDrive files).

## Document structure assumptions
- Each patient block starts with a paragraph beginning with a typed bed number.
- Bed number is typed text (not Word auto-numbering), followed by a space.
- Bed numbers range 31 to 72, in ascending order through the document.
- A block runs from its bed paragraph until the next bed paragraph (or end of document for the last).

## Bed detection rules
- A paragraph counts as a bed start if it begins with an integer 31-72 followed by a space.
- Numbers must be strictly ascending. A matching paragraph that breaks ascending order is ignored (filters stray matches like "40 mg" inside a block).
- Beds expected but not found in the document are flagged separately (skipped or mistyped numbers).
- Also scan tables and text boxes if bed lines are located there.

## Insertion rules
- Insert a new paragraph at the end of the block, after the last non-empty paragraph and before the next bed paragraph (ignore trailing blank paragraphs).
- New paragraph copies the paragraph and run formatting (font, size, spacing, indent) of the block's body text.
- Append only for older text: lines from earlier shifts are never modified or deleted.
- Lines from the current shift can be edited or deleted: lines added or edited this session, and lines starting with the current shift tag (clock or override). This covers reopening your own export later in the same shift. The tag itself is kept; only the text after it changes. Edits keep the paragraph's formatting and can be undone.
- Multiple entries in the same bed stack in the order entered.
- The export keeps the opened file's name. iOS web apps cannot write to Files directly and Save to Files never replaces (it adds " 2"), and the Shortcuts app cannot write into OneDrive folders, so overwriting goes through Word's Save a Copy, which offers Replace. iOS web apps cannot be share targets either, so a document arrives from Word through the Send to Handoff shortcut and the clipboard.

## Entry format
`<tag> <text>`, e.g. `10/16D Extubated, tolerating RA.`

Tag = `M/D` + shift letter, no space between date and letter, single space before the text. No leading zeros on month or day (`10/6D`, not `10/06D`).

### Shift letter and date (from the phone clock at Insert)
| Local time | Letter | Date used |
|---|---|---|
| 06:00 to 17:59 | D | today |
| 18:00 to 23:59 | N | today |
| 00:00 to 05:59 | N | previous day |

- Month and year rollover handled (3am on 11/1 gives `10/31N`; 3am on 1/1 gives `12/31N`).
- Tag is shown in the preview and can be overridden (date and D/N) before inserting, for backfilling or late notes.
- Uses the phone's local time zone.

## Not-updated checklist
- Main screen lists every detected bed.
- A check appears next to each bed that has received an entry this session.
- Beds without an entry are highlighted so skipped patients are obvious before export.
- Beds missing from the document are flagged separately.
- Checks reset when a new document is loaded.

## Workflow aids (Dec 2026)
- Refresh from Word: load the newest copy and replay this session's changes onto it, matching lines by bed and text. Changes already in that copy are skipped; ones that can't be placed are listed, never guessed. Each line change records the bed line at the time; if the newer copy's bed line differs, the change is listed, never put under another patient. A copy with a different file name, or one last saved before the open copy, needs confirming first. The list is kept with the saved session until dismissed. A replayed discharge that now removes more lines than when it was made is listed too.
- Insert & next, previous/next bed buttons and swipe.
- Long-press bed menu: Seen, Note pended / Note signed, Empty this shift. Phone-only marks keyed to the shift tag; never written to the document.
- Review screen before export: every pending change by bed, and beds not updated.
- Quick phrases, editable, stored on the phone.
- Bed screen top: the first paragraph under the bed line as the patient summary, then "Since last shift": lines tagged with the previous or current shift (an untagged line belongs to the tagged line above it) plus this session's lines.
- The summary can be edited from its card (the one older line that can be): Save confirms with old and new text, it is an ordinary edit for undo and refresh, and it doesn't make the bed "updated".
- Shift change: the shift of your last change or mark is kept past 18:00/06:00 for notes, marks and ticks; a banner asks once (Keep / Switch). After 6 hours past that shift's end the clock's shift is used.
- Reminders per bed (text + time, phone only): due ones listed on the home screen and flagged on the grid, a toast while open; optional copy to iOS Reminders through the "Handoff Reminder" shortcut (shortcuts:// URL, title line + date line). Cleared on admit, dropped 12 h after due.
- Unsaved-changes line on the home screen with one-tap Save/Export; orange after 30 min or in the last 30 min of a shift.
- Daily checklist per bed (SAT/SBT, sedation/delirium, lines, prophylaxis, glucose/nutrition, antibiotics, code status, family). Items editable; ticks phone-only, keyed to the shift tag, cleared on admit; grid shows n/m.
- Admit a patient: a bed paragraph inserted in ascending order with the neighbouring bed line's formatting. Numbers outside 31–72 are remembered on the phone so detection finds them later. Admitting clears the bed's phone-only marks.
- Discharge a patient: remove the whole block (bed line through the blank paragraphs before the next bed; for the last bed, through its last line). A table row, a whole table or the paragraph holding a text box is removed when all its text belongs to the block; a cell or text box that would be left with no paragraph gets an empty one; a paragraph carrying a section break keeps the break and loses its text. Nothing outside the block is removed. The bed shows as open until a patient is admitted. Undo restores the block exactly. The confirmation lists the lines that go and, for the last bed, warns that everything to the end of the document goes. This is the one change that deletes older lines: it removes the patient, not a note.

## Data safety (Dec 2026)
- Export replaces the whole file, so the home screen and review screen show when the open copy was last saved (docProps/core.xml), and the export stamps its own save time.
- The session is written to storage at once when the app goes to the background, and a failed save is reported.
- Clear all and opening another document ask first whenever the session has changes, exported or not.

## UI notes
- Single-column, large tap targets, one bed's entry screen at a time.
- Bed list as a scrollable grid or list with status (updated / not updated).
- Preview of the insertion point (the last line of the block above, the new line below).
- The bed screen lists the full text of the block, with this shift's lines marked and editable.
- Undo for the last change (insert, edit or delete) before export.

## Privacy and safety
- No network calls after the page loads except Microsoft sign-in and Graph for OneDrive open and save (CSP limits connect-src to Microsoft hosts); no analytics.
- Drafts and session state live in memory by default. Optional local-storage draft saving, with a clear-all button.
- iOS may clear web storage if the app goes unused, so treat it as a scratchpad and export promptly.
- Edited file contains PHI. Handle the exported copy per institutional policy.
- Check institutional policy on PHI on personal devices.

## Edge cases and risks
- Tracked changes, text boxes, or heavily nested tables may make placement less reliable.
- A block with no body paragraph (bed line only): fall back to formatting of the bed paragraph.
- Bed paragraph that is the last paragraph in the document: append after it.
- Template changes: if bed formatting changes between shifts, detection should still work because it relies only on the leading number.
- Always verify the exported document before relying on it.

## Open items
1. Confirm "M/DD" reads as month/day plus the letter D (current assumption).
2. Confirm single space between tag and text.
3. Test against a blank or fully de-identified copy of the real document to confirm anchors and formatting copy correctly (do not upload real PHI).

## Out of scope (for now)
- De-identification or tokenization.
- LLM integration.
- Overwriting the original file in place.
- Custom dictation button (use the iOS keyboard mic).

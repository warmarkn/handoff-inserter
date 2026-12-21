// Shift tag logic. Tag = M/D + D|N, no leading zeros, e.g. "10/16D".
//   06:00-17:59 -> D, today
//   18:00-23:59 -> N, today
//   00:00-05:59 -> N, previous day

export function shiftFor(now) {
  const h = now.getHours();
  if (h >= 6 && h < 18) return { date: dayOf(now, 0), letter: 'D' };
  if (h >= 18) return { date: dayOf(now, 0), letter: 'N' };
  return { date: dayOf(now, -1), letter: 'N' };
}

// Local midnight of `d` shifted by `offset` days; Date handles month/year rollover.
function dayOf(d, offset) {
  return new Date(d.getFullYear(), d.getMonth(), d.getDate() + offset);
}

export function formatTag(date, letter) {
  return `${date.getMonth() + 1}/${date.getDate()}${letter}`;
}

export function makeTag(now = new Date()) {
  const s = shiftFor(now);
  return formatTag(s.date, s.letter);
}

// "2026-10-17" <-> local Date, for <input type="date">.
export function toISODate(date) {
  const p = (n) => String(n).padStart(2, '0');
  return `${date.getFullYear()}-${p(date.getMonth() + 1)}-${p(date.getDate())}`;
}

export function fromISODate(s) {
  const [y, m, d] = s.split('-').map(Number);
  return new Date(y, m - 1, d);
}

// The shift before `s`: D on a day follows N of the day before; N follows D of the same day.
export function prevShift(s) {
  if (s.letter === 'N') return { date: s.date, letter: 'D' };
  return { date: new Date(s.date.getFullYear(), s.date.getMonth(), s.date.getDate() - 1), letter: 'N' };
}

// Leading tag of a line ("10/16D ..."), or null.
const LEAD_TAG = /^(\d{1,2}\/\d{1,2}[DN])(?=[\s:.,-]|$)/;
export function lineTag(text) {
  const m = LEAD_TAG.exec(text);
  return m ? m[1] : null;
}

// Lines written in any of `tags`. An untagged line belongs to the tagged line above it
// (a multi-paragraph entry); untagged lines before the first tag (the summary) don't count.
export function recentLines(lines, tags) {
  const want = new Set(tags);
  const out = [];
  let inRecent = false;
  for (const l of lines) {
    const t = lineTag(l.text);
    if (t) inRecent = want.has(t);
    if (inRecent) out.push(l);
  }
  return out;
}

// Phone-only marks (seen, note pended/signed, empty, checklist ticks) are kept for
// MARK_GRACE_HOURS after the shift they were made in ends. Tags whose marks are live at `now`:
// this shift's, plus the previous shift's while within the grace window.
export const MARK_GRACE_HOURS = 6;
export function liveMarkTags(now = new Date(), graceHours = MARK_GRACE_HOURS) {
  const cur = shiftFor(now);
  const tags = [formatTag(cur.date, cur.letter)];
  const start = new Date(cur.date.getFullYear(), cur.date.getMonth(), cur.date.getDate(), cur.letter === 'D' ? 6 : 18);
  if (now - start < graceHours * 3600e3) {
    const p = prevShift(cur);
    tags.push(formatTag(p.date, p.letter));
  }
  return tags;
}

// Imaging: every sentence in a bed's lines that mentions a CT or MR study, with the shift tag
// of the entry it was written in (an untagged line takes the tag of the tagged line above it;
// lines before the first tag, such as the summary, have none). Matches CT, MRI and MRA as
// whole words, plus CTA, CTP, CTV, CTH and MRV, in any case. The tag and any "//" are dropped
// from the sentence. In document order, so oldest first.
const IMAGING_RE = /\b(?:CT[AHPV]?|MR[AIV])\b/i;
export function imagingLines(lines) {
  const out = [];
  let tag = null;
  for (const l of lines) {
    const t = lineTag(l.text);
    if (t) tag = t;
    const body = (t ? l.text.slice(t.length) : l.text).replace(/^[\s:.,-]+/, '');
    // Sentence ends: . ! ? or ; followed by a space. "s/p" and "12/18" have no space, so stay whole.
    for (const s of body.split(/(?<=[.!?;])\s+/)) {
      const text = s.replace(/^\s*(?:\/\/\s*)?/, '').trim();
      if (text && IMAGING_RE.test(text)) out.push({ tag, text });
    }
  }
  return out;
}

// Saving a new physical exam for a patient. The exam it replaces goes into the dated history
// (newest first) unless it was saved in this same shift, when the new one is taken as a
// correction and replaces it. Returns the fields to store with the patient.
export const EXAM_HISTORY_MAX = 60;
export function saveExam(e, exam, now = new Date()) {
  const hist = [...((e && e.examHist) || [])];
  if (e && e.exam && e.examAt && makeTag(new Date(e.examAt)) !== makeTag(now)) hist.unshift({ at: e.examAt, exam: e.exam });
  return { exam, examAt: exam ? now.getTime() : null, examHist: hist.slice(0, EXAM_HISTORY_MAX) };
}

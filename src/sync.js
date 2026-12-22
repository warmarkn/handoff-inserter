// Sync between two devices by QR codes, with no server: one device shows a series of QR codes,
// the other reads them with its camera. The payload (this session's document changes and the
// phone-only data) is compressed and encrypted with AES-GCM under a key derived from a short
// random code that the sender shows on screen and the receiver types in. The codes alone are
// useless without it, so a photo of the screen gives nothing away.

// ---------- base45 (RFC 9285): bytes as QR alphanumeric characters, ~97% as dense as binary ----------
const B45 = '0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ $%*+-./:';

export function b45encode(bytes) {
  let out = '';
  for (let i = 0; i < bytes.length; i += 2) {
    if (i + 1 < bytes.length) {
      let n = bytes[i] * 256 + bytes[i + 1];
      const c = n % 45; n = (n - c) / 45;
      const d = n % 45; const e = (n - d) / 45;
      out += B45[c] + B45[d] + B45[e];
    } else {
      const n = bytes[i];
      out += B45[n % 45] + B45[Math.floor(n / 45)];
    }
  }
  return out;
}

export function b45decode(str) {
  const v = [...str].map((ch) => {
    const i = B45.indexOf(ch);
    if (i < 0) throw new Error('Not a Handoff sync code');
    return i;
  });
  const out = [];
  for (let i = 0; i < v.length; i += 3) {
    if (i + 2 < v.length) {
      const n = v[i] + v[i + 1] * 45 + v[i + 2] * 2025;
      if (n > 0xffff) throw new Error('Not a Handoff sync code');
      out.push(n >> 8, n & 0xff);
    } else {
      if (i + 1 >= v.length) throw new Error('Not a Handoff sync code');
      const n = v[i] + v[i + 1] * 45;
      if (n > 0xff) throw new Error('Not a Handoff sync code');
      out.push(n);
    }
  }
  return Uint8Array.from(out);
}

// ---------- frames: the payload split over several QR codes ----------
// Each code reads `HX1/<id>/<n>/<count>/<base45 part>`: id ties the codes of one send together.
export const FRAME_CHARS = 600;
const FRAME_RE = /^HX1\/([0-9A-Z]{4})\/(\d+)\/(\d+)\/(.*)$/s;

export function makeFrames(text, id, size = FRAME_CHARS) {
  const parts = [];
  for (let i = 0; i < text.length; i += size) parts.push(text.slice(i, i + size));
  if (!parts.length) parts.push('');
  return parts.map((p, i) => `HX1/${id}/${i + 1}/${parts.length}/${p}`);
}

// Collects codes as the camera reads them, in any order, repeats ignored.
export class FrameCollector {
  constructor() { this.reset(); }
  reset() { this.id = null; this.count = 0; this.parts = new Map(); }
  // Returns true when the code was a new part of a send.
  add(text) {
    const m = FRAME_RE.exec(text || '');
    if (!m) return false;
    const [, id, i, n] = m;
    const idx = Number(i), count = Number(n);
    if (!count || idx < 1 || idx > count) return false;
    // A code from a different send starts again (the sender started a new one).
    if (id !== this.id || count !== this.count) { this.id = id; this.count = count; this.parts = new Map(); }
    if (this.parts.has(idx)) return false;
    this.parts.set(idx, m[4]);
    return true;
  }
  get got() { return this.parts.size; }
  get done() { return this.count > 0 && this.parts.size === this.count; }
  missing() { return Array.from({ length: this.count }, (_, i) => i + 1).filter((i) => !this.parts.has(i)); }
  text() { return Array.from({ length: this.count }, (_, i) => this.parts.get(i + 1)).join(''); }
}

// ---------- the code typed on the receiver ----------
// 8 characters from 31 that can't be confused (no 0/O, 1/I/L): about 40 bits.
const CODE_ALPHABET = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789';
export const CODE_LENGTH = 8;

export function randomCode(rand = (n) => crypto.getRandomValues(new Uint8Array(n))) {
  let out = '';
  while (out.length < CODE_LENGTH) {
    for (const b of rand(16)) {
      // Rejection sampling keeps every character equally likely.
      if (b < 248 && out.length < CODE_LENGTH) out += CODE_ALPHABET[b % 31];
    }
  }
  return out;
}
export const showCode = (c) => `${c.slice(0, 4)}-${c.slice(4)}`;
// What the user typed, as the code: case, spaces and dashes don't matter.
export const normalizeCode = (s) => String(s || '').toUpperCase().replace(/[^0-9A-Z]/g, '');
export const codeOk = (c) => c.length === CODE_LENGTH && [...c].every((ch) => CODE_ALPHABET.includes(ch));

// ---------- compress + encrypt ----------
const VERSION = 1;
const ITERATIONS = 210000;
const enc = new TextEncoder(), dec = new TextDecoder();

async function streamBytes(bytes, stream) {
  const out = new Response(new Blob([bytes]).stream().pipeThrough(stream));
  return new Uint8Array(await out.arrayBuffer());
}
const deflate = (b) => streamBytes(b, new CompressionStream('deflate'));
const inflate = (b) => streamBytes(b, new DecompressionStream('deflate'));

async function deriveKey(code, salt) {
  const base = await crypto.subtle.importKey('raw', enc.encode(code), 'PBKDF2', false, ['deriveKey']);
  return crypto.subtle.deriveKey({ name: 'PBKDF2', salt, iterations: ITERATIONS, hash: 'SHA-512' },
    base, { name: 'AES-GCM', length: 256 }, false, ['encrypt', 'decrypt']);
}

// Object -> base45 text (version byte, salt, iv, ciphertext).
export async function seal(obj, code) {
  const salt = crypto.getRandomValues(new Uint8Array(16));
  const iv = crypto.getRandomValues(new Uint8Array(12));
  const key = await deriveKey(code, salt);
  const plain = await deflate(enc.encode(JSON.stringify(obj)));
  const ct = new Uint8Array(await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, key, plain));
  const out = new Uint8Array(1 + 16 + 12 + ct.length);
  out[0] = VERSION; out.set(salt, 1); out.set(iv, 17); out.set(ct, 29);
  return b45encode(out);
}

export class WrongCode extends Error {}

export async function open(text, code) {
  const b = b45decode(text);
  if (b[0] !== VERSION || b.length < 29 + 16) throw new Error('These codes come from a different version of Handoff. Update both devices and try again.');
  const key = await deriveKey(code, b.slice(1, 17));
  let plain;
  try {
    plain = await crypto.subtle.decrypt({ name: 'AES-GCM', iv: b.slice(17, 29) }, key, b.slice(29));
  } catch {
    throw new WrongCode('That code does not match. Check the code on the other device and type it again.');
  }
  return JSON.parse(dec.decode(await inflate(new Uint8Array(plain))));
}

// ---------- phone-only data: what is sent and how two copies are merged ----------
// How each localStorage key is kept: 'map' = an object keyed by bed (each bed merged on its
// own), 'list' = an array of { id } (each item on its own), 'whole' = one value,
// 'union' = an array of numbers, both kept. Device settings (which side, sort order,
// folded checklist) are not sent.
export const SYNC_KEYS = {
  'handoff.seen': 'map',
  'handoff.empty': 'map',
  'handoff.pended': 'map',
  'handoff.signed': 'map',
  'handoff.nightNote': 'map',
  'handoff.checks': 'map',
  'handoff.exam': 'map',
  'handoff.reminders': 'list',
  'handoff.round': 'whole',
  'handoff.checklist': 'whole',
  'handoff.phrases': 'whole',
  'handoff.extraBeds': 'union',
};

// The value as { entry: value }, so a change can be stamped per entry.
export function entries(kind, v) {
  if (v == null) return {};
  if (kind === 'map') return v && typeof v === 'object' && !Array.isArray(v) ? v : {};
  if (kind === 'list') return Object.fromEntries((Array.isArray(v) ? v : []).filter((x) => x && x.id != null).map((x) => [x.id, x]));
  return { '*': v };
}
function fromEntries(kind, e) {
  if (kind === 'map') return e;
  if (kind === 'list') return Object.values(e);
  return '*' in e ? e['*'] : undefined;
}

// Stamp key for an entry. Stamps are { 'key|entry': ms } and record deletions too, so a mark
// cleared on one device is cleared on the other instead of coming back.
export const stampKey = (key, entry) => `${key}|${entry}`;

// The entries of `key` whose value changed from `oldV` to `newV`.
export function changedEntries(key, oldV, newV) {
  const kind = SYNC_KEYS[key];
  if (!kind) return [];
  const a = entries(kind, oldV), b = entries(kind, newV);
  const out = [];
  for (const k of new Set([...Object.keys(a), ...Object.keys(b)])) {
    if (JSON.stringify(a[k]) !== JSON.stringify(b[k])) out.push(k);
  }
  return out;
}

// Merge another device's copy into ours, entry by entry: the newer change wins (a deletion
// counts as a change). With no stamps on either side (data from before sync existed) ours is
// kept and theirs fills in what we don't have. Returns { values: { key: value }, stamps,
// changed: number of entries taken from theirs }.
export function mergeData(mine, mineStamps, theirs, theirStamps) {
  const values = {}, stamps = { ...mineStamps };
  let changed = 0;
  for (const [key, kind] of Object.entries(SYNC_KEYS)) {
    if (!(key in theirs) && !Object.keys(theirStamps).some((s) => s.startsWith(`${key}|`))) continue;
    if (kind === 'union') {
      const a = Array.isArray(mine[key]) ? mine[key] : [], b = Array.isArray(theirs[key]) ? theirs[key] : [];
      const u = [...new Set([...a, ...b])].sort((x, y) => x - y);
      if (u.length !== a.length) { values[key] = u; changed += u.length - a.length; }
      continue;
    }
    const a = entries(kind, mine[key]), b = entries(kind, theirs[key]);
    const out = { ...a };
    let any = false;
    const names = new Set([...Object.keys(a), ...Object.keys(b)]);
    for (const s of Object.keys(theirStamps)) if (s.startsWith(`${key}|`)) names.add(s.slice(key.length + 1));
    for (const k of names) {
      const sk = stampKey(key, k);
      const ma = mineStamps[sk] || 0, tb = theirStamps[sk] || 0;
      const take = tb > ma || (tb === ma && !(k in a) && k in b);
      if (!take) continue;
      if (tb > ma) stamps[sk] = tb;
      if (JSON.stringify(a[k]) === JSON.stringify(b[k])) continue;
      if (k in b) out[k] = b[k]; else delete out[k];
      any = true;
      changed++;
    }
    if (any) values[key] = fromEntries(kind, out);
  }
  return { values, stamps, changed };
}

// Stamps older than this are dropped (nothing that old is still being merged).
export const STAMP_KEEP_MS = 4 * 86400e3;
export const pruneStamps = (st, now = Date.now()) => Object.fromEntries(Object.entries(st).filter(([, t]) => now - t < STAMP_KEEP_MS));

// OneDrive through Microsoft Graph: sign-in (OAuth 2 authorization code + PKCE, redirect flow,
// no library), browse folders, download a .docx, and replace it in place.
// Signs in with Handoff's own Microsoft app registration (work or school accounts in any
// organisation); OneDrive setup can still override the app ID.
// Nothing here runs until the user taps a OneDrive button.

// App registration "Handoff": multi-tenant (AzureADMultipleOrgs), SPA redirect DEFAULT_REDIRECT,
// delegated Graph Files.ReadWrite and User.Read.
export const DEFAULT_CLIENT_ID = 'f0a3db64-fae5-4c57-a52f-ae7377c319bd';
export const DEFAULT_REDIRECT = 'https://warmarkn.github.io/handoff-inserter/';
// Work and school accounts only, matching the registration's sign-in audience.
const AUTH = 'https://login.microsoftonline.com/organizations/oauth2/v2.0';
const GRAPH = 'https://graph.microsoft.com/v1.0';
const SCOPES = 'Files.ReadWrite User.Read offline_access openid profile';
// cfg2: app IDs saved before the built-in registration are dropped, with their sign-in.
const K_CFG = 'handoff.od.cfg2', K_TOK = 'handoff.od.tok', K_AUTH = 'handoff.od.auth', K_FILE = 'handoff.od.file';
const K_OLD_CFG = 'handoff.od.cfg';

const ls = {
  get: (k) => { try { return JSON.parse(localStorage.getItem(k)); } catch { return null; } },
  set: (k, v) => localStorage.setItem(k, JSON.stringify(v)),
  del: (k) => localStorage.removeItem(k),
};

try {
  if (localStorage.getItem(K_OLD_CFG) !== null) { ls.del(K_OLD_CFG); ls.del(K_TOK); }
} catch { /* no storage: nothing to migrate */ }

// Must match a redirect URI on the app registration exactly, so /index.html is dropped.
export const redirectUri = (loc = location) => loc.origin + loc.pathname.replace(/index\.html$/, '');
export const clientId = () => (ls.get(K_CFG) || {}).clientId || DEFAULT_CLIENT_ID;
export const customClientId = () => clientId() !== DEFAULT_CLIENT_ID;
// An empty ID goes back to the built-in app. A change of app signs out of the old one.
export function setClientId(id) {
  const next = String(id).trim() || DEFAULT_CLIENT_ID;
  if (next !== clientId()) ls.del(K_TOK);
  if (next === DEFAULT_CLIENT_ID) ls.del(K_CFG); else ls.set(K_CFG, { clientId: next });
}
export const lastFile = () => ls.get(K_FILE);
export const rememberFile = (f) => ls.set(K_FILE, f);
export const signedIn = () => !!ls.get(K_TOK);
export function signOut() { ls.del(K_TOK); ls.del(K_FILE); }

const b64url = (bytes) => btoa(String.fromCharCode(...new Uint8Array(bytes))).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
export function randomString(n = 32) { return b64url(crypto.getRandomValues(new Uint8Array(n))); }
export async function pkceChallenge(verifier) {
  return b64url(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier)));
}

export function authorizeUrl({ client, redirect, state, challenge, hint }) {
  const p = new URLSearchParams({
    client_id: client, response_type: 'code', redirect_uri: redirect, response_mode: 'query',
    scope: SCOPES, state, code_challenge: challenge, code_challenge_method: 'S256', prompt: 'select_account',
  });
  if (hint) p.set('login_hint', hint);
  return `${AUTH}/authorize?${p}`;
}

// Leaves the app for Microsoft's sign-in page; it comes back to this page with ?code=.
// `action` says what to continue with afterwards ('open' or 'save').
export async function signIn(action) {
  const client = clientId();
  if (!client) throw new Error('Enter the Microsoft app ID first.');
  const verifier = randomString(48), state = randomString(16);
  ls.set(K_AUTH, { verifier, state, action });
  location.assign(authorizeUrl({ client, redirect: redirectUri(), state, challenge: await pkceChallenge(verifier) }));
}

async function tokenRequest(params) {
  const r = await fetch(`${AUTH}/token`, {
    method: 'POST',
    headers: { 'content-type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({ client_id: clientId(), scope: SCOPES, ...params }),
  });
  const j = await r.json().catch(() => ({}));
  if (!r.ok) {
    const e = new Error(j.error_description ? j.error_description.split('\r\n')[0] : `Microsoft sign-in failed (${r.status}).`);
    e.code = j.error;
    throw e;
  }
  ls.set(K_TOK, { access: j.access_token, exp: Date.now() + (j.expires_in - 120) * 1000, refresh: j.refresh_token || (ls.get(K_TOK) || {}).refresh });
}

// On load: finish a sign-in that just came back. Returns the action to continue, or null.
export async function completeSignIn(loc = location) {
  const q = new URLSearchParams(loc.search);
  if (!q.has('code') && !q.has('error')) return null;
  history.replaceState(null, '', loc.pathname);
  const pending = ls.get(K_AUTH);
  ls.del(K_AUTH);
  if (q.has('error')) throw new Error(`Microsoft sign-in: ${(q.get('error_description') || q.get('error')).split('\r\n')[0]}`);
  if (!pending || q.get('state') !== pending.state) throw new Error('Sign-in reply did not match. Tap the OneDrive button again.');
  await tokenRequest({ grant_type: 'authorization_code', code: q.get('code'), redirect_uri: redirectUri(), code_verifier: pending.verifier });
  return pending.action || 'open';
}

class NeedSignIn extends Error {}
export const isNeedSignIn = (e) => e instanceof NeedSignIn;

async function accessToken() {
  const t = ls.get(K_TOK);
  if (!t) throw new NeedSignIn('Sign in to Microsoft.');
  if (t.access && Date.now() < t.exp) return t.access;
  if (!t.refresh) throw new NeedSignIn('Sign in to Microsoft again.');
  try {
    await tokenRequest({ grant_type: 'refresh_token', refresh_token: t.refresh });
  } catch (e) {
    // invalid_grant: the refresh token expired (24 hours for single-page apps) or was revoked.
    if (e.code === 'invalid_grant' || e.code === 'interaction_required') { ls.del(K_TOK); throw new NeedSignIn('Microsoft sign-in expired.'); }
    throw e;
  }
  return ls.get(K_TOK).access;
}

async function graph(path, opts = {}) {
  const token = await accessToken();
  const r = await fetch(path.startsWith('https:') ? path : GRAPH + path, {
    ...opts, headers: { ...(opts.headers || {}), authorization: `Bearer ${token}` },
  });
  if (r.status === 401) { ls.del(K_TOK); throw new NeedSignIn('Microsoft sign-in expired.'); }
  return r;
}

async function graphJson(path) {
  const r = await graph(path);
  if (!r.ok) throw new Error(await graphError(r));
  return r.json();
}

async function graphError(r) {
  const j = await r.json().catch(() => ({}));
  const msg = j.error && j.error.message;
  return `OneDrive: ${msg || `error ${r.status}`}`;
}

const itemPath = (f) => `/drives/${encodeURIComponent(f.driveId)}/items/${encodeURIComponent(f.id)}`;

// One folder's entries: folders and .docx files, folders first. `folder` null = the top level,
// which also lists "Shared with me" items (shared folders live on someone else's drive).
const SELECT = 'id,name,folder,file,cTag,eTag,lastModifiedDateTime,parentReference,remoteItem';
export async function listFolder(folder) {
  const entries = [];
  const add = (it) => {
    const remote = it.remoteItem;
    const target = remote || it;
    const isFolder = !!(target.folder || it.folder);
    if (!isFolder && !/\.docx$/i.test(it.name)) return;
    entries.push({
      name: it.name, folder: isFolder,
      driveId: (remote && remote.parentReference && remote.parentReference.driveId) || (it.parentReference && it.parentReference.driveId),
      id: target.id, shared: !!remote,
    });
  };
  const path = folder ? `${itemPath(folder)}/children` : '/me/drive/root/children';
  let next = `${path}?$top=200&$select=${SELECT}`;
  while (next) {
    const j = await graphJson(next);
    j.value.forEach(add);
    next = j['@odata.nextLink'] || null;
  }
  if (!folder) {
    try { (await graphJson('/me/drive/sharedWithMe')).value.forEach(add); } catch { /* not offered for every account */ }
  }
  entries.sort((a, b) => (b.folder - a.folder) || a.name.localeCompare(b.name));
  return entries;
}

export async function fileInfo(f) {
  const r = await graph(`${itemPath(f)}?$select=id,name,cTag,eTag,lastModifiedDateTime,lastModifiedBy,parentReference`);
  if (r.status === 404) throw new Error(`OneDrive: ${f.name} was not found. It may have been moved, renamed or deleted.`);
  if (!r.ok) throw new Error(await graphError(r));
  const j = await r.json();
  return {
    driveId: f.driveId, id: j.id, name: j.name, cTag: j.cTag, eTag: j.eTag,
    modified: j.lastModifiedDateTime, parentId: j.parentReference && j.parentReference.id,
    by: j.lastModifiedBy && j.lastModifiedBy.user && j.lastModifiedBy.user.displayName,
  };
}

// Someone has the file open in a way that blocks replacing it (Word without co-authoring,
// or a checkout). SharePoint answers 423 Locked; some setups answer 409 resourceLocked.
async function isLocked(r) {
  if (r.status === 423) return true;
  if (r.status !== 409) return false;
  const j = await r.clone().json().catch(() => ({}));
  return /lock/i.test(JSON.stringify(j.error || {}));
}

// Save `blob` as `name` in a folder, replacing an earlier file of that name (an earlier copy
// from this shift). Used when the original is locked.
export async function saveCopy(f, parentId, name, blob) {
  const r = await graph(`/drives/${encodeURIComponent(f.driveId)}/items/${encodeURIComponent(parentId)}:/${encodeURIComponent(name)}:/content?@microsoft.graph.conflictBehavior=replace`, {
    method: 'PUT',
    headers: { 'content-type': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' },
    body: blob,
  });
  if (!r.ok) throw new Error(await graphError(r));
  const j = await r.json();
  return { driveId: f.driveId, id: j.id, name: j.name };
}

// The newest content plus the tag that identifies it.
export async function download(f) {
  const r = await graph(`${itemPath(f)}?$select=id,name,cTag,eTag,lastModifiedDateTime,lastModifiedBy,@microsoft.graph.downloadUrl`);
  if (!r.ok) throw new Error(await graphError(r));
  const j = await r.json();
  // The download URL is pre-authenticated and allows cross-origin reads (/content's redirect may not).
  const d = await fetch(j['@microsoft.graph.downloadUrl']);
  if (!d.ok) throw new Error(`OneDrive download failed (${d.status}).`);
  return {
    bytes: await d.arrayBuffer(),
    info: { driveId: f.driveId, id: j.id, name: j.name, cTag: j.cTag, eTag: j.eTag, modified: j.lastModifiedDateTime },
  };
}

// Replace the file's content, only if it is still the version this session started from.
// Returns the new info, or { conflict: info } if someone else changed it since.
export async function replace(f, blob) {
  const now = await fileInfo(f);
  if (now.cTag !== f.cTag) return { conflict: now };
  const r = await graph(`${itemPath(f)}/content`, {
    method: 'PUT',
    headers: { 'content-type': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', 'if-match': now.eTag },
    body: blob,
  });
  if (r.status === 412) return { conflict: await fileInfo(f) };
  if (await isLocked(r)) return { locked: true, parentId: now.parentId };
  if (!r.ok) throw new Error(await graphError(r));
  const j = await r.json();
  return { info: { driveId: f.driveId, id: j.id, name: j.name, cTag: j.cTag, eTag: j.eTag, modified: j.lastModifiedDateTime } };
}

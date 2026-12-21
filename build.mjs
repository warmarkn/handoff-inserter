// Inlines JSZip + src/* into docs/index.html and stamps the service worker version.
import { readFile, writeFile } from 'node:fs/promises';
import { createHash } from 'node:crypto';

const read = (p) => readFile(new URL(p, import.meta.url), 'utf8');

// `import ... from '...';`, including imports that span several lines.
const IMPORT_RE = /^import\b[^;]*;/gm;

// Turn an ES module into a scoped block: `const { a, b } = (() => { ...; return { a, b }; })();`
function inlineModule(src) {
  const names = [];
  const body = src
    .replace(IMPORT_RE, '')
    .replace(/^export \{([^}]+)\};?$/gm, (_, list) => { names.push(...list.split(',').map((s) => s.trim())); return ''; })
    .replace(/^export (async function|function|const|let|class) (\w+)/gm, (_, kw, name) => { names.push(name); return `${kw} ${name}`; });
  return `const { ${names.join(', ')} } = (() => {\n${body}\nreturn { ${names.join(', ')} };\n})();`;
}

const [jszip, qrgen, jsqr, tag, core, sync, od, app, css, html, sw] = await Promise.all([
  read('node_modules/jszip/dist/jszip.min.js'),
  // QR codes: qrcode-generator (MIT) draws them, jsQR (Apache-2.0) reads them from the camera.
  read('node_modules/qrcode-generator/dist/qrcode.js'),
  read('node_modules/jsqr/dist/jsQR.js'),
  read('src/tag.js'),
  read('src/core.js'),
  read('src/sync.js'),
  read('src/onedrive.js'),
  read('src/app.js'),
  read('src/app.css'),
  read('src/index.template.html'),
  read('src/sw.js'),
]);

const js = [
  jszip,
  qrgen,
  jsqr,
  '"use strict";',
  inlineModule(tag),
  inlineModule(core),
  `const SYNC = (() => {\n${inlineModule(sync)}\nreturn { b45encode, b45decode, makeFrames, FrameCollector, randomCode, showCode, normalizeCode, codeOk, seal, open, WrongCode, SYNC_KEYS, changedEntries, mergeData, stampKey, pruneStamps };\n})();`,
  `const OD = (() => {\n${inlineModule(od)}\nreturn { redirectUri, clientId, setClientId, lastFile, rememberFile, signedIn, signOut, signIn, completeSignIn, isNeedSignIn, listFolder, fileInfo, download, replace, saveCopy };\n})();`,
  `(() => {\n${app.replace(IMPORT_RE, '')}\n})();`,
].join('\n');

// Literal "</script" inside the inlined code would close the tag early.
const safeJs = js.replace(/<\/script/gi, '<\\/script');
const out = html.replace('/*__CSS__*/', () => css).replace('/*__JS__*/', () => safeJs);
await writeFile(new URL('docs/index.html', import.meta.url), out);

// Icons count too, so a new icon reaches phones that already have the app cached.
const icons = await Promise.all(['docs/icon-180.png', 'docs/icon-512.png'].map((p) => readFile(new URL(p, import.meta.url))));
const hash = createHash('sha256').update(out);
for (const icon of icons) hash.update(icon);
const version = hash.digest('hex').slice(0, 12);
await writeFile(new URL('docs/sw.js', import.meta.url), sw.replace('__VERSION__', version));
console.log(`docs/index.html ${(out.length / 1024).toFixed(0)} KB, sw ${version}`);

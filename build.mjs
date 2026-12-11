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
    .replace(/^export (async function|function|const|let) (\w+)/gm, (_, kw, name) => { names.push(name); return `${kw} ${name}`; });
  return `const { ${names.join(', ')} } = (() => {\n${body}\nreturn { ${names.join(', ')} };\n})();`;
}

const [jszip, tag, core, od, app, css, html, sw] = await Promise.all([
  read('node_modules/jszip/dist/jszip.min.js'),
  read('src/tag.js'),
  read('src/core.js'),
  read('src/onedrive.js'),
  read('src/app.js'),
  read('src/app.css'),
  read('src/index.template.html'),
  read('src/sw.js'),
]);

const js = [
  jszip,
  '"use strict";',
  inlineModule(tag),
  inlineModule(core),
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

// Offline build: two self-contained HTML files (app + guide) that open from disk (file://), no server.
// ES modules are bundled into one script, SheetJS / JSZip / styles inlined, proper names swapped out
// (tools/offline-rules.mjs), and an optional demo state preloaded on first open.
//   node tools/build-offline.mjs <out dir> [demo-state.json]
import fs from 'node:fs';
import path from 'node:path';
import { FILES, GUIDE_VI, GUIDE_TR, APP, DATA, sub, LEAK } from './offline-rules.mjs';

const ROOT = new URL('../public/', import.meta.url).pathname;
const [out, demoPath] = process.argv.slice(2);
if (!out) { console.error('usage: node tools/build-offline.mjs <out dir> [demo-state.json]'); process.exit(1); }
const read = (f) => fs.readFileSync(path.join(ROOT, f), 'utf8');
const inline = (js) => js.replace(/<\/script/gi, '<\\/script');

function bundle(names, extra = '') {
  let code = 'const __M = {};\n';
  for (const n of names) {
    let src = read(`js/${n}.js`);
    const exp = [];
    src = src.replace(/^import\s+\{([^}]+)\}\s+from\s+'\.\/([\w-]+)\.js';?/gm, (_, list, m) => `const {${list.replace(/\b(\w+)\s+as\s+(\w+)/g, '$1: $2')}} = __M['${m}'];`)
      .replace(/^import\s+\*\s+as\s+(\w+)\s+from\s+'\.\/([\w-]+)\.js';?/gm, (_, v, m) => `const ${v} = __M['${m}'];`)
      .replace(/^import\s+(\w+)\s+from\s+'\.\/([\w-]+)\.js';?/gm, (_, v, m) => `const ${v} = __M['${m}'].default;`)
      .replace(/^export\s+default\s+/gm, '__exp.default = ')
      .replace(/^export\s+(async\s+function|function)\s+(\w+)/gm, (_, k, v) => { exp.push(v); return `${k} ${v}`; })
      .replace(/^export\s+const\s+(\w+)/gm, (_, v) => { exp.push(v); return `const ${v}`; })
      .replace(/^export\s+\{([^}]+)\};?/gm, (_, list) => { exp.push(...list.split(',').map((s) => s.trim())); return ''; });
    if (/^\s*(import|export)\s/m.test(src)) throw new Error(`unhandled import/export in ${n}.js`);
    code += `__M['${n}'] = (() => { const __exp = {};\n${src}\n;return Object.assign(__exp, { ${exp.join(', ')} }); })();\n`;
  }
  return code + extra;
}

// ---- app
let app = bundle(['xl', 'i18n-dict', 'i18n', 'importers', 'model', 'engine', 'exporter', 'full-export', 'store', 'sidedata', 'process', 'pa', 'planning', 'default-ctb', 'monthly', 'app']);
const regName = "const regName = (r) => ({ AG: 'Vùng 1', CC: 'Vùng 2' })[r] || r;\n";
app = regName + app;
app = sub(app, APP)
  .replace('render(); watchCode(); });', 'render(); });')                       // no code watch: there is no server to ask
  .replace("if (!window.JSZip) await loadScript('vendor/jszip.min.js');", '');   // inlined below
// dictionary entries for the region labels
app = app.replace('__exp.default = {', '__exp.default = {"Vùng":["Region","지역"], "Vùng 1":["Region 1","지역 1"], "Vùng 2":["Region 2","지역 2"], ');   // first default export = the dictionary
if (!app.includes('"Vùng 1":[')) throw new Error('dictionary hook not found');
if (app.includes('watchCode();')) throw new Error('watchCode still called');

const css = sub(read('styles.css'), APP);
let demo = '';
if (demoPath) {
  const json = sub(fs.readFileSync(demoPath, 'utf8'), DATA);
  JSON.parse(json);
  demo = `<script type="application/json" id="demoState">${json.replace(/<\//g, '<\\/')}</script>
  <script>/* demo data, loaded the first time the file is opened on this computer */
    try { if (!localStorage.getItem('capacity-hq-v1')) localStorage.setItem('capacity-hq-v1', document.getElementById('demoState').textContent); } catch (e) {}</script>\n  `;
}
let index = sub(read('index.html'), APP)
  .replace('<link rel="stylesheet" href="styles.css" />', `<style>\n${css}\n</style>`)
  .replace('<script src="vendor/xlsx.full.min.js"></script>', () => `${demo}<script>${inline(read('vendor/xlsx.full.min.js'))}</script>\n  <script>${inline(read('vendor/jszip.min.js'))}</script>`)
  .replace('<script type="module" src="js/app.js"></script>', () => `<script type="module">\n${inline(app)}\n</script>`);

// ---- guide
const remap = JSON.parse(fs.readFileSync(new URL('./guide-remap.json', import.meta.url), 'utf8'));
let guideHtml = sub(read('huong-dan.html'), GUIDE_VI);
const gm = /<script type="module">([\s\S]*?)<\/script>/.exec(guideHtml);
const tail = gm[1].replace(/^\s*import .*$/gm, '');
let gjs = bundle(['i18n-dict', 'i18n', 'i18n-guide'], `const { translateBlocks, startTranslating, langSwitch } = __M['i18n'];\nconst GUIDE = __M['i18n-guide'].default;\n${tail}`);
gjs = sub(gjs, GUIDE_TR);
gjs = sub(gjs, APP.filter(([a]) => !a.startsWith('${') && !a.startsWith('[c.line')));
// re-key guide blocks whose Vietnamese text changed (key = hash of that text)
for (const [o, n] of Object.entries(remap)) {
  const k = `"${o}": [`;
  if (!gjs.includes(k)) throw new Error(`guide key ${o} not found`);
  gjs = gjs.replace(k, `"${n}": [`);
}
guideHtml = sub(guideHtml.replace(gm[0], () => `<script type="module">\n${inline(gjs)}\n</script>`), APP.filter(([a]) => a.startsWith('href=') || a.startsWith('WeWork') || a.includes('same rule')))
  .replace('<link rel="stylesheet" href="styles.css" />', () => `<style>\n${css}\n</style>`);

// ---- check and write
const leaks = [];
for (const [name, t] of [[FILES.MAIN, index], [FILES.GUIDE, guideHtml]]) {
  // the vendor libraries are third-party code; the rest must be clean
  const own = t.replace(/<script>[\s\S]*?<\/script>/g, (s) => (s.length > 50000 ? '' : s));
  const re = new RegExp(LEAK.source, 'g');
  let m;
  while ((m = re.exec(own))) leaks.push(`${name}: …${own.slice(Math.max(0, m.index - 50), m.index + 40).replace(/\s+/g, ' ')}…`);
}
if (leaks.length) { console.error(leaks.join('\n')); process.exit(2); }
fs.mkdirSync(out, { recursive: true });
fs.writeFileSync(path.join(out, FILES.MAIN), index);
fs.writeFileSync(path.join(out, FILES.GUIDE), guideHtml);
console.log(`${FILES.MAIN}: ${(index.length / 1e6).toFixed(2)} MB, ${FILES.GUIDE}: ${(guideHtml.length / 1e6).toFixed(2)} MB${demoPath ? ', demo data included' : ''}`);

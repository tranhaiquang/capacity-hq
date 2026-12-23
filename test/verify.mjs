// Runs the app's engine on the December 2026 files and compares every area with the 표지 sheet.
import { read, capaPath, hrPath } from './load.mjs';
import { parseCapacityFile, parseHrList } from '../public/js/importers.js';
import { buildMaster, learnHrMap } from '../public/js/model.js';
import { compute } from '../public/js/engine.js';

const cap = parseCapacityFile(read(capaPath, { cellFormula: true }));
const master = buildMaster(cap);
const learn = learnHrMap(master, cap);
const hr = parseHrList(read(hrPath));
const out = compute(master, { hr, plans: cap.plans });

console.log(`HR groups mapped ${learn.mapped}, not mapped ${learn.missing.length}`);
for (const m of learn.missing) console.log('   not mapped:', m.key, '→', m.ct1, m.direct, m.indirect);
console.log('HR total', out.checks.hrTotal, 'assigned', out.checks.assigned, 'unassigned groups', out.checks.unassigned.length);

const F = ['design', 'plan', 'leanD', 'leanI', 'curD', 'curI'];
let bad = 0, ok = 0;
const tol = (a, b) => Math.abs((a || 0) - (b || 0)) < 0.051;
for (let i = 0; i < cap.areas.length; i++) {
  const x = cap.areas[i].xl, a = master.areas[i], r = out.areas.get(a.id);
  const diffs = F.filter((f) => x[f] !== null && !tol(r[f], x[f]));
  if (diffs.length) { bad++; console.log(`✗ ${a.plant} ${a.group} | ${a.name} | ${a.type} [${a.kind}]`, diffs.map((f) => `${f}: app ${+(r[f] || 0).toFixed(2)} vs xl ${+(x[f] || 0).toFixed(2)}`).join('; ')); }
  else ok++;
}
console.log(`\nAreas matching Excel: ${ok}/${cap.areas.length}  (${bad} differ)`);
const t = out.total;
console.log('Company total: lean', t.leanD, '+', t.leanI, ' current', t.curD, '+', t.curI, ' diff', t.diffT);
if (process.argv.includes('--lines')) {
  for (const [k, r] of out.areas) if (r.lines.length) { console.log(k); for (const l of r.lines) console.log('   ', l.label, l.model, 'D', l.design, 'P', +(l.plan||0).toFixed(1), 'L', l.leanD, l.leanI, 'C', l.curD, l.curI); }
}
process.exitCode = bad ? 1 : 0;

// line level: every C2B line against the Lasting-may sheets
let lok = 0, lbad = 0;
for (const blk of cap.c2bLines) {
  const a = master.areas.find((x) => x.kind === 'c2b' && x.c2bPlant === blk.plant && x.proc === blk.proc);
  const r = out.areas.get(a.id);
  for (const xl of blk.lines) {
    const l = r.lines.find((x) => x.label === xl.label);
    const e = xl.xl;
    const checks = [['plan8', l.plan8, e.plan8], ['leanD', l.leanD, e.leanD], ['leanI', l.leanI, e.leanI], ['curD', l.curD, e.curD], ['curI', l.curI, e.curI], ['takt', l.takt, typeof e.takt === 'number' ? e.takt : null]]
      .filter(([, x, y]) => !((x ?? 0) === (y ?? 0) || Math.abs((x ?? 0) - (y ?? 0)) < 0.051 || (y === null && !x)));
    const modelBad = e.model && l.model && e.model !== l.model;
    if (checks.length || modelBad) { lbad++; console.log(`✗ line ${blk.plant} ${blk.proc} ${xl.label}`, checks.map(([f, x, y]) => `${f} ${x} vs ${y}`).join('; '), modelBad ? `model ${l.model} vs ${e.model}` : ''); }
    else lok++;
  }
}
console.log(`C2B lines matching Excel: ${lok}/${lok + lbad}`);
if (lbad) process.exitCode = 1;

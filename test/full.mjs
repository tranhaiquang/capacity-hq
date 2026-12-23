// Full-file export: every sheet of the factory file kept, input sheets replaced, then read back by the app.
import fs from 'node:fs';
import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import { read, capaPath } from './load.mjs';
import { parseCapacityFile, parseC2BPlans } from '../public/js/importers.js';
import { buildMaster, learnHrMap } from '../public/js/model.js';
import { compute } from '../public/js/engine.js';
import { buildFullWorkbook, shiftFormula } from '../public/js/full-export.js';

// formula shifting
const eq = (a, b, m) => { if (a !== b) { console.log('FAIL', m, '\n  got ', a, '\n  want', b); process.exitCode = 1; } };
eq(shiftFormula('IF($L4="",$B3,$L4)', 2), 'IF($L6="",$B5,$L6)', 'relative rows');
eq(shiftFormula('SUM($O$2:$P$2)-$Q$2', 5), 'SUM($O$2:$P$2)-$Q$2', 'absolute rows');
eq(shiftFormula("VLOOKUP($X4,'HR_AnGiang 18.11'!$J:$Q,2,0)&amp;\"C2B(A4)\"", 1), "VLOOKUP($X5,'HR_AnGiang 18.11'!$J:$Q,2,0)&amp;\"C2B(A4)\"", 'text and sheet names untouched');
eq(shiftFormula('LOG10(A1)+ATAN2(B2,C3)', 1), 'LOG10(A2)+ATAN2(B3,C4)', 'function names');

const wb0 = read(capaPath, { cellFormula: true });
const cap = parseCapacityFile(wb0);
const m = buildMaster(cap); learnHrMap(m, cap);
const out = compute(m, { hr: cap.hrPivot, plans: cap.plans });
const pairs = [...new Set(cap.plans.models.map((x) => `${x.plant}|${x.proc}`))];
const t0 = Date.now();
const { buffer, report } = await buildFullWorkbook(JSZip, fs.readFileSync(capaPath), {
  master: m, out, hr: cap.hrPivot, hrDate: new Date('2026-12-18T08:00:00+07:00'), month: '2026-12',
  capaDate: Date.now(), planDate: Date.now(),
  plans: ['A', 'C', 'E'].flatMap((plant) => ['ASS', 'STT'].map((proc) => ({ wb: wb0, plant, proc }))), XLSX,
});
const f = process.argv[2] || '/private/tmp/claude-501/s/674759033510/scratchpad/full-export.xlsx';
fs.writeFileSync(f, buffer);
console.log('ms', Date.now() - t0, 'size', buffer.byteLength, 'report', JSON.stringify(report));

// read back like the app does at step 1
const back = XLSX.read(buffer, { cellFormula: true });
// Rule: every formula of the template stays the same formula in the export (HR rows and the rebuilt Capa C2B
// sheets get new rows, so they are compared by presence of the formula columns elsewhere)
const tpl = XLSX.read(fs.readFileSync(capaPath), { cellFormula: true });
const norm = (f) => String(f).replace(/HR_AnGiang \d+\.\d+/g, 'HR');
function sameFormulas(buf, label) {
  const ex = XLSX.read(buf, { cellFormula: true });
  let lost = [], changed = [];
  for (const n of tpl.SheetNames) {
    if (/^HR_/i.test(n) || /capa.{0,3}(ass|stt)/i.test(n)) continue;
    const a = tpl.Sheets[n], b = ex.Sheets[ex.SheetNames.find((x) => x.replace(/HR_AnGiang \d+\.\d+/, 'HR') === n.replace(/HR_AnGiang \d+\.\d+/, 'HR'))];
    for (const k of Object.keys(a)) {
      if (k[0] === '!' || !a[k].f) continue;
      if (!b?.[k]?.f) lost.push(`${n}!${k}`); else if (norm(b[k].f) !== norm(a[k].f)) changed.push(`${n}!${k}`);
    }
  }
  eq(lost.length + changed.length, 0, `${label}: every template formula kept (lost ${lost.slice(0, 4)} changed ${changed.slice(0, 4)})`);
}
sameFormulas(buffer, 'month');
{
  const stf = back.Sheets[back.SheetNames.find((n) => /제조준비 stockfit/i.test(n))];
  eq(stf.G29?.f, 'IFERROR(ROUND(27000*0.95/M29,2),"")', 'Stockfit G29 keeps the original formula');
  eq(report.fixedFormulas.length, 0, 'no formula rewritten');
}
// HR sheet: codes typed by hand in column J stay with their group; Phylon press lines get P/L + their number
{
  const hs = back.Sheets[back.SheetNames.find((n) => /^HR_/.test(n))];
  const os = wb0.Sheets[wb0.SheetNames.find((n) => /^HR_/.test(n))];
  const rowsOf = (ws) => { const out = []; let p = '', d = ''; const R = XLSX.utils.decode_range(ws['!ref']);
    for (let r = 4; r <= R.e.r + 1; r++) { if (ws['L' + r]?.v) p = String(ws['L' + r].v).trim(); if (ws['M' + r]?.v) d = String(ws['M' + r].v).trim();
      if (ws['N' + r]) out.push({ k: `${p}|${d}|${String(ws['N' + r].v).trim()}`, j: ws['J' + r] }); } return out; };
  const now = new Map(rowsOf(hs).map((x) => [x.k, x.j]));
  let kept = 0, lost = [];
  for (const x of rowsOf(os)) if (x.j && !x.j.f && x.j.v && !/\|PHYLON\|PHYLON\d/.test(x.k)) { const n = now.get(x.k); if (!n) continue; if (!n.f && n.v === x.j.v) kept++; else lost.push(x.k); }
  eq(lost.length, 0, `typed CT1 codes kept (${kept}) ${lost.slice(0, 3).join(', ')}`);
  for (const [k, v] of now) if (/^D - NB\|PHYLON\|PHYLON(\d+)$/.test(k)) eq(v?.v, `DNB(C2B)P/L${Number(/(\d+)$/.exec(k)[1])}`, `Phylon line code ${k}`);
  console.log('typed CT1 kept', kept);
}
// Plan D Phylon: a changed target reaches Cycle OS-Phy (Target/ day) and the P/L line of the app
{
  const { applyPhylon } = await import('../public/js/planning.js');
  const m2 = buildMaster(cap); learnHrMap(m2, cap);
  const r = applyPhylon(m2, [{ model: 'U2010 - Top', region: 'AG', target: 3000 }, { model: 'MWTGARO v2', region: 'AG', target: 600 },
    { model: 'MWIDKAIR', region: 'AG', target: 800 }, { model: 'U2010 - Bot', region: 'AG', target: 2300 }]);
  eq(r.changes.length > 0, true, 'Phylon plan changes a press');
  const o2 = compute(m2, { hr: cap.hrPivot, plans: cap.plans });
  const pl = [...o2.areas.values()].flatMap((a) => a.lines || []).find((l) => l.fromPhylon && /^11\b/.test(l.label));
  eq(pl.plan, 3000, 'P/L line 11 plan from Plan D');
  const { buffer: b2, report: rep2 } = await buildFullWorkbook(JSZip, fs.readFileSync(capaPath), { master: m2, out: o2, hr: null, month: '2026-12', plans: [], XLSX });
  const cy = XLSX.read(b2).Sheets['Cycle OS-Phy'];
  eq(cy.BO50?.v, 3000, 'Cycle OS-Phy BO50 = new Phylon target');
  eq(cy.BO49?.v, 268, 'CC press kept when the block plans no Củ Chi');
  console.log('cycle targets written', rep2.cycleTargets);
}
const orig = XLSX.read(fs.readFileSync(capaPath), { cellFormula: true });
eq(back.SheetNames.length, orig.SheetNames.length, 'sheet count');
console.log('sheets', back.SheetNames.length, '| HR sheet:', back.SheetNames.find((n) => /^HR_/.test(n)));
const states = (w) => (w.Workbook?.Sheets || []).map((s) => s.Hidden || 0).join('');
eq(states(back), states(orig), 'hidden sheets');
let fDiff = [];
for (const [i, n] of orig.SheetNames.entries()) {
  const count = (ws) => Object.keys(ws).filter((k) => k[0] !== '!' && ws[k].f).length;
  const a = count(orig.Sheets[n]), b = count(back.Sheets[back.SheetNames[i]]);
  if (a !== b) fDiff.push(`${n}: ${a} → ${b}`);
}
console.log('formula count changes:', fDiff.length ? fDiff.join(' | ') : 'none');
const cap2 = parseCapacityFile(back);
const hrA = cap.hrPivot.total, hrB = cap2.hrPivot.total;
console.log('HR total', hrA, '→', hrB, '| groups', cap.hrPivot.rows.length, '→', cap2.hrPivot.rows.length);
const pa = parseC2BPlans(orig), pb = parseC2BPlans(back);
const sumPlan = (p) => p.models.reduce((s, x) => s + Object.values(x.days).reduce((t, d) => t + d.p8 + d.pOT, 0), 0);
eq(pb.models.length, pa.models.length, 'plan models'); eq(sumPlan(pb), sumPlan(pa), 'plan quantity');
console.log('plan models', pa.models.length, '→', pb.models.length, '| qty', sumPlan(pa), '→', sumPlan(pb));
const m2 = buildMaster(cap2); learnHrMap(m2, cap2);
const out2 = compute(m2, { hr: cap2.hrPivot, plans: cap2.plans });
console.log('total lean', out.total.leanT.toFixed(1), '→', out2.total.leanT.toFixed(1), '| current', out.total.curT, '→', out2.total.curT, '| plan', out.total.plan, '→', out2.total.plan);
eq(out2.total.curT, out.total.curT, 'current head count after round trip');
eq(Math.round(out2.total.plan), Math.round(out.total.plan), 'plan after round trip');
const zipA = await JSZip.loadAsync(fs.readFileSync(capaPath)), zipB = await JSZip.loadAsync(buffer);
const parts = (z) => Object.keys(z.files).filter((p) => !z.files[p].dir).sort();
eq(parts(zipB).join(','), parts(zipA).join(','), 'same parts (external links, comments, printer settings…)');
let same = 0; for (const p of parts(zipA)) if ((await zipA.file(p).async('string')) === (await zipB.file(p)?.async('string'))) same++;
console.log('parts', parts(zipA).length, '→', parts(zipB).length, '| byte-identical', same);

// shift with columns, shared formulas written out
eq(shiftFormula('SUM(J12:J13)*$K$2+K$3+$L4', 1, 2), 'SUM(L13:L14)*$K$2+M$3+$L5', 'rows and columns');

// one week: each area on its busiest day
import { monthWeeks } from '../public/js/engine.js';
const weeks = monthWeeks('2026-12');
const w2 = weeks[1];
const outW = compute(m, { hr: cap.hrPivot, plans: cap.plans, week: w2 });
const { buffer: bw } = await buildFullWorkbook(JSZip, fs.readFileSync(capaPath), { master: m, out: outW, month: '2026-12', week: w2, hr: null, plans: [], XLSX });
fs.writeFileSync(f.replace('.xlsx', '-week2.xlsx'), bw);
const cw = XLSX.read(bw, { cellFormula: true }).Sheets['표지'];
let wOk = 0, wBad = [];
for (const a of m.areas.filter((x) => x.kind === 'c2b' && x.sheetRow)) {
  const r = outW.areas.get(a.id);
  const v = cw[`L${a.sheetRow}`]?.v ?? 0;
  if (Math.abs(v - r.plan) < 0.01) wOk++; else wBad.push(`${a.name} ${v}≠${r.plan}`);
}
console.log('week 2', w2.from, '→', w2.to, '| C2B areas plan written', wOk, wBad.length ? `bad ${wBad.slice(0, 3)}` : '', '| peak days', [...outW.areas.values()].filter((r) => r.peakDate).map((r) => r.peakDate.slice(8)).join(' '));
console.log('G2', cw.G2.v, '| G3', cw.G3.v);
console.log('month plan', out.total.plan.toFixed(0), 'lean', out.total.leanT.toFixed(0), '| week 2 plan', outW.total.plan.toFixed(0), 'lean', outW.total.leanT.toFixed(0));
sameFormulas(bw, 'week');
const { buffer: bv } = await buildFullWorkbook(JSZip, fs.readFileSync(capaPath), { master: m, out: outW, capaOut: out, month: '2026-12', week: w2, values: true, hr: cap.hrPivot, plans: [], XLSX });
sameFormulas(bv, 'week from planning files');
if (wBad.length) process.exitCode = 1;

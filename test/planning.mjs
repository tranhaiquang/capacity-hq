// The factory planning files: NB lasting plan (all departments) and plan D (outsole presses).
import fs from 'node:fs';
import { read, capaPath } from './load.mjs';
import { parseNbPlan, parsePlanD, applyPlanD, matchDepts, deptName } from '../public/js/planning.js';
import { parseCapacityFile } from '../public/js/importers.js';
import { buildMaster, learnHrMap } from '../public/js/model.js';
import { compute, monthWeeks } from '../public/js/engine.js';
const dir = process.env.PLAN_DIR || [`${process.env.HOME}/Desktop/Demo app capacity/FILE DATA/1. Kế hoạch`, `${process.env.HOME}/Desktop/Demo app capacity/Planning`].find((d) => fs.existsSync(d)) || '';
const nbF = `${dir}/PRODUCTION PLAN (LASTING NB) 2026.12~2027.01 (update 12.03).xlsx`, dF = [`${dir}/PRODUCTION PLAN D.xlsx`, ...(fs.existsSync(dir) ? fs.readdirSync(dir).filter((f) => /^PRODUCTION PLAN D\b.*\.xlsx$/.test(f)).map((f) => `${dir}/${f}`) : [])].find((f) => fs.existsSync(f));
if (!fs.existsSync(nbF)) { console.log('planning: no sample files, skipped'); process.exit(); }
const fail = (m) => { console.log('FAIL', m); process.exitCode = 1; };
const nb = parseNbPlan(read(nbF));
console.log('month', nb.month, '| sheets', nb.sheets.map((s) => `${s.name}=${s.dept}`).join(', '), '| skipped', nb.skipped.join(', '));
const pairs = {}; for (const m of nb.models) pairs[`${m.plant}${m.proc}`] = (pairs[`${m.plant}${m.proc}`] || new Set()).add(m.line);
console.log('C2B lines', Object.entries(pairs).map(([k, v]) => `${k}:${v.size}`).join(' '), '| models', nb.models.length);
const c14 = nb.models.find((m) => m.plant === 'C' && m.proc === 'ASS' && m.line === 14 && m.model === 'IZ530');
if (!c14 || c14.days['2026-12-02']?.p8 !== 1050) fail('C ASS line 14 IZ530 on 12-02 = 1050');
if (nb.models.some((m) => Object.keys(m.days).some((d) => !d.startsWith('2026-12')))) fail('only December days');
const d = parsePlanD(read(dF));
console.log('plan D sheet', d.sheet, '| outsole', d.blocks.OUTSOLE.map((x) => `${x.model}(${x.region})=${x.target}`).join(', '));
if (d.sheet !== '12.01') fail('latest plan D sheet');
const cap = parseCapacityFile(read(capaPath, { cellFormula: true }));
const m = buildMaster(cap); learnHrMap(m, cap);
const pd = applyPlanD(m, d);
console.log('press targets', pd.changes.map((c) => `${c.line}/${c.region} ${c.model} ${c.before}→${c.after}`).join(' | '), '| no press line:', pd.missing.map((x) => x.model).join(', '));
const md = matchDepts(m, nb.depts);
console.log('departments', md.list.map((x) => `${deptName(x.dept)} ${x.plant} → ${x.areaName || '—'}`).join(' | '));
const plans = { sheets: nb.sheets, models: nb.models };
const out = compute(m, { hr: cap.hrPivot, plans, areaDays: md.areaDays });
const w = monthWeeks(nb.month)[1];
const outW = compute(m, { hr: cap.hrPivot, plans, areaDays: md.areaDays, week: w });
console.log('month: plan', out.total.plan.toFixed(0), 'lean', out.total.leanT.toFixed(0), '| week 2: plan', outW.total.plan.toFixed(0), 'lean', outW.total.leanT.toFixed(0));
const cutC = m.areas.find((a) => a.name.trim() === 'Cutting (C2B)_Plant C');
console.log('Cutting C plan month', out.areas.get(cutC.id).plan, '| week 2', outW.areas.get(cutC.id).plan, 'on', outW.areas.get(cutC.id).peakDate);
for (const a of m.areas.filter((x) => x.kind === 'c2b' && x.type === 'Direct')) { const r = out.areas.get(a.id); console.log(' ', a.name, 'plan', r.plan.toFixed(0), 'lean', r.leanD, '+', r.leanI); }

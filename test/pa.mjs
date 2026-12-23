// PA folder: read every file, keep one per model/process/target, write C2B standards into DTB CBD.
import fs from 'node:fs';
import path from 'node:path';
import { read, capaPath } from './load.mjs';
import { parsePA, dedupePA, applyPA, fromFileName, paDate } from '../public/js/pa.js';
import { parseCapacityFile } from '../public/js/importers.js';
import { buildMaster, learnHrMap } from '../public/js/model.js';
import { compute } from '../public/js/engine.js';
const eq = (a, b, m) => { if (JSON.stringify(a) !== JSON.stringify(b)) { console.log('FAIL', m, a, '≠', b); process.exitCode = 1; } };
const mt = (n) => { const { model, target } = fromFileName(n); return { model, target }; };
eq(mt('20251203 PA C2B U2010 (800prs).xlsx'), { model: 'U2010', target: 800 }, 'file name');
eq(mt('PA MWEVOZ V4 - 1050- CHỈNH CT.xlsx'), { model: 'MWEVOZ V4', target: 1050 }, 'target after a dash');
eq(mt('SPRAY, LAZER-2 - PA MWTGARO V2 -1150..xlsx'), { model: 'MWTGARO V2', target: 1150 }, 'planning tag in front');
eq(fromFileName('PA GR530 (STT.1100 - ASS.1050).xlsx').targets, { STT: 1100, ASS: 1050 }, 'target per process');
eq(fromFileName('PA COMP-STT-1 - U740.xlsx').tag, 'PA COMP-STT-1', 'computer stitching tag');
eq(mt('MR530.xlsx'), { model: 'MR530', target: null }, 'bare model file');
eq(['45965', '2.12.25', '29.11.2025', '18/10/2025'].map(paDate), ['2025-11-04', '2025-12-02', '2025-11-29', '2025-10-18'], 'update dates');
{ // newest update wins, whatever the order the files come in
  const r = (file, date, direct) => ({ model: 'X1', process: 'Assembly', target: 1000, file, date, direct, indirect: 3 });
  const pick = dedupePA([r('old.xlsx', '2025-11-01', 40), r('new.xlsx', '2025-12-02', 44), r('mid.xlsx', '2025-11-20', 42)]);
  eq([pick.length, pick[0].file, pick[0].direct, pick[0].older.length], [1, 'new.xlsx', 44, 2], 'newest PA wins');
  const tie = dedupePA([r('Summary X1.xlsx', '2025-12-02', 41), r('PA C2B X1.xlsx', '2025-12-02', 44)]);
  eq(tie[0].file, 'PA C2B X1.xlsx', 'same date: PA file over Summary');
  // same date, two files: the one matching the Capacity HQ standard wins, in either order (MR530 LEATHER 40 / DÒNG THƯỜNG 39)
  const m = { cbd: [{ model: 'X1', std: { ASS: { 1000: 40 } } }] };
  const a = { ...r('A dòng thường.xlsx', '2025-11-01', 39), proc: 'ASS' }, b = { ...r('B leather.xlsx', '2025-11-01', 40), proc: 'ASS' };
  eq([dedupePA([a, b], m)[0].direct, dedupePA([b, a], m)[0].direct], [40, 40], 'same date: the file that fits DTB CBD wins');
}
const dir = process.env.PA_DIR || `${process.env.HOME}/Desktop`;
const files = fs.existsSync(dir) ? fs.readdirSync(dir, { recursive: true }).filter((f) => /U2010 \(Target \d+prs\)\/[^~].*\.xlsx$/.test(f)) : [];
if (!files.length) { console.log('PA: no sample folder, skipped'); process.exit(); }
const rows = dedupePA(files.flatMap((f) => parsePA(read(path.join(dir, f)), path.basename(f))));
for (const r of rows) console.log(r.model.padEnd(8), r.process.padEnd(18), String(r.target).padStart(5), 'TT', String(r.direct).padStart(6), 'GT', r.indirect, r.proc || '-');
const cap = parseCapacityFile(read(capaPath, { cellFormula: true }));
const m = buildMaster(cap); learnHrMap(m, cap);
const before = compute(m, { hr: cap.hrPivot, plans: cap.plans });
const ch = applyPA(m, rows);
console.log('changes', ch.map((c) => `${c.model} ${c.proc} ${c.level}: ${c.before.d}/${c.before.i} → ${c.after.d}/${c.after.i}`).join(' | '));
const u = m.cbd.find((x) => x.model === 'U2010');
eq(u.std.ASS['800'], 41, 'U2010 ASS 800'); eq(u.ind.ASS['800'], 3, 'U2010 ASS 800 indirect'); eq(u.std.STT['1000'], 63, 'U2010 STT 1000');
const after = compute(m, { hr: cap.hrPivot, plans: cap.plans });
console.log('lean total', before.total.leanT.toFixed(1), '→', after.total.leanT.toFixed(1));

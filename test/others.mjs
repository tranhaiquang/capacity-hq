// HR → 기타인원 → 표지: a group sent through a row of the 기타인원 sheet lands in that row's 표지 area,
// and the export writes that row's code into the group's CT1 cell (the other CT1 cells keep their formula).
import fs from 'node:fs';
import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import { read, capaPath } from './load.mjs';
import { parseCapacityFile } from '../public/js/importers.js';
import { buildMaster, learnHrMap } from '../public/js/model.js';
import { compute } from '../public/js/engine.js';
import { buildFullWorkbook } from '../public/js/full-export.js';

let fail = 0;
const ok = (c, msg) => { if (!c) { fail++; console.log('FAIL', msg); } else console.log('ok  ', msg); };
const cap = parseCapacityFile(read(capaPath));
const m = buildMaster(cap);
learnHrMap(m, cap);
ok(m.others.length > 200, `기타인원 rows with a 표지 area: ${m.others.length}`);
ok(Object.values(m.hrMap).filter((t) => t.other).length > 100, 'HR groups of the old file reach their area through a 기타인원 row');

// the code of each row is the one its SUMIF looks for: 기타동 rows have no NB (기타Cleaner), C2B rows do (CNB(C2B)…)
const cl = m.others.find((x) => /^기타동/.test(x.group) && x.dept === 'Cleaner');
ok(cl?.key === '기타Cleaner', `office row code as the formula builds it: ${cl?.key}`);
const nk = (k) => String(k || '').trim().toUpperCase();
const keys = new Set(m.others.map((x) => nk(x.key)));
const via = cap.hrPivot.rows.filter((r) => keys.has(nk(r.ct1)));
ok(via.length > 400 && via.every((r) => m.hrMap[r.key]?.other), `HR groups of the old file whose CT1 a 기타인원 row sums: ${via.length}, all shown with that row`);

// a new HR group that no CT1 rule covers, sent through the office row of plant D
const o = m.others.find((x) => /OFFICE|Office/.test(x.dept)) || m.others[0];
const row = { key: 'Z - NB|OFFICE|TEST', plant: 'Z - NB', dept: 'OFFICE', line: 'TEST', direct: 0, indirect: 3 };
m.hrMap[row.key] = { area: o.area, other: o.key, typed: true };
const hr = { ...cap.hrPivot, rows: [...cap.hrPivot.rows, row] };
const before = compute(m, { hr: cap.hrPivot, plans: cap.plans }).areas.get(o.area);
const out = compute(m, { hr, plans: cap.plans });
ok(out.areas.get(o.area).curI === before.curI + 3, `3 people counted in the 표지 area of "${o.dept}"`);

const { buffer } = await buildFullWorkbook(JSZip, fs.readFileSync(capaPath), { master: m, out, hr, hrDate: new Date(), month: '2026-12', plans: [], XLSX });
const wb = XLSX.read(buffer, { cellFormula: true });
const ws = wb.Sheets[wb.SheetNames.find((n) => /^HR_/i.test(n))];
const refs = Object.keys(ws).filter((k) => /^N\d+$/.test(k));
const r = refs.find((k) => ws[k].v === 'TEST' && ws[`L${k.slice(1)}`]?.v === 'Z - NB');
ok(!!r, 'the new group is written on the HR sheet');
const j = r && ws[`J${r.slice(1)}`];
ok(j?.v === o.key && !j.f, `its CT1 cell holds the 기타인원 code ${o.key}`);
const formulas = refs.filter((k) => ws[`J${k.slice(1)}`]?.f).length;
ok(formulas > 400, `other CT1 cells keep their formula (${formulas})`);
process.exit(fail ? 1 : 0);

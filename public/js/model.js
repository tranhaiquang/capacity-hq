// Turns what was read from last month's Capacity HQ file into the app's master data.

import { hrKey } from './importers.js';

export const DEFAULT_CONFIG = {
  workSeconds: 28800,     // 8 h
  taktFactor: 0.95,       // C2B takt time = 28 800 s × 0.95 / KH 8h
  hoursPerDay: 8,         // PPH = KH / người / 8
  osShiftSeconds: 27000,  // Cycle OS-Phy: thời gian một ca (giây)
  osRunFactor: 0.87,      // Running capa outsole = 87 % thời gian
  otHours: 1,             // running capa tăng ca = design / 8 × 1
};

const slug = (s) => String(s).normalize('NFKD').replace(/[^\w가-힣]+/g, '-').replace(/^-|-$/g, '').toLowerCase();

export function areaId(a) { return slug(`${a.plant}-${a.group}-${a.name}-${a.type}`); }

/**
 * @param cap result of parseCapacityFile
 * @param hr  optional parseHrList result; when given, every HR group is mapped to an area
 */
export function buildMaster(cap) {
  const areas = cap.areas.map((a, order) => ({
    id: null, order, sheetRow: a.row + 1, plant: a.plant, group: a.group, name: a.name, type: a.type, kind: a.kind,
    hrName: a.hrName, c2bPlant: a.c2bPlant, proc: a.proc,
    manual: { ...a.manual }, mirrorD: a.mirrorD, mirrorI: a.mirrorI, planFrom: a.planFrom,
  }));
  const seen = new Set();
  for (const a of areas) {
    let id = areaId(a), n = 2;
    while (seen.has(id)) id = `${areaId(a)}-${n++}`;
    seen.add(id); a.id = id;
    if (a.kind === 'c2bIndirect') { a.hrName = `NB${a.c2bPlant}(C2B)${a.proc}Indirect Prod`; a.mirrorD = a.mirrorI = true; }
    if ((a.kind === 'stockfit' || a.kind === 'os') && a.type === 'Indirect') { a.mirrorD = a.mirrorI = true; }
    if (a.kind === 'os' && a.type === 'Direct') a.mirrorI = true;
    if (/기타인원|non-production/i.test(a.group + a.name)) { a.mirrorD = a.mirrorI = true; }
  }
  for (const a of areas) if (a.planFrom !== null && a.planFrom !== undefined) a.planFrom = areas[a.planFrom]?.id ?? null;

  const c2bLines = {};
  for (const b of cap.c2bLines) {
    c2bLines[`${b.plant}|${b.proc}`] = b.lines.map((l) => ({
      label: l.label,
      design: l.design,
      // a typed-in running capa (not =SUM(…)) is kept as an override
      running: l.runningFormula ? null : l.running,
    }));
  }

  for (const a of areas) {
    const o = a.kind === 'stockfit' && cap.stockfit.totals?.[a.name.trim()];
    if (o) a.capaOverride = o;
  }
  const stockfitLines = cap.stockfit.lines.filter((l) => !l.indirect).map((l) => ({
    area: l.area, label: l.label, model: l.model, linked: l.linked, linkPlant: l.linkPlant,
    design: l.design, running: l.running, plan8: l.plan8, planOT: l.planOT, leanD: l.leanD, leanI: l.leanI,
  }));

  // outsole press lines are recomputed from the cycle data; the other O/S and P/L sections stay as typed
  const osLines = [];
  const firstSection = {};
  for (const l of cap.os.lines) {
    if (l.indirect) continue;
    firstSection[l.part] ??= l.section;
    const press = l.part === 'O/S' && l.section === firstSection[l.part] && /TDL/i.test(l.section);
    const phy = l.part === 'P/L' && l.section === firstSection[l.part] && /^P\/L$/i.test(l.section) && /^\d+\s*-/.test(l.label);
    osLines.push({
      part: l.part, section: l.section, label: l.label, model: l.model,
      capa: l.section === firstSection[l.part], fromCycle: press, fromPhylon: phy,
      design: l.design, running: l.running, plan: l.plan, leanD: l.leanD, leanI: l.leanI,
    });
  }

  return {
    version: 1,
    month: cap.month,
    config: { ...DEFAULT_CONFIG, osShiftSeconds: cap.cycle.params?.shiftSeconds ?? 27000, osRunFactor: cap.cycle.params?.runFactor ?? 0.87,
      plShiftSeconds: cap.phylon?.params?.shiftSeconds ?? 27000, plRunFactor: cap.phylon?.params?.runFactor ?? 0.95 },
    areas,
    c2bLines,
    stockfitLines,
    osLines,
    cycle: cap.cycle.rows.map(({ xl, ...r }) => r),
    phylon: cap.phylon?.rows || [],
    phylonTargetCol: cap.phylon?.targetCol ?? null,
    cbd: cap.cbd,
    stf: cap.stf,
    hrMap: {},
  };
}

/**
 * Rows of the '기타인원 구분 - nhân sự khác' sheet, each with the area (and line) its people reach on 표지.
 * HR → this sheet (SUMIF on the HR code) → 표지 (SUMIFS on the row's label), as Excel counts them.
 */
export function otherRows(master, cap) {
  const out = [];
  const seen = new Set();
  for (const o of cap.others?.rows || []) {
    const key = o.keys[0];
    if (seen.has(key.toUpperCase())) continue;
    const t = resolveTarget(master, o.target);
    if (!t) continue;
    seen.add(key.toUpperCase());
    out.push({ key, row: o.row, side: o.side, group: o.group, dept: o.dept, label: o.area, area: t.area, ...(t.line ? { line: t.line } : {}) });
  }
  return out;
}

/** Version of the 기타인원 codes kept in master.others (2: 기타동 rows have no NB/AD, as the formula builds them). */
export const OTHERS_V = 2;

/** Marks the HR groups whose code of the old file is counted by a row of the 기타인원 sheet (that row is shown on the assignment screen). */
export function tagOthers(master, cap) {
  const nk = (k) => String(k || '').trim().toUpperCase();
  const byKey = new Map((master.others || []).map((o) => [nk(o.key), o]));
  let n = 0;
  for (const r of cap.hrPivot?.rows || []) {
    const t = master.hrMap[r.key], o = byKey.get(nk(r.ct1));
    if (t && o && t.area === o.area) { t.other = o.key; n++; }
  }
  return n;
}

/** Resolve a CT1 target of the old file to an area (and line) of the app. */
export function resolveTarget(master, t) {
  if (!t) return null;
  const A = master.areas;
  const direct = (a) => a.type === 'Direct';
  let area = null;
  if (t.kind === 'row') { area = A.find((a) => a.sheetRow === t.row); return area ? { area: area.id } : null; }
  if (t.kind === 'c2b') area = A.find((a) => a.kind === 'c2b' && direct(a) && a.c2bPlant === t.plant && a.proc === t.proc);
  else if (t.kind === 'stockfit') {
    if (t.line === 'Indirect Prod') {
      const p = (/^NB([A-Z])/.exec(t.area) || [])[1];
      area = A.find((a) => a.kind === 'stockfit' && a.type === 'Indirect' && a.group.endsWith(` ${p}`));
      return area ? { area: area.id } : null;
    }
    area = A.find((a) => a.kind === 'stockfit' && direct(a) && a.name.trim() === t.area.trim());
  } else if (t.kind === 'os') {
    area = A.find((a) => a.kind === 'os' && a.group.includes(t.part === 'P/L' ? 'P/L' : 'O/S') && a.type === (t.indirect ? 'Indirect' : 'Direct'));
    return area ? { area: area.id } : null;
  } else if (t.kind === 'name') {
    const n = t.name.trim().toUpperCase();
    const up = (x) => String(x || '').trim().toUpperCase();
    const cands = A.filter((a) => up(a.hrName) === n);
    const pool = cands.length ? cands : A.filter((a) => up(a.name) === n && a.kind === 'manual');
    // the same name can sit in two plant tables (Excel copies rows): keep the table of the plant in the name
    const p = (/PLANT\s*([A-Z])\b/.exec(n) || /^NB([A-Z])\(/.exec(n) || [])[1];
    const table = p ? ({ B: 'C', D: 'C' }[p] || p) : null;
    area = (table && pool.find((a) => a.plant === table)) || pool[0];
    // a total label of the 기타인원 sheet (NBC 기타 합계…) is no area name: 표지 sums it on this row
    if (!area && t.row) area = A.find((a) => a.sheetRow === t.row);
    return area ? { area: area.id } : null;
  }
  if (!area) return null;
  return t.line ? { area: area.id, line: t.line } : { area: area.id };
}

/**
 * Groups the old file counted by hand (office, outsole support teams …): a best guess, marked auto
 * so the IE can confirm it on the "Gán nhân sự" screen.
 */
export function guessTarget(master, r) {
  const A = master.areas;
  const k = String(r.ct1 || '');
  const all = `${k} ${r.key}`.toUpperCase();
  const find = (f) => A.find(f);
  if (k.startsWith('기타') || /^(OFFICE|CE|CLEANER|MAINTENANCE|MATERIAL W\/H|QC|LABEL|LAMINATION|DEVELOPMENT)\|/.test(r.key)) {
    const a = find((x) => /기타인원/.test(x.group) && x.plant === 'C') || find((x) => /기타인원/.test(x.group));
    return a ? { area: a.id, auto: true } : null;
  }
  if (/^D/.test(k) || /^D - NB\|/.test(r.key)) {
    // decide on the CT1 key only: Excel counts a key in one place, whatever HR line it comes from
    const key = k.toUpperCase();
    const pl = /P\/L|\(PL\)|PHYLON|CMP/.test(key);
    const support = /SUPERVISOR|MANAGER|W\/H|OFFICE|PC |MAINT|MECHANIC|LEAN|OTHER|REPLACE/.test(key) || r.indirect > r.direct;
    const a = find((x) => x.kind === 'os' && x.group.includes(pl ? 'P/L' : 'O/S') && x.type === (support ? 'Indirect' : 'Direct'));
    return a ? { area: a.id, auto: true } : null;
  }
  if (/STOCKFIT/.test(all)) {
    const p = { D: 'C', B: 'C' }[k[0]] || k[0];
    const a = find((x) => x.kind === 'stockfit' && x.type === 'Indirect' && x.plant === p);
    return a ? { area: a.id, auto: true } : null;
  }
  return null;
}

/**
 * HR groups that are new this month and are numbered like groups already mapped (PHYLON10 next to PHYLON11, PHYLON12):
 * they go where their siblings go, when all of them go to one area as a whole (not to one line each).
 * Fills master.hrMap and returns how many groups it placed.
 */
// HR groups that IE sends to a fixed row of the 기타인원 sheet (IE 2026-12-21): the group name does not build the row's code
const OTHER_ROUTES = [
  { hr: /^A\b[^|]*\|COMPUTER STITCHING\|MANAGER$/i, label: 'NBA(C2B)STTIndirect Prod', dept: /^Supervisor-Computer Stitching$/i },
  { hr: /^D\b[^|]*\|OFFICE\|INSOLE$/i, label: 'NBD(C2B)P/LIndirect Prod', dept: /^PC INSOLE$/i },
];
// the row IE named, else (a Capacity HQ file without it) a row of the same 표지 label, so Excel counts them in the same area
function routeRow(master, rule) {
  const same = (master.others || []).filter((x) => x.area && String(x.label || '').trim().toUpperCase() === rule.label.toUpperCase());
  return same.find((x) => rule.dept.test(String(x.dept || '').trim())) || same[0] || null;
}

export function autoMapHr(master, rows) {
  let fixed = 0;
  for (const r of rows || []) {
    if (master.hrMap[r.key]) continue;
    const rule = OTHER_ROUTES.find((x) => x.hr.test(r.key));
    const o = rule && routeRow(master, rule);
    if (o && master.areas.some((a) => a.id === o.area)) { master.hrMap[r.key] = { area: o.area, other: o.key, typed: true, auto: true }; fixed++; }
  }
  const stem = (k) => { const [p, d, l = ''] = String(k).split('|'); return `${p}|${d}|${l.replace(/\d+/g, '#').trim().toUpperCase()}`; };
  const byStem = new Map();
  for (const [k, t] of Object.entries(master.hrMap || {})) if (/\d/.test(k.split('|')[2] || '')) {
    const s = stem(k); if (!byStem.has(s)) byStem.set(s, []); byStem.get(s).push(t);
  }
  let n = 0;
  for (const r of rows || []) {
    if (master.hrMap[r.key] || !/\d/.test(r.line || '')) continue;
    const sib = byStem.get(stem(r.key));
    if (!sib?.length || sib.some((t) => t.line || t.area !== sib[0].area)) continue;
    if (!master.areas.some((a) => a.id === sib[0].area)) continue;
    master.hrMap[r.key] = { area: sib[0].area, auto: true };
    n++;
  }
  // a new group of a plant whose groups all go to one area (OFFICE → 비생산 Non-production) goes there too
  const byPlant = new Map();
  for (const [k, t] of Object.entries(master.hrMap || {})) {
    const p = k.split('|')[0]; if (!byPlant.has(p)) byPlant.set(p, []); byPlant.get(p).push(t);
  }
  for (const r of rows || []) {
    if (master.hrMap[r.key]) continue;
    const sib = byPlant.get(String(r.key).split('|')[0]);
    if (!sib || sib.length < 3 || sib.some((t) => t.line || t.area !== sib[0].area)) continue;
    if (!master.areas.some((a) => a.id === sib[0].area)) continue;
    master.hrMap[r.key] = { area: sib[0].area, auto: true };
    n++;
  }
  return n + fixed;
}

/** HR mapping learned from the HR_AnGiang sheet of the old file. */
export function learnHrMap(master, cap) {
  const map = {};
  const missing = [];
  // Excel's SUMIF ignores case and outer spaces: "기타DEVELOPMENT" is counted with "기타Development"
  const nk = (k) => String(k || '').trim().toUpperCase();
  const targets = new Map();
  for (const [k, t] of Object.entries(cap.keyTargets || {})) if (!targets.has(nk(k))) targets.set(nk(k), t);
  for (const r of cap.hrPivot?.rows || []) {
    const target = resolveTarget(master, cap.keyTargets[r.ct1] || targets.get(nk(r.ct1))) || guessTarget(master, r);
    if (target) map[r.key] = target;
    else missing.push({ key: r.key, ct1: r.ct1, direct: r.direct, indirect: r.indirect });
  }
  master.hrMap = map;
  master.others = otherRows(master, cap);
  master.othersV = OTHERS_V;
  tagOthers(master, cap);
  return { mapped: Object.keys(map).length, missing };
}

export { hrKey };

// The two planning files of the factory:
//  • PRODUCTION PLAN (LASTING NB) …: one sheet per department (ASS, STT, STF, CUTTING, PRE-STT, OS, PL, STF1,
//    COMP-STT, INSOLE, EMB, SPRAY). Row = building (P1 = plant A, P3 = C, P5 = E), line, model, 8H / OT;
//    one column per day.
//  • PRODUCTION PLAN D: plant D presses (OUTSOLE, PHYLON, CMP), target per model and day, one sheet per update.
import { grid, str, num, isNum, norm } from './xl.js';

const dateKey = (v) => {
  if (v instanceof Date) return v.toISOString().slice(0, 10);
  if (isNum(v) && v > 40000 && v < 60000) return new Date(Math.round((v - 25569) * 86400000)).toISOString().slice(0, 10);
  return null;
};
const plantOf = (build) => { const m = /^P(\d)/i.exec(str(build)); return m ? 'ABCDEFGH'[Number(m[1]) - 1] : ''; };
const lineOf = (code) => { const m = /^P\d(\d{1,2})$/i.exec(str(code)); return m ? Number(m[1]) : null; };
/** Update date written in a sheet name ("ASS 12.03", "11.21)"), as month*100+day, 0 when none. */
const nameDate = (name) => { const m = /(\d{1,2})\.(\d{1,2})/.exec(name); return m ? Number(m[1]) * 100 + Number(m[2]) : 0; };

const DEPT_NAME = { ASS: 'Ráp (Assembly)', STT: 'May (Stitching)', STF: 'Dán (Stockfit)', STF1: 'Dán 1st (Stockfit 1st)', CUTTING: 'Cutting', 'PRE-STT': 'Pre-stitching', OS: 'Outsole', EVA: 'Phylon / EVA', 'COMP-STT-1': 'Computer stitching', 'COMP-STT': 'Computer stitching', INSOLE: 'Insole', EMB: 'Embroider', SPRAY: 'Spray, laser' };
export const deptName = (d) => DEPT_NAME[d] || d;

/** One department sheet, or null when the sheet has another layout. */
function deptSheet(rows) {
  let h = -1;
  for (let r = 0; r < Math.min(8, rows.length); r++) {
    const row = rows[r] || [];
    if (row.some((v) => norm(v) === 'DEPT CODE') && row.some((v) => norm(v) === 'LINE')) { h = r; break; }
  }
  if (h < 0) return null;
  const hdr = rows[h];
  const ci = (re) => hdr.findIndex((v) => re.test(norm(v)));
  const cDept = ci(/^DEPT CODE$/), cBuild = ci(/^BUILD CODE$/), cLine = ci(/^LINE$/), cNew = ci(/^NEW LINE/), cMode = ci(/^PLAN$/), cModel = ci(/^GROUP SUM$/), cVendor = ci(/^VENDOR$/);
  const dates = [];
  hdr.forEach((v, c) => { const d = dateKey(v); if (d) dates.push({ c, d }); });
  if (!dates.length || cBuild < 0) return null;
  const out = [];
  let dept = '';
  for (let r = h + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    const a = norm(row[cDept]);
    if (/^(G\.?\s*TOTAL|SUMMARY)/.test(a)) break;
    const plant = plantOf(row[cBuild]);
    if (!plant || !a) continue;
    dept ||= a;
    const line = lineOf(row[cNew]) ?? lineOf(row[cLine]);
    const mode = /OT/i.test(str(row[cMode])) ? 'OT' : '8H';
    const days = {};
    for (const { c, d } of dates) { const q = num(row[c]); if (q > 0) days[d] = q; }
    out.push({ dept: a, plant, line, lineCode: str(row[cNew]) || str(row[cLine]), model: str(row[cModel]), vendor: cVendor >= 0 ? norm(row[cVendor]) : '', mode, days });
  }
  return { dept, rows: out, dates: dates.map((x) => x.d), totals: summaryTotals(rows, h + 1), vendors: summaryByVendor(rows, h + 1) };
}

/**
 * The "SUMMARY PLAN BY MODEL" block under a department table: its "P1 TOTAL", "P3 TOTAL"… rows, per day.
 * There the rows are grouped by the xưởng that does the work (COMP-STT-1: U740 V2 with build code P1 sits under
 * P3 TOTAL, the computer stitching machines of the plant C table, which stand in xưởng B). [{plant, days}]
 */
/** The summary-by-model block, rows added up per VENDOR (ANGIANG = made in the factory, ACTIVE / ORTHOLITE = bought). */
function summaryByVendor(rows, from) {
  let r0 = -1;
  for (let r = from; r < rows.length; r++) if ((rows[r] || []).some((v) => /^SUMMARY PLAN/.test(norm(v)))) { r0 = r; break; }
  if (r0 < 0) return {};
  let h = -1;
  for (let r = r0 + 1; r < Math.min(rows.length, r0 + 5); r++) if ((rows[r] || []).some((v) => norm(v) === 'VENDOR') && (rows[r] || []).some((v) => dateKey(v))) { h = r; break; }
  if (h < 0) return {};
  const cV = rows[h].findIndex((v) => norm(v) === 'VENDOR'), cM = rows[h].findIndex((v) => norm(v) === 'GROUP SUM');
  const dates = [];
  rows[h].forEach((v, c) => { const d = dateKey(v); if (d) dates.push({ c, d }); });
  const out = {};
  for (let r = h + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    if (row.some((v) => /^G\.?\s*TOTAL$|^SUMMARY/.test(norm(v)))) break;
    const vd = norm(row[cV]);
    if (!vd || /TOTAL/.test(vd)) continue;
    const x = (out[vd] ||= { days: {}, byModel: {} });
    const m = cM >= 0 ? str(row[cM]) : '';
    for (const { c, d } of dates) {
      const q = num(row[c]); if (!(q > 0)) continue;
      x.days[d] = (x.days[d] || 0) + q;
      if (m) { const bm = (x.byModel[m] ||= {}); bm[d] = (bm[d] || 0) + q; }
    }
  }
  return out;
}
function summaryTotals(rows, from) {
  let r0 = -1;
  for (let r = from; r < rows.length; r++) if ((rows[r] || []).some((v) => /^SUMMARY PLAN/.test(norm(v)))) { r0 = r; break; }
  if (r0 < 0) return [];
  let h = -1;
  for (let r = r0 + 1; r < Math.min(rows.length, r0 + 5); r++) if ((rows[r] || []).some((v) => dateKey(v))) { h = r; break; }
  if (h < 0) return [];
  const dates = [];
  (rows[h] || []).forEach((v, c) => { const d = dateKey(v); if (d) dates.push({ c, d }); });
  const out = [];
  for (let r = h + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    if (row.some((v) => /^G\.?\s*TOTAL$/.test(norm(v)))) break;
    const t = row.map((v) => /^P(\d)\s*TOTAL$/.exec(norm(v))).find(Boolean);
    if (!t) continue;
    const days = {};
    for (const { c, d } of dates) { const q = num(row[c]); if (q > 0) days[d] = q; }
    out.push({ plant: 'ABCDEFGH'[Number(t[1]) - 1], days });
  }
  return out;
}

/**
 * @returns { file:'nb', month:'YYYY-MM', sheets:[{name, dept}], models (C2B ASS/STT, as parseC2BPlans), depts:[{dept, plant, days}] }
 * Only the days of the first month of the file are kept (the file also shows next month's forecast).
 */
export function parseNbPlan(wb, want = '') {
  const hidden = new Map((wb.Workbook?.Sheets || []).map((s) => [s.name, !!s.Hidden]));
  const found = [];
  for (const name of wb.SheetNames) {
    const ws = wb.Sheets[name];
    if (!ws?.['!ref']) continue;
    const p = deptSheet(grid(ws));
    if (p && p.rows.length) found.push({ name, ...p, hidden: hidden.get(name), upd: nameDate(name) });
  }
  if (!found.length) return null;
  // a department can have several versions (ASS 12.01 hidden, ASS 12.03): visible first, then the latest update
  const best = new Map();
  for (const s of found) {
    const cur = best.get(s.dept);
    if (!cur || (cur.hidden && !s.hidden) || (cur.hidden === s.hidden && s.upd > cur.upd)) best.set(s.dept, s);
  }
  // the month of the plan: first month of the lasting (ASS) sheet; some sheets also keep last month's days
  const main = best.get('ASS') || best.get('STT') || [...best.values()][0];
  const months = [...new Set(main.dates.map((d) => d.slice(0, 7)))].sort();
  const month = want && months.includes(want) ? want : months[0] || '';
  const inMonth = (d) => d.startsWith(month);
  const models = new Map(), depts = new Map();
  for (const s of best.values()) {
    for (const r of s.rows) {
      const days = Object.fromEntries(Object.entries(r.days).filter(([d]) => inMonth(d)));
      if (s.dept === 'ASS' || s.dept === 'STT') {
        if (!r.line || !r.model) continue;
        const k = `${r.plant}|${s.dept}|${r.line}|${r.model.toUpperCase()}`;
        const m = models.get(k) || models.set(k, { plant: r.plant, proc: s.dept, line: r.line, model: r.model, qty: 0, days: {} }).get(k);
        for (const [d, q] of Object.entries(days)) {
          const e = m.days[d] || (m.days[d] = { p8: 0, d8: null, i8: null, pOT: 0, dOT: null, iOT: null });
          if (r.mode === 'OT') e.pOT += q; else e.p8 += q;
          m.qty += q;
        }
      } else {
        const k = `${s.dept}|${r.plant}`;
        const x = depts.get(k) || depts.set(k, { dept: s.dept, plant: r.plant, sheet: s.name, days: {}, models: new Set(), byModel: {} }).get(k);
        for (const [d, q] of Object.entries(days)) x.days[d] = (x.days[d] || 0) + q;
        // per model and day, for areas whose people follow the model mix (insole, buffing…)
        if (r.model) { const bm = (x.byModel[r.model] ||= {}); for (const [d, q] of Object.entries(days)) bm[d] = (bm[d] || 0) + q; }
        if (Object.keys(days).length && r.model) x.models.add(r.model);
      }
    }
  }
  // the technical-dept Insole makes what the INSOLE sheet's summary by model gives to vendor ANGIANG (IE, 2026-12-19)
  const insS = [...best.values()].find((s) => s.dept === 'INSOLE' && s.vendors?.ANGIANG);
  if (insS) {
    const ag = insS.vendors.ANGIANG, keep = (o) => Object.fromEntries(Object.entries(o).filter(([d]) => inMonth(d)));
    const days = keep(ag.days);
    const byModel = Object.fromEntries(Object.entries(ag.byModel).map(([m, o]) => [m, keep(o)]).filter(([, o]) => Object.keys(o).length));
    if (Object.keys(days).length) depts.set('INSOLE-AG', { dept: 'INSOLE-AG', plant: '', sheet: insS.name, days, models: new Set(Object.keys(byModel)), byModel });
  }
  // computer stitching per xưởng, from the P1/P3/P5 TOTAL rows of the summary block (shown in the app only)
  const cs = [...best.values()].find((s) => /^COMP-STT/.test(s.dept) && s.totals?.length);
  const compStt = cs ? cs.totals.map((t) => ({ plant: t.plant, sheet: cs.name, days: Object.fromEntries(Object.entries(t.days).filter(([d]) => inMonth(d))) })) : [];
  return {
    file: 'nb', month, months, compStt,
    sheets: [...best.values()].map((s) => ({ name: s.name, dept: s.dept, proc: s.dept === 'ASS' || s.dept === 'STT' ? s.dept : '' })),
    skipped: found.filter((s) => best.get(s.dept) !== s).map((s) => s.name),
    models: [...models.values()].filter((m) => Object.keys(m.days).length),
    depts: [...depts.values()].map((x) => ({ ...x, models: [...x.models] })).filter((x) => Object.keys(x.days).length),
  };
}

/** PRODUCTION PLAN D: targets of the latest sheet, per block (OUTSOLE, PHYLON, CMP), AG or Củ Chi. */
export function parsePlanD(wb) {
  const sheets = wb.SheetNames.filter((n) => nameDate(n) && wb.Sheets[n]?.['!ref']);
  if (!sheets.length) return null;
  const name = sheets.sort((a, b) => nameDate(b) - nameDate(a))[0];
  const rows = grid(wb.Sheets[name]);
  const blocks = {};
  for (let r = 0; r < rows.length; r++) {
    const title = norm(rows[r]?.[1]);
    if (!/^(OUTSOLE|PHYLON|CMP)$/.test(title) || !/M[ÃA] H[ÀA]NG/i.test(norm(rows[r + 1]?.[1]))) continue;
    const hdr = rows[r + 1];
    // two blocks side by side: this month (B..) and the EXPECT PLAN of next month (O..R); the right-most TARGET is the one to use
    const ts = hdr.map((v, i) => (/^TARGET$/.test(norm(v)) ? i : -1)).filter((i) => i >= 0);
    const cT = ts[ts.length - 1];
    const cM = Math.max(1, ...hdr.map((v, i) => (i < cT && /M[ÃA] H[ÀA]NG/i.test(norm(v)) ? i : -1)));
    const list = [];
    let region = 'AG';
    for (let k = r + 2; k < rows.length; k++) {
      const model = str(rows[k]?.[cM]) || str(rows[k]?.[1]);
      if (!model || /^TOTAL$/i.test(model)) break;
      if (/C[UỦ]\s*CHI/i.test(str(rows[k]?.[0]))) region = 'CC';
      list.push({ model, region, target: num(rows[k]?.[cT]) });
    }
    blocks[title] = list;
  }
  if (!blocks.OUTSOLE && !blocks.PHYLON) return null;
  return { file: 'd', sheet: name, update: str(rows[0]?.[6]), blocks };
}

const key = (s) => norm(s).replace(/[^A-Z0-9]/g, '');
/** Same model in the plan and on a press line: "PZ740/530" covers PZ740, "MWKAIR V2" = "MWKAIR V2". */
export const sameModel = (plan, line) => { const p = key(plan), l = key(line); return p === l || norm(plan).split('/').map(key).includes(l) || (l.length >= 4 && p.startsWith(l)); };

/**
 * New outsole targets onto the Cycle OS-Phy rows: a model's target is shared by its press lines in the
 * same proportion as before. Returns the changes and the plan models that have no press line.
 */
export function applyPlanD(master, planD) {
  const changes = [], missing = [];
  const rows = (master.cycle || []).map((c, i) => ({ c, i })).filter(({ c }) => c.model);
  for (const p of planD.blocks.OUTSOLE || []) {
    const mine = rows.filter(({ c }) => (c.region || 'AG').toUpperCase() === p.region && sameModel(p.model, c.model));
    if (!mine.length) { if (p.target) missing.push(p); continue; }
    const old = mine.reduce((s, { c }) => s + (c.target || 0), 0);
    let left = p.target;
    mine.forEach(({ c, i }, k) => {
      const share = k === mine.length - 1 ? left : Math.round(old ? (p.target * (c.target || 0)) / old : p.target / mine.length);
      left -= share;
      if (share !== c.target) changes.push({ i, line: c.line, region: c.region, model: c.model, before: c.target, after: share });
      c.target = share;
    });
  }
  // press lines whose model is no longer planned
  for (const { c, i } of rows) {
    const planned = (planD.blocks.OUTSOLE || []).some((p) => (c.region || 'AG').toUpperCase() === p.region && sameModel(p.model, c.model));
    if (!planned && c.target) { changes.push({ i, line: c.line, region: c.region, model: c.model, before: c.target, after: 0 }); c.target = 0; }
  }
  // Phylon presses: the same, on the PHYLON block of Cycle OS-Phy
  const ph = applyPhylon(master, planD.blocks.PHYLON || []);
  return { changes: [...changes, ...ph.changes], missing: [...missing, ...ph.missing] };
}

/** Plan model ↔ press row model of the Phylon block: "U2010 - Top" = "U2010 TOP, G2010 TOP", "GARO" in "MWTGARO v2". */
const phyParts = (m) => String(m || '').split(/[,/]/).map(key).filter(Boolean);
const phyCode = (m) => (/[A-Z]+\d{3,}/.exec(key(m)) || [])[0] || '';
function phylonRowsOf(rows, p) {
  const P = key(p.model);
  const inRegion = rows.filter(({ c }) => (c.region || 'AG').toUpperCase() === p.region);
  let hit = inRegion.filter(({ c }) => phyParts(c.model).some((l) => l === P || (P.length >= 4 && l.includes(P))));
  if (!hit.length && phyCode(p.model)) hit = inRegion.filter(({ c }) => phyParts(c.model).some((l) => l.startsWith(phyCode(p.model))));
  return hit;
}
/**
 * Phylon targets onto the press rows: plan lines that land on the same rows are added up ("U2811 Non - Collab" twice →
 * U2811 TOP and U2811 BOT), then shared by the rows in the proportion of their old targets (equal when all were 0).
 */
export function applyPhylon(master, list) {
  const changes = [], missing = [];
  const rows = (master.phylon || []).map((c, i) => ({ c, i })).filter(({ c }) => c.model);
  if (!rows.length || !list.some((p) => p.target)) return { changes, missing };
  const groups = new Map();
  for (const p of list) {
    const mine = phylonRowsOf(rows, p);
    if (!mine.length) { if (p.target) missing.push({ ...p, part: 'P/L' }); continue; }
    const sig = mine.map(({ i }) => i).join(',');
    const g = groups.get(sig) || { mine, target: 0 };
    g.target += p.target || 0; groups.set(sig, g);
  }
  const next = new Map(rows.map(({ i }) => [i, 0]));
  for (const { mine, target } of groups.values()) {
    const old = mine.reduce((s, { c }) => s + (c.target || 0), 0);
    let left = target;
    mine.forEach(({ c, i }, k) => {
      const share = k === mine.length - 1 ? left : Math.round(old ? (target * (c.target || 0)) / old : target / mine.length);
      left -= share;
      next.set(i, next.get(i) + share);
    });
  }
  // only the regions the PHYLON block plans (a block with no Củ Chi part leaves the Củ Chi presses as they are)
  const regions = new Set(list.filter((p) => p.target).map((p) => p.region));
  for (const { c, i } of rows) {
    if (!regions.has((c.region || 'AG').toUpperCase())) continue;
    const after = next.get(i);
    if (after !== (c.target || 0)) changes.push({ i, part: 'P/L', line: c.line, region: c.region, model: c.model, before: c.target || 0, after });
    c.target = after;
  }
  return { changes, missing };
}

/**
 * Departments of the plan file that match one area of the cover sheet (plan only; Lean stays as it is).
 * Returns { areaId: days } and the list of departments with the area they went to (or none).
 */
const RULES = [
  ['CUTTING', (a, p) => new RegExp(`^Cutting \\(C2B\\)_Plant ${p}$`, 'i').test(a.name.trim())],
  ['INSOLE', (a, p) => a.plant === p && /^Insole\b/i.test(a.name.trim()) && !/Plant [B-Z]/i.test(a.name.replace(`Plant ${p}`, ''))],
  ['EMB', (a, p) => new RegExp(`^Embroider\\s*\\(C2B\\)_Plant ${p}$`, 'i').test(a.name.trim())],
  ['COMP-STT-1', (a, p) => new RegExp(`^Computer Stitching \\(C2B\\)_Plant ${p}$`, 'i').test(a.name.trim())],
  ['COMP-STT', (a, p) => new RegExp(`^Computer Stitching \\(C2B\\)_Plant ${p}$`, 'i').test(a.name.trim())],
];
/** The technical-dept Insole area (NB 기술부 INSOLE): its plan is the INSOLE sheet's rows of vendor ANGIANG. */
const insoleArea = (master) => master.areas.find((a) => a.type === 'Direct' && a.kind === 'manual' && /INSOLE/i.test(a.group) && /^Insole$/i.test(a.name.trim()));
/** Areas a xưởng does not run are left blank in the Capacity HQ file (no plan, no Lean): the plan file must not fill them. */
const runs = (a) => !!(a.manual.plan || a.manual.leanD || a.xl?.plan || a.xl?.leanD);

export function matchDepts(master, depts) {
  const areaDays = {}, list = [];
  const ag = depts.find((d) => d.dept === 'INSOLE-AG');
  const ins = ag ? insoleArea(master) : null;
  for (const d of depts) {
    if (d.dept === 'INSOLE-AG') continue;
    const rule = RULES.find(([k]) => k === d.dept);
    const hits = rule ? master.areas.filter((a) => a.type === 'Direct' && a.kind === 'manual' && !a.planFrom && rule[1](a, d.plant)
      && a !== ins && (!['EMB', 'COMP-STT', 'COMP-STT-1'].includes(d.dept) || runs(a))) : [];
    const area = hits.length === 1 ? hits[0] : null;
    if (area) areaDays[area.id] = d.days;
    if (d.dept === 'PRE-STT') continue;   // shown once below, as the plan xưởng B works to
    list.push({ dept: d.dept, plant: d.plant, sheet: d.sheet, area: area?.id ?? null, areaName: area?.name ?? '', days: d.days, models: d.models });
  }
  // Pre-stitching (PRE-STT) is for reference only: the separate areas of xưởng B and E (ATOM, Skiving, HF,
  // Silk, Nosew…) take their plan and people from their own data file (sheet TOTAL (nhập capa HQ), Summary).
  const pre = depts.filter((d) => d.dept === 'PRE-STT');
  if (pre.length) {
    const days = {};
    for (const d of pre) for (const [k, q] of Object.entries(d.days)) days[k] = (days[k] || 0) + (q || 0);
    list.push({ dept: 'PRE-STT', plant: 'B', sheet: pre.map((d) => d.sheet)[0], area: null, areaName: '', days, models: [] });
  }
  if (ins && Object.values(ag.days).some((q) => q > 0)) {
    areaDays[ins.id] = ag.days;
    list.push({ dept: 'INSOLE', plant: 'ANGIANG', sheet: ag.sheet, area: ins.id, areaName: ins.name, days: ag.days, models: ag.models });
  }
  return { areaDays, list };
}

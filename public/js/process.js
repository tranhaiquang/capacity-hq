// Cycle-time tables of the central areas (khu tập trung): buffing, insole… and the painting capacity sheet.
// Process tables give a cycle per model and operation; people = plan of the model × cycle ÷ working time.
// The painting sheet already holds the standard workers per area.

import { grid, str, num, norm, isNum } from './xl.js';

const K = (s) => norm(s).replace(/[^A-Z0-9]/g, '');

/** "IZ/GZ/PZ530" → IZ530, GZ530, PZ530; "MWKAIR MWIDKAIR" → both; "#574 (MWL574 V2/V3)" → 574…, MWL574 V2, V3. */
function aliasesOf(s) {
  const out = new Set([K(s)]);
  if (s.includes('/')) {
    const parts = s.split('/').map((x) => x.trim());
    const tail = (/(\d{3,})\S*$/.exec(parts[parts.length - 1]) || [])[0] || '';
    const head = (/^(.*?\d{3,})/.exec(parts[0]) || [])[1] || '';
    for (const p of parts) out.add(K(/\d{3,}/.test(p) ? p : /^V\d+$/i.test(p) && head ? `${head} ${p}` : p + tail));
  }
  const words = s.split(/\s+/);
  if (words.length > 1 && words.every((w) => w.length >= 5)) words.forEach((w) => out.add(K(w)));
  return out;
}
function covers(rowModel, planModel) {
  const p = K(planModel);
  const raw = norm(rowModel).trim();
  const inner = [...raw.matchAll(/\(([^)]*)\)/g)].map((m) => m[1]);
  const outer = raw.replace(/\(.*?\)/g, ' ').replace(/[.\s]+$/, '').trim();
  if (/^#/.test(outer)) { const d = K(outer); if (d && p.includes(d)) return true; }
  else if (aliasesOf(outer).has(p)) return true;
  return inner.some((x) => aliasesOf(x).has(p) || [...aliasesOf(x)].some((a) => a.length >= 4 && p.startsWith(a) && /^V?\d*$/.test(p.slice(a.length))));
}
const isAll = (m) => /^ALL$/i.test(String(m).trim());

/** NB "PROCESS ANALYSIS" table (Buffing, Insole…): rows of model + cycle time with allowance. */
function processTable(wb) {
  for (const sheet of wb.SheetNames) {
    const rows = grid(wb.Sheets[sheet]);
    const h = rows.findIndex((r, i) => i < 12 && (r || []).some((v) => /PROCESS CYCLE TIME/.test(norm(v))) && (r || []).some((v) => /^MODEL\b/.test(norm(v))));
    if (h < 0) continue;
    const hdr = rows[h].map(norm);
    const cModel = hdr.findIndex((v) => /^MODEL\b/.test(v));
    const cCycle = hdr.findIndex((v) => /PROCESS CYCLE TIME/.test(v));
    const cName = hdr.findIndex((v) => /COMPONENT/.test(v));
    // title rows: "BUFFING - PLANT A" under PROCESS, working time under "Working time" (the real one, after breaks, if given)
    let title = '', work = 0;
    for (let r = 0; r < h; r++) {
      const row = rows[r] || [];
      row.forEach((v, c) => {
        const t = norm(v);
        if (/^PROCESS$/.test(t)) for (let k = r + 1; k < h; k++) { const x = str(rows[k]?.[c]); if (x) title = x; }   // the last one under the English/Vietnamese labels
        const real = /^WORKING TIME$/.test(t), any = /WORKING TIME/.test(t);
        if (real || (any && !work)) for (let k = r + 1; k < h; k++) { const x = rows[k]?.[c]; if (isNum(x) && x > 1000) { work = x; break; } }
      });
    }
    const items = [];
    for (let r = h + 1; r < rows.length; r++) {
      const row = rows[r] || [];
      const model = str(row[cModel]), cyc = row[cCycle];
      if (!model || !isNum(cyc) || cyc <= 0 || /^(MODEL|MÃ HÀNG)$/i.test(model)) continue;
      items.push({ model, part: str(row[cName]), cycle: cyc });
    }
    if (items.length) return { kind: 'process', sheet, title, work: work || 28800, items };
  }
  return null;
}

/** Painting-style capacity sheet: Area | … | Target | Worker Direct | Worker Indirect. The "(OK)" version wins. */
function workerSheet(wb) {
  const order = [...wb.SheetNames].sort((a, b) => (/\bOK\b/i.test(b) ? 1 : 0) - (/\bOK\b/i.test(a) ? 1 : 0));
  for (const sheet of order) {
    const rows = grid(wb.Sheets[sheet]);
    const h = rows.findIndex((r, i) => i < 10 && (r || []).some((v) => /^AREA\b/.test(norm(v))) && (r || []).some((v) => /^TARGET\b/.test(norm(v))));
    if (h < 0) continue;
    const hdr = rows[h].map(norm), sub = (rows[h + 1] || []).map(norm);
    const at = (re) => { let i = sub.findIndex((v) => re.test(v)); if (i < 0) i = hdr.findIndex((v) => re.test(v)); return i; };
    const cArea = hdr.findIndex((v) => /^AREA\b/.test(v)), cModel = hdr.findIndex((v) => /^MODEL\b/.test(v));
    const cTarget = hdr.findIndex((v) => /^TARGET\b/.test(v)), cTotal = hdr.findIndex((v) => /^TOTAL TARGET\b/.test(v));
    const cD = at(/WORKER DIRECT/), cI = at(/WORKER INDIRECT/);
    if (cArea < 0 || cD < 0) continue;
    const areas = [];
    let cur = null;
    for (let r = h + 1; r < rows.length; r++) {
      const row = rows[r] || [];
      const first = str(row.find((v) => str(v)) ?? '');
      if (/^TOTAL$/i.test(first) || /^CAPACITY MACHINE/i.test(first)) break;
      const name = str(row[cArea]);
      if (name && !/^(KHU VỰC|AREA)/i.test(name)) areas.push((cur = { name, target: 0, total: null, leanD: 0, leanI: 0, models: [] }));
      if (!cur) continue;
      if (cTotal >= 0 && isNum(row[cTotal]) && cur.total === null) cur.total = row[cTotal];
      if (isNum(row[cTarget])) cur.target += row[cTarget];
      cur.leanD += num(row[cD]); cur.leanI += cI >= 0 ? num(row[cI]) : 0;
      if (cModel >= 0 && str(row[cModel])) cur.models.push(str(row[cModel]));
    }
    const list = areas.filter((a) => a.leanD || a.leanI).map((a) => ({ ...a, plan: a.total ?? a.target }));
    if (list.length) return { kind: 'workers', sheet, areas: list };
  }
  return null;
}

/** What the file holds, or null when it is neither table. */
export function parseProcessFile(wb) {
  return processTable(wb) || workerSheet(wb);
}

/** People of a process table for a plan { model: pairs }: Σ pairs × cycle ÷ working time. Lists the planned models with no row. */
export function peopleFor(table, plan) {
  let people = 0, qty = 0;
  const used = [], missing = [];
  for (const [model, q] of Object.entries(plan)) {
    if (!(q > 0)) continue;
    qty += q;
    // exact model rows first (MWKAIR V2 ≠ MWKAIRS V2), then the grouped names
    let rows = table.items.filter((x) => K(x.model) === K(model));
    if (!rows.length) rows = table.items.filter((x) => !isAll(x.model) && covers(x.model, model));
    if (!rows.length) { missing.push(model); continue; }
    rows = rows.concat(table.items.filter((x) => isAll(x.model)));   // operations done for every model
    const cyc = rows.reduce((s, x) => s + x.cycle, 0);
    const p = (q * cyc) / table.work;
    people += p;
    used.push({ model, qty: q, cycle: Math.round(cyc * 100) / 100, people: Math.round(p * 100) / 100 });
  }
  return { people, qty, used, missing };
}

/** Busiest day of a set of daily plans, and each model's pairs on that day. */
export function busiestDay(byModel) {
  const tot = {};
  for (const days of Object.values(byModel)) for (const [d, q] of Object.entries(days)) tot[d] = (tot[d] || 0) + q;
  const day = Object.entries(tot).sort((a, b) => b[1] - a[1] || (a[0] < b[0] ? -1 : 1))[0]?.[0] || null;
  const plan = {};
  if (day) for (const [m, days] of Object.entries(byModel)) if (days[day]) plan[m] = (plan[m] || 0) + days[day];
  return { day, plan };
}

/** The cover-sheet area a table belongs to, per xưởng. */
const TARGETS = [
  { re: /BUFF/i, area: (a, x) => a.kind === 'stockfit' && a.type === 'Direct' && a.plant === x && /BUFFING\s*OUTSOLE/i.test(a.name), xuongs: ['A', 'C'], plan: 'ASS', label: (x) => `KH ráp xưởng ${x}` },
  { re: /INSOLE/i, area: (a) => a.type === 'Direct' && /INSOLE/i.test(a.group) && /^Insole$/i.test(a.name.trim()), xuongs: ['D'], plan: 'INSOLE-AG', from: [''], label: () => 'KH Insole ANGIANG' },   // INSOLE sheet, vendor ANGIANG only (IE 2026-12-19)
];
const WORKER_AREAS = [
  [/UV/i, (a) => /MID\s*WASH\s*\+\s*UV\s*D\b/i.test(a.name)],
  [/PAINT/i, (a) => /^C\s+PAINTING/i.test(a.name.trim())],
];

/**
 * Writes the people of one parsed file into the master.
 * plans: { ass: { xưởng: { model: { day: pairs } } }, dept: { 'INSOLE|A': { model: { day: pairs } } } }
 * Returns rows for the log: { area, name, before, after, day, qty, missing, note }.
 */
export function applyProcess(master, parsed, plans, shareFn) {
  const out = [];
  const setLines = (a, leanD, leanI, plan) => {
    const lines = master.stockfitLines.filter((l) => l.area.trim() === a.name.trim());
    const before = { plan: lines.reduce((s, l) => s + (l.plan8 || 0) + (l.planOT || 0), 0), leanD: lines.reduce((s, l) => s + (l.leanD || 0), 0), leanI: lines.reduce((s, l) => s + (l.leanI || 0), 0) };
    if (!lines.length) return null;
    const d = shareFn(leanD, lines.map((l) => l.leanD)), i = leanI === null ? null : shareFn(leanI, lines.map((l) => l.leanI));
    const p = plan === null ? null : shareFn(plan, lines.map((l) => (l.plan8 || 0) + (l.planOT || 0)));
    lines.forEach((l, k) => { l.leanD = d[k]; if (i) l.leanI = i[k]; if (p) { l.plan8 = p[k]; l.planOT = 0; } });
    return { before, after: { plan: plan ?? before.plan, leanD, leanI: leanI ?? before.leanI } };
  };
  if (parsed.kind === 'workers') {
    for (const w of parsed.areas) {
      const rule = WORKER_AREAS.find(([re]) => re.test(w.name));
      const a = rule && master.areas.find((x) => x.type === 'Direct' && rule[1](x));
      if (!a) { out.push({ name: w.name, missing: [], note: 'chưa có khu tương ứng trong danh mục' }); continue; }
      const r = a.kind === 'stockfit' ? setLines(a, Math.round(w.leanD), Math.round(w.leanI), w.plan) : null;
      if (r) out.push({ area: a.id, name: a.name, plant: a.plant, ...r, note: `sheet ${parsed.sheet}` });
    }
    return out;
  }
  const t = TARGETS.find((x) => x.re.test(parsed.title));
  if (!t) return [{ name: parsed.title || parsed.sheet, missing: [], note: 'chưa biết bảng này thuộc khu nào' }];
  for (const x of t.xuongs) {
    const a = master.areas.find((y) => t.area(y, x));
    if (!a) { out.push({ name: `${parsed.title} · xưởng ${x}`, missing: [], note: 'chưa có khu tương ứng trong danh mục' }); continue; }
    const byModel = {};
    const srcs = t.plan === 'ASS' ? [plans.ass?.[x]] : (t.from || [x]).map((p) => plans.dept?.[`${t.plan}|${p}`]);
    for (const src of srcs) for (const [m, days] of Object.entries(src || {})) { const z = (byModel[m] ||= {}); for (const [d, q] of Object.entries(days)) z[d] = (z[d] || 0) + q; }
    if (!Object.keys(byModel).length) { out.push({ area: a.id, name: a.name, plant: a.plant, missing: [], note: `chưa có ${t.label(x)}: nhập file planning ở Bước 3 trước` }); continue; }
    const { day, plan } = busiestDay(byModel);
    const r = peopleFor(parsed, plan);
    const leanD = Math.ceil(r.people - 1e-9);
    let res;
    if (a.kind === 'stockfit') res = setLines(a, leanD, null, r.qty);
    else { const m = a.manual; res = { before: { plan: m.plan, leanD: m.leanD, leanI: m.leanI } }; m.leanD = leanD; res.after = { plan: m.plan, leanD, leanI: m.leanI }; }
    out.push({ area: a.id, name: a.name, plant: a.plant, ...res, day, qty: r.qty, people: Math.round(r.people * 10) / 10, used: r.used, missing: r.missing, note: `${t.label(x)} ngày ${day.slice(8)}/${day.slice(5, 7)}` });
  }
  return out;
}

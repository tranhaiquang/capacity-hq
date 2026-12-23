// Separate data workbooks (cutting, pre-stitching, silk, HF, nosew, EMB …): each has a summary table
// that IE used to copy into 표지 by hand. We read those tables and fill the manual areas.
import { grid, str, num, isNum, norm, findSheets } from './xl.js';

/** Plant letter written in a title or name: "TREATMENT PLANT B", "HF_Plant E". */
const plantIn = (s) => (/PLANT\s*([A-F])\b/i.exec(String(s || '')) || [])[1]?.toUpperCase() || null;

/** Area name as it is matched: no "_Plant X", no Vietnamese note in brackets, no spaces. */
export function areaKey(s) {
  return norm(s)
    .replace(/\((?![A-Z0-9]{2,4}\))[^)]*\)?$/g, '')     // trailing "(Cắt …" but keep "(C2B)"
    .replace(/[_\s-]*PLANT\s*[A-F]\b/g, '')
    .replace(/[^A-Z0-9()]/g, '');
}

/**
 * Reads every summary table it can recognise in the workbook.
 * Returns [{sheet, plant, name, plan, leanD, leanI, adjusted}] (leanI null when the table has none).
 */
export function parseSideData(wb) {
  const out = [];
  // 1. "TOTAL (nhập capa HQ)": no header row; C name, D plan, E manpower, F IE-adjusted manpower
  for (const { name, ws } of findSheets(wb, /nhập capa|capa\s*hq/i)) {
    const rows = grid(ws);
    let plant = null;
    for (let r = 0; r < Math.min(rows.length, 4); r++) plant ||= plantIn((rows[r] || []).map(str).join(' '));
    for (let r = 2; r < rows.length; r++) {
      const row = rows[r] || [];
      const nm = str(row[2]);
      if (!nm || /^total/i.test(str(row[1])) || !isNum(row[3]) && !isNum(row[4])) continue;
      // F is the manpower IE adjusted, close to E; anything else there (a date typed next to the table) is not
      const f = isNum(row[5]) ? row[5] : null;
      const adj = f !== null && f >= 0 && Math.abs(f - num(row[4])) <= Math.max(10, num(row[4]) * 0.5) ? Math.ceil(f - 1e-9) : null;
      out.push({ sheet: name, plant: plantIn(nm) || plant, name: nm, plan: num(row[3]), leanD: adj ?? num(row[4]), leanI: null, adjusted: adj !== null ? num(row[4]) : null });
    }
  }
  // 2. tables with an AREA / Khu vực header and PLAN, DIRECT, INDIRECT next to it (cutting Summary sheet)
  for (const ws0 of wb.SheetNames) {
    if (/nhập capa|capa\s*hq/i.test(ws0)) continue;
    const ws = wb.Sheets[ws0];
    if (ws['!state'] === 'hidden' || (wb.Workbook?.Sheets || []).find((s) => s.name === ws0)?.Hidden) continue;
    const rows = grid(ws);
    for (let r = 0; r < Math.min(rows.length, 15); r++) {
      const row = rows[r] || [];
      const c = row.findIndex((v) => /^(AREA|KHU VỰC)\b/i.test(str(v)));
      if (c < 0) continue;
      const head = (cc) => `${str(row[cc])} ${str((rows[r + 1] || [])[cc])}`.toUpperCase();
      const find = (re, from = c + 1) => { for (let k = from; k < from + 8; k++) if (re.test(head(k))) return k; return -1; };
      const cPlan = find(/PLAN|KẾ HOẠCH/), cD = find(/(^|\s)DIRECT|TRỰC TIẾP|STANDARD|TIÊU CHUẨN/), cI = find(/INDIRECT|GIÁN TIẾP/);
      if (cPlan < 0 || cD < 0) continue;
      let title = '';
      for (let k = 0; k <= r; k++) title += ' ' + (rows[k] || []).map(str).join(' ');
      for (let k = r + 1; k < rows.length; k++) {
        const x = rows[k] || [];
        const nm = str(x[c]);
        if (!nm || /TOTAL/i.test(nm)) { if (/TOTAL/i.test(nm)) break; continue; }
        if (!isNum(x[cPlan]) && !isNum(x[cD])) continue;
        out.push({ sheet: ws0, plant: plantIn(nm) || plantIn(title), name: nm, plan: num(x[cPlan]), leanD: num(x[cD]), leanI: cI >= 0 && isNum(x[cI]) ? x[cI] : null, adjusted: null });
      }
      break;
    }
  }
  return out;
}

/** Which plant table an HR plant letter belongs to (B and D are counted in plant C's table). */
export const tableOf = (p) => ({ B: 'C', D: 'C' }[p] || p);

/**
 * Finds the area for each item. Areas in groups of the item's plant win; then any plant.
 * Returns {matches:[{item, area}], unmatched:[item]}.
 */
export function matchSideData(master, items) {
  const manual = master.areas.filter((a) => a.kind === 'manual' && !a.planFrom);
  const matches = [], unmatched = [];
  for (const it of items) {
    const k = areaKey(it.name);
    if (!k) continue;
    const same = manual.filter((a) => areaKey(a.name) === k && a.type === 'Direct');
    const t = it.plant ? tableOf(it.plant) : null;
    // the same name can exist in two tables (Pre Stitching A lists the Plant B areas): the plant's own group wins
    const pick = same.find((a) => a.plant === t && it.plant && new RegExp(`\\b${it.plant}$`).test(a.group.trim()))
      || same.find((a) => a.plant === t && (a.xl?.plan || a.manual.plan || a.manual.leanD))
      || same.find((a) => a.plant === t) || (t ? null : same[0]);
    if (pick) { matches.push({ item: it, area: pick.id }); continue; }
    // "HF_Plant E" = "HF (C2B)_Plant E": the same name without the (C2B) tag
    const bare = (x) => areaKey(x).replace(/\(C2B\)/g, '');
    const own = (a) => a.type === 'Direct' && (!t || a.plant === t) && (!it.plant || new RegExp(`\\b${it.plant}$`).test(a.group.trim()) || new RegExp(`plant\\s*${it.plant}\\b`, 'i').test(a.name));
    const loose = manual.filter((a) => own(a) && bare(a.name) === bare(it.name));
    if (loose.length === 1) { matches.push({ item: it, area: loose[0].id }); continue; }
    // "COMPUTER STITCHING_PLANT B" is the total of "Computer Stitching 01…32_Plant B": shared over those lines
    const lines = manual.filter((a) => own(a) && new RegExp(`^${bare(it.name)}\\d{1,2}$`).test(bare(a.name)));
    if (lines.length > 1) { matches.push({ item: it, areas: lines.map((a) => a.id) }); continue; }
    unmatched.push(it);
  }
  return { matches, unmatched };
}

/** Writes the matched values into the master. Design follows the plan unless IE had set it apart. */
export function applySideData(master, matches, source) {
  const changes = [];
  for (const { item, area, areas } of matches) {
    if (areas) { changes.push(...shareOver(master, item, areas, source)); continue; }
    const a = master.areas.find((x) => x.id === area);
    const m = a.manual;
    const before = { plan: m.plan, leanD: m.leanD, leanI: m.leanI };
    const followed = m.design === null || m.design === undefined || m.design === 0 || m.design === m.plan;
    const ranWith = m.running === null || m.running === undefined || m.running === 0 || m.running === m.plan;
    m.plan = item.plan;
    if (followed) m.design = item.plan;
    if (ranWith) m.running = item.plan;
    if (!a.mirrorD) m.leanD = item.leanD;
    if (item.leanI !== null && !a.mirrorI) m.leanI = item.leanI;
    a.source = { ...source, sheet: item.sheet };
    changes.push({ area, name: a.name, plant: a.plant, before, after: { plan: m.plan, leanD: m.leanD, leanI: m.leanI }, adjusted: item.adjusted });
  }
  return changes;
}

/** Whole numbers in proportion to the weights, adding up to the total (largest remainder). */
export function share(total, weights) {
  const w = weights.map((x) => Math.max(0, x || 0));
  const sum = w.reduce((a, b) => a + b, 0) || w.length;
  const raw = w.map((x) => (sum === w.length && !w.some(Boolean) ? 1 : x) * total / sum);
  const out = raw.map(Math.floor);
  let left = Math.round(total) - out.reduce((a, b) => a + b, 0);
  raw.map((x, i) => [x - Math.floor(x), i]).sort((a, b) => b[0] - a[0]).forEach(([, i]) => { if (left > 0) { out[i]++; left--; } });
  return out;
}

/**
 * A total row over numbered lines (COMPUTER STITCHING_PLANT B = lines 01…30): the total is not spread over the lines.
 * Each line keeps the Lean of the Capacity HQ file, worked out from its model (IE rule: U740 lines 1–12 = 23 people
 * per 500 pairs + 1 lãnh hàng, MR530 lines 13–30 = 18 per 500 pairs; 1000 pairs doubles the people) and keeps its plan.
 */
function shareOver(master, item, ids, source) {
  const as = ids.map((id) => master.areas.find((x) => x.id === id));
  return as.map((a) => {
    const m = a.manual;
    const before = { plan: m.plan, leanD: m.leanD, leanI: m.leanI };
    a.source = { ...source, sheet: item.sheet, sharedFrom: item.name };
    return { area: a.id, name: a.name, plant: a.plant, before, after: { plan: m.plan, leanD: m.leanD, leanI: m.leanI }, sharedFrom: item.name };
  });
}

// Readers for the Excel files the IE team already uses.
// Nothing here keeps employee names: the HR list is reduced to head counts per Plant / Dept / Line.

import { grid, formula, findSheet, findSheets, str, num, at, col, norm, isNum } from './xl.js';

/* ------------------------------------------------------------------ HR */

/** Raw HR list (one row per employee) → head count per Plant|Dept|Line. */
/** Two formulas that differ only by their row numbers ($J:$J…표지!$H264 vs …$H264): the cell copies the people now. */
const sameAsNow = (o, r) => !!o && !!r && /기타인원/.test(o) && o.replace(/\$/g, '').replace(/([A-Z])\d+/g, '$1#') === r.replace(/\$/g, '').replace(/([A-Z])\d+/g, '$1#');

export function parseHrList(wb) {
  // HR's data sits in the sheet named "List …" (e.g. "List 12.16"), shown or hidden; the other sheets are reports.
  // With several, the newest date in the name wins.
  const day = (n) => { const m = /(\d{1,2})[./-](\d{1,2})/.exec(n); return m ? +m[1] * 100 + +m[2] : 0; };
  const lists = wb.SheetNames.filter((n) => /^\s*list\b/i.test(n)).sort((x, y) => day(y) - day(x));
  for (const name of lists) {
    const rows = grid(wb.Sheets[name]);
    for (let h = 0; h < Math.min(rows.length, 12); h++) {
      const head = (rows[h] || []).map(norm);
      const iEmp = head.indexOf('EMPCD');
      const iPlant = head.indexOf('PLANT');
      const iDept = head.indexOf('DEPT');
      const iLine = head.indexOf('LINE');
      const iDI = head.findIndex((x) => x.startsWith('TRỰC TIẾP/GIÁN TIẾP') || x.startsWith('TRUC TIEP/GIAN TIEP') || x === 'DIRECT/INDIRECT');
      if (iEmp < 0 || iPlant < 0 || iDept < 0 || iLine < 0 || iDI < 0) continue;
      const map = new Map();
      let direct = 0, indirect = 0, unknown = 0;
      for (let r = h + 1; r < rows.length; r++) {
        const row = rows[r] || [];
        if (!str(row[iEmp])) continue;
        const plant = str(row[iPlant]), dept = str(row[iDept]), line = str(row[iLine]);
        const di = norm(row[iDI]);
        const k = hrKey(plant, dept, line);
        let e = map.get(k);
        if (!e) map.set(k, (e = { key: k, plant, dept, line, direct: 0, indirect: 0 }));
        if (di.startsWith('DIRECT') || di.startsWith('TRỰC')) { e.direct++; direct++; }
        else if (di.startsWith('INDIRECT') || di.startsWith('GIÁN')) { e.indirect++; indirect++; }
        else unknown++;
      }
      return { sheet: name, rows: [...map.values()], total: { direct, indirect, unknown } };
    }
  }
  // Already pivoted (HR_AnGiang style)?
  const piv = lists.length ? null : parseHrPivot(wb);
  if (piv) return piv;
  throw new Error(lists.length
    ? `Sheet ${lists.join(', ')} thiếu một trong các cột Empcd, PLANT, DEPT, LINE, Trực tiếp/gián tiếp.`
    : 'Không thấy sheet tên List… trong file HR (sheet ẩn cũng được).');
}

export const hrKey = (plant, dept, line) => `${norm(plant)}|${norm(dept)}|${norm(line)}`;

/** HR_AnGiang sheet of the capacity file (pivot pasted by IE, with the CT1 key column). */
export function parseHrPivot(wb) {
  const s = findSheet(wb, /^HR_/i);
  if (!s) return null;
  const rows = grid(s.ws);
  let h = rows.findIndex((r) => r && norm(r[11]) === 'DEPTNM' && norm(r[13]) === 'WORKNM');
  if (h < 0) return null;
  const map = new Map();
  let direct = 0, indirect = 0;
  let plant = '', dept = '';
  for (let r = h + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    if (str(row[11])) plant = str(row[11]);
    if (str(row[12])) dept = str(row[12]);
    const line = str(row[13]);
    if (!line && !str(row[9])) continue;
    if (/total/i.test(plant) || /total/i.test(dept) || /total/i.test(line)) continue;
    const d = num(row[14]), i = num(row[15]);
    const k = hrKey(plant, dept, line);
    let e = map.get(k);
    if (!e) map.set(k, (e = { key: k, plant, dept, line, direct: 0, indirect: 0, ct1: str(row[9]) }));
    e.direct += d; e.indirect += i; direct += d; indirect += i;
  }
  return { sheet: s.name, rows: [...map.values()], total: { direct, indirect, unknown: 0 } };
}

/* ------------------------------------------------------------------ C2B daily plan */

const PLANT_OF = { 1: 'A', 7: 'A', A: 'A', 2: 'B', B: 'B', 3: 'C', C: 'C', 4: 'D', D: 'D', 5: 'E', E: 'E', 6: 'F', F: 'F' };
export function lineCode(code) {
  const m = /^P([0-9A-Z])(\d{2})(\s+Total)?$/i.exec(str(code));
  if (!m) return null;
  return { plant: PLANT_OF[m[1].toUpperCase()] || m[1].toUpperCase(), line: Number(m[2]), total: !!m[3] };
}
export const lineLabel = (n) => `${n}반 line`;
export const lineNo = (label) => { const m = /^(\d+)\s*반/.exec(str(label)); return m ? Number(m[1]) : null; };

const toDateKey = (v) => {
  if (v instanceof Date) return v.toISOString().slice(0, 10);
  if (isNum(v)) { const d = new Date(Math.round((v - 25569) * 86400000)); return d.toISOString().slice(0, 10); }
  return str(v);
};

/**
 * Capa-ASS / Capa-STT (C2B) sheets: per line and model, the plan of every day (8H and overtime) and,
 * when IE filled them, the direct / indirect head count for that day.
 */
export function parseC2BPlans(wb) {
  const sheets = findSheets(wb, /capa.{0,3}(ass|stt).*plant\s*[a-z]/i);
  const out = { sheets: [], models: [], totals: [] };
  for (const { name, ws } of sheets) {
    const proc = /stt/i.test(name) ? 'STT' : 'ASS';
    const rows = grid(ws);
    const hr = rows.findIndex((r) => r && norm(r[8]) === 'PLAN');
    if (hr < 2) continue;
    const blocks = [];
    let date = null;
    for (let c = 8; c < (rows[hr] || []).length; c++) {
      const d = at(rows, hr - 2, c);
      if (d !== null && d !== '' && !/AVG|MAX|PLAN|MP|FX|MODEL/i.test(str(d))) date = toDateKey(d);
      if (norm(at(rows, hr, c)) === 'PLAN' && date) {
        const mode = /over/i.test(str(at(rows, hr - 1, c))) ? 'OT' : '8H';
        blocks.push({ c, date, mode });
      }
    }
    const sheetPlant = (/plant\s*([a-z])/i.exec(name) || [])[1]?.toUpperCase();
    out.sheets.push({ name, proc, plant: sheetPlant, days: [...new Set(blocks.map((b) => b.date))].length });
    for (let r = hr + 1; r < rows.length; r++) {
      const row = rows[r] || [];
      const lc = lineCode(row[4]);
      if (!lc) continue;
      const days = {};
      for (const b of blocks) {
        const p = num(row[b.c]), d = row[b.c + 1], i = row[b.c + 2];
        if (!p && !isNum(d) && !isNum(i)) continue;
        const e = days[b.date] || (days[b.date] = { p8: 0, d8: null, i8: null, pOT: 0, dOT: null, iOT: null });
        if (b.mode === '8H') { e.p8 = p; e.d8 = isNum(d) ? d : null; e.i8 = isNum(i) ? i : null; }
        else { e.pOT = p; e.dOT = isNum(d) ? d : null; e.iOT = isNum(i) ? i : null; }
      }
      const rec = { plant: lc.plant, proc, line: lc.line, model: str(row[5]), qty: num(row[7]), days };
      (lc.total ? out.totals : out.models).push(rec);
    }
  }
  return out;
}

/**
 * Simple long template, for months where IE has the raw plan only:
 * Plant | Process (ASS/STT) | Line | Model | Date | Plan 8H | Plan OT
 */
export function parsePlanTemplate(wb) {
  for (const name of wb.SheetNames) {
    const rows = grid(wb.Sheets[name]);
    const h = rows.findIndex((r) => r && r.map(norm).includes('MODEL') && r.map(norm).some((x) => x.startsWith('PLAN 8H') || x === 'KH 8H'));
    if (h < 0) continue;
    const head = rows[h].map(norm);
    const ix = (re) => head.findIndex((x) => re.test(x));
    const iP = ix(/^PLANT|^NHÀ/), iPr = ix(/^PROCESS|^CÔNG ĐOẠN|^CONG DOAN/), iL = ix(/^LINE/), iM = ix(/^MODEL/), iD = ix(/^DATE|^NGÀY/),
      i8 = ix(/^PLAN 8H|^KH 8H/), iOT = ix(/^PLAN OT|^KH OT|^KH TĂNG CA/);
    const map = new Map();
    for (let r = h + 1; r < rows.length; r++) {
      const row = rows[r] || [];
      const plant = str(row[iP]).toUpperCase().replace(/^PLANT\s*/, '');
      const proc = /STT|MAY|STITCH/i.test(str(row[iPr])) ? 'STT' : 'ASS';
      const line = lineNo(row[iL]) ?? num(row[iL]);
      const model = str(row[iM]);
      if (!plant || !line || !model) continue;
      const k = `${plant}|${proc}|${line}|${model}`;
      let rec = map.get(k);
      if (!rec) map.set(k, (rec = { plant, proc, line, model, qty: 0, days: {} }));
      const date = toDateKey(row[iD]);
      const e = rec.days[date] || (rec.days[date] = { p8: 0, d8: null, i8: null, pOT: 0, dOT: null, iOT: null });
      e.p8 += num(row[i8]); if (iOT >= 0) e.pOT += num(row[iOT]);
      rec.qty += num(row[i8]) + (iOT >= 0 ? num(row[iOT]) : 0);
    }
    if (map.size) return { sheets: [{ name, proc: 'mixed' }], models: [...map.values()], totals: [] };
  }
  return null;
}

/* ------------------------------------------------------------------ old capacity file → master data */

const LASTING_RE = /lasting-may\s*\(plant\s*([a-z])\)/i;

/** Read everything the app needs as master data from last month's Capacity HQ file. */
export function parseCapacityFile(wb) {
  const res = { month: null, warnings: [] };
  const cover = findSheet(wb, '표지');
  if (!cover) throw new Error('Không thấy sheet 표지 — đây có phải file Capacity HQ không?');
  const cv = grid(cover.ws);
  const title = str(at(cv, 0, 6)) || str(at(cv, 1, 6));
  const m = /(\d{4})년\s*(\d{1,2})월/.exec(title);
  if (m) res.month = `${m[1]}-${m[2].padStart(2, '0')}`;

  res.hrPivot = parseHrPivot(wb);
  res.c2bLines = parseLastingSheets(wb);
  res.others = parseOtherStaff(wb);
  res.stockfit = parseStockfit(wb);
  res.os = parseOsPhy(wb);
  res.cycle = parseCycle(wb);
  res.phylon = parsePhylonCycle(wb);
  res.cbd = parseCbd(wb);
  res.stf = parseStfStandard(wb);
  res.areas = parseCover(wb, cover.ws, cv);
  res.plans = parseC2BPlans(wb);
  res.coverLabels = coverLabels(cover.ws, res.areas);
  res.keyTargets = buildKeyTargets(res);
  return res;
}

/**
 * 표지 cells that add up people of the 기타인원 sheet by a label (SUMIFS(기타인원!I:I, 기타인원!$E:$E, 표지!$G324)):
 * label → the 표지 area row that counts it. A detail row (192+) is counted by the area row with the same key in column A.
 */
function coverLabels(ws, areas) {
  const out = {};
  const rowOfKey = new Map();
  for (const a of areas) { const k = str(ws[`A${a.row + 1}`]?.v); if (k && !rowOfKey.has(k)) rowOfKey.set(k, a.row + 1); }
  const areaRows = new Set(areas.map((a) => a.row + 1));
  for (const ref of Object.keys(ws)) {
    const f = ws[ref]?.f;
    if (!f || !/기타인원/.test(f)) continue;
    const r = Number(ref.replace(/^[A-Z]+/, ''));
    for (const m of f.matchAll(/표지!\$?([A-Z]+)\$?(\d+)/g)) {
      const label = str(ws[`${m[1]}${m[2]}`]?.v);
      if (!label || out[label]) continue;
      const row = areaRows.has(r) ? r : rowOfKey.get(str(ws[`A${r}`]?.v));
      if (row) out[label] = row;
    }
  }
  return out;
}

/** Lasting-may (Plant X) sheets: line list, design capa and the HR keys of each line. */
function parseLastingSheets(wb) {
  const out = [];
  for (const { name, ws } of findSheets(wb, LASTING_RE)) {
    const plant = LASTING_RE.exec(name)[1].toUpperCase();
    const rows = grid(ws);
    // two blocks with the same layout: Lasting (model in D) and Stitching (model in HL)
    const right = (rows[2] || []).findIndex((v, c) => c > 10 && /stitching/i.test(str(v)));
    const blocks = [{ proc: 'ASS', base: col('D'), keyCol: 0 }];
    if (right > 0) blocks.push({ proc: 'STT', base: right, keyCol: 1 });
    for (const b of blocks) {
      const lines = [];
      for (let r = 7; r < rows.length; r++) {
        const row = rows[r] || [];
        const model = str(row[b.base]);
        const label = str(row[b.base + 1]);
        if (/합계|total/i.test(model) || /합계|total/i.test(label)) continue;
        if (model === 'Indirect Prod') continue;
        if (!label) continue;
        const v = (o) => row[b.base + o];
        lines.push({
          label,
          key: str(row[b.keyCol]),
          designFormula: formula(ws, r, b.base + 3),
          runningFormula: formula(ws, r, b.base + 4),
          design: isNum(v(3)) ? v(3) : null,
          running: isNum(v(4)) ? v(4) : null,
          // values as Excel computed them — only used to check the app
          xl: { model, takt: v(2), plan: v(7), plan8: v(8), planOT: v(9), leanD: v(14), leanI: v(15), curD: v(20), curI: v(21) },
        });
      }
      out.push({ plant, proc: b.proc, sheet: name, lines });
    }
  }
  return out;
}

/**
 * '기타인원 구분 - nhân sự khác': which HR keys are counted in which area.
 * The sheet counts people with SUMIF(HR key = <plant>NB<(C2B)><bộ phận>), so the same key is rebuilt here
 * (its own check columns AG/AH are not reliable: some give #VALUE!).
 */
function parseOtherStaff(wb) {
  const s = findSheet(wb, /기타인원/);
  if (!s) return { rows: [] };
  const rows = grid(s.ws);
  const out = [];
  // left block: area E, group F, dept H — right block: area P, group Q, dept S
  for (const [ac, gc, dc, sc] of [[col('E'), col('F'), col('H'), 'I'], [col('P'), col('Q'), col('S'), 'T']]) {
    // the code its SUMIF looks for in CT1 of the HR sheet, as the formula builds it:
    // plant (before 동) & NB/AD (from the brand head G4 / R4, none for 기타동) & MID(group, "(", 8) & dept with its two parts swapped
    const brand = /^NEW BALANCE$/i.test(str(rows[3]?.[gc + 1]).slice(3)) ? 'NB' : 'AD';
    // total rows (I240 = SUM(I$184:I$239)) carry the label 표지 sums for the rows of their block
    const totalOf = new Map();
    for (let r = 5; r < rows.length; r++) {
      const m = /^SUM\(\$?[A-Z]+\$?(\d+):\$?[A-Z]+\$?(\d+)\)$/.exec(s.ws[`${sc}${r + 1}`]?.f || '');
      const label = str(rows[r]?.[ac]);
      if (m && label) for (let k = Number(m[1]); k <= Number(m[2]); k++) if (!totalOf.has(k)) totalOf.set(k, label);
    }
    let group = '';
    for (let r = 5; r < rows.length; r++) {
      const row = rows[r] || [];
      if (str(row[gc])) group = str(row[gc]);
      const area = str(row[ac]), dept = str(row[dc]);
      if (!area || !dept || area === 'Total' || /total/i.test(dept) || /^#/.test(area)) continue;
      const g = group.indexOf('동');
      const plantPart = g > 0 ? group.slice(0, g) : '';
      const p = group.indexOf('(');
      const paren = p >= 0 ? group.slice(p, p + 8).trim() : '';
      const dash = dept.indexOf('-');
      const d = dash > 0 ? dept.slice(dash + 1) + dept.slice(0, dash) : dept;
      const code = plantPart + (plantPart === '기타' ? '' : brand) + paren + d;
      const keys = [...new Set([code, plantPart + 'NB' + paren + d, plantPart + 'NB' + d, plantPart + d])];
      out.push({ row: r + 1, side: sc === 'I' ? 'L' : 'R', group, dept, area, total: totalOf.get(r + 1), keys });
    }
  }
  return { rows: out };
}

/** 제조준비 Stockfit: sub-areas and their lines. */
function parseStockfit(wb) {
  const s = findSheet(wb, /제조준비\s*stockfit/i);
  if (!s) return { lines: [], totals: {} };
  const rows = grid(s.ws);
  const lines = [];
  const totals = {};
  for (let r = 6; r < rows.length; r++) {
    const row = rows[r] || [];
    const area = str(row[0]);
    const label = str(row[5]);
    if (!area || !label) continue;
    if (/^NB/.test(area) && /합계 total/i.test(label)) {
      // a total that is not the plain sum of its own column was set by IE on purpose (typed, or linked to another cell)
      const special = (c) => {
        if (!isNum(row[c])) return false;
        const f = (formula(s.ws, r, c) || '').replace(/\$/g, '');
        const L = String.fromCharCode(65 + c);
        return !new RegExp(`^=SUM\\(${L}\\d+:${L}\\d+\\)$`).test(f);
      };
      if (special(7) || special(11)) totals[area.replace(/^NB/, '')] = { design: special(7) ? row[7] : null, running: special(8) ? row[8] : null, plan: special(11) ? row[11] : null };
      continue;
    }
    if (/합계|total|결근|absent/i.test(label) || /^NB/.test(area) || /합계/.test(area)) {
      if (/indirect/i.test(label) && /^NB/.test(area)) {
        lines.push({ area, label: 'Indirect Prod', indirect: true, key: area, leanD: num(row[18]), leanI: num(row[19]) });
      }
      continue;
    }
    const eF = formula(s.ws, r, 4) || '';
    const linked = /lasting-may/i.test(eF);
    const lm = LASTING_RE.exec(eF);
    lines.push({
      area, label, model: str(row[4]), linked, linkPlant: lm ? lm[1].toUpperCase() : null,
      design: num(row[7]), running: num(row[8]), plan8: num(row[12]), planOT: num(row[13]),
      plan: num(row[11]), leanD: num(row[18]), leanI: num(row[19]),
      key: str(row[37]),
      xl: { curD: num(row[24]), curI: num(row[25]) },
    });
  }
  return { lines, totals };
}

/** 기술동 OS PHY: outsole / phylon lines (manual ones keep their values; TDL press lines are recomputed from Cycle OS-Phy). */
function parseOsPhy(wb) {
  const s = findSheet(wb, /기술동 OS PHY\s*$/);
  if (!s) return { lines: [] };
  const rows = grid(s.ws);
  const lines = [];
  let section = '', part = 'O/S', pending = null;
  for (let r = 7; r < rows.length; r++) {
    const row = rows[r] || [];
    const key = str(row[0]), region = str(row[1]), d = str(row[3]), label = str(row[5]);
    if (/합계 Total O\/S/i.test(d)) { part = 'P/L'; continue; }
    if (d && !/합계/.test(d)) section = d;
    if (/indirect/i.test(str(row[4])) && /^NB/.test(key)) {
      lines.push({ part: /P\/L|PHY/i.test(key) ? 'P/L' : 'O/S', section: 'Indirect', label: 'Indirect Prod', indirect: true, key,
        leanD: num(row[11]), leanI: num(row[14]), xl: { curD: num(row[16]), curI: num(row[19]) } });
      continue;
    }
    if (region === 'CC' && pending && !key && (!label || label === pending.label)) {
      pending.plan += num(row[9]);
      for (const [f, c] of [['leanPress', 11], ['leanTrim', 12], ['leanCut', 13]]) { pending[f] += num(row[c]); pending.leanD += num(row[c]); }
      pending.modelCC = str(row[4]);
      continue;
    }
    if (!label || /합계|결근|absent/i.test(label)) continue;
    if (/^(O\/S|P\/L)$/.test(label)) continue;
    const rec = {
      part, section: section || part, region, label, key, model: str(row[4]),
      design: num(row[7]), running: num(row[8]), plan: num(row[9]),
      leanPress: num(row[11]), leanTrim: num(row[12]), leanCut: num(row[13]), leanI: num(row[14]),
      xl: { curD: num(row[16]) + num(row[17]) + num(row[18]), curI: num(row[19]) },
    };
    rec.leanD = rec.leanPress + rec.leanTrim + rec.leanCut;
    lines.push(rec);
    pending = rec;
  }
  return { lines };
}

/** Cycle OS-Phy: press data of each outsole line, used to recompute capa and operators. */
function parseCycle(wb) {
  const s = findSheet(wb, /cycle os-phy/i);
  if (!s) return { rows: [], params: null };
  const rows = grid(s.ws);
  const params = { shiftSeconds: num(at(rows, 1, col('S'))) || 27000, runFactor: num(at(rows, 1, col('T'))) || 0.87 };
  const out = [];
  let line = '';
  const first = rows.findIndex((r, i) => i > 2 && r && /^(AG|CC)$/.test(str(r[col('B')])));
  for (let r = Math.max(first, 3); r < rows.length; r++) {
    const row = rows[r] || [];
    if (str(row[col('D')])) line = str(row[col('D')]);
    const region = str(row[col('B')]);
    if (!/^(AG|CC)$/.test(region)) continue;
    const g = (c) => row[col(c)];
    const model = str(g('E'));
    out.push({
      row: r + 1, line, region, model, part: str(g('F')),
      moldDesign: num(g('G')), moldRunning: num(g('H')), layer: num(g('I')) || 1, cavity: num(g('J')) || 1,
      moldPerOp: num(g('K')), heatTime: num(g('M')), opTime: num(g('N')), target: num(g('X')),
      outTrim: num(g('AE')), outHotTrim: num(g('AH')), outCutRubber: num(g('AK')), out2ndCut: num(g('AN')),
      xl: { design3: g('S'), running3: g('W'), moldNeed3: g('Z'), press: g('AA'), trim: g('AC'), hot: g('AF'), cut: g('AI') },
    });
  }
  return { rows: out, params };
}

/**
 * Cycle OS-Phy, PHYLON block (right of the outsole block, title "PHYLON" above "Machine"): one row per press and model,
 * target per day in "Target/ day". Columns are found from the header row, so a moved block still reads.
 */
export function parsePhylonCycle(wb) {
  const s = findSheet(wb, /cycle os-phy/i);
  if (!s) return { rows: [], params: null };
  const rows = grid(s.ws);
  let tr = -1, tc = -1;
  for (let r = 0; r < 4 && tr < 0; r++) (rows[r] || []).forEach((v, c) => { if (tr < 0 && /^PHYLON$/i.test(str(v))) { tr = r; tc = c; } });
  if (tr < 0) return { rows: [], params: null };
  const hdr = rows[tr + 1] || [];
  const find = (re, from = tc) => { for (let c = from; c < hdr.length; c++) if (re.test(str(hdr[c]).replace(/\s+/g, ' '))) return c; return -1; };
  const C = {
    line: find(/^Line$/i), model: find(/^Model$/i), part: find(/^Part$/i), mold: find(/^Mold\s*\/\s*Machine/i),
    layer: find(/^Layer/i), cavity: find(/cavity/i), moldPerOp: find(/^Mold\s*\/\s*Op/i), heat: find(/^Heat/i), cool: find(/^Cool/i),
    op: find(/^Operation time/i), design: find(/Design/i), target: find(/^Target/i),
  };
  if (Object.values(C).some((c) => c < 0)) return { rows: [], params: null };
  C.region = tc - 1;
  C.running = C.mold + 1;                        // "Design Capa | Running Capa" under Mold/Machine
  const sub = rows[tr + 2] || [];
  C.perMachine = sub.findIndex((v, c) => c > C.target && /mold\s*\/\s*machine/i.test(str(v).replace(/\s+/g, ' ')));
  const params = { shiftSeconds: num(at(rows, tr, C.design + 3)) || 27000, runFactor: num(at(rows, tr, C.design + 4)) || 0.95 };
  const out = [];
  let line = '';
  for (let r = tr + 3; r < rows.length; r++) {
    const row = rows[r] || [];
    const region = str(row[C.region]);
    if (!/^(AG|CC)$/.test(region)) continue;
    if (str(row[C.line])) line = str(row[C.line]);
    out.push({
      row: r + 1, line, region, model: str(row[C.model]), part: str(row[C.part]),
      moldDesign: num(row[C.mold]), moldRunning: num(row[C.running]), layer: num(row[C.layer]) || 1, cavity: num(row[C.cavity]) || 1,
      moldPerOp: num(row[C.moldPerOp]), totalTime: num(row[C.heat]) + num(row[C.cool]) + num(row[C.op]),
      target: num(row[C.target]), perMachine: C.perMachine >= 0 ? num(row[C.perMachine]) || 24 : 24,
    });
  }
  return { rows: out, params, targetCol: C.target };
}

/** DTB CBD: man-power standard per model for each CBD level. */
function parseCbd(wb) {
  const s = findSheet(wb, /^DTB CBD/i);
  if (!s) return [];
  const rows = grid(s.ws);
  const sec = rows[1] || [], lv = rows[2] || [];
  const cols = [];
  let cur = '';
  for (let c = 4; c < lv.length; c++) {
    if (str(sec[c])) cur = /STITCH/i.test(sec[c]) ? 'STT' : /STOCK/i.test(sec[c]) ? 'STF' : /ASSEM/i.test(sec[c]) ? 'ASS' : '';
    const m = /CBD\s*(\d+)/i.exec(str(lv[c]));
    if (cur && m) cols.push({ c, proc: cur, level: Number(m[1]) });
  }
  const out = [];
  let category = '';
  for (let r = 3; r < rows.length; r++) {
    const row = rows[r] || [];
    if (str(row[0])) category = str(row[0]);
    const model = str(row[1]);
    if (!model) continue;
    const std = { ASS: {}, STT: {}, STF: {} };
    for (const k of cols) if (isNum(row[k.c])) std[k.proc][k.level] = row[k.c];
    out.push({ category, model, type: str(row[2]), target: num(row[3]) || null, std });
  }
  return out;
}

/** STF STANDARD: stockfit man-power per area and model. */
function parseStfStandard(wb) {
  const s = findSheet(wb, /^STF STANDARD/i);
  if (!s) return [];
  const rows = grid(s.ws);
  const out = [];
  let area = '';
  for (let r = 1; r < rows.length; r++) {
    const row = rows[r] || [];
    if (str(row[0])) area = str(row[0]);
    const model = str(row[4]);
    if (!model || model === 'Model') continue;
    out.push({ area: area.trim(), model, direct: num(row[5]), indirect: num(row[6]) });
  }
  return out;
}

/** Detail tables of 표지 (one per plant): the list of areas and how each one gets its numbers. */
function parseCover(wb, ws, rows) {
  const areas = [];
  let plant = null, group = '', type = '', lastName = '', firstName = '', inTable = false;
  for (let r = 0; r < rows.length; r++) {
    const row = rows[r] || [];
    const g = str(row[6]), h = str(row[7]), i = str(row[8]);
    const pm = /^\d+\.\s*NEW BALANCE PLANT\s*([A-Z])/i.exec(g);
    if (pm) { plant = pm[1].toUpperCase(); inTable = true; group = ''; continue; }
    if (!inTable) continue;
    if (/공정|CÔNG ĐOẠN/i.test(g)) continue;
    if (g && /합계|total/i.test(g)) { group = ''; continue; }
    if (g) { group = g; type = ''; lastName = ''; firstName = h; }
    if (!group) continue;
    if (i) type = i;
    if (!h && !i && !isNum(row[16]) && !formula(ws, r, 16)) continue;
    // a row without a name is the indirect line of the group's main area (A동 Plant A(C2B) …)
    const name = h || firstName || lastName;
    if (h) lastName = h;
    const qf = formula(ws, r, 16) || '';
    const lf = formula(ws, r, 11) || '';
    const jf = formula(ws, r, 9) || '';
    const nf = formula(ws, r, 13) || '';
    let kind = 'manual';
    let hrName = null;
    if (/lasting-may/i.test(qf)) kind = /indirect/i.test(type) ? 'c2bIndirect' : 'c2b';
    else if (/제조준비 stockfit/i.test(qf)) kind = 'stockfit';
    else if (/OS PHY/i.test(qf)) kind = 'os';
    else if (/기타인원/.test(qf)) {
      const ref = /표지!\$?([A-Z]+)\$?(\d+)\s*\)?\s*$/.exec(qf);
      hrName = ref ? str(at(rows, Number(ref[2]) - 1, col(ref[1]))) : name;
    }
    const lm = LASTING_RE.exec(qf);
    const refRow = (f) => { const x = /^=\+?\$?[A-Z]+\$?(\d+)$/.exec(f.replace(/\s/g, '')); return x ? Number(x[1]) - 1 : null; };
    const v = (c) => (isNum(row[c]) ? row[c] : null);
    areas.push({
      row: r, plant, group, name, type: /indirect/i.test(type) ? 'Indirect' : 'Direct', blankName: !h,
      kind, hrName, c2bPlant: lm ? lm[1].toUpperCase() : null, proc: /stitching/i.test(group) && !/pre/i.test(group) ? 'STT' : 'ASS',
      manual: { design: v(9), running: v(10), plan: v(11), leanD: v(13), leanI: v(14) },
      mirrorD: /^=\+?Q\d+$/.test(nf.replace(/\$/g, '')),
      // O is the people now (=R, or the same 기타인원 SUMIFS as R): IE asks for it equal to HR (SWING ARM, TRAVELLING, HF B)
      mirrorI: /^=\+?R\d+$/.test((formula(ws, r, 14) || '').replace(/\$/g, '')) || sameAsNow(formula(ws, r, 14), formula(ws, r, 17)),
      planRef: refRow(lf) ?? refRow(jf),
      xl: { design: v(9), running: v(10), plan: v(11), leanD: v(13), leanI: v(14), curD: v(16), curI: v(17) },
    });
  }
  // turn row references into area references
  const byRow = new Map(areas.map((a, ix) => [a.row, ix]));
  for (const a of areas) a.planFrom = a.planRef !== null && byRow.has(a.planRef) && areas[byRow.get(a.planRef)] !== a ? byRow.get(a.planRef) : null;
  return areas;
}

/** Where each HR key (CT1 column of HR_AnGiang) is counted in the old file. */
function buildKeyTargets(res) {
  const t = {};
  const add = (k, target) => { if (k && !t[k]) t[k] = target; };
  for (const blk of res.c2bLines) for (const ln of blk.lines) add(ln.key, { kind: 'c2b', plant: blk.plant, proc: blk.proc, line: ln.label });
  for (const ln of res.stockfit.lines) add(ln.key, { kind: 'stockfit', area: ln.area, line: ln.indirect ? 'Indirect Prod' : ln.label });
  for (const ln of res.os.lines) add(ln.key, { kind: 'os', part: ln.part, indirect: !!ln.indirect, line: ln.label });
  const known = new Map((res.hrPivot?.rows || []).map((r) => [norm(r.ct1), r.ct1]));
  // OS PHY sheet rows "DNB(C2B)Trimming O/S", "…Cutting P/L": trimming and cutting workers of the press lines
  for (const r of res.hrPivot?.rows || []) {
    const m = /^DNB\(C2B\)(Trimming|Cutting) (O\/S|P\/L)$/i.exec(String(r.ct1 || '').trim());
    if (m) add(r.ct1, { kind: 'os', part: m[2].toUpperCase(), indirect: false, line: `${m[1]} ${m[2].toUpperCase()}` });
  }
  for (const o of res.others.rows) {
    o.target = otherTarget(o, res.coverLabels);
    const k = o.keys.map((x) => known.get(norm(x))).find(Boolean);
    if (k) add(k, o.target);
  }
  return t;
}

/**
 * Where a row of the 기타인원 sheet ends up: its label (column E / P) is summed on 표지 (office → 기타인원 Non-production),
 * or by name in the Stockfit / OS PHY sheets.
 */
function otherTarget(o, coverLabels) {
  const row = coverLabels?.[o.area] || coverLabels?.[o.total];
  const stf = /^NB([A-Z])\(C2B\)STFIndirect Prod$/i.exec(o.area);
  const os = /^NB[A-Z]\(C2B\)(O\/S|P\/L)Indirect Prod$/i.exec(o.area);
  if (row) return { kind: 'name', name: o.area, row };
  if (stf) return { kind: 'stockfit', area: `NB${stf[1]}`, line: 'Indirect Prod' };
  if (os) return { kind: 'os', part: os[1].toUpperCase(), indirect: true, line: 'Indirect Prod' };
  return { kind: 'name', name: o.area };
}

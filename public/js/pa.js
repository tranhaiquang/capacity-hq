// Process analysis (PA) files: the man-power standard of a model, per process and target (pairs/day).
// Line Balancing worksheets (STT, ASS, STF, COM-A, 1st STF, Washing…): row under the header gives
// process, model, target, Direct Standard Labor by process (= direct, else IE Std Labor); the "Water Spider Allocation" table gives the indirect.
// Cutting CAPA sheets: one row per model, TOTAL MANPOWER.
import { grid, str, num, isNum } from './xl.js';

const clean = (s) => str(s).replace(/\s+/g, ' ').trim();
export const paProc = (name) => (/stitch/i.test(name) ? 'STT' : /assem/i.test(name) ? 'ASS' : /stock\s*fit/i.test(name) && !/1st|prep/i.test(name) ? 'STF' : '');

/** UPDATE DATE as written in PA sheets (Excel serial, 2.12.25, 29.11.2025, 18/10/2025, 2025-12-02) → 'YYYY-MM-DD', or ''. */
export function paDate(v) {
  const s = clean(v);
  if (!s) return '';
  const iso = (y, m, d) => (y >= 2000 && y < 2100 && m >= 1 && m <= 12 && d >= 1 && d <= 31 ? `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}` : '');
  if (/^\d{5}(\.\d+)?$/.test(s)) { const t = new Date(Date.UTC(1899, 11, 30) + Math.floor(+s) * 864e5); return iso(t.getUTCFullYear(), t.getUTCMonth() + 1, t.getUTCDate()); }
  let m = /^(\d{4})[-./](\d{1,2})[-./](\d{1,2})/.exec(s);
  if (m) return iso(+m[1], +m[2], +m[3]);
  m = /^(\d{1,2})[-./](\d{1,2})[-./](\d{2,4})/.exec(s);
  if (m) return iso(m[3].length === 2 ? 2000 + +m[3] : +m[3], +m[2], +m[1]);
  return '';
}
/** Date at the start of a file name: "20251203 PA C2B …" → '2025-12-03'. */
export const fileNameDate = (name) => { const m = /(?:^|[\\/])(20\d{2})(\d{2})(\d{2})(?!\d)/.exec(String(name || '')); return m ? `${m[1]}-${m[2]}-${m[3]}` : ''; };

/** Model and target written in the file name: "20251203 PA C2B U2010 (800prs).xlsx" → U2010, 800. */
export function fromFileName(name) {
  let base = String(name || '').replace(/^.*[\\/]/, '').replace(/\.(xlsx|xlsm|xls)$/i, '').replace(/[.\s]+$/, '');
  // "(STT.1100 - ASS.1050)": a target per process
  const targets = {};
  for (const m of base.matchAll(/\b(STT|ASS|STF)\s*[.:]\s*(\d{3,5})/gi)) targets[m[1].toUpperCase()] = +m[2];
  let target = num((/\((\d{3,5})\s*(prs|pairs|đôi)?\)/i.exec(base) || [])[1]) || null;
  // planning-sheet tags in front, e.g. "SPRAY, LAZER-2 - ", "COMP-STT-1 - ", "STT - "
  const tag = (/^(?:\s*\d{6,8}\s*)?((?:\s*(?:PA|SPRAY|LAZER-?\d*|COMP-?STT-?\d*|STT|ASS|STF\d*|INSOLE-?\d*|CUTTING-?\d*|PRE-?STT-?\d*|EMB-?\d*)\s*[,&]?\s*)+)-/i.exec(base) || [])[1] || '';
  base = base.replace(/^\s*\d{6,8}\s*/, '').replace(/^(?:\s*(?:PA|SPRAY|LAZER-?\d*|COMP-?STT-?\d*|STT|ASS|STF\d*|INSOLE-?\d*|CUTTING-?\d*|PRE-?STT-?\d*|EMB-?\d*)\s*[,&]?\s*)+-\s*/i, '');
  // "- 1050", "-1150": the target written after a dash
  const dash = /-\s*(\d{3,5})\b(?!\s*\))/.exec(base);
  if (!target && dash && +dash[1] >= 300 && +dash[1] <= 5000) target = +dash[1];
  const model = base.replace(/\([^)]*\)/g, ' ')
    .replace(/-\s*\d{3,5}\b/g, ' ')
    .replace(/\b(PA|C2B|1st|2nd|STF|STT|ASS|Comp-?STT(-\d)?|Cutting|Online|Offline|Summary|Target|\d+\s*prs|CT\s*CHỈNH|CHỈNH\s*CT|DÒNG\s*THƯỜNG|LEATHER|DA\s*CUỒN)\b/giu, ' ')
    .replace(/(^|\s)(CHỈNH|CT|DÒNG THƯỜNG|DA CUỒN)(?=\s|$)/giu, ' ')
    .replace(/^[\s\-.,]+|[\s\-.,]+$/g, '')
    .replace(/\s+/g, ' ').trim();
  return { model, target, targets, tag: tag.trim() };
}

function lineBalancing(rows, sheet, file) {
  let h = -1;
  for (let r = 0; r < Math.min(4, rows.length); r++) if ((rows[r] || []).some((v) => /IE\s*Std\s*Labor/i.test(clean(v)))) { h = r; break; }
  if (h < 0) return null;
  const hdr = rows[h];
  const colOf = (re) => hdr.findIndex((v) => re.test(clean(v)));
  const cProc = colOf(/PROCESS/i), cModel = colOf(/^Model$/i), cTarget = colOf(/Target Output/i), cStd = colOf(/IE\s*Std\s*Labor/i), cByProc = colOf(/Direct\s*Standard\s*Labor\s*by\s*proc/i), cDate = colOf(/UPDATE DATE/i), cInd = colOf(/^Indirect\s*labor/i);
  // values sit on the first row under the header that has the standard
  let v = null;
  for (let r = h + 1; r <= h + 3; r++) if (isNum(rows[r]?.[cStd])) { v = rows[r]; break; }
  if (!v) return null;
  // indirect: the "Indirect labor / CN gián tiếp" column of the header (IE 2026-12-21: MR530 ráp = 3, not the
  // Water Spider table, whose QC rows are not indirect workers); a sheet without that column falls back to the table, less QC
  let indirect = 0; const parts = [];
  const iv = cInd >= 0 ? str(v[cInd]).trim() : '';   // IE types it as text in some files ('3')
  if (iv !== '' && Number.isFinite(Number(iv))) { indirect = Number(iv); parts.push(`CN gián tiếp ${indirect}`); }
  else for (let r = 0; r < rows.length; r++) {
    const c = (rows[r] || []).findIndex((x) => /water\s*spider\s*alloc/i.test(clean(x)));
    if (c < 0) continue;
    const head = rows[r + 1] || [];
    let cv = head.findIndex((x, i) => i > c && /MP|alloc|qty|người/i.test(clean(x)));
    if (cv < 0) cv = c + 2;
    for (let k = r + 2; k < Math.min(rows.length, r + 14); k++) {
      const lab = clean(rows[k]?.[c]);
      if (!lab) break;
      const n = num(rows[k]?.[cv]);
      if (n && !/^QC\b/i.test(lab)) { indirect += n; parts.push(`${lab} ${n}`); }
    }
    break;
  }
  const name = clean(v[cProc]) || sheet;
  return {
    kind: 'lb', file, sheet, process: name, proc: paProc(name),
    sheetModel: clean(v[cModel]), target: num(v[cTarget]) || null,
    // people placed per process (IE: PZ530 stitching 58, not the 55 of IE Std Labor), when the sheet has it
    direct: (cByProc >= 0 && num(v[cByProc]) > 0) ? num(v[cByProc]) : num(v[cStd]), indirect, indirectParts: parts.join(', '),
    updated: cDate >= 0 ? clean(v[cDate]) : '',
  };
}

function cuttingCapa(rows, sheet, file) {
  let h = -1;
  for (let r = 0; r < Math.min(8, rows.length); r++) if ((rows[r] || []).some((v) => /TOTAL\s*MANPOWER/i.test(clean(v))) && (rows[r] || []).some((v) => /^MODEL/i.test(clean(v)))) { h = r; break; }
  if (h < 0) return [];
  const hdr = rows[h];
  const cModel = hdr.findIndex((v) => /^MODEL/i.test(clean(v))), cPlan = hdr.findIndex((v) => /^PLAN/i.test(clean(v))), cTot = hdr.findIndex((v) => /TOTAL\s*MANPOWER/i.test(clean(v)));
  const title = clean(rows[0]?.find((x) => clean(x))) || sheet;
  const out = [];
  for (let r = h + 1; r < rows.length; r++) {
    const m = clean(rows[r]?.[cModel]), plan = num(rows[r]?.[cPlan]), d = num(rows[r]?.[cTot]);
    if (m && plan > 0 && d > 0) out.push({ kind: 'cut', file, sheet, process: /offline/i.test(title) ? 'Cutting offline' : /online/i.test(title) ? 'Cutting online' : 'Cutting', proc: '', sheetModel: m, target: plan, direct: Math.round(d * 100) / 100, indirect: 0, indirectParts: '', updated: '' });
  }
  return out;
}

/** Every standard found in one workbook. Model = the file name's model (as IE names the files), else the sheet's. */
export function parsePA(wb, fileName, modified = '') {
  const fn = fromFileName(fileName);
  const fdate = fileNameDate(fileName);
  const out = [];
  for (const sheet of wb.SheetNames) {
    const ws = wb.Sheets[sheet];
    if (!ws?.['!ref']) continue;
    const rows = grid(ws);
    const lb = lineBalancing(rows, sheet, fileName);
    const found = lb ? [lb] : cuttingCapa(rows, sheet, fileName);
    for (const x of found) {
      const single = x.sheetModel && !/[,\n]/.test(x.sheetModel) ? x.sheetModel : '';
      const fnModel = /[a-z0-9]{3,}/i.test(fn.model) ? fn.model : '';
      x.model = (x.kind === 'cut' ? x.sheetModel : fnModel || single) || single || x.sheetModel;
      x.target = x.target || fn.targets[x.proc] || fn.target;
      // a PA filed under COMP-STT-1 is computer stitching: it must not replace the stitching (STT) standard
      if (/COMP-?STT/i.test(fn.tag) && !/^STT\b/i.test(fn.tag.replace(/COMP-?STT-?\d*/gi, '')) && x.proc === 'STT') { x.proc = ''; x.process = 'Computer stitching'; }
      x.updatedOn = paDate(x.updated);
      x.date = x.updatedOn || fdate || modified || '';
      x.dateFrom = x.updatedOn ? 'UPDATE DATE' : fdate ? 'tên file' : modified ? 'ngày sửa file' : '';
      out.push(x);
    }
  }
  return out;
}

/** Same model, process and target found twice (Summary files repeat the sheets): keep one. */
/**
 * One standard per model, process and target: the most recently updated PA wins
 * (UPDATE DATE in the sheet, else the date in the file name, else the file's modified date).
 * On the same date a PA file wins over a Summary file. `older` counts the versions set aside.
 */
export function dedupePA(rows, master = null) {
  const seen = new Map();
  // two files of one model with the same date (PA MR530 LEATHER 40 and DÒNG THƯỜNG 39, both 01.11.2026): keep the one
  // whose number the Capacity HQ file already uses (DTB CBD), whatever order the files were picked in
  const std = (r) => master?.cbd?.find((x) => x.model.trim().toUpperCase() === r.model.trim().toUpperCase())?.std?.[r.proc]?.[String(r.target)];
  const fits = (r) => r.proc && std(r) != null && std(r) === r.direct;
  const newer = (a, b) => (a.date || '') > (b.date || '') || ((a.date || '') === (b.date || '') && (
    (fits(a) && !fits(b)) || (fits(a) === fits(b) && /summary/i.test(b.file) && !/summary/i.test(a.file))));
  for (const r of rows) {
    const k = `${r.model.toUpperCase()}|${r.process.toUpperCase()}|${r.target}`;
    const cur = seen.get(k);
    if (!cur) { seen.set(k, { ...r, older: [] }); continue; }
    const [win, lose] = newer(r, cur) ? [{ ...r, older: cur.older }, cur] : [cur, r];
    if (lose.date !== win.date || lose.direct !== win.direct || lose.indirect !== win.indirect) win.older.push({ file: lose.path || lose.file, date: lose.date, direct: lose.direct, indirect: lose.indirect });
    seen.set(k, win);
  }
  return [...seen.values()].sort((a, b) => a.model.localeCompare(b.model) || a.process.localeCompare(b.process) || (a.target || 0) - (b.target || 0));
}

/**
 * Writes the C2B standards (Stitching, Assembly, Stockfitting) into DTB CBD of the master, at the PA target.
 * Returns what changed. Other processes are kept for reference only.
 */
export function applyPA(master, rows, at = Date.now()) {
  const changes = [];
  for (const r of rows) {
    if (!r.proc || !r.target || !r.model) { r.applied = ''; continue; }
    let m = master.cbd.find((x) => x.model.trim().toUpperCase() === r.model.trim().toUpperCase());
    if (!m) { m = { category: 'PA', model: r.model, type: '', target: null, std: { ASS: {}, STT: {}, STF: {} } }; master.cbd.push(m); }
    m.ind ||= {}; m.pa ||= {};
    const lv = String(r.target);
    const before = { d: m.std[r.proc]?.[lv] ?? null, i: m.ind[r.proc]?.[lv] ?? null };
    (m.std[r.proc] ||= {})[lv] = r.direct;
    (m.ind[r.proc] ||= {})[lv] = r.indirect || null;
    (m.pa[r.proc] ||= {})[lv] = { file: r.file, sheet: r.sheet, at };
    r.applied = `DTB CBD ${{ STT: 'May', ASS: 'Ráp', STF: 'Dán' }[r.proc]} ${lv}`;
    if (before.d !== r.direct || before.i !== (r.indirect || null)) changes.push({ model: r.model, proc: r.proc, level: lv, before, after: { d: r.direct, i: r.indirect || null } });
  }
  return changes;
}

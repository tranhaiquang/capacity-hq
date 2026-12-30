// Export = the factory's own Capacity HQ file, complete: every sheet (hidden ones too), every formula, format,
// comment, external link and print setting is kept byte for byte. Only the input data is replaced, the way IE
// does it by hand each month:
//   • HR_AnGiang sheet  ← head counts per Plant / Dept / Line of the new HR file (renamed to its date)
//   • Capa-ASS / Capa-STT (C2B) sheets ← the same sheets of the new plan file
//   • 표지 cells IE types by hand (not formulas) ← the app's numbers (cutting, pre-stitching, HF … data files)
//   • 표지 title month and update dates
// Excel recalculates everything when the file opens (fullCalcOnLoad), exactly as if IE had pasted the data.

const COLS = { J: 'design', K: 'running', L: 'plan', N: 'leanD', O: 'leanI', Q: 'curD', R: 'curI' };
const PLAN_SHEET = /capa.{0,3}(ass|stt).*plant\s*([a-z])/i;

/* ------------------------------------------------------------------ small XML helpers */
const escXml = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const unXml = (s) => String(s).replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
const colNum = (c) => [...c].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
const colName = (n) => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
const CELL_RE = /<c r="([A-Z]+)(\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;

function sharedStrings(xml) {
  if (!xml) return [];
  return [...xml.matchAll(/<si>([\s\S]*?)<\/si>/g)].map((m) => [...m[1].matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map((t) => unXml(t[1])).join(''));
}

/** Sheet XML split into the part before <sheetData>, its rows (keyed by row number) and the part after. */
function splitSheet(xml) {
  const a = xml.indexOf('<sheetData'); const aEnd = xml.indexOf('>', a) + 1;
  const selfClosed = xml[aEnd - 2] === '/';
  const b = selfClosed ? aEnd : xml.indexOf('</sheetData>');
  const rows = new Map();
  if (!selfClosed) for (const m of xml.slice(aEnd, b).matchAll(/<row r="(\d+)"[^>]*?(?:\/>|>[\s\S]*?<\/row>)/g)) rows.set(Number(m[1]), m[0]);
  return { head: xml.slice(0, a) + '<sheetData>', rows, tail: `</sheetData>${xml.slice(selfClosed ? aEnd : b + '</sheetData>'.length)}` };
}
function joinSheet({ head, rows, tail }) {
  return head + [...rows.entries()].sort((x, y) => x[0] - y[0]).map(([, r]) => r).join('') + tail;
}
const cellsOf = (rowXml) => [...rowXml.matchAll(CELL_RE)].map((m) => ({ col: m[1], row: Number(m[2]), attrs: m[3], inner: m[4] || '', xml: m[0] }));
const attr = (attrs, name) => (new RegExp(`\\b${name}="([^"]*)"`).exec(attrs) || [])[1];

/** Puts one cell into a row (in column order), replacing what was there. */
function setCell(rowXml, col, cellXml) {
  const cells = cellsOf(rowXml).filter((c) => c.col !== col);
  const open = /^<row[^>]*?(\/?)>/.exec(rowXml);
  const rowOpen = open[0].replace(/\/>$/, '>').replace(/\sspans="[^"]*"/, '');
  const all = [...cells.map((c) => [colNum(c.col), c.xml]), [colNum(col), cellXml]].sort((x, y) => x[0] - y[0]);
  return `${rowOpen}${all.map((x) => x[1]).join('')}</row>`;
}
const numCell = (ref, s, v) => `<c r="${ref}"${s ? ` s="${s}"` : ''}><v>${v}</v></c>`;
const strCell = (ref, s, v) => `<c r="${ref}"${s ? ` s="${s}"` : ''} t="inlineStr"><is><t xml:space="preserve">${escXml(v)}</t></is></c>`;

// Compact NB workbook: edit only typed inputs; Excel recalculates the existing formulas.
export async function buildMonthlyWorkbook(JSZip, bytes, { baseline, hr, plan, lines, day, regular }) {
  if (!hr.groups?.length || hr.groups.reduce((n, g) => n + g.direct + g.indirect, 0) !== hr.direct + hr.indirect)
    throw Error('HR: Deptnm / Teamnm / Worknm');
  const zip = await JSZip.loadAsync(bytes);
  const path = n => `xl/worksheets/sheet${n}.xml`;
  const read = async n => splitSheet(await zip.file(path(n)).async('string'));
  const [cover, nb, stock, pivot] = await Promise.all([read(1), read(2), read(3), read(8)]);
  function put(sheet, row, values) {
    let xml = sheet.rows.get(row);
    if (!xml) throw Error(`Excel: ${row}`);
    const cells = cellsOf(xml);
    for (const [col, value] of Object.entries(values)) {
      const cell = cells.find(c => c.col === col);
      if (cell && /<f\b/.test(cell.inner)) continue;
      const style = attr(cell?.attrs || '', 's'), ref = col + row;
      const replacement = value == null ? `<c r="${ref}"${style ? ` s="${style}"` : ''}/>` :
        typeof value === 'number' ? numCell(ref, style, value) : strCell(ref, style, value);
      xml = cell ? xml.replace(cell.xml, () => replacement) : setCell(xml, col, replacement);
    }
    sheet.rows.set(row, xml);
  }
  const [year, month] = plan.month.split('-');
  put(cover, 2, { E: `${year}년 ${month}월 가동라인 디자인 케파 대비 생산계획 [DRAFT]` });
  const byKey = new Map(lines.map(l => [`${l.proc}:${l.id}`, l]));
  for (const key of byKey.keys()) if (!baseline.lines[key]?.row) throw Error(`Excel: ${key}`);
  for (const [key, { row }] of Object.entries(baseline.lines)) {
    const line = byKey.get(key);
    const p8 = line?.days[regular] || 0, total = line?.days[day] || 0;
    if (total < p8) throw Error(`${key}: ${day} < ${regular}`);
    const ot = total - p8;
    const model = !line?.qty ? 'No Plan' : line.model;
    const d = line?.direct, i = line?.indirect;
    put(nb, row, key.startsWith('ASS:') ?
      { B: model, J: p8 || null, K: ot || null, P: d, Q: i, S: ot ? d : null, T: ot ? i : null } :
      { AH: model, AP: p8 || null, AQ: ot || null, AV: d, AW: i, AY: ot ? d : null, AZ: ot ? i : null });
  }
  // Column R contains manual classifications tied to the original group, not to sorted HR rows.
  const strings = sharedStrings(await zip.file('xl/sharedStrings.xml')?.async('string'));
  const pending = new Map(hr.groups.map(g => [JSON.stringify([g.dept,g.team,g.work]), g]));
  const original = new Map(), available = [];
  let dept = '', team = '';
  for (const [r, xml] of pivot.rows) {
    if (r < 3) continue;
    const cells = cellsOf(xml);
    const get = col => {
      const c = cells.find(cell => cell.col === col);
      const v = /<v>(.*?)<\/v>/.exec(c?.inner)?.[1];
      return c && attr(c.attrs, 't') === 's' ? strings[v] : unXml(/<t[^>]*>(.*?)<\/t>/.exec(c?.inner)?.[1] || v || '');
    };
    if (get('J')) { dept = get('J'); team = ''; }
    team = get('K') || team;
    const work = get('L');
    if (!work) {
      if (cells.some(c => c.col === 'H' && c.inner.includes('<f'))) available.push(r);
      continue;
    }
    const key = JSON.stringify([dept,team,work]);
    original.set(r, pending.get(key));
    pending.delete(key);
  }
  if (pending.size > available.length) throw Error('HR: Worknm');
  for (const g of pending.values()) {
    const r = available.shift();
    put(pivot, r, { J:g.dept, K:g.team, L:g.work, R:'Other' });
    original.set(r, g);
  }
  for (const [r, g] of original) {
    put(pivot, r, { M:g?.direct, N:g?.indirect, O:g ? g.direct + g.indirect : null, P:g?.maternity });
  }
  const date = /(?:^|\D)(\d{1,2})[.-](\d{1,2})(?:\D|$)/.exec(hr.file);
  const hrName = date ? `HR_Cuong (${date[1].padStart(2,'0')}-${date[2].padStart(2,'0')})` : 'HR_Cuong';
  // Older Excel releases silently return blanks for the template's TEXTBEFORE/XLOOKUP.
  for (const [r, xml] of stock.rows) {
    if (r < 54 || r > 70 || r === 66) continue;
    const n = `VALUE(LEFT(F${r},FIND("반",F${r})-1))`;
    const key = r < 66 ? `"P50"&IF(${n}<=6,ROUNDUP(${n}/2,0),4)&" # UV "&${n}` : `"P50"&${n}&" # OS PRIMER "&${n}`;
    stock.rows.set(r, xml.replace(CELL_RE, (full, col, row, attrs, inner) => {
      if (!['Y','Z'].includes(col) || !inner?.includes('TEXTBEFORE')) return full;
      const lookup = `VLOOKUP(${key},'${hrName}'!$L$3:$N$697,${col === 'Y' ? 2 : 3},FALSE)`;
      return fCell(col + row, attr(attrs,'s'), escXml(`IFERROR(IF(${lookup}=0,"",${lookup}),"")`));
    }));
  }
  const rename = xml => xml.replace(/HR_Cuong \(\d{1,2}-\d{1,2}\)/g, hrName);
  for (let n = 1; n <= 10; n++) {
    const modified = { 1: cover, 2: nb, 3: stock, 8: pivot }[n];
    const xml = modified ? joinSheet(modified) : await zip.file(path(n)).async('string');
    zip.file(path(n), rename(xml));
  }
  const workbook = await zip.file('xl/workbook.xml').async('string');
  zip.file('xl/workbook.xml', rename(workbook).replace(/<calcPr\b[^>]*\/>/, '<calcPr calcMode="auto" fullCalcOnLoad="1"/>'));
  return zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
}
/** Formula cell; with a known result it is stored too, so readers that do not calculate still see the number. */
const fCell = (ref, s, f, v) => {
  const st = s ? ` s="${s}"` : '';
  if (v === undefined || v === null || v === '') return `<c r="${ref}"${st}><f>${f}</f></c>`;
  if (typeof v === 'number') return Number.isFinite(v) ? `<c r="${ref}"${st}><f>${f}</f><v>${v}</v></c>` : `<c r="${ref}"${st}><f>${f}</f></c>`;
  if (typeof v === 'boolean') return `<c r="${ref}"${st} t="b"><f>${f}</f><v>${v ? 1 : 0}</v></c>`;
  return `<c r="${ref}"${st} t="str"><f>${f}</f><v>${escXml(v)}</v></c>`;
};

/** Moves the relative references of an (XML-escaped) formula by dr rows and dc columns, leaving text and sheet names alone. */
export function shiftFormula(f, dr, dc = 0) {
  if (!dr && !dc) return f;
  return f.replace(/("(?:[^"]|"")*")|('(?:[^']|'')*')|(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(A-Za-z_])/g,
    (m, dq, sq, c1, col, c2, row, off, str) => {
      if (dq || sq) return m;
      if (off > 0 && /[A-Za-z0-9_.]/.test(str[off - 1])) return m;
      return `${c1}${c1 ? col : colName(colNum(col) + dc)}${c2}${c2 ? row : Number(row) + dr}`;
    });
}

/** Every shared formula of a sheet written out in full, so any cell can be changed alone. */
function unshare(sh) {
  const masters = new Map();
  for (const [, row] of sh.rows) for (const c of cellsOf(row)) {
    const f = /<f([^>]*)>([\s\S]*?)<\/f>/.exec(c.inner);
    if (f && /t="shared"/.test(f[1]) && attr(f[1], 'ref')) masters.set(attr(f[1], 'si'), { text: f[2], col: colNum(c.col), row: c.row });
  }
  if (!masters.size) return;
  for (const [n, row] of sh.rows) {
    if (!/t="shared"/.test(row)) continue;
    sh.rows.set(n, row.replace(CELL_RE, (x, col, r, a, inner = '') => {
      const f = /<f([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/.exec(inner);
      if (!f || !/t="shared"/.test(f[1])) return x;
      const m = masters.get(attr(f[1], 'si'));
      if (!m) return x;
      const keep = f[1].replace(/\s+(t|ref|si)="[^"]*"/g, '');
      const text = shiftFormula(m.text, Number(r) - m.row, colNum(col) - m.col);
      return `<c r="${col}${r}"${a}>${inner.replace(f[0], `<f${keep}>${text}</f>`)}</c>`;
    }));
  }
}

/**
 * Cells whose formula differs from the one the rest of its column uses (rows 8–30 of the Lasting-may and
 * Stockfit sheets). get(c, row) gives the formula text (unescaped) of column c (0-based) and row, or null.
 * A column needs one formula on at least 5 rows; a variant on at most 2 rows is an outlier.
 * Total rows (SUM over the lines above, with OFFSET) are meant to differ and are left out.
 */
export function columnOutliers(get, width, first = 8, last = 30) {
  const out = [];
  for (let c = 0; c < width; c++) {
    const pats = new Map();
    for (let r = first; r <= last; r++) {
      const f = get(c, r);
      if (!f || /SUM\(\s*OFFSET\(/i.test(f)) continue;
      const p = f.replace(new RegExp(`(?<![A-Za-z0-9_.$])(\\$?[A-Z]{1,3})${r}(?![\\d(])`, 'g'), '$1{r}');
      (pats.get(p) || pats.set(p, []).get(p)).push(r);
    }
    if (pats.size < 2) continue;
    const sorted = [...pats.entries()].sort((x, y) => y[1].length - x[1].length);
    if (sorted[0][1].length < 5) continue;
    for (const [, rs] of sorted.slice(1)) {
      if (rs.length > 2) continue;
      for (const r of rs) out.push({ c, row: r, bad: get(c, r), common: sorted[0][0], fixed: sorted[0][0].replace(/\{r\}/g, String(r)) });
    }
  }
  return out;
}

const excelSerial = (d) => (new Date(d).getTime() - Date.UTC(1899, 11, 30)) / 86400000 + 7 / 24; // Vietnam time
const round = (x) => Math.round(x * 10000) / 10000;

/* ------------------------------------------------------------------ main */
/**
 * @param JSZip     JSZip constructor
 * @param template  bytes of the Capacity HQ file imported at step 1
 * @param o.master, o.out   app data and compute() result
 * @param o.capaOut        compute() for the Capa C2B sheets (all the days of the plan); a week file keeps only the days of o.week
 * @param o.hr      { rows:[{plant,dept,line,direct,indirect}] } when HR came from a new HR file, else null (sheet kept)
 * @param o.hrDate  date of that HR file (for the sheet name HR_AnGiang dd.mm and 표지 AB6)
 * @param o.plans   [{ wb: SheetJS workbook (cellFormula), plant, proc }] newest first, or []
 * @param o.XLSX    SheetJS (to read the plan sheets)
 * @param o.values  true when the plan did not come in Capa C2B sheets (planning files): the Lasting / Cycle sheets
 *                  still hold the old month, so 표지 keeps the app's numbers as values, as for a week.
 * @param o.week    { n, from, to } for the capa of one week (each area on its busiest day); n = 0 is the whole month on its busiest days.
 *                  The Capa C2B sheets get only the days of that week (the rest empty), so the Lasting / Stockfit
 *                  sheets calculate that week alone; 표지 keeps the app's week numbers as values for those columns.
 */
export async function buildFullWorkbook(JSZip, template, o) {
  const zip = await JSZip.loadAsync(template);
  const read = (p) => zip.file(p)?.async('string');
  const report = { sheets: 0, written: 0, hrRows: null, hrName: null, plans: [], kept: [] };

  const wbXml = await read('xl/workbook.xml');
  const rels = await read('xl/_rels/workbook.xml.rels');
  const sst = sharedStrings(await read('xl/sharedStrings.xml'));
  const sheets = [...wbXml.matchAll(/<sheet [^>]*name="([^"]*)"[^>]*r:id="([^"]*)"/g)].map((m) => {
    const target = new RegExp(`Id="${m[2]}"[^>]*Target="([^"]*)"`).exec(rels)?.[1] || new RegExp(`Target="([^"]*)"[^>]*Id="${m[2]}"`).exec(rels)?.[1];
    return { name: unXml(m[1]), path: `xl/${target.replace(/^\/?xl\//, '')}` };
  });
  report.sheets = sheets.length;
  const textOf = (c) => (/\bt="s"/.test(c.attrs) ? sst[Number((/<v>(\d+)<\/v>/.exec(c.inner) || [])[1])] ?? ''
    : /\bt="inlineStr"/.test(c.attrs) ? unXml([...c.inner.matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map((t) => t[1]).join('')) : unXml((/<v>([\s\S]*?)<\/v>/.exec(c.inner) || [])[1] || ''));
  const edits = new Map();   // path → new xml

  /* ---- 1. 표지: hand-typed numbers, title, dates */
  const cover = sheets.find((s) => s.name.trim() === '표지');
  if (!cover) throw new Error('File mẫu không có sheet 표지. Hãy nhập lại file Capacity HQ ở Bước 1.');
  const cv = splitSheet(await read(cover.path));
  // Rule: a cell with a formula in the template keeps that formula, always (month, week, planning files).
  // Only cells IE types by hand get the app's numbers.
  report.coverFormulas = 0;
  for (const a of o.master.areas) {
    if (!a.sheetRow) continue;
    const r = o.out.areas.get(a.id);
    if (!r) continue;
    let row = cv.rows.get(a.sheetRow) || `<row r="${a.sheetRow}"></row>`;
    const cells = new Map(cellsOf(row).map((c) => [c.col, c]));
    for (const [col, key] of Object.entries(COLS)) {
      const c = cells.get(col);
      const v = r[key];
      const fText = c && /<f[\s>/]/.test(c.inner) ? unXml((/<f[^>]*>([\s\S]*?)<\/f>/.exec(c.inner) || [])[1] || '') : null;
      if (fText !== null) {
        report.coverFormulas++;                                      // a formula: Excel computes it from the sheets;
        const f = /<f([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/.exec(c.inner);   // the app's number is stored as its last result
        const fx = f[0].replace(/\s+t="shared"|\s+ref="[^"]*"|\s+si="[^"]*"/g, '');
        if (f[2] !== undefined || !/si=/.test(f[1])) row = setCell(row, col, `<c r="${col}${a.sheetRow}"${attr(c.attrs, 's') ? ` s="${attr(c.attrs, 's')}"` : ''}>${f[1].includes('si=') ? f[0] : fx}${Number.isFinite(v) ? `<v>${round(v)}</v>` : ''}</c>`);
        continue;
      }
      const had = c && /<v>/.test(c.inner);
      if (!had && !v) continue;                                    // stays blank
      const s = c ? attr(c.attrs, 's') : undefined;
      row = setCell(row, col, v === null || v === undefined ? `<c r="${col}${a.sheetRow}"${s ? ` s="${s}"` : ''}/>` : numCell(`${col}${a.sheetRow}`, s, round(v)));
      report.written++;
    }
    cv.rows.set(a.sheetRow, row);
  }
  // The Lasting-may sheets find each day's people in the Capa C2B sheets by the month written in 표지 G2
  // (G2 → D2 → the date row → "직접공 Trực tiếp8H<date>"). G2 must name the month those sheets hold,
  // or Excel finds no day and every Lean column of the detail sheets comes out empty.
  const serialMonth = (n) => { const d = new Date(Date.UTC(1899, 11, 30) + n * 86400000); return `${d.getUTCFullYear()}-${String(d.getUTCMonth() + 1).padStart(2, '0')}`; };
  let capaMonth = null;
  for (const s of sheets) {
    const m = PLAN_SHEET.exec(s.name);
    if (!m) continue;
    const proc = /stt/i.test(m[1]) ? 'STT' : 'ASS', plant = m[2].toUpperCase();
    const src = (o.plans || []).find((p) => p.plant === plant && p.proc === proc);
    const texts = [];
    if (src) {
      const n = src.wb.SheetNames.find((x) => { const k = PLAN_SHEET.exec(x); return k && k[2].toUpperCase() === plant && (/stt/i.test(k[1]) ? 'STT' : 'ASS') === proc; });
      for (const [k, c] of Object.entries(src.wb.Sheets[n] || {})) if (k[0] !== '!' && /^[A-Z]+3$/.test(k)) texts.push(String(c?.v ?? ''));
    } else {
      const row = splitSheet(await read(s.path)).rows.get(3);
      if (row) for (const c of cellsOf(row)) texts.push(textOf(c));
    }
    const serials = texts.map((t) => Number((/^Plan8H(\d{5})$/.exec(t.trim()) || [])[1])).filter((x) => x > 0);
    if (serials.length) { capaMonth = serialMonth(Math.min(...serials)); break; }
  }
  // with the planning files the Capa C2B sheets are rebuilt for the app's month (step 3b): the title keeps that month
  if (o.values) capaMonth = null;
  report.capaMonth = capaMonth;
  const [yy, mm] = String(capaMonth || o.month || '').split('-');
  const dm = (d) => `${d.slice(8, 10)}/${d.slice(5, 7)}`;
  const wk = o.week?.n ? { ko: ` ${o.week.n}주차 (${dm(o.week.from)}~${dm(o.week.to)})`, vi: ` - tuần ${o.week.n} (${dm(o.week.from)}–${dm(o.week.to)})` } : { ko: '', vi: '' };
  const retitle = (rn, re, to) => {
    const c = cv.rows.has(rn) && cellsOf(cv.rows.get(rn)).find((x) => x.col === 'G');
    if (!c) return;
    const isF = /<f[\s>/]/.test(c.inner);
    const t = isF ? unXml((/<v>([\s\S]*?)<\/v>/.exec(c.inner) || [])[1] || '') : textOf(c);
    if (!t || !re.test(t)) return;
    if (isF) {
      // a title formula follows G2 by itself in Excel; its saved value is what previews show: bring it up to date too
      cv.rows.set(rn, setCell(cv.rows.get(rn), 'G', c.xml.replace(/<v>[\s\S]*?<\/v>/, `<v>${escXml(t.replace(re, to))}</v>`)));
      return;
    }
    cv.rows.set(rn, setCell(cv.rows.get(rn), 'G', strCell(`G${rn}`, attr(c.attrs, 's'), t.replace(re, to))));
  };
  if (yy && mm) {
    retitle(2, /\d{4}년\s*\d{1,2}월(\s*\d+주차\s*\([^)]*\))?/, `${yy}년 ${String(Number(mm)).padStart(2, '0')}월${wk.ko}`);
    retitle(3, /tháng\s*\d{1,2}\/\d{4}(\s*-\s*tuần[^)]*\))?/i, `tháng ${mm}/${yy}${wk.vi}`);
  }
  for (const [addr, d] of [['AB4', o.capaDate], ['AB5', o.planDate], ['AB6', o.hrDate]]) {
    if (!d) continue;
    const rn = Number(addr.slice(2));
    const row = cv.rows.get(rn) || `<row r="${rn}"></row>`;
    const c = cellsOf(row).find((x) => x.col === 'AB');
    if (c && /<f[\s>/]/.test(c.inner)) continue;
    cv.rows.set(rn, setCell(row, 'AB', numCell(addr, c && attr(c.attrs, 's'), round(excelSerial(d)))));
  }
  edits.set(cover.path, joinSheet(cv));


  /* ---- 2. HR sheet: new head counts, same formulas on every row */
  let rename = null;
  const hrSheet = sheets.find((s) => /^HR_/i.test(s.name));
  if (o.hr?.rows?.length && hrSheet) {
    const sh = splitSheet(await read(hrSheet.path));
    let h = 0;
    for (const [n, row] of sh.rows) { const l = cellsOf(row).find((c) => c.col === 'L'); if (l && /^deptnm$/i.test(textOf(l).trim())) { h = n; break; } }
    if (!h) throw new Error(`Không nhận ra bố cục sheet ${hrSheet.name} trong file mẫu.`);
    const first = sh.rows.get(h + 1);
    const rowAttrs = /^<row([^>]*)>/.exec(first)[1].replace(/\sr="\d+"/, '');
    // formula text for every column: plain formulas and shared-formula masters, by column
    const masters = new Map(); const byCol = new Map();
    for (const [n, row] of [...sh.rows.entries()].filter(([n]) => n > h).sort((x, y) => x[0] - y[0])) {
      for (const c of cellsOf(row)) {
        const f = /<f([^>]*)>([\s\S]*?)<\/f>/.exec(c.inner);
        if (!f) continue;
        const si = attr(f[1], 'si');
        if (si !== undefined) masters.set(si, { text: f[2], row: n });
        if (!byCol.has(c.col)) byCol.set(c.col, { text: f[2], row: n });
      }
      if (n > h + 40) break;
    }
    const tmpl = cellsOf(first).map((c) => {
      const f = /<f([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/.exec(c.inner);
      let formula = null;
      if (f) {
        const si = attr(f[1], 'si');
        formula = f[2] ? { text: f[2], row: h + 1 } : (masters.get(si) || byCol.get(c.col));
      }
      return { col: c.col, s: attr(c.attrs, 's'), formula, xml: c.xml };
    });
    // CT1 (column J) is a formula on most rows, but IE types the code by hand where the formula has no rule
    // (stockfit lines, buffing…): those typed codes are kept for the same Plant / Dept / Line.
    const nk = (...a) => a.map((x) => String(x ?? '').trim().toUpperCase()).join('|');
    const typed = new Map();
    {
      let pl = '', dp = '';
      for (const [n, row] of [...sh.rows.entries()].filter(([n]) => n > h).sort((x, y) => x[0] - y[0])) {
        const cs = cellsOf(row), get = (col) => cs.find((c) => c.col === col);
        const L = get('L'), M = get('M'), N = get('N'), J = get('J');
        if (L && textOf(L).trim()) pl = textOf(L).trim();
        if (M && textOf(M).trim()) dp = textOf(M).trim();
        if (J && N && !/<f[\s>\/]/.test(J.inner) && textOf(J).trim()) typed.set(nk(pl, dp, textOf(N)), textOf(J));
      }
    }
    // Phylon press lines: HR line PHYLONnn is press line nn of 기술동 OS PHY (code …(C2B)P/Lnn), as the formula does for PHYLON01…09
    // a group the IE sent through a row of the 기타인원 sheet on the app: the code that row sums (its own formula has no rule for it)
    const viaOther = (d) => { const t = o.master?.hrMap?.[d.key]; return t?.typed && t.other ? t.other : null; };
    const ct1 = (d) => {
      if (viaOther(d)) return viaOther(d);
      const ph = /^PHYLON\s*0*(\d+)$/i.exec(String(d.line || '').trim());
      const pm = /^([A-Z]) - ([A-Z]{2})$/i.exec(String(d.plant || '').trim());
      if (ph && Number(ph[1]) >= 10 && pm && /^PHYLON$/i.test(String(d.dept || '').trim())) return `${pm[1]}${pm[2]}(C2B)P/L${Number(ph[1])}`;
      return typed.get(nk(d.plant, d.dept, d.line)) ?? null;
    };
    report.hrTyped = 0;
    const VALUE = new Set(['A', 'L', 'M', 'N', 'O', 'P', 'Q']);
    const rows = [...o.hr.rows].filter((r) => (r.direct || 0) + (r.indirect || 0) > 0)
      .sort((x, y) => String(x.plant).localeCompare(String(y.plant)) || String(x.dept).localeCompare(String(y.dept)) || String(x.line).localeCompare(String(y.line), undefined, { numeric: true }));
    for (const n of [...sh.rows.keys()]) if (n > h) sh.rows.delete(n);
    rows.forEach((d, i) => {
      const n = h + 1 + i;
      const prev = rows[i - 1];
      const val = {
        A: i + 1,
        L: !prev || prev.plant !== d.plant ? d.plant : null,
        M: !prev || prev.plant !== d.plant || prev.dept !== d.dept ? d.dept : null,
        N: d.line, O: d.direct || null, P: d.indirect || null, Q: (d.direct || 0) + (d.indirect || 0),
      };
      const cells = tmpl.map((t) => {
        const ref = `${t.col}${n}`;
        if (VALUE.has(t.col)) {
          const v = val[t.col];
          if (v === null || v === undefined || v === '') return `<c r="${ref}"${t.s ? ` s="${t.s}"` : ''}/>`;
          return typeof v === 'number' ? numCell(ref, t.s, v) : strCell(ref, t.s, v);
        }
        const code = t.col === 'J' ? ct1(d) : null;
        if (code) { report.hrTyped++; return strCell(ref, t.s, code); }
        if (t.formula) {
          const known = { B: d.plant, C: d.dept, J: d.ct1 || undefined, X: ct1(d) || d.ct1 || undefined }[t.col];
          return fCell(ref, t.s, shiftFormula(t.formula.text, n - t.formula.row), known);
        }
        return t.xml.replace(/r="[A-Z]+\d+"/, `r="${ref}"`);
      });
      sh.rows.set(n, `<row r="${n}"${rowAttrs}>${cells.join('')}</row>`);
    });
    const last = h + rows.length;
    sh.head = sh.head.replace(/<dimension ref="([A-Z]+\d+):([A-Z]+)\d+"\/>/, `<dimension ref="$1:$2${last}"/>`);
    sh.tail = sh.tail.replace(/(<autoFilter ref="[A-Z]+\d+:[A-Z]+)\d+"/, `$1${last}"`);
    edits.set(hrSheet.path, joinSheet(sh));
    report.hrRows = rows.length;
    if (o.hrDate) {
      const d = new Date(o.hrDate);
      const name = hrSheet.name.replace(/\d{1,2}[.\-/]\d{1,2}\s*$/, '').trim() + ` ${String(d.getDate()).padStart(2, '0')}.${String(d.getMonth() + 1).padStart(2, '0')}`;
      if (name !== hrSheet.name) rename = { from: hrSheet.name, to: name };
    }
  }

  /* ---- 3. plan sheets: copy the matching sheets of the new plan file */
  for (const s of sheets) {
    const m = PLAN_SHEET.exec(s.name);
    if (!m) continue;
    const proc = /stt/i.test(m[1]) ? 'STT' : 'ASS', plant = m[2].toUpperCase();
    const src = (o.plans || []).find((p) => p.plant === plant && p.proc === proc);
    if (!src) { report.kept.push(s.name); continue; }
    const srcName = src.wb.SheetNames.find((n) => { const k = PLAN_SHEET.exec(n); return k && k[2].toUpperCase() === plant && (/stt/i.test(k[1]) ? 'STT' : 'ASS') === proc; });
    const ws = src.wb.Sheets[srcName];
    if (!ws?.['!ref']) { report.kept.push(s.name); continue; }
    const sh = splitSheet(await read(s.path));
    const style = new Map();            // address → s of the template, and last style seen per column
    const colStyle = new Map();
    for (const [, row] of [...sh.rows.entries()].sort((x, y) => x[0] - y[0])) for (const c of cellsOf(row)) {
      const st = attr(c.attrs, 's'); if (st === undefined) continue;
      style.set(`${c.col}${c.row}`, st); colStyle.set(c.col, st);
    }
    const rowAttr = new Map([...sh.rows.entries()].map(([n, r]) => [n, /^<row([^>]*?)\/?>/.exec(r)[1].replace(/\sr="\d+"/, '').replace(/\sspans="[^"]*"/, '')]));
    const lastAttr = [...rowAttr.values()].pop() || '';
    const range = o.XLSX.utils.decode_range(ws['!ref']);
    const out = new Map();
    for (let R = 0; R <= range.e.r; R++) {
      const n = R + 1; const cells = [];
      for (let C = 0; C <= range.e.c; C++) {
        const col = colName(C + 1); const ref = `${col}${n}`;
        const c = ws[o.XLSX.utils.encode_cell({ r: R, c: C })];
        const st = style.get(ref) ?? (n > Math.max(0, ...sh.rows.keys()) ? colStyle.get(col) : undefined);
        if (!c || (c.v === undefined && !c.f)) { if (style.has(ref)) cells.push(`<c r="${ref}" s="${st}"/>`); continue; }
        if (c.f) cells.push(fCell(ref, st, escXml(c.f), c.t === 'e' ? undefined : c.v));
        else if (c.t === 'n' || c.t === 'd') cells.push(numCell(ref, st, c.t === 'd' ? round(excelSerial(c.v)) : c.v));
        else if (c.t === 'b') cells.push(`<c r="${ref}"${st ? ` s="${st}"` : ''} t="b"><v>${c.v ? 1 : 0}</v></c>`);
        else if (c.t === 'e') continue;
        else cells.push(strCell(ref, st, c.v));
      }
      if (cells.length || rowAttr.has(n)) out.set(n, `<row r="${n}"${rowAttr.get(n) ?? lastAttr}>${cells.join('')}</row>`);
    }
    // template rows beyond the plan's last row keep only their style (no old numbers)
    for (const [n, row] of sh.rows) if (!out.has(n)) out.set(n, row.replace(CELL_RE, (x, col, r, a) => `<c r="${col}${r}"${attr(a, 's') ? ` s="${attr(a, 's')}"` : ''}/>`));
    sh.rows = out;
    const lastRow = Math.max(...out.keys()); const lastCol = colName(Math.max(range.e.c + 1, 1));
    sh.head = sh.head.replace(/<dimension ref="[^"]*"\/>/, `<dimension ref="A1:${lastCol}${lastRow}"/>`);
    edits.set(s.path, joinSheet(sh));
    report.plans.push({ sheet: s.name, from: srcName });
  }

  /* ---- 3b. plan from the planning files: rebuild each Capa C2B sheet as IE does by hand (guide, File 3):
   * one row per model of each line with its plan and its standard people (PA / Lean data files) day by day,
   * then the line's Total row (plan summed, people = the model that needs the most), the plant row and Grand Total.
   * The Lasting-may sheets and 표지 then calculate from these rows by their own formulas; current people come from HR. */
  report.capaRows = 0;
  const capaOut = o.capaOut || o.out;
  if (o.values && capaOut) {
    const DIGIT = { A: '1', B: '2', C: '3', D: '4', E: '5' };
    const [yy, mm] = String(o.month).split('-').map(Number);
    const ndays = new Date(Date.UTC(yy, mm, 0)).getUTCDate();
    // a week file holds only the days of that week: the other days stay empty, so nothing outside the week is calculated
    const inSpan = (date) => !o.week?.n || (date >= o.week.from && date <= o.week.to);
    for (const s of sheets) {
      const m = PLAN_SHEET.exec(s.name);
      if (!m || report.plans.some((x) => x.sheet === s.name)) continue;
      const proc = /stt/i.test(m[1]) ? 'STT' : 'ASS', plant = m[2].toUpperCase();
      const area = o.master.areas.find((x) => x.kind === 'c2b' && x.type === 'Direct' && x.c2bPlant === plant && x.proc === proc);
      const res = area && capaOut.areas.get(area.id);
      const lines = (res?.lines || []).filter((l) => l.byModel?.some((bm) => Object.entries(bm.days).some(([d, x]) => inSpan(d) && (x.p8 > 0 || x.pOT > 0))));
      if (!lines.length) continue;
      report.kept = report.kept.filter((n) => n !== s.name);
      const sh = splitSheet(edits.get(s.path) || await read(s.path));
      unshare(sh);
      // prototype rows of the template: a model row, a line Total row, the plant row, Grand Total
      const proto = {};
      for (const [rn, row] of [...sh.rows.entries()].sort((x, y) => x[0] - y[0])) {
        if (rn < 9) continue;
        const e = textOf(cellsOf(row).find((c) => c.col === 'E') || { inner: '', attrs: '' }).trim();
        const kind = /^P\w\d{2}$/.test(e) ? 'model' : /^P\w\d{2} Total$/.test(e) ? 'total' : /^Grand Total$/i.test(e) ? 'grand' : /^P\w$/.test(e) ? 'plant' : null;
        if (!kind) continue;
        const pr = { rn, cells: cellsOf(row), attrs: /^<row([^>]*?)\/?>/.exec(row)[1].replace(/\sr="\d+"/, '') };
        // the first data row carries the thick line under the header: it is the pattern for row 9 only;
        // the other rows follow the next row of the same kind (thin grid all round)
        if (rn === 9) proto.first = { ...pr, kind };
        if (!proto[kind] || (proto[kind].rn === 9 && rn > 9)) proto[kind] = pr;
      }
      if (!proto.model || !proto.total) continue;
      proto.plant ||= proto.total; proto.grand ||= proto.total;
      const first = 9;
      const keep = new Map([...sh.rows.entries()].filter(([n]) => n < first));
      // D4: the month of the sheet (its date row follows it)
      const d4 = cellsOf(keep.get(4) || '').find((c) => c.col === 'D');
      if (!d4 || !/<f[\s>/]/.test(d4.inner)) keep.set(4, setCell(keep.get(4), 'D', numCell('D4', attr(cellsOf(keep.get(4)).find((c) => c.col === 'D')?.attrs || '', 's'), yy * 100 + mm)));
      const dayIdx = (date) => { const [y, mo, d] = date.split('-').map(Number); return y === yy && mo === mm && d <= ndays && inSpan(date) ? d - 1 : -1; };
      const DAY0 = colNum('I');
      const makeRow = (kind, rn, vals) => {
        const p = rn === 9 && proto.first?.kind === kind ? proto.first : proto[kind];
        const cells = [];
        const done = new Set();
        for (const c of p.cells) {
          const st = attr(c.attrs, 's');
          const f = /<f([^>]*?)>([\s\S]*?)<\/f>/.exec(c.inner);
          if (f) {
            const text = shiftFormula(f[2], rn - p.rn, 0);   // the template's formula, moved to this row only
            const fa = /t="array"/.test(f[1]) ? ` t="array" ref="${c.col}${rn}"` : f[1].replace(/\s+(t|ref|si)="[^"]*"/g, '');
            cells.push([colNum(c.col), `<c r="${c.col}${rn}"${st ? ` s="${st}"` : ''}><f${fa}>${text}</f></c>`]);
            done.add(c.col); continue;
          }
          if (c.col in vals) continue;
          cells.push([colNum(c.col), `<c r="${c.col}${rn}"${st ? ` s="${st}"` : ''}/>`]);
        }
        const styleOf = (col) => attr(p.cells.find((c) => c.col === col)?.attrs || '', 's');
        for (const [col, v] of Object.entries(vals)) {
          if (done.has(col) || v === null || v === undefined || v === '') { if (!done.has(col)) cells.push([colNum(col), `<c r="${col}${rn}"${styleOf(col) ? ` s="${styleOf(col)}"` : ''}/>`]); continue; }
          cells.push([colNum(col), typeof v === 'number' ? numCell(`${col}${rn}`, styleOf(col), round(v)) : strCell(`${col}${rn}`, styleOf(col), v)]);
        }
        cells.sort((x, y) => x[0] - y[0]);
        return `<row r="${rn}"${p.attrs}>${cells.map((x) => x[1]).join('')}</row>`;
      };
      const put = (vals, idx, p8, d8, i8, pOT, dOT, iOT, total) => {
        const c = DAY0 + idx * 8;
        const n = (x) => (x === null || x === undefined ? null : x);
        vals[colName(c)] = p8 ?? (total ? 0 : null);
        vals[colName(c + 1)] = p8 > 0 ? n(d8) : null; vals[colName(c + 2)] = p8 > 0 ? n(i8) : null; vals[colName(c + 3)] = p8 > 0 ? (d8 || 0) + (i8 || 0) : null;
        vals[colName(c + 4)] = pOT > 0 ? pOT : total ? 0 : null;
        vals[colName(c + 5)] = pOT > 0 ? n(dOT) : null; vals[colName(c + 6)] = pOT > 0 ? n(iOT) : null; vals[colName(c + 7)] = pOT > 0 ? (dOT || 0) + (iOT || 0) : null;
      };
      const out = new Map(keep);
      let rn = first;
      const plantCode = `P${DIGIT[plant] || plant}`;
      const plantDays = Array.from({ length: ndays }, () => ({ p8: 0, pOT: 0, d8: 0, i8: 0, dOT: 0, iOT: 0 }));
      let plantQty = 0;
      for (const l of lines) {
        const no = Number((/^(\d+)/.exec(l.label) || [])[1]);
        const code = `${plantCode}${String(no).padStart(2, '0')}`;
        let lineQty = 0;
        for (const bm of l.byModel) {
          const days = Object.entries(bm.days).filter(([d, x]) => dayIdx(d) >= 0 && (x.p8 > 0 || x.pOT > 0));
          if (!days.length) continue;
          const qty = days.reduce((t, [, x]) => t + x.p8 + x.pOT, 0);
          lineQty += qty;
          const vals = { B: l.design || null, C: proc, D: plantCode, E: code, F: bm.model, G: 'NB', H: qty };
          for (let i = 0; i < ndays; i++) put(vals, i, null, null, null, null, null, null, false);
          for (const [d, x] of days) put(vals, dayIdx(d), x.p8 || null, x.d8, x.i8, x.pOT, x.dOT, x.iOT, false);
          out.set(rn, makeRow('model', rn, vals)); rn++; report.capaRows++;
        }
        const vals = { B: plantCode, E: `${code} Total`, H: lineQty };
        for (let i = 0; i < ndays; i++) put(vals, i, 0, null, null, 0, null, null, true);
        for (const d of l.days) {
          const i = dayIdx(d.date); if (i < 0) continue;
          put(vals, i, d.p8, d.d8, d.i8, d.pOT, d.dOT, d.iOT, true);
          const pd = plantDays[i]; pd.p8 += d.p8; pd.pOT += d.pOT;
          if (d.p8 > 0) { pd.d8 += d.d8; pd.i8 += d.i8; }
          if (d.pOT > 0) { pd.dOT += d.dOT; pd.iOT += d.iOT; }
        }
        out.set(rn, makeRow('total', rn, vals)); rn++;
        plantQty += lineQty;
      }
      for (const [kind, label] of [['plant', plantCode], ['grand', 'Grand Total']]) {
        const vals = { B: kind === 'grand' ? 'Gr' : null, E: label, H: plantQty };
        plantDays.forEach((pd, i) => put(vals, i, pd.p8, pd.d8, pd.i8, pd.pOT, pd.dOT, pd.iOT, true));
        out.set(rn, makeRow(kind, rn, vals)); rn++;
      }
      // template rows below the new last row keep only their style
      for (const [n, row] of sh.rows) if (n >= rn && !out.has(n)) out.set(n, row.replace(CELL_RE, (x, col, r, a) => `<c r="${col}${r}"${attr(a, 's') ? ` s="${attr(a, 's')}"` : ''}/>`));
      sh.rows = out;
      const dim = /<dimension ref="([A-Z]+)\d+:([A-Z]+)\d+"\/>/.exec(sh.head);
      if (dim) sh.head = sh.head.replace(dim[0], `<dimension ref="${dim[1]}1:${dim[2]}${Math.max(...out.keys())}"/>`);
      edits.set(s.path, joinSheet(sh));
      report.plans.push({ sheet: s.name, from: 'planning' });
    }
  }

  /* Formulas of Lasting-may, Stockfit, OS PHY… are never rewritten: the file keeps the factory's own formulas.
   * Ones that look wrong (a #REF!, another column) are only listed on the Checks page (columnOutliers). */
  report.fixedFormulas = [];

  /* ---- 3f. Cycle OS-Phy: today's target of each press (outsole column X, Phylon "Target/ day") from the app, so that
   * 기술동 OS PHY and 표지 calculate the plan of Plan D. Only typed numbers are replaced, never a formula. */
  report.cycleTargets = 0;
  {
    const cy = sheets.find((x) => /cycle os-phy/i.test(x.name));
    const phyCol = Number.isInteger(o.master.phylonTargetCol) ? colName(o.master.phylonTargetCol + 1) : null;
    const sets = [...(o.master.cycle || []).filter((c) => c.row).map((c) => ['X', c]),
      ...(phyCol ? (o.master.phylon || []).filter((c) => c.row).map((c) => [phyCol, c]) : [])];
    if (cy && sets.length) {
      const sh = splitSheet(edits.get(cy.path) || await read(cy.path));
      let n = 0;
      for (const [col, c] of sets) {
        const row = sh.rows.get(c.row);
        if (!row) continue;
        const cell = cellsOf(row).find((x) => x.col === col);
        if (cell && /<f[\s>\/]/.test(cell.inner)) continue;
        const old = cell ? Number((/<v>([^<]*)<\/v>/.exec(cell.inner) || [])[1] || 0) : 0;
        const v = c.target || 0;
        if (old === v && (cell || !v) && !/\bt="/.test(cell?.attrs || '')) continue;
        const st = cell ? attr(cell.attrs, 's') : undefined;
        sh.rows.set(c.row, setCell(row, col, v ? numCell(`${col}${c.row}`, st, v) : `<c r="${col}${c.row}"${st ? ` s="${st}"` : ''}/>`));
        n++;
      }
      if (n) { edits.set(cy.path, joinSheet(sh)); report.cycleTargets = n; }
    }
  }

  /* ---- 4. rename the HR sheet everywhere it is named, recalc on open */
  const paths = Object.keys(zip.files).filter((p) => /^xl\/(worksheets\/[^/]+\.xml|workbook\.xml|sharedStrings\.xml)$|^docProps\/app\.xml$/.test(p));
  for (const p of paths) {
    let x = edits.get(p) ?? await read(p);
    if (rename) x = x.split(escXml(rename.from)).join(escXml(rename.to));
    if (p === 'xl/workbook.xml') {
      x = /<calcPr[^>]*fullCalcOnLoad/.test(x) ? x : x.replace(/<calcPr\b/, '<calcPr fullCalcOnLoad="1"');
      if (!/<calcPr\b/.test(x)) x = x.replace('</workbook>', '<calcPr fullCalcOnLoad="1"/></workbook>');
    }
    if (edits.has(p) || rename || p === 'xl/workbook.xml') zip.file(p, x);
  }
  if (zip.file('xl/calcChain.xml')) {   // stale order of calculation: Excel rebuilds it
    zip.remove('xl/calcChain.xml');
    zip.file('[Content_Types].xml', (await read('[Content_Types].xml')).replace(/<Override[^>]*calcChain[^>]*\/>/, ''));
    zip.file('xl/_rels/workbook.xml.rels', rels.replace(/<Relationship[^>]*calcChain[^>]*\/>/, ''));
  }
  report.hrName = rename?.to || hrSheet?.name || null;
  const buffer = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 6 } });
  return { buffer, report };
}

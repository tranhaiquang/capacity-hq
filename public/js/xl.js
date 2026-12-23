// Small helpers over a SheetJS workbook. Works in the browser (window.XLSX) and in Node (passed in).

let X = typeof window !== 'undefined' ? window.XLSX : null;
export function useXLSX(lib) { X = lib; }
export function XLSXlib() { return X; }

export const col = (letters) => X.utils.decode_col(letters);
export const colName = (i) => X.utils.encode_col(i);

/** 2D array of cached values (0-based rows/cols). Empty cells are null. */
export function grid(ws) {
  if (!ws || !ws['!ref']) return [];
  // always from A1, so row/column indexes are the sheet's own (a used range can start at B2)
  const r = X.utils.decode_range(ws['!ref']);
  r.s.r = 0; r.s.c = 0;
  return X.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: true, range: r });
}

/** Formula text of a cell, if the workbook was read with cellFormula. */
export function formula(ws, r, c) {
  const cell = ws[X.utils.encode_cell({ r, c })];
  return cell && cell.f ? '=' + cell.f : null;
}

export function findSheet(wb, test) {
  const names = wb.SheetNames;
  const re = typeof test === 'string' ? null : test;
  const name = names.find((n) => (re ? re.test(n) : n.trim() === test.trim()));
  return name ? { name, ws: wb.Sheets[name] } : null;
}

export function findSheets(wb, re) {
  return wb.SheetNames.filter((n) => re.test(n)).map((name) => ({ name, ws: wb.Sheets[name] }));
}

export const str = (v) => (v === null || v === undefined ? '' : String(v)).trim();
export const num = (v) => {
  if (v === null || v === undefined || v === '') return 0;
  if (typeof v === 'number') return Number.isFinite(v) ? v : 0;
  const n = Number(String(v).replace(/,/g, '').trim());
  return Number.isFinite(n) ? n : 0;
};
export const isNum = (v) => typeof v === 'number' && Number.isFinite(v);
export const at = (rows, r, c) => (rows[r] ? rows[r][c] : null) ?? null;
export const norm = (s) => str(s).replace(/\s+/g, ' ').toUpperCase();

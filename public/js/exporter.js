// Excel export in the layout HQ expects (표지 summary + detail sheets).

import { XLSXlib } from './xl.js';

const PLANT_TITLE = { A: '2. NEW BALANCE PLANT A', C: '3. NEW BALANCE PLANT C (B, C, D)', E: '4. NEW BALANCE PLANT E' };
const r2 = (x) => (x === null || x === undefined || x === '' ? '' : Math.round(x * 100) / 100);
const nz = (x) => (x ? r2(x) : '');

const HEAD1 = ['공정 CÔNG ĐOẠN', 'Khu vực', 'Loại', '디자인 캐파 Design Capa', '가동 캐파 Running Capa', '생산 계획 Kế hoạch', '계획/캐파 KH so với Capa',
  'LEAN 직접 Trực tiếp', 'LEAN 간접 Gián tiếp', 'LEAN Total', '현재 직접 Trực tiếp', '현재 간접 Gián tiếp', '현재 Total',
  'DIFF Trực tiếp', 'DIFF Gián tiếp', 'DIFF Total', 'PPH Lean', 'PPH Hiện tại', 'PPH Diff', 'Prod/Person Lean', 'Prod/Person Hiện tại', 'Prod/Person Diff'];

const rowOf = (label, name, type, r) => [label, name, type, nz(r.design), nz(r.running), nz(r.plan), r.ratio ? r2(r.ratio) : '',
  r2(r.leanD), r2(r.leanI), r2(r.leanT), r2(r.curD), r2(r.curI), r2(r.curT), nz(r.diffD), nz(r.diffI), nz(r.diffT),
  nz(r.pphLean), nz(r.pphCur), nz(r.pphDiff), nz(r.ppLean), nz(r.ppCur), nz(r.ppLean !== null && r.ppCur !== null ? r.ppLean - r.ppCur : null)];

export function buildWorkbook(master, out, meta = {}) {
  const X = XLSXlib();
  const wb = X.utils.book_new();
  const month = meta.month || master.month || '';

  // 표지
  const aoa = [
    [`${month.replace('-', '년 ')}월 가동라인 디자인 — Capacity HQ`],
    [`Nhà máy: AN GIANG · HR: ${meta.hrDate || ''} · Kế hoạch: ${meta.planName || ''} · Xuất lúc ${new Date().toLocaleString('vi-VN')}`],
    [],
    ['1. 전체 합계 Total tất cả'], HEAD1,
  ];
  for (const p of out.plants) aoa.push(rowOf(`Plant ${p.plant}`, PLANT_TITLE[p.plant] || p.plant, '', p));
  aoa.push(rowOf('전체 합계 Total All An Giang', '', '', out.total));
  for (const p of out.plants) {
    aoa.push([], [PLANT_TITLE[p.plant] || `PLANT ${p.plant}`], HEAD1);
    for (const g of out.groups.filter((x) => x.plant === p.plant)) {
      g.areas.forEach((id, i) => {
        const a = master.areas.find((x) => x.id === id);
        aoa.push(rowOf(i === 0 ? g.group : '', a.name, a.type === 'Indirect' ? 'Indirect Prod' : 'Direct Prod', out.areas.get(id)));
      });
      aoa.push(rowOf(`${g.group} 합계 Total`, '', '', g));
    }
    aoa.push(rowOf(`NB${p.plant} 사내 합계 Total Samho`, '', '', p));
  }
  const ws = X.utils.aoa_to_sheet(aoa);
  ws['!cols'] = [{ wch: 34 }, { wch: 34 }, { wch: 13 }, ...Array(19).fill({ wch: 11 })];
  X.utils.book_append_sheet(wb, ws, '표지');

  // lines
  const L = [['Xưởng', 'Công đoạn', 'Khu vực', 'Line', 'Model', 'Takt (s)', 'Design capa', 'Running capa', 'KH 8h', 'KH tăng ca', 'KH tổng', 'KH/Capa', 'CBD',
    'Lean TT', 'Lean GT', 'Hiện tại TT', 'Hiện tại GT', 'Diff TT', 'Diff GT', 'Diff tổng']];
  for (const a of master.areas) {
    const r = out.areas.get(a.id);
    for (const l of r.lines) {
      const d = (l.curD || 0) - (l.leanD || 0), i = (l.curI || 0) - (l.leanI || 0);
      L.push([a.plant, a.group, a.name, l.label, l.model || '', l.takt ?? '', nz(l.design), nz(l.running), nz(l.plan8), nz(l.planOT), nz(l.plan),
        l.ratio ? r2(l.ratio) : '', l.cbd ?? '', r2(l.leanD), r2(l.leanI), l.curD ?? '', l.curI ?? '', l.curD !== undefined ? r2(d) : '', l.curI !== undefined ? r2(i) : '', l.curD !== undefined ? r2(d + i) : '']);
    }
  }
  const wl = X.utils.aoa_to_sheet(L);
  wl['!cols'] = [{ wch: 5 }, { wch: 24 }, { wch: 28 }, { wch: 18 }, { wch: 22 }, ...Array(15).fill({ wch: 10 })];
  X.utils.book_append_sheet(wb, wl, 'Lines');

  // outsole press
  if (out.cycle?.length) {
    const C = [['Line', 'AG/CC', 'Model', 'Total time (s)', 'Design 3 ca', 'Running 3 ca', 'Target/ngày', 'Mold need 3 ca', 'Press', 'Trimming', 'Hot trimming', 'Cutting rubber', '2nd cutting']];
    for (const c of out.cycle.filter((x) => x.model || x.target)) C.push([c.line, c.region, c.model, c.totalTime, c.design3, c.running3, c.target, c.moldNeed3, r2(c.press), c.trim, c.hotTrim, c.cutRubber, c.cut2]);
    X.utils.book_append_sheet(wb, X.utils.aoa_to_sheet(C), 'Outsole press');
  }

  // HR mapping
  const H = [['Plant', 'Dept', 'Line', 'Trực tiếp', 'Gián tiếp', 'Tính vào khu', 'Line', 'Ghi chú']];
  for (const row of meta.hrRows || []) {
    const t = master.hrMap[row.key];
    const a = t && master.areas.find((x) => x.id === t.area);
    H.push([row.plant, row.dept, row.line, row.direct, row.indirect, a ? `${a.group} · ${a.name}${a.type === 'Indirect' ? ' (GT)' : ''}` : 'CHƯA GÁN', t?.line || '', t?.auto ? 'tự đoán' : '']);
  }
  X.utils.book_append_sheet(wb, X.utils.aoa_to_sheet(H), 'HR gán khu');
  return wb;
}

/** Detail sheets (line, outsole, HR mapping) as plain tables: [{name, columns:[[header, width, kind]], rows}] */
export function detailSheets(master, out, hrRows = []) {
  const lines = [];
  for (const a of master.areas) {
    const r = out.areas.get(a.id);
    for (const l of r.lines) {
      const has = l.curD !== undefined && l.curD !== null;
      const d = (l.curD || 0) - (l.leanD || 0), i = (l.curI || 0) - (l.leanI || 0);
      lines.push([a.plant, a.group, a.name, l.label, l.model || '', l.takt ?? '', nz(l.design), nz(l.running), nz(l.plan8), nz(l.planOT), nz(l.plan),
        l.ratio ?? (l.running ? l.plan / l.running : ''), l.cbd ?? '', r2(l.leanD), r2(l.leanI), has ? l.curD : '', has ? l.curI ?? '' : '', has ? r2(d) : '', has ? r2(i) : '', has ? r2(d + i) : '']);
    }
  }
  const sheets = [{
    name: 'Lines',
    columns: [['Xưởng', 6, 'text'], ['Công đoạn', 26, 'text'], ['Khu vực', 32, 'text'], ['Line', 16, 'text'], ['Model', 24, 'text'], ['Takt (s)', 9, 'dec'],
      ['Design capa', 11], ['Running capa', 11], ['KH 8h', 10], ['KH tăng ca', 10], ['KH tổng', 10], ['KH/Capa', 9, 'pct'], ['CBD', 7],
      ['Lean TT', 9, 'dec'], ['Lean GT', 9, 'dec'], ['Hiện tại TT', 10], ['Hiện tại GT', 10], ['Diff TT', 9, 'dec'], ['Diff GT', 9, 'dec'], ['Diff tổng', 9, 'dec']],
    rows: lines,
  }];
  const cyc = (out.cycle || []).filter((x) => x.model || x.target);
  if (cyc.length) sheets.push({
    name: 'Outsole press',
    columns: [['Line', 10, 'text'], ['AG/CC', 7, 'text'], ['Model', 18, 'text'], ['Total time (s)', 11, 'dec'], ['Design 3 ca', 11], ['Running 3 ca', 11], ['Target/ngày', 11],
      ['Mold need 3 ca', 11], ['Press', 9, 'dec'], ['Trimming', 10], ['Hot trimming', 10], ['Cutting rubber', 10], ['2nd cutting', 10]],
    rows: cyc.map((c) => [c.line, c.region, c.model, c.totalTime, c.design3, c.running3, c.target, c.moldNeed3, r2(c.press), c.trim, c.hotTrim, c.cutRubber, c.cut2]),
  });
  sheets.push({
    name: 'HR gán khu',
    columns: [['Plant', 9, 'text'], ['Dept', 26, 'text'], ['Line', 22, 'text'], ['Trực tiếp', 10], ['Gián tiếp', 10], ['Tính vào khu', 52, 'text'], ['Line', 14, 'text'], ['Ghi chú', 10, 'text']],
    rows: hrRows.map((row) => {
      const t = master.hrMap[row.key];
      const a = t && master.areas.find((x) => x.id === t.area);
      return [row.plant, row.dept, row.line, row.direct, row.indirect, a ? `${a.group} · ${a.name}${a.type === 'Indirect' ? ' (GT)' : ''}` : 'CHƯA GÁN', t?.line || '', t?.auto ? 'tự đoán' : ''];
    }),
  });
  return sheets;
}

export function downloadWorkbook(wb, filename) {
  XLSXlib().writeFile(wb, filename, { compression: true });
}

/** Blank plan template for months where IE only has the raw plan. */
export function planTemplate() {
  const X = XLSXlib();
  const wb = X.utils.book_new();
  const ws = X.utils.aoa_to_sheet([
    ['Plant', 'Process', 'Line', 'Model', 'Date', 'Plan 8H', 'Plan OT'],
    ['A', 'ASS', 1, 'U2010', '2026-12-01', 1000, 0],
    ['A', 'STT', 1, 'U2010', '2026-12-01', 1000, 0],
  ]);
  ws['!cols'] = [{ wch: 7 }, { wch: 9 }, { wch: 6 }, { wch: 16 }, { wch: 12 }, { wch: 9 }, { wch: 9 }];
  X.utils.book_append_sheet(wb, ws, 'Plan');
  return wb;
}

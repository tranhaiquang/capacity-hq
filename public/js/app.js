import { useXLSX, XLSXlib, findSheets, grid, formula } from './xl.js';
import { parseCapacityFile, parseHrList, parseC2BPlans, parsePlanTemplate, parsePhylonCycle } from './importers.js';
import { buildMaster, learnHrMap, autoMapHr, otherRows, tagOthers, OTHERS_V } from './model.js';
import { LOCALE, startTranslating, langSwitch } from './i18n.js';
import { compute, monthWeeks, xuongOf, modelAs } from './engine.js';
import { downloadWorkbook, planTemplate } from './exporter.js';
import { buildFullWorkbook, buildMonthlyWorkbook, columnOutliers } from './full-export.js';
import * as store from './store.js';
import { parseSideData, matchSideData, applySideData, share } from './sidedata.js';
import { parseProcessFile, applyProcess } from './process.js';
import { parsePA, dedupePA, applyPA } from './pa.js';
import { parseNbPlan, parsePlanD, applyPlanD, matchDepts, deptName } from './planning.js';
import { monthlyHR, monthlyPlan, monthlyCapacity, monthlySummary, monthlyBaseline } from './monthly.js';
import { period as ctbPeriod } from './default-ctb.js';

useXLSX(window.XLSX);

/* ------------------------------------------------------------------ icons (Lucide-style strokes) */
const ICONS = {
  chart: '<path d="M3 3v18h18"/><path d="M7 16v-5"/><path d="M12 16V8"/><path d="M17 16v-3"/>',
  list: '<path d="M8 6h13M8 12h13M8 18h13"/><path d="M3 6h.01M3 12h.01M3 18h.01"/>',
  upload: '<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><path d="m17 8-5-5-5 5"/><path d="M12 3v12"/>',
  download: '<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><path d="m7 10 5 5 5-5"/><path d="M12 15V3"/>',
  users: '<path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M22 21v-2a4 4 0 0 0-3-3.87"/><path d="M16 3.13a4 4 0 0 1 0 7.75"/>',
  sliders: '<path d="M4 21v-7M4 10V3M12 21v-9M12 8V3M20 21v-5M20 12V3M1 14h6M9 8h6M17 16h6"/>',
  check: '<path d="M20 6 9 17l-5-5"/>',
  plus: '<path d="M12 5v14M5 12h14"/>',
  alert: '<path d="M10.3 3.9 1.8 18a2 2 0 0 0 1.7 3h17a2 2 0 0 0 1.7-3L13.7 3.9a2 2 0 0 0-3.4 0Z"/><path d="M12 9v4M12 17h.01"/>',
  x: '<path d="M18 6 6 18M6 6l12 12"/>',
  shield: '<path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10Z"/><path d="m9 12 2 2 4-4"/>',
  chevron: '<path d="m9 18 6-6-6-6"/>',
  file: '<path d="M14.5 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7.5L14.5 2Z"/><path d="M14 2v6h6"/>',
  book: '<path d="M2 4h6a4 4 0 0 1 4 4v13a3 3 0 0 0-3-3H2z"/><path d="M22 4h-6a4 4 0 0 0-4 4v13a3 3 0 0 1 3-3h7z"/>',
  clock: '<circle cx="12" cy="12" r="10"/><path d="M12 6v6l4 2"/>',
  more: '<circle cx="5" cy="12" r="1.6"/><circle cx="12" cy="12" r="1.6"/><circle cx="19" cy="12" r="1.6"/>',
  sun: '<circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.93 4.93l1.41 1.41M17.66 17.66l1.41 1.41M2 12h2M20 12h2M6.34 17.66l-1.41 1.41M19.07 4.93l-1.41 1.41"/>',
  moon: '<path d="M21 12.79A9 9 0 1 1 11.21 3 7 7 0 0 0 21 12.79z"/>',
  save: '<path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2Z"/><path d="M17 21v-8H7v8M7 3v5h8"/>',
  arrowRight: '<path d="M5 12h14m-6-6 6 6-6 6"/>',
  external: '<path d="M15 3h6v6M10 14 21 3M18 13v6a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h6"/>',
  trash: '<path d="M3 6h18M8 6V4h8v2M19 6l-1 14H6L5 6"/>',
  folder: '<path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2Z"/>',
};
const icon = (n) => `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.65" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${ICONS[n] || ''}</svg>`;

/* ------------------------------------------------------------------ state */
const KEY = 'capacity-hq-v1';
let S = load();
let OUT = null;
let VERS = [];            // saved calculations (light rows), newest first
const WORK_KEYS = ['master', 'hr', 'plans', 'files', 'sideLog', 'issues', 'learn', 'hrFromCapa', 'plansFromCapa', 'templateKey', 'planFiles', 'paLog', 'deptPlans', 'planLog', 'monthPlans', 'procLog'];
const ui = { week: 0, day: '', ov: null, tab: 'overview', plant: 'A', open: new Set(), hrFilter: 'all', hrSearch: '', detailSearch: '', master: 'manual' };

function load() {
  try { return JSON.parse(localStorage.getItem(KEY)) || {}; } catch { return {}; }
}
/** Persists the working data; any change makes it "not saved as a calculation yet" unless told otherwise. */
function save({ clean = false } = {}) {
  S.dirty = !clean;
  stashMonth();
  try { localStorage.setItem(KEY, JSON.stringify(S)); }
  catch { toast('Không lưu được trên máy này (bộ nhớ trình duyệt đầy). Hãy dùng "Lưu dữ liệu ra file".'); }
}
/** Weeks (Monday–Sunday) of a month written 'MM/YYYY'. */
const weeksOf = (m) => (m ? monthWeeks(`${m.slice(3)}-${m.slice(0, 2)}`) : []);
/** The whole month as one span (n = 0): each area on its busiest day of the month. */
const monthSpan = (m) => { const ws = weeksOf(m); return ws.length ? { n: 0, from: ws[0].from, to: ws[ws.length - 1].to } : null; };
/** ui.week = 0: the whole month; 1–5: that week. Either way each area is taken on its busiest day of the span. */
const weekOf = (m) => (ui.week ? weeksOf(m)[ui.week - 1] || null : monthSpan(m));
/** What the screens compute on: one day when a day is picked, else the week or the month (busiest day of it). */
const periodOf = (m) => (ui.day && m && ui.day.startsWith(`${m.slice(3)}-${m.slice(0, 2)}`) ? { n: 0, day: ui.day, from: ui.day, to: ui.day } : weekOf(m));
const dm = (d) => `${d.slice(8, 10)}/${d.slice(5, 7)}`;
const weekLabel = (w) => (w?.n ? `tuần ${w.n} (${dm(w.from)}–${dm(w.to)})` : 'cả tháng');
function recompute() {
  OUT = S.master ? compute(S.master, { hr: S.hr, plans: S.plans, areaDays: S.deptPlans?.areaDays, week: periodOf(monthOf()) }) : null;
}

/* ------------------------------------------------------------------ helpers */
const $ = (s, el = document) => el.querySelector(s);
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
const nf0 = new Intl.NumberFormat(LOCALE, { maximumFractionDigits: 0 });
const nf1 = new Intl.NumberFormat(LOCALE, { maximumFractionDigits: 1 });
const nf2 = new Intl.NumberFormat(LOCALE, { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const fmt = (x, d = 0) => (x === null || x === undefined || x === '' || Number.isNaN(x) ? '' : (d === 2 ? nf2 : d === 1 ? nf1 : nf0).format(x));
const n1 = (x) => (x ? fmt(x, Number.isInteger(x) ? 0 : 1) : x === 0 ? '0' : '');
const pct = (x) => (x === null || x === undefined ? '' : `${Math.round(x * 100)}%`);
const diff = (x, strong = true) => {
  if (!x || Math.abs(x) < 0.05) return '<span class="muted">0</span>';
  const s = `${x > 0 ? '+' : '−'}${fmt(Math.abs(x), Number.isInteger(x) ? 0 : 1)}`;
  return `<span class="${x < 0 ? 'num-short' : 'num-over'}" title="${x < 0 ? 'Thiếu' : 'Dư'} ${fmt(Math.abs(x), 1)} người">${strong ? s : s}</span>`;
};
const areaById = (id) => S.master?.areas.find((a) => a.id === id);
// the non-production area is where the OFFICE groups of the HR file go: say so, people look for "Office"
const officeHint = (a) => (/non-?production/i.test(a.name) ? ' · OFFICE' : '');
const areaLabel = (a) => (a ? `${a.group} · ${a.name}${officeHint(a)}${a.type === 'Indirect' ? ' (gián tiếp)' : ''}` : '');
const PLANT_NAME = { A: 'Xưởng A', B: 'Xưởng B', C: 'Xưởng C', D: 'Xưởng D', E: 'Xưởng E' };
const xuongOfArea = (a) => xuongOf(a.plant, a.group, a.name);

function toast(msg) {
  const t = $('#toast');
  t.textContent = msg; t.classList.add('show');
  clearTimeout(toast.t); toast.t = setTimeout(() => t.classList.remove('show'), Math.max(3600, String(msg).length * 55));
}
function busy(on, msg = 'Đang đọc file…') {
  let b = $('#busy');
  if (on && !b) { b = document.createElement('div'); b.id = 'busy'; b.className = 'busy'; b.innerHTML = `<span class="spinner"></span>${esc(msg)}`; document.body.append(b); }
  if (!on && b) b.remove();
}
function confirmDlg(title, text, okLabel, danger = false) {
  const d = $('#dlg');
  d.innerHTML = `<h2>${esc(title)}</h2><p>${esc(text)}</p><div class="row"><button class="btn" value="no">Huỷ</button><button class="btn ${danger ? 'danger' : 'primary'}" value="yes">${esc(okLabel)}</button></div>`;
  return new Promise((res) => {
    d.querySelectorAll('button').forEach((b) => b.addEventListener('click', () => { d.close(); res(b.value === 'yes'); }));
    d.addEventListener('cancel', () => res(false), { once: true });
    d.showModal();
  });
}
function pickFiles(accept = '.xlsx,.xlsm,.xls') {
  return new Promise((res) => {
    const inp = $('#filePick');
    inp.accept = accept; inp.value = ''; inp.multiple = true;
    inp.onchange = () => { inp.multiple = false; res([...inp.files]); };
    inp.click();
  });
}
function pickFile(accept = '.xlsx,.xlsm,.xls') {
  return new Promise((res) => {
    const inp = $('#filePick');
    inp.accept = accept; inp.value = '';
    inp.onchange = () => res(inp.files[0] || null);
    inp.click();
  });
}
const wbCache = new Map();   // filled while one drop of mixed files is sorted, so each file is read once
async function readWorkbook(file, opts = {}) {
  if (wbCache.has(file)) return wbCache.get(file);
  const buf = await file.arrayBuffer();
  return XLSXlib().read(buf, { cellDates: false, ...opts });
}
const nextFrame = () => new Promise((r) => setTimeout(r, 30));

/* ------------------------------------------------------------------ imports */
async function importCapacity(file) {
  busy(true, 'Đang đọc file Capacity HQ…'); await nextFrame();
  let wb, cap, master, bytes;
  try {
    bytes = await file.arrayBuffer();
    wb = XLSXlib().read(bytes, { cellDates: false, cellFormula: true });
    if (!CREATE_ONLY) {
      cap = parseCapacityFile(wb);
      master = buildMaster(cap);
    }
  } catch (e) { console.error(e); busy(false); toast(e.message || 'Không đọc được file Capacity HQ.'); return; }
  busy(false);
  // a file with no area list (e.g. an early short export of the app) must not replace the current data
  if (!master?.areas.length) {
    const baseline = monthlyBaseline(wb);
    if (baseline) {
      const next = { ...monthly, baseline: { ...baseline, file: file.name } };
      try {
        if (baseline.factory) next.baseline.templateKey = await store.putTemplate(file.name, bytes);
        localStorage.setItem(monthlyKey, JSON.stringify(next));
      }
      catch (e) { toast(e.message); return; }
      monthly = next;
      monthlyError = '';
      go('import');
      return;
    }
    if (CREATE_ONLY) { toast('Capacity HQ: 표지 / NB 제조 재봉 Lasting-may'); return; }
    toast(`File "${file.name}" không có danh sách khu trên sheet 표지 (${wb.SheetNames.length} sheet). Hãy chọn file Capacity HQ đầy đủ của nhà máy, hoặc file Excel app xuất ra bản đầy đủ.`);
    return;
  }
  if (S.master && !(await confirmDlg('Nhập lại danh mục?', `Danh mục khu, line, tiêu chuẩn và bảng gán nhân sự hiện tại sẽ được thay bằng dữ liệu trong file này (${master.areas.length} khu). Những chỗ bạn đã sửa tay trên app sẽ mất.`, 'Nhập lại'))) return;
  busy(true, 'Đang đọc file Capacity HQ…'); await nextFrame();
  try {
    const learn = learnHrMap(master, cap);
    S.master = master;
    S.files = { ...(S.files || {}), capa: { name: file.name, at: Date.now(), month: cap.month } };
    if (!S.hr || S.hrFromCapa !== false) { S.hr = stripHr(cap.hrPivot); S.hrFromCapa = true; S.files.hr = { name: `${file.name} (sheet ${cap.hrPivot?.sheet})`, at: Date.now() }; }
    if (!S.plans || S.plansFromCapa !== false) { S.plans = cap.plans; S.plansFromCapa = true; S.planFiles = []; S.files.plan = { name: `${file.name} (sheet Capa C2B)`, at: Date.now() }; }
    S.issues = findFileIssues(wb, cap);
    delete S.sideLog;
    S.learn = { mapped: learn.mapped, missing: learn.missing.length };
    save(); recompute();
    // the file itself is the layout of the export (kept in this browser's IndexedDB, it holds no names)
    try { S.templateKey = await store.putTemplate(file.name, bytes); save(); }
    catch { toast('Không lưu được file mẫu trên máy này: file xuất sẽ dùng mẫu đơn giản.'); }
    toast(`Đã nhập danh mục tháng ${cap.month || ''}: ${master.areas.length} khu, ${learn.mapped} nhóm nhân sự đã gán.`);
    go('overview');
  } catch (e) { console.error(e); toast(e.message || 'Không đọc được file này.'); }
  finally { busy(false); }
}
const stripHr = (hr) => hr && { sheet: hr.sheet, total: hr.total, rows: hr.rows.map(({ key, plant, dept, line, direct, indirect }) => ({ key, plant, dept, line, direct, indirect })) };

async function importHr(file) {
  busy(true, 'Đang đếm nhân sự…'); await nextFrame();
  try {
    const wb = await readWorkbook(file);
    const hr = parseHrList(wb);
    S.hr = stripHr(hr); S.hrFromCapa = false;
    if (S.master) autoMapHr(S.master, S.hr.rows);   // new numbered groups (PHYLON10…) go with their siblings
    S.files = { ...(S.files || {}), hr: { name: `${file.name} (sheet ${hr.sheet})`, at: Date.now() } };
    save(); recompute();
    const un = OUT?.checks.unassigned.length || 0;
    toast(`Đã đếm ${fmt(hr.total.direct + hr.total.indirect)} người.${un ? ` Còn ${un} nhóm chưa gán khu.` : ''}`);
    go(un ? 'hr' : 'overview');
  } catch (e) { console.error(e); toast(e.message || 'Không đọc được file nhân sự.'); }
  finally { busy(false); }
}

/** Step 3: any of the planning files, one or several at once. */
async function importPlan(input) {
  const files = (Array.isArray(input) ? input : [input]).filter(Boolean);
  busy(true, 'Đang đọc kế hoạch…'); await nextFrame();
  const msgs = [];
  const log = { at: Date.now(), files: [] };
  try {
    for (const file of files) {
      const bytes = await file.arrayBuffer();
      const wb = XLSXlib().read(bytes, { cellDates: false });
      // 1. PRODUCTION PLAN D (outsole presses)
      const d = parsePlanD(wb);
      if (d) {
        const r = applyPlanD(S.master, d);
        log.files.push({ name: file.name, kind: 'd', sheet: d.sheet, changes: r.changes, missing: r.missing, blocks: Object.fromEntries(Object.entries(d.blocks).map(([k, v]) => [k, v.filter((x) => x.target)])) });
        msgs.push(`Plan D (sheet ${d.sheet}): ${r.changes.length} máy ép đổi target`);
        continue;
      }
      // 2. PRODUCTION PLAN (LASTING NB): every department
      const nb = parseNbPlan(wb);
      let plans = null, kind = '';
      if (nb && nb.models.length) {
        // the first month of the file is read on top of that month's own plans
        if (ymOf(monthOf()) !== nb.month && S.monthPlans?.[nb.month]) { stashMonth(); S.plans = S.monthPlans[nb.month].plans; S.deptPlans = S.monthPlans[nb.month].deptPlans; }
        plans = { sheets: nb.sheets, models: nb.models }; kind = 'nb';
        const md = matchDepts(S.master, nb.depts);
        S.deptPlans = { month: nb.month, file: file.name, areaDays: md.areaDays, list: md.list, compStt: nb.compStt, byModel: Object.fromEntries(nb.depts.map((d) => [`${d.dept}|${d.plant}`, d.byModel])) };
        // the other months of the file: each one calculated with the same HR and danh mục
        const was = ymOf(monthOf());
        const keysNb = new Set(nb.models.map((m) => `${m.plant}|${m.proc}`));
        for (const ym of nb.months.filter((x) => x !== nb.month)) {
          const o = parseNbPlan(wb, ym);
          // a month needs a real plan, not the 2–3 days the file shows ahead of the next month
          if (!o?.models.length || new Set(o.models.flatMap((m) => Object.keys(m.days))).size < 7) continue;
          const mo = matchDepts(S.master, o.depts);
          const prev = S.monthPlans?.[ym]?.plans?.models || [];
          (S.monthPlans ||= {})[ym] = { plans: { sheets: o.sheets, models: [...prev.filter((m) => !keysNb.has(`${m.plant}|${m.proc}`)), ...o.models] },
            deptPlans: { month: ym, file: file.name, areaDays: mo.areaDays, list: mo.list, compStt: o.compStt, byModel: Object.fromEntries(o.depts.map((d) => [`${d.dept}|${d.plant}`, d.byModel])) } };
        }
        const more = nb.months.filter((x) => x !== nb.month && S.monthPlans?.[x]);
        if (more.length) msgs.push(`các tháng sau trong file: ${more.map(mOfYm).join(', ')} (dùng chung nhân sự, danh mục)`);
        if (was && was !== nb.month && S.monthPlans?.[was]) S.afterImport = mOfYm(was);
        // Ráp (ASS) and May (STT): the line plans of each xưởng added up per day, shown first in the table
        const lineRows = [];
        for (const proc of ['ASS', 'STT']) for (const plant of [...new Set(nb.models.map((m) => m.plant))].sort()) {
          const ms = nb.models.filter((m) => m.proc === proc && m.plant === plant);
          if (!ms.length) continue;
          const days = {};
          for (const m of ms) for (const [d, x] of Object.entries(m.days)) days[d] = (days[d] || 0) + (x.p8 || 0) + (x.pOT || 0);
          lineRows.push({ dept: proc, plant, days, areaName: `${new Set(ms.map((m) => m.line)).size} line, ${new Set(ms.map((m) => m.model)).size} model` });
        }
        log.files.push({ name: file.name, kind, month: nb.month, sheets: nb.sheets, skipped: nb.skipped, depts: [...lineRows, ...md.list].map(({ days, ...x }) => ({ ...x, avg: Math.round(Object.values(days).reduce((a, b) => a + b, 0) / (Object.values(days).filter((q) => q > 0).length || 1)), peak: Math.max(0, ...Object.values(days)) })) });
        msgs.push(`kế hoạch tháng ${nb.month.slice(5)}/${nb.month.slice(0, 4)}: ${nb.sheets.length} bộ phận, ${new Set(nb.models.map((m) => `${m.plant}${m.proc}${m.line}`)).size} line ráp/may`);
      } else {
        // 3. Capa-ASS / Capa-STT (C2B) sheets, or the app's simple template
        plans = parseC2BPlans(wb); kind = 'c2b';
        if (!plans.models.length) { plans = parsePlanTemplate(wb); kind = 'tpl'; }
        if (!plans || !plans.models.length) { msgs.push(`${file.name}: không nhận ra kế hoạch`); continue; }
        log.files.push({ name: file.name, kind });
      }
      // replace only the plant/process pairs present in the new file
      const keys = new Set(plans.models.map((m) => `${m.plant}|${m.proc}`));
      const keep = S.plansFromCapa ? [] : (S.plans?.models || []).filter((m) => !keys.has(`${m.plant}|${m.proc}`));
      S.plans = { sheets: plans.sheets, models: [...keep, ...plans.models] };
      S.plansFromCapa = false;
      S.planFiles = (S.planFiles || []).map((f) => ({ ...f, pairs: f.pairs.filter((k) => !keys.has(k)) })).filter((f) => f.pairs.length);
      if (kind === 'c2b') {
        // the plan file's Capa-ASS / Capa-STT sheets are copied into the exported Capacity HQ file
        try { S.planFiles.unshift({ key: await store.putTemplate(file.name, bytes), name: file.name, at: Date.now(), pairs: [...keys] }); }
        catch { toast('Không lưu được file kế hoạch trên máy này: file xuất sẽ giữ sheet kế hoạch của file mẫu.'); }
      }
      if (kind === 'c2b' || kind === 'tpl') msgs.push(`kế hoạch ${[...keys].map((k) => k.replace('|', ' ')).join(', ')}`);
    }
    if (!log.files.length) throw new Error(`Không thấy kế hoạch trong ${files.length > 1 ? 'các file này' : 'file này'}: cần file PRODUCTION PLAN (LASTING NB), PRODUCTION PLAN D, hoặc các sheet Capa-ASS / Capa-STT (C2B)_PLANT…`);
    S.planLog = { at: log.at, files: [...log.files, ...(S.planLog?.files || []).filter((f) => !log.files.some((n) => n.kind === f.kind))] };
    S.files = { ...(S.files || {}), plan: { name: files.map((f) => f.name).join(', '), at: Date.now() } };
    save();
    // stay on the month that was open before, when the file has it
    if (S.afterImport) { const m = S.afterImport; delete S.afterImport; switchMonth(m); }
    recompute(); render();
    toast(`Đã đọc ${msgs.join('; ')}.`);
    $('#planLog')?.scrollIntoView({ behavior: 'smooth', block: 'start' });
  } catch (e) { console.error(e); toast(e.message || 'Không đọc được file kế hoạch.'); }
  finally { busy(false); }
}
function planLogView() {
  const L = S.planLog;
  if (!L?.files?.length) return '';
  const part = (f) => {
    if (f.kind === 'nb') return `<h3>${esc(f.name)}</h3>
      <p class="muted small">Tháng ${esc(f.month.slice(5))}/${esc(f.month.slice(0, 4))}.${f.skipped.length ? ` Sheet bỏ qua (bản cũ hoặc ẩn): ${f.skipped.map((x) => esc(x.trim())).join(', ')}.` : ''} Ráp và may tính theo từng line (mã New line P314 → line 14 Xưởng C).</p>
      <div class="table-wrap" style="box-shadow:none"><table><thead><tr><th class="l">Bộ phận</th><th class="l">Xưởng</th><th>KH TB/ngày</th><th>Ngày cao nhất</th><th class="l">Dùng cho khu</th></tr></thead><tbody>
      ${f.depts.map((x) => `<tr><td class="l">${esc(deptName(x.dept))}</td><td class="l">${esc(PLANT_NAME[x.plant] || x.plant)}</td><td>${fmt(x.avg)}</td><td>${fmt(x.peak)}</td><td class="l small">${x.dept === 'PRE-STT' ? '<span class="muted">tham khảo; khu rời lấy kế hoạch và số người từ file data rời</span>' : x.areaName ? esc(x.areaName) : x.dept === 'STF' ? 'Line Dán chính lấy KH ráp của từng line; số này để đối chiếu' : '<span class="muted">tham khảo (chưa có khu tương ứng, hoặc khu theo KH ráp)</span>'}</td></tr>`).join('')}
      </tbody></table></div>`;
    if (f.kind === 'd') return `<h3>${esc(f.name)}</h3>
      <p class="muted small">Sheet ${esc(f.sheet)} (mới nhất). Target ép outsole và Phylon được chia cho các máy ép của model đó theo tỷ lệ cũ (Danh mục → Outsole, Phylon).${f.missing.length ? ` Chưa có máy ép cho: ${f.missing.map((x) => `${x.part === 'P/L' ? 'Phylon ' : ''}${esc(x.model)} ${fmt(x.target)}`).join(', ')}.` : ''}</p>
      ${f.changes.length ? `<div class="table-wrap" style="box-shadow:none"><table><thead><tr><th class="l">Line ép</th><th class="l">Vùng</th><th class="l">Model</th><th>Target</th></tr></thead><tbody>
      ${f.changes.map((c) => `<tr><td class="l">${c.part === 'P/L' ? 'Phylon ' : ''}${esc(c.line)}</td><td class="l">${esc(c.region)}</td><td class="l">${esc(c.model)}</td><td><span class="muted">${fmt(c.before)} →</span> <b>${fmt(c.after)}</b></td></tr>`).join('')}</tbody></table></div>` : ''}
      ${f.blocks.CMP?.length ? `<p class="small muted" style="margin-top:8px">CMP (tham khảo): ${f.blocks.CMP.map((x) => `${esc(x.model)} ${fmt(x.target)}`).join(', ')}.</p>` : ''}`;
    return `<h3>${esc(f.name)}</h3><p class="muted small">${f.kind === 'c2b' ? 'Sheet Capa-ASS / Capa-STT (C2B).' : 'File mẫu kế hoạch của app.'}</p>`;
  };
  return `<div class="panel table-panel" id="planLog"><div class="panel-hd"><h2>Kế hoạch đã đọc</h2><span>${L.files.length} file</span></div><div class="panel-body">${L.files.map(part).join('')}</div></div>`;
}

async function importSide(files, quiet = false) {
  busy(true, 'Đang đọc file data…'); await nextFrame();
  const log = { at: Date.now(), files: [], changes: [], unmatched: [] };
  try {
    for (const file of files) {
      const wb = await readWorkbook(file);
      const items = parseSideData(wb);
      if (!items.length) { log.files.push({ name: file.name, rows: 0 }); continue; }
      const { matches, unmatched } = matchSideData(S.master, items);
      const ch = applySideData(S.master, matches, { file: file.name, at: Date.now() });
      log.files.push({ name: file.name, rows: items.length, matched: matches.length });
      log.changes.push(...ch.map((c) => ({ ...c, file: file.name })));
      log.unmatched.push(...unmatched.map((u) => ({ ...u, file: file.name })));
    }
    S.sideLog = log;
    S.files = { ...(S.files || {}), side: { name: files.map((f) => f.name).join(', '), at: Date.now() } };
    save(); recompute(); render();
    const n = log.changes.length;
    if (quiet) return n ? `${n} khu từ file data rời${log.unmatched.length ? ` (${log.unmatched.length} dòng chưa có khu)` : ''}` : '';
    toast(n ? `Đã cập nhật ${n} khu từ file data.${log.unmatched.length ? ` ${log.unmatched.length} dòng chưa có khu.` : ''}` : 'Không thấy bảng tổng hợp nào trong file này.');
    $('#sideLog')?.scrollIntoView({ behavior: 'smooth', block: 'start' });
  } catch (e) { console.error(e); toast(e.message || 'Không đọc được file data.'); }
  finally { busy(false); }
}

/** PA files of a folder (or picked one by one): standards per model, process and target. */
const isExcel = (f) => /\.(xlsx|xlsm|xls)$/i.test(f.name) && !/^~\$/.test(f.name);
async function importPA(all, quiet = false) {
  const files = all.filter(isExcel);
  if (!files.length) { toast('Thư mục này không có file Excel nào.'); return; }
  const log = { at: Date.now(), folder: (all[0]?.webkitRelativePath || '').split('/')[0] || '', files: [], rows: [], changes: [] };
  try {
    let found = [];
    for (const [i, file] of files.entries()) {
      busy(true, `Đang đọc file PA ${i + 1}/${files.length}…`); await nextFrame();
      try {
        const mod = file.lastModified ? new Date(file.lastModified - new Date(file.lastModified).getTimezoneOffset() * 6e4).toISOString().slice(0, 10) : '';
        const rows = parsePA(await readWorkbook(file), file.webkitRelativePath || file.name, mod);
        found.push(...rows.map((r) => ({ ...r, path: file.webkitRelativePath || file.name })));
        log.files.push({ name: file.webkitRelativePath || file.name, n: rows.length });
      } catch (e) { console.error(e); log.files.push({ name: file.webkitRelativePath || file.name, n: 0, error: true }); }
    }
    found = dedupePA(found, S.master);
    log.changes = applyPA(S.master, found, log.at);
    log.rows = found.map(({ model, process, proc, target, direct, indirect, indirectParts, path, sheet, applied, kind, date, dateFrom, older }) => ({ model, process, proc, target, direct, indirect, indirectParts, path, sheet, applied, kind, date, dateFrom, older }));
    S.paLog = log;
    S.files = { ...(S.files || {}), pa: { name: log.folder || files.map((f) => f.name).join(', '), at: log.at } };
    save(); recompute(); render();
    const used = found.filter((r) => r.applied).length;
    if (quiet) return found.length ? `${found.length} tiêu chuẩn từ ${log.files.filter((f) => f.n).length} file PA` : '';
    toast(found.length ? `Đọc được ${found.length} tiêu chuẩn từ ${log.files.filter((f) => f.n).length}/${files.length} file. ${used} tiêu chuẩn may, ráp, stockfit đã ghi vào DTB CBD${log.changes.length ? ` (${log.changes.length} số thay đổi)` : ''}.` : 'Không thấy bảng Line Balancing hay CAPA nào trong các file này.');
    $('#paLog')?.scrollIntoView({ behavior: 'smooth', block: 'start' });
  } catch (e) { console.error(e); toast(e.message || 'Không đọc được file PA.'); }
  finally { busy(false); }
}
/** One box for PA files and loose data files: each file goes where its sheets say it belongs. */
async function importStd(all) {
  const files = all.filter(isExcel);
  if (!files.length) { toast('Không có file Excel nào.'); return; }
  const side = [], pa = [], proc = [];
  try {
    for (const [i, file] of files.entries()) {
      busy(true, `Đang xem file ${i + 1}/${files.length}…`); await nextFrame();
      try {
        const wb = await readWorkbook(file); wbCache.set(file, wb);
        if (parseSideData(wb).length) side.push(file);
        else { const t = parseProcessFile(wb); if (t) proc.push({ file, t }); else pa.push(file); }
      }
      catch (e) { console.error(e); pa.push(file); }
    }
    busy(false);
    const msgs = [];
    if (side.length) msgs.push(await importSide(side, true));
    if (proc.length) msgs.push(importProcess(proc));
    if (pa.length) msgs.push(await importPA(pa, true));
    const m = msgs.filter(Boolean);
    toast(m.length ? `Đã cập nhật: ${m.join('; ')}.` : 'Không thấy số người trong các file này.');
    $(proc.length ? '#procLog' : side.length && !pa.length ? '#sideLog' : '#paLog')?.scrollIntoView({ behavior: 'smooth', block: 'start' });
  } finally { wbCache.clear(); busy(false); }
}
/** Cycle-time tables of the central areas (buffing, insole) and the painting sheet: people from the plan of each model. */
function importProcess(list) {
  const ass = {};
  for (const m of (S.plans?.models || []).filter((m) => m.proc === 'ASS')) {
    const z = ((ass[m.plant] ||= {})[m.model] ||= {});
    for (const [d, v] of Object.entries(m.days)) z[d] = (z[d] || 0) + (v.p8 || 0) + (v.pOT || 0);
  }
  const log = { at: Date.now(), rows: [] };
  for (const { file, t } of list) for (const r of applyProcess(S.master, t, { ass, dept: S.deptPlans?.byModel || {} }, share)) log.rows.push({ ...r, file: file.name });
  // keep what earlier drops computed for other files
  const names = new Set(list.map((x) => x.file.name));
  log.rows.push(...(S.procLog?.rows || []).filter((r) => !names.has(r.file)));
  S.procLog = log;
  S.files = { ...(S.files || {}), proc: { name: list.map((x) => x.file.name).join(', '), at: log.at } };
  save(); recompute(); render();
  const n = log.rows.filter((r) => r.after).length;
  return n ? `${n} khu tập trung từ bảng chu kỳ` : '';
}
/* ---- files of step 4 in use, read from what is applied (so the list is always what the numbers come from) */
const baseName = (p) => String(p || '').split('/').pop();
function stdFiles() {
  const M = S.master; if (!M) return [];
  const map = new Map();
  const add = (kind, name, at) => {
    if (!name) return;
    const k = `${kind}|${name}`, x = map.get(k);
    if (!x) map.set(k, { kind, name, at: at || 0, n: 1 }); else { x.n++; x.at = Math.max(x.at, at || 0); }
  };
  for (const a of M.areas) if (a.source?.file) add('side', a.source.file, a.source.at);
  for (const f of S.sideLog?.files || []) if (!map.has(`side|${f.name}`)) { add('side', f.name, S.sideLog.at); map.get(`side|${f.name}`).n = 0; }
  for (const r of S.procLog?.rows || []) if (r.after && r.file) add('proc', r.file, S.procLog.at);
  // every file of the PA folder is listed, also the ones with no Assembly/Stitching/Stockfit standard (n = 0)
  for (const f of S.paLog?.files || []) { add('pa', f.name, S.paLog.at); map.get(`pa|${f.name}`).n = f.n || 0; }
  const ORD = { side: 0, proc: 1, pa: 2 };
  return [...map.values()].sort((x, y) => (!x.n - !y.n) || (ORD[x.kind] - ORD[y.kind]) || x.name.localeCompare(y.name, undefined, { numeric: true }));
}
let BASE = null;   // the master as the Capacity HQ file has it (before any step-4 file), to take numbers back to
async function baseMaster() {
  const key = S.templateKey || 'template';
  if (BASE?.key === key) return BASE.m;
  const f = await store.getFile(key).catch(() => null);
  if (!f?.bytes) throw new Error('Không thấy file Capacity HQ trên máy này để lấy lại số gốc. Hãy nhập lại file ở Bước 1.');
  const cap = parseCapacityFile(XLSXlib().read(f.bytes, { cellDates: false }));
  BASE = { key, m: buildMaster(cap), cap };
  return BASE.m;
}
const baseCap = async () => { await baseMaster(); return BASE.cap; };

/** Step 2: back to the HR sheet of the Capacity HQ file. */
async function removeHrFile() {
  if (!(await confirmDlg('Bỏ file này?', `Số người sẽ lấy lại từ sheet HR của file Capacity HQ (Bước 1). Muốn dùng lại thì thả file vào Bước 2.`, 'Bỏ file', true))) return;
  busy(true, 'Đang bỏ file…'); await nextFrame();
  try {
    const cap = await baseCap();
    S.hr = stripHr(cap.hrPivot); S.hrFromCapa = true;
    S.files = { ...(S.files || {}), hr: { name: `${S.files?.capa?.name || 'Capacity HQ'} (sheet ${cap.hrPivot?.sheet})`, at: Date.now() } };
    save(); recompute(); render();
    toast('Đã bỏ file HR: số người lấy từ file Capacity HQ.');
  } catch (e) { console.error(e); toast(e.message || 'Không bỏ được file này.'); }
  finally { busy(false); }
}
/** Step 3: takes one plan file out; what it set goes back to the Capacity HQ file (plans of its Capa C2B sheets, press targets). */
async function removePlanFile(name) {
  const f = (S.planLog?.files || []).find((x) => x.name === name);
  if (!f) return;
  if (!(await confirmDlg('Bỏ file này?', `Kế hoạch lấy từ "${name}" sẽ trở về kế hoạch của file Capacity HQ (Bước 1). Muốn dùng lại thì thả file vào Bước 3.`, 'Bỏ file', true))) return;
  busy(true, 'Đang bỏ file…'); await nextFrame();
  try {
    const cap = await baseCap(), B = BASE.m, M = S.master;
    if (f.kind === 'd') {
      for (const key of ['cycle', 'phylon']) (M[key] || []).forEach((c, i) => {
        const b = (B[key] || []).find((x) => (c.row && x.row === c.row)) || B[key]?.[i];
        if (b && b.model === c.model) c.target = b.target;
      });
    } else if (f.kind === 'nb') {
      for (const [ym, x] of Object.entries(S.monthPlans || {})) if (x.deptPlans?.file === name) delete S.monthPlans[ym];
      const mine = S.deptPlans?.file === name;
      if (mine) {
        delete S.deptPlans;
        const left = Object.keys(S.monthPlans || {}).sort();
        if (left.length) { S.plans = S.monthPlans[left[0]].plans; S.deptPlans = S.monthPlans[left[0]].deptPlans; }
        else { S.plans = cap.plans; S.plansFromCapa = true; S.planFiles = []; }
      }
    } else {
      const pf = (S.planFiles || []).find((x) => x.name === name);
      const keys = new Set(pf?.pairs || []);
      S.plans = { ...S.plans, models: [...(S.plans?.models || []).filter((m) => !keys.has(`${m.plant}|${m.proc}`)), ...(cap.plans?.models || []).filter((m) => keys.has(`${m.plant}|${m.proc}`))] };
      S.planFiles = (S.planFiles || []).filter((x) => x.name !== name);
    }
    S.planLog.files = S.planLog.files.filter((x) => x.name !== name);
    if (!S.planLog.files.length) delete S.planLog;
    const names = (S.planLog?.files || []).map((x) => x.name);
    S.files = { ...(S.files || {}), plan: names.length ? { name: names.join(', '), at: Date.now() } : { name: `${S.files?.capa?.name || 'Capacity HQ'} (sheet Capa C2B)`, at: Date.now() } };
    if (!names.length) S.plansFromCapa = true;
    save(); recompute(); render();
    toast(`Đã bỏ ${name}.`);
  } catch (e) { console.error(e); toast(e.message || 'Không bỏ được file này.'); }
  finally { busy(false); }
}
/** One row of a step's file list: name, facts, and a remove button when the file can be taken out. */
const fileRow = (name, meta, del) => `<li><b title="${esc(name)}">${esc(name)}</b><span class="small muted">${meta}</span>${del ? `<button class="ic-btn danger" ${del} title="Bỏ ${esc(name)}" aria-label="Bỏ ${esc(name)}">${icon('trash')}</button>` : ''}</li>`;
const fileList = (rows) => (rows.length ? `<div class="std-list mini"><ul>${rows.join('')}</ul></div>` : '');
/** Takes one step-4 file out: the areas / standards it set go back to the numbers of the Capacity HQ file. */
async function removeStdFile(kind, name) {
  const short = baseName(name);
  if (!(await confirmDlg('Bỏ file này?', `Các số lấy từ "${short}" sẽ trở về số của file Capacity HQ (Bước 1). Muốn dùng lại thì thả file vào Bước 4.`, 'Bỏ file', true))) return;
  busy(true, 'Đang bỏ file…'); await nextFrame();
  try {
    const B = await baseMaster(), M = S.master;
    const FIELDS = ['plan', 'design', 'running', 'leanD', 'leanI'];
    const backArea = (a) => {
      const b = B.areas.find((x) => x.id === a.id);
      for (const k of FIELDS) a.manual[k] = b ? b.manual[k] ?? null : null;
      for (const l of M.stockfitLines || []) {
        if (l.area.trim() !== a.name.trim()) continue;
        const bl = (B.stockfitLines || []).find((x) => x.area.trim() === l.area.trim() && x.label === l.label);
        if (bl) for (const k of ['leanD', 'leanI', 'plan8', 'planOT']) l[k] = bl[k];
      }
    };
    let n = 0;
    if (kind === 'side') {
      for (const a of M.areas) if (a.source?.file === name) { backArea(a); delete a.source; n++; }
      if (S.sideLog) {
        S.sideLog.files = S.sideLog.files.filter((f) => f.name !== name);
        S.sideLog.changes = S.sideLog.changes.filter((c) => c.file !== name);
        S.sideLog.unmatched = S.sideLog.unmatched.filter((u) => u.file !== name);
        if (!S.sideLog.files.length) delete S.sideLog;
      }
    } else if (kind === 'proc') {
      const ids = new Set((S.procLog?.rows || []).filter((r) => r.file === name && r.area).map((r) => r.area));
      for (const a of M.areas) if (ids.has(a.id)) { backArea(a); n++; }
      S.procLog.rows = S.procLog.rows.filter((r) => r.file !== name);
      if (!S.procLog.rows.length) delete S.procLog;
    } else if (kind === 'pa') {
      // the standards this file wrote: its rows marked as used (the newest copy of each model / process / target)
      const keys = new Set((S.paLog?.rows || []).filter((r) => r.path === name && r.applied && r.proc).map((r) => `${r.model.trim().toUpperCase()}|${r.proc}|${r.target}`));
      for (const m of M.cbd || []) for (const [proc, lvs] of Object.entries(m.pa || {})) for (const [lv, x] of Object.entries(lvs || {})) if (x?.file === name) keys.add(`${m.model.trim().toUpperCase()}|${proc}|${lv}`);
      for (const k of keys) {
        const [model, proc, lv] = k.split('|');
        const m = (M.cbd || []).find((y) => y.model.trim().toUpperCase() === model);
        if (!m) continue;
        const b = (B.cbd || []).find((y) => y.model.trim().toUpperCase() === model);
        const bd = b?.std?.[proc]?.[lv], bi = b?.ind?.[proc]?.[lv];
        if (bd === undefined || bd === null) delete m.std[proc]?.[lv]; else (m.std[proc] ||= {})[lv] = bd;
        if (m.ind?.[proc]) { if (bi === undefined || bi === null) delete m.ind[proc][lv]; else m.ind[proc][lv] = bi; }
        if (m.pa?.[proc]) delete m.pa[proc][lv];
        n++;
      }
      M.cbd = (M.cbd || []).filter((m) => m.category !== 'PA' || Object.values(m.std || {}).some((o) => Object.keys(o || {}).length));
      if (S.paLog) {
        S.paLog.rows = S.paLog.rows.filter((r) => r.path !== name);
        S.paLog.files = S.paLog.files.filter((f) => f.name !== name);
        S.paLog.changes = S.paLog.changes.filter((c) => S.paLog.rows.some((r) => r.applied && r.model.toUpperCase() === c.model.toUpperCase() && r.proc === c.proc && String(r.target) === c.level));
        if (!S.paLog.rows.length) delete S.paLog;
      }
    }
    save(); recompute(); render();
    toast(`Đã bỏ ${short}: ${n} ${kind === 'pa' ? 'tiêu chuẩn' : 'khu'} trở về số của file Capacity HQ.`);
  } catch (e) { console.error(e); toast(e.message || 'Không bỏ được file này.'); }
  finally { busy(false); }
}
function stdListView() {
  const list = stdFiles();
  if (!list.length) return '';
  const KIND = { side: 'Data rời', proc: 'Bảng chu kỳ', pa: 'File PA' };
  // why a file gives no number: the known kinds say where those numbers come from instead
  const why = (f) => {
    const n = baseName(f.name);
    if (/capa[\s_-]*(ass|stt)/i.test(n)) return 'Không dùng: file Capa C2B cũ, kế hoạch xưởng này đã lấy từ file kế hoạch NB ở Bước 3';
    if (/\bSTF\b|stockfit/i.test(n)) return 'Không dùng: Washing, UV, 1st Stockfit lấy từ sheet 제조준비 Stockfit của file Capacity HQ';
    if (/outsole|phylon/i.test(n)) return 'Không dùng: Outsole, Phylon lấy từ Plan D và file Capacity HQ';
    return f.kind === 'pa' ? 'Không dùng: không có tiêu chuẩn Ráp, May, Dán' : 'Không dùng: không khớp khu nào';
  };
  const count = (f) => (!f.n ? why(f) : f.kind === 'pa' ? `${f.n} tiêu chuẩn` : `${f.n} khu`);
  const used = list.filter((f) => f.n).length;
  return `<div class="std-list" role="list" aria-label="File đã nhập">
    <p class="small muted">${used === list.length ? `${list.length} file đang dùng.` : `${list.length} file đã nhập, ${used} file đang dùng; ${list.length - used} file app đọc nhưng không có số để dùng (ở cuối danh sách).`} Thả thêm file để thêm hoặc thay bản cũ cùng tên.</p>
    <ul>${list.map((f) => `<li role="listitem"${f.n ? '' : ' class="unused"'}><span class="k">${KIND[f.kind]}</span><b title="${esc(f.name)}">${esc(baseName(f.name))}</b><span class="small muted">${count(f)}${f.at ? ` · ${new Date(f.at).toLocaleDateString(LOCALE)}` : ''}</span><button class="ic-btn danger" data-act="del-std" data-kind="${f.kind}" data-file="${esc(f.name)}" title="Bỏ ${esc(baseName(f.name))}" aria-label="Bỏ ${esc(baseName(f.name))}">${icon('trash')}</button></li>`).join('')}</ul>
  </div>`;
}
function pickFolder() {
  return new Promise((res) => {
    const inp = Object.assign(document.createElement('input'), { type: 'file', multiple: true });
    inp.webkitdirectory = true; inp.style.display = 'none';
    inp.addEventListener('change', () => { res([...inp.files]); inp.remove(); }, { once: true });
    inp.addEventListener('cancel', () => { res([]); inp.remove(); }, { once: true });
    document.body.append(inp); inp.click();
  });
}
/** Files of a dropped folder, subfolders included. */
async function droppedFiles(dt) {
  const entries = [...(dt.items || [])].map((i) => i.webkitGetAsEntry?.()).filter(Boolean);
  if (!entries.some((e) => e.isDirectory)) return [...dt.files];
  const out = [];
  const walk = async (e, dir) => {
    if (e.isFile) { const f = await new Promise((r, j) => e.file(r, j)); Object.defineProperty(f, 'webkitRelativePath', { value: `${dir}${f.name}` }); out.push(f); return; }
    const rd = e.createReader();
    for (;;) { const batch = await new Promise((r, j) => rd.readEntries(r, j)); if (!batch.length) break; for (const x of batch) await walk(x, `${dir}${e.name}/`); }
  };
  for (const e of entries) await walk(e, '');
  return out;
}

/* ------------------------------------------------------------------ saved calculations (each month, as many times as needed) */
const pickTotals = (r) => ({ design: r.design, running: r.running, plan: r.plan, leanD: r.leanD, leanI: r.leanI, leanT: r.leanT, curD: r.curD, curI: r.curI, curT: r.curT, diffD: r.diffD, diffI: r.diffI, diffT: r.diffT, pphLean: r.pphLean, pphCur: r.pphCur });
function summaryOf(out) {
  return {
    total: pickTotals(out.total),
    plants: out.plants.map((p) => ({ plant: p.plant, ...pickTotals(p) })),
    groups: out.groups.map((g) => ({ plant: g.plant, group: g.group, ...pickTotals(g) })),
  };
}
const workState = () => Object.fromEntries(WORK_KEYS.filter((k) => S[k] !== undefined).map((k) => [k, S[k]]));
const monthKey = (m) => { const [mm, yy] = String(m).split('/'); return Number(yy) * 12 + Number(mm) || 0; };
const byMonth = () => {
  const g = new Map();
  for (const v of VERS) (g.get(v.month) || g.set(v.month, []).get(v.month)).push(v);
  return [...g.entries()].sort((a, b) => monthKey(b[0]) - monthKey(a[0])).map(([month, list]) => ({ month, list: list.sort((a, b) => b.n - a.n) }));
};
/** Every saved calculation is a closed one; a month is represented by its latest (plans change, IE recalculates). */
const monthPick = (list) => list.slice().sort((a, b) => b.savedAt - a.savedAt)[0];

async function refreshVersions() {
  try { VERS = (await store.listVersions()).sort((a, b) => b.savedAt - a.savedAt); } catch { VERS = []; }
}

/** A new capacity run: every step empty. Unsaved work is first kept as a run in History, so nothing is lost. */
async function newRun() {
  const had = !!S.master;
  if (!(await confirmDlg('Tạo lần tính mới?', `Dữ liệu đang làm (file Capacity HQ, nhân sự, kế hoạch, file PA và data rời) sẽ được xoá để nhập lại từ đầu.${had && S.dirty ? ' Phần chưa lưu sẽ được tự lưu thành một lần tính trong Lịch sử trước khi xoá.' : ''} Các lần tính đã lưu vẫn ở Lịch sử.`, 'Tạo mới', true))) return;
  busy(true, 'Đang tạo lần tính mới…'); await nextFrame();
  try {
    let kept = '';
    if (had && S.dirty) { const r = await saveVersion({ note: 'Tự lưu trước khi tạo lần tính mới', auto: true }); kept = ` Dữ liệu cũ đã lưu thành Lần ${r.n} của tháng ${r.month}.`; }
    for (const k of [...WORK_KEYS, 'afterImport', 'dirty', 'current']) delete S[k];
    Object.assign(ui, { week: 0, day: '', ov: null, plant: 'A', open: new Set(), hrSearch: '', detailSearch: '' });
    BASE = null;
    save({ clean: true }); recompute();
    go('import');
    toast(`Đã tạo lần tính mới: mọi bước đang trống.${kept}`);
  } catch (e) { console.error(e); toast(e.message || 'Không tạo được lần tính mới.'); }
  finally { busy(false); }
}
async function saveVersion({ month, note = '', auto = false } = {}) {
  month ||= monthOf() || '';
  const n = Math.max(0, ...VERS.filter((v) => v.month === month).map((v) => v.n)) + 1;
  const row = await store.addVersion({ month, n, savedAt: Date.now(), note, auto, files: { hr: S.files?.hr?.name || '', plan: S.files?.plan?.name || '', side: S.files?.side?.name || '' }, ...summaryOf(ui.week || ui.day ? compute(S.master, { hr: S.hr, plans: S.plans, areaDays: S.deptPlans?.areaDays, week: monthSpan(month) }) : OUT) }, workState());
  S.current = { id: row.id, month, n, savedAt: row.savedAt };
  save({ clean: true });
  await refreshVersions();
  return row;
}

async function askSaveVersion() {
  const d = $('#dlg');
  const m = monthOf();
  const iso = m ? `${m.slice(3)}-${m.slice(0, 2)}` : '';
  const nNext = (mm) => Math.max(0, ...VERS.filter((v) => v.month === mm).map((v) => v.n)) + 1;
  d.innerHTML = `<form method="dialog" id="saveForm">
    <h2>Lưu lần tính</h2>
    <p>Lưu toàn bộ dữ liệu đang làm (danh mục, cách gán, số người, kế hoạch) để sau này mở lại hoặc xuất lại đúng như bây giờ. Các lần lưu trước không bị thay.</p>
    <label class="field"><span>Tháng</span><input class="input" type="month" name="month" value="${iso}" required /></label>
    <p class="small muted" id="nHint" style="margin:6px 0 12px"></p>
    <label class="field"><span>Ghi chú <span class="muted">(không bắt buộc)</span></span><input class="input" name="note" maxlength="120" placeholder="Ví dụ: HR ngày 18/11, KH bản 2" /></label>
    <div class="row" style="margin-top:16px"><button class="btn" value="no" type="button" data-close>Huỷ</button><button class="btn primary" value="yes">${icon('save')}Lưu</button></div>
  </form>`;
  const f = $('#saveForm', d);
  const toMonth = (v) => (v ? `${v.slice(5, 7)}/${v.slice(0, 4)}` : '');
  const hint = () => { const mm = toMonth(f.month.value); $('#nHint', d).textContent = mm ? `Sẽ lưu thành Lần ${nNext(mm)} của tháng ${mm}.` : ''; };
  f.month.addEventListener('input', hint); hint();
  return new Promise((res) => {
    $('[data-close]', d).addEventListener('click', () => { d.close(); res(false); });
    d.addEventListener('cancel', () => res(false), { once: true });
    f.addEventListener('submit', async (e) => {
      e.preventDefault();
      const month = toMonth(f.month.value);
      if (!month) return;
      d.close();
      try { const r = await saveVersion({ month, note: f.note.value.trim() }); render(); toast(`Đã lưu Lần ${r.n} của tháng ${month}.`); res(true); }
      catch (err) { console.error(err); toast(err.message || 'Không lưu được.'); res(false); }
    });
    d.showModal();
    f.note.focus();
  });
}

async function openVersion(id) {
  const v = VERS.find((x) => x.id === id);
  const st = await store.getState(id);
  if (!st) { toast('Lần tính này chỉ có số tổng, không mở lại được.'); return; }
  if (S.dirty && S.master && !(await confirmDlg(`Mở tháng ${v.month} · Lần ${v.n}?`, 'Dữ liệu đang làm có thay đổi chưa lưu. Nếu mở, các thay đổi đó sẽ mất. Muốn giữ, hãy bấm Huỷ rồi Lưu lần tính trước.', 'Mở, bỏ thay đổi'))) return;
  S = { ...st, current: { id, month: v.month, n: v.n, savedAt: v.savedAt } };
  ui.ov = null; save({ clean: true }); recompute(); go('overview');
  toast(`Đang mở tháng ${v.month} · Lần ${v.n}.`);
}

async function exportVersion(id) {
  const v = VERS.find((x) => x.id === id);
  const st = await store.getState(id);
  if (!st) { toast('Lần tính này chỉ có số tổng, không xuất lại được.'); return; }
  const w = ui.tab === 'overview' ? weekOf(v.month) : monthSpan(v.month);
  const out = compute(st.master, { hr: st.hr, plans: st.plans, areaDays: st.deptPlans?.areaDays, week: w });
  await exportWith(st, out, v.month, exportName(v.month, w, v.n), '', w);
}

/**
 * Data imported before the app read the PHYLON block of Cycle OS-Phy: that block (and the sheet row of each outsole
 * press, used when the export writes the targets) is read once from the Capacity HQ file kept in this browser.
 */
async function migrateMaster() {
  const M = S.master;
  if (!M || M.phylonMigrated || (M.phylon && M.cycle?.every((c) => c.row))) return;
  const f = await store.getFile(S.templateKey || 'template').catch(() => null);
  if (!f?.bytes) return;
  try {
    const wb = XLSXlib().read(f.bytes, { cellDates: false });
    const cap = parseCapacityFile(wb);
    // sheet row of each outsole press: same line, region and model (in order), so presses edited on the app still find theirs
    const used = new Set();
    for (const c of M.cycle || []) {
      if (c.row) continue;
      const k = cap.cycle.rows.findIndex((r, i) => !used.has(i) && r.line === c.line && r.region === c.region && r.model === c.model);
      if (k >= 0) { used.add(k); c.row = cap.cycle.rows[k].row; }
    }
    if (!M.phylon) {
      const ph = parsePhylonCycle(wb);
      M.phylon = ph.rows; M.phylonTargetCol = ph.targetCol ?? null;
      M.config.plShiftSeconds ??= ph.params?.shiftSeconds ?? 27000; M.config.plRunFactor ??= ph.params?.runFactor ?? 0.95;
      const first = M.osLines.find((l) => l.part === 'P/L')?.section;
      for (const l of M.osLines) if (l.part === 'P/L' && l.section === first && /^P\/L$/i.test(l.section) && /^\d+\s*-/.test(l.label)) l.fromPhylon = true;
    }
    M.phylonMigrated = 1;
    save({ clean: !S.dirty }); recompute(); render();
  } catch (e) { console.error(e); }
}

/** Data imported before the app kept the rows of the 기타인원 sheet: read them once from the Capacity HQ file kept in this browser. */
async function migrateOthers() {
  const M = S.master;
  if (!M || (M.others && M.othersV === OTHERS_V)) return;
  const f = await store.getFile(S.templateKey || 'template').catch(() => null);
  if (!f?.bytes) return;
  try {
    const cap = parseCapacityFile(XLSXlib().read(f.bytes, { cellDates: false, cellFormula: true }));
    const old = new Map((M.others || []).map((o) => [o.key, `${o.side}${o.row}`]));
    M.others = otherRows(M, cap);
    M.othersV = OTHERS_V;
    // a group already sent through a row keeps that row (same place on the sheet) under the row's corrected code
    const bySpot = new Map(M.others.map((o) => [`${o.side}${o.row}`, o]));
    for (const t of Object.values(M.hrMap || {})) {
      if (!t.other) continue;
      const o = bySpot.get(old.get(t.other));
      if (o) t.other = o.key; else { delete t.other; delete t.typed; }
    }
    tagOthers(M, cap);
    save({ clean: !S.dirty });
  } catch (e) { console.error(e); }
}

/** Old "chốt tháng" rows (totals only) become calculations once. */
async function migrateHistory() {
  if (!S.history?.length) return;
  for (const h of S.history) {
    if (VERS.some((v) => v.month === h.month && v.savedAt === h.savedAt)) continue;
    await store.addVersion({ month: h.month, n: 1, savedAt: h.savedAt, note: 'Chốt trước đây (chỉ có số tổng)', legacy: true, files: h.files || {}, total: h.total, plants: h.plants || [], groups: h.groups || [] }, null);
  }
  delete S.history;
  save({ clean: !S.dirty });
  await refreshVersions();
}

/** Formula slips found in the old file: a cell whose formula differs from the rest of its column. */
function findFileIssues(wb, cap) {
  const out = [];
  for (const { name, ws } of findSheets(wb, /lasting-may|제조준비 stockfit/i)) {
    const rows = grid(ws);
    const width = Math.min(Math.max(...rows.slice(0, 40).map((r) => (r || []).length)), 40);
    for (const x of columnOutliers((c, row) => formula(ws, row - 1, c) || null, width)) {
      const cell = XLSXlib().utils.encode_cell({ r: x.row - 1, c: x.c });
      out.push({ sheet: name, cell, bad: x.bad, common: x.common.replace(/\{r\}/g, 'n') });
    }
    if (/제조준비 stockfit/i.test(name)) {   // AB = Y − S (people now − Lean); some rows take AL (a text key)
      const bad = rows.map((_, r) => r).filter((r) => new RegExp(`\\bAL${r + 1}-S${r + 1}\\b`).test(formula(ws, r, 27) || ''));
      if (bad.length) out.push({ sheet: name, cell: `AB${bad[0] + 1}${bad.length > 1 ? `:AB${bad.at(-1) + 1}` : ''}`, bad: formula(ws, bad[0], 27), common: 'IFERROR(IF(Yn-Sn=0,"",Yn-Sn),"")' });
    }
    let refs = 0;
    for (const k of Object.keys(ws)) if (k[0] !== '!' && ws[k].t === 'e') refs++;
    if (refs) out.push({ sheet: name, cell: '', text: `${refs} ô đang báo lỗi (#REF!, #VALUE!, #N/A…)` });
  }
  for (const [area, o] of Object.entries(cap.stockfit.totals || {})) {
    out.push({ sheet: '제조준비 Stockfit', cell: '', text: `Dòng tổng "${area}" không cộng các line (Capa ${fmt(o.design)}, KH ${fmt(o.plan)}): app giữ nguyên con số này.` });
  }
  return out.slice(0, 40);
}

/* ------------------------------------------------------------------ chrome */
const TABS = [
  // id, title, icon, short label for the phone tab bar
  ['overview', 'Tổng quan', 'chart', 'Tổng quan'],
  ['detail', 'Chi tiết khu vực', 'list', 'Chi tiết'],
  ['import', 'Nhập dữ liệu', 'upload', 'Nhập'],
  ['hr', 'Gán nhân sự', 'users', 'Gán NS'],
  ['master', 'Danh mục', 'sliders', 'Danh mục'],
  ['checks', 'Kiểm tra', 'shield', 'Kiểm tra'],
  ['history', 'Lịch sử', 'clock', 'Lịch sử'],
];
const CREATE_ONLY = true; // Temporary single-screen workflow. Keep saved runs intact.
const TOP = ['import', 'overview', 'detail'];
const BAR = ['overview', 'detail', 'import', 'history'];   // phones: these four + "Thêm"
function go(tab) {
  ui.tab = CREATE_ONLY ? 'create' : tab;
  history.replaceState(null, '', `#${ui.tab}`);
  render();
  $('#main').focus({ preventScroll: true });
  window.scrollTo({ top: 0 });
}

/* light / dark, same switch and rule as WeWork */
const darkMQ = matchMedia('(prefers-color-scheme: dark)');
const themeNow = () => { try { return localStorage.getItem('chq-theme'); } catch { return null; } };
function applyTheme() {
  const cur = themeNow() || (darkMQ.matches ? 'dark' : 'light');
  document.documentElement.dataset.mode = cur;
  document.querySelectorAll('[data-theme-sw]').forEach((b) => b.setAttribute('aria-pressed', String(b.dataset.themeSw === cur)));
  const tb = $('#themeBtn');
  if (tb) {
    tb.innerHTML = icon(cur === 'dark' ? 'sun' : 'moon');
    tb.title = cur === 'dark' ? 'Chuyển sang sáng' : 'Chuyển sang tối';
    tb.setAttribute('aria-label', tb.title);
  }
}
darkMQ.addEventListener?.('change', applyTheme);
const themeSwitch = () => `<button type="button" data-theme-sw="light" aria-pressed="false">${icon('sun')}<span>Sáng</span></button><button type="button" data-theme-sw="dark" aria-pressed="false">${icon('moon')}<span>Tối</span></button><i aria-hidden="true"></i>`;
document.addEventListener('click', (e) => {
  if (e.target.closest('#themeBtn')) {
    const next = document.documentElement.dataset.mode === 'dark' ? 'light' : 'dark';
    try { localStorage.setItem('chq-theme', next); } catch {}
    applyTheme();
    return;
  }
  const b = e.target.closest('[data-theme-sw]'); if (!b) return;
  try { localStorage.setItem('chq-theme', b.dataset.themeSw); } catch {}
  applyTheme();
});

function navItem([id, label, ic], { badge = 0 } = {}) {
  return `<a href="#${id}" data-tab="${id}" data-nav="${id}" ${ui.tab === id ? 'aria-current="page"' : ''}>${icon(ic)}<span>${label}</span>${badge ? `<span class="badge" aria-label="${badge} nhóm chưa gán">${badge}</span>` : ''}</a>`;
}
function renderChrome() {
  if (CREATE_ONLY) {
    document.documentElement.dataset.view = 'create';
    $('#nav').innerHTML = $('#tabbar').innerHTML = navItem(['create', 'Tạo Capacity', 'upload']);
    $('#vtitle').textContent = 'Tạo Capacity';
    $('#sub').textContent = monthly.plan?.month || 'Vietnam Samho';
    document.title = 'Capacity Analysis: Vietnam Samho';
    applyTheme();
    return;
  }
  const un = OUT?.checks.unassigned.length || 0;
  const tab = TABS.find(([id]) => id === ui.tab) || TABS[0];
  document.documentElement.dataset.view = tab[0];
  $('#nav').innerHTML = TOP.map(id => navItem(TABS.find(t => t[0] === id))).join('')
    + `<button type="button" data-nav="more" data-act="more" aria-haspopup="dialog" aria-controls="dlg" ${TOP.includes(ui.tab) ? '' : 'aria-current="page"'}>${icon('more')}<span>Thêm</span>${un ? `<span class="badge" aria-label="${un} nhóm chưa gán">${un}</span>` : ''}</button>`;
  const inMore = !BAR.includes(ui.tab);
  $('#tabbar').innerHTML = BAR.map((id) => { const t = TABS.find((x) => x[0] === id); return navItem([t[0], t[3], t[2]], { short: true }); }).join('')
    + `<button type="button" data-nav="more" data-act="more" ${inMore ? 'aria-current="page"' : ''} aria-label="Thêm${un ? `, ${un} nhóm chưa gán` : ''}">${icon('more')}<span class="t">${inMore ? tab[3] : 'Thêm'}</span>${un ? `<span class="badge" aria-hidden="true">${un}</span>` : ''}</button>`;
  $('#vtitle').textContent = tab[1];
  document.title = `${tab[1]}: Capacity Analysis`;
  const m = monthOf();
  const cur = S.current;
  const where = cur ? ` · Lần ${cur.n}${cur.month !== m ? ` (${cur.month})` : ''}` : '';
  $('#sub').textContent = `${m ? `Tháng ${m}${periodOf(m)?.day ? ` · ${dm(periodOf(m).day)}` : ui.week && weekOf(m) ? ` · ${weekLabel(weekOf(m))}` : ''}` : 'Vietnam Samho'}${S.master ? `${where}${S.dirty || !cur ? ' · chưa lưu' : ''}` : ''}`;
  $('#topActions').innerHTML = S.master ? `<button class="ic-btn bordered" id="btnSave" title="Lưu lần tính" aria-label="Lưu lần tính">${icon('save')}</button><button class="btn primary" id="btnExport" title="Xuất Excel" aria-label="Xuất Excel">${icon('download')}<span class="lbl">Xuất Excel</span></button>` : '';
  $('#btnExport')?.addEventListener('click', exportExcel);
  $('#btnSave')?.addEventListener('click', askSaveVersion);
  applyTheme();
}
function moreSheet(visible = BAR) {
  const d = $('#dlg');
  const un = OUT?.checks.unassigned.length || 0;
  d.innerHTML = `<h2>Thêm</h2>
    <div class="nav sheet-list">${TABS.filter(([id]) => !visible.includes(id)).map((t) => navItem(t, { badge: t[0] === 'hr' ? un : 0 })).join('')}
      <a href="huong-dan.html" data-nav="guide">${icon('book')}<span>Hướng dẫn sử dụng</span></a></div>
    <div class="theme-sw" role="group" aria-label="Giao diện">${themeSwitch()}</div>
    <div class="lang-sw" role="group" aria-label="Ngôn ngữ">${langSwitch()}</div>
    <div class="row" style="margin-top:14px"><button class="btn" value="close" type="button">Đóng</button></div>`;
  applyTheme();
  d.querySelector('[value=close]').addEventListener('click', () => d.close());
  d.querySelectorAll('[data-tab]').forEach((a) => a.addEventListener('click', () => d.close()));
  d.showModal();
}
function monthOf() {
  if (/^\d{4}-\d{2}$/.test(S.deptPlans?.month || '')) return `${S.deptPlans.month.slice(5)}/${S.deptPlans.month.slice(0, 4)}`;
  const d = S.plans?.models?.[0] && Object.keys(S.plans.models.find((m) => Object.keys(m.days).length)?.days || {})[0];
  if (d && /^\d{4}-\d{2}/.test(d)) return `${d.slice(5, 7)}/${d.slice(0, 4)}`;
  if (S.master?.month) return `${S.master.month.slice(5)}/${S.master.month.slice(0, 4)}`;
  return '';
}
/* Months of the plan file: each month keeps its own plans; HR, danh mục and the data files are shared by all months. */
/** Months shown side by side: the last 12 (across the new year), written Tháng 12/2026 when they span two years. */
const monthBtns = (months, month) => {
  const xs = months.slice(-12);
  const two = new Set(xs.map((m) => m.slice(3))).size > 1;
  return xs.map((m) => `<button data-ovmonth="${m}" aria-pressed="${m === month}">Tháng ${Number(m.slice(0, 2))}${two ? `/${m.slice(3)}` : ''}</button>`).join('');
};
const ymOf = (m) => (m ? `${m.slice(3)}-${m.slice(0, 2)}` : '');
const mOfYm = (ym) => `${ym.slice(5)}/${ym.slice(0, 4)}`;
function stashMonth() {
  const ym = S?.plans && ymOf(monthOf());
  if (ym) (S.monthPlans ||= {})[ym] = { plans: S.plans, deptPlans: S.deptPlans || null };
}
/** Months that have a plan in the working data, 'MM/YYYY'. */
const workMonths = () => (S.master ? Object.keys(S.monthPlans || {}).sort().map(mOfYm) : []);
/** Work on another month of the plan: same HR and danh mục, that month's plans. */
function switchMonth(m) {
  const e = S.monthPlans?.[ymOf(m)];
  if (!e || m === monthOf()) return false;
  stashMonth();
  S.plans = e.plans; S.deptPlans = e.deptPlans;
  if (S.current && S.current.month !== m) delete S.current;
  ui.week = 0; ui.day = '';
  save(); recompute();
  return true;
}
function loadScript(src) {
  return new Promise((res, rej) => { const el = Object.assign(document.createElement('script'), { src, onload: res, onerror: () => rej(new Error('Không tải được thư viện Excel. Kiểm tra mạng rồi thử lại.')) }); document.head.append(el); });
}

/** Name of the downloaded file: Capacity HQ_tháng 12-2026_tuần 2_lần 7.xlsx (no week part for the whole month). */
const exportName = (m, w, n) => ['Capacity HQ', m && `tháng ${m.replace('/', '-')}`, w?.n && `tuần ${w.n}`, n && `lần ${n}`].filter(Boolean).join('_') + '.xlsx';
async function exportExcel() {
  // every file that leaves the app can be found again: unsaved work is saved as a new calculation first
  let note = '';
  if (S.dirty || !S.current) {
    try { const r = await saveVersion({ note: 'Tự lưu khi xuất Excel', auto: true }); note = ` Đã lưu thành Lần ${r.n} của tháng ${r.month}.`; renderChrome(); }
    catch (e) { console.error(e); note = ' (Chưa lưu được lần tính.)'; }
  }
  const m = S.current?.month || monthOf();
  const w = weekOf(m);
  const out = ui.day ? compute(S.master, { hr: S.hr, plans: S.plans, areaDays: S.deptPlans?.areaDays, week: w }) : OUT;
  await exportWith(S, out, m, exportName(m, w, S.current?.n), note, w);
  if (ui.tab === 'history') render();
}

/** Date written in a file name (HR 25.11.xlsx, HR_AnGiang 25-11…), else the day it was imported. */
function dateOfFile(f, month) {
  // "(261216) HR classification…": YYMMDD in brackets, the way HR names its files
  const ymd = /\((\d{2})(\d{2})(\d{2})\)/.exec(f?.name || '');
  if (ymd && Number(ymd[2]) >= 1 && Number(ymd[2]) <= 12 && Number(ymd[3]) >= 1 && Number(ymd[3]) <= 31) return new Date(2000 + Number(ymd[1]), Number(ymd[2]) - 1, Number(ymd[3]), 8);
  const m = /(?:^|[^\d])(\d{1,2})[.\-_/](\d{1,2})(?:[.\-_/](\d{2,4}))?(?!\d)/.exec(f?.name || '');
  if (m && Number(m[1]) <= 31 && Number(m[2]) <= 12) {
    const y = m[3] ? (m[3].length === 2 ? 2000 + Number(m[3]) : Number(m[3])) : Number(String(month || '').slice(0, 4)) || new Date(f.at || Date.now()).getFullYear();
    return new Date(y, Number(m[2]) - 1, Number(m[1]), 8);
  }
  return f?.at ? new Date(f.at) : null;
}

async function exportWith(st, out, m, name, note = '', week = null) {
  const tpl = await store.getFile(st.templateKey || 'template').catch(() => null)
    || await store.getFile('template').catch(() => null);
  const month = m ? `${m.slice(3)}-${m.slice(0, 2)}` : st.master.month;
  if (tpl && st.master.areas.some((a) => a.sheetRow)) {
    busy(true, 'Đang tạo file Capacity HQ đầy đủ…'); await nextFrame();
    try {
      if (!window.JSZip) await loadScript('vendor/jszip.min.js');
      // newest plan file first for each plant / process
      const plans = [];
      for (const f of st.plansFromCapa === false ? st.planFiles || [] : []) {
        const file = await store.getFile(f.key).catch(() => null);
        if (!file) continue;
        const wb = XLSXlib().read(file.bytes, { cellDates: false, cellFormula: true });
        for (const k of f.pairs) { const [plant, proc] = k.split('|'); if (!plans.some((p) => p.plant === plant && p.proc === proc)) plans.push({ wb, plant, proc }); }
      }
      const newHr = st.hrFromCapa === false && st.hr?.rows?.length ? st.hr : null;
      const hrDate = newHr ? dateOfFile(st.files?.hr, month) : null;
      // plan from the planning files (not Capa C2B sheets): the calculation sheets keep the old month, 표지 gets values
      const covered = new Set(plans.map((p) => `${p.plant}|${p.proc}`));
      const values = st.plansFromCapa === false && ((st.plans?.models || []).some((m) => !covered.has(`${m.plant}|${m.proc}`)) || (st.planLog?.files || []).some((f) => f.kind === 'd' || f.kind === 'nb'));
      const { buffer, report } = await buildFullWorkbook(window.JSZip, tpl.bytes, {
        master: st.master, out, month, week, values, hr: newHr, hrDate, plans, XLSX: XLSXlib(),
        // every day of the plan; for a week file the export keeps only the days of that week
        capaOut: week ? compute(st.master, { hr: st.hr, plans: st.plans, areaDays: st.deptPlans?.areaDays }) : out,
        planDate: st.plansFromCapa === false ? st.files?.plan?.at : null,
      });
      const url = URL.createObjectURL(new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
      Object.assign(document.createElement('a'), { href: url, download: name }).click();
      setTimeout(() => URL.revokeObjectURL(url), 4000);
      const stale = values ? ` Kế hoạch lấy từ file planning: ${report.capaRows ? 'các sheet Capa C2B được điền kế hoạch và số người tiêu chuẩn từng ngày, sheet Lasting-may tự tính từ đó' : 'sheet Capa C2B và Lasting-may giữ như file mẫu'}; trên 표지 các cột KH, capa, Lean là số app tính.` : st.plansFromCapa === false && report.kept.length ? ` Sheet kế hoạch giữ như file mẫu: ${report.kept.join(', ')} (file kế hoạch không có các sheet này).` : '';
      const fm = report.capaMonth && report.capaMonth !== month ? ` Lưu ý: các sheet Capa C2B trong file là tháng ${report.capaMonth.slice(5)}/${report.capaMonth.slice(0, 4)}, nên tiêu đề 표지 và các sheet chi tiết (Lasting-may, Lean…) theo tháng này. Muốn tháng ${month.slice(5)}/${month.slice(0, 4)}, hãy nhập file Capacity HQ hoặc file Capa C2B của tháng đó.` : '';
      toast(`Đã tạo file Capacity HQ ${week?.n ? `${weekLabel(week)} ` : ''}đủ ${report.sheets} sheet${report.hrRows ? `, sheet ${report.hrName} có ${report.hrRows} nhóm nhân sự` : ''}. Excel tự tính lại khi mở.${stale}${fm}${note}`);
      return;
    } catch (e) { console.error(e); toast(`Không tạo được file Excel: ${e.message || 'lỗi không rõ'}. Chưa có file nào được tải về.`); }
    finally { busy(false); }
    return;
  }
  // the file must look exactly like the factory's Capacity HQ file, so there is no simplified fallback
  toast(`Chưa có file mẫu trên máy này nên chưa tải được file Excel. Hãy nhập lại file Capacity HQ mới nhất ở Bước 1 (file mẫu), rồi bấm Xuất Excel lại.${note}`);
}

/* ------------------------------------------------------------------ views */
function render() {
  renderChrome();
  const main = $('#main');
  if (CREATE_ONLY) {
    main.innerHTML = monthlyView();
    bind(main);
    return;
  }
  if (!S.master && ['import', 'overview', 'detail', 'checks'].includes(ui.tab) &&
      !(ui.tab === 'overview' && (ui.ov || (!monthly.plan && VERS.length)))) {
    main.innerHTML = monthlyView();
    bind(main);
    return;
  }
  // no working data (a new run): the overview opens the latest saved run, so old runs stay viewable
  if (!S.master && ui.tab === 'overview' && !ui.ov && VERS.length) {
    const g = byMonth().sort((x, y) => monthKey(y.month) - monthKey(x.month))[0];
    ui.ov = (g && monthPick(g.list) || VERS[0]).id;
  }
  if (!S.master && ui.tab !== 'import' && !((ui.tab === 'history' || (ui.tab === 'overview' && ui.ov)) && VERS.length)) { main.innerHTML = viewEmpty(); bind(main); return; }
  main.innerHTML = ({ overview: viewOverview, detail: viewDetail, import: viewImport, hr: viewHr, master: viewMaster, checks: viewChecks, history: viewHistory }[ui.tab] || viewOverview)();
  bind(main);
}

function viewEmpty() {
  return `<div class="panel empty">
    <h2>Bắt đầu với file Capacity HQ tháng trước</h2>
    <p>App đọc file Excel IE đang dùng để lấy danh sách khu, line, tiêu chuẩn người và cách gán nhân sự. Từ tháng sau chỉ cần đưa vào danh sách nhân sự và kế hoạch, app tự tính phần còn lại.</p>
    <button class="btn primary" data-act="pick-capa">${icon('upload')}Chọn file Capacity HQ</button>
    <p class="small" style="margin-top:14px"><a href="huong-dan.html">Đọc hướng dẫn sử dụng</a></p>
    <p class="small muted" style="margin-top:6px">File chỉ được đọc trên máy này, không gửi đi đâu. Họ tên nhân viên không được lưu, app chỉ đếm số người.</p>
  </div>`;
}

function kpi(label, value, hint, tone = '') {
  return `<div class="card kpi ${tone ? `k-${tone}` : ''}"><div class="label">${label}</div><div class="value">${value}</div><div class="hint">${hint}</div></div>`;
}

/* ------------------------------------------------------------------ overview: working data or any saved calculation */
const OV = new Map();   // version id → { st, out } (computed once, kept while the page is open)
/** What the overview shows: the working data, or a saved calculation (read-only). */
function ovCtx() {
  if (ui.ov && VERS.some((v) => v.id === ui.ov)) {
    const meta = VERS.find((v) => v.id === ui.ov);
    const hit = OV.get(`${ui.ov}|${ui.week}|${ui.day}`);
    if (!hit) return { meta, loading: true };
    return { meta, ...hit };
  }
  ui.ov = null;
  return { meta: null, st: S, out: OUT };
}
async function loadOv(id) {
  const key = `${id}|${ui.week}|${ui.day}`;
  if (OV.has(key)) return;
  const meta = VERS.find((v) => v.id === id);
  const st = await store.getState(id).catch(() => null);
  if (st?.master) { OV.set(key, { st, out: compute(st.master, { hr: st.hr, plans: st.plans, areaDays: st.deptPlans?.areaDays, week: periodOf(meta.month) }) }); return; }
  // older rows kept only the totals: show those
  const withRatio = (r) => ({ ...r, ratio: r.ratio ?? (r.running ? r.plan / r.running : null) });
  OV.set(key, { st: null, legacy: true, out: { total: withRatio(meta.total), plants: (meta.plants || []).map(withRatio), groups: (meta.groups || []).map(withRatio) } });
}
/** The calculation just before the one on screen (same month first, else the previous month's latest). */
function prevOf(month, n) {
  const same = VERS.filter((v) => v.month === month && v.n < n).sort((a, b) => b.n - a.n)[0];
  if (same) return same;
  const pm = byMonth().map((g) => g.month).filter((m) => monthKey(m) < monthKey(month)).sort((a, b) => monthKey(b) - monthKey(a))[0];
  return pm ? monthPick(byMonth().find((g) => g.month === pm).list) : null;
}
/** Months that have numbers: every saved month, plus the month being worked on. */
function ovMonths() {
  const ms = new Set(byMonth().map((g) => g.month));
  if (S.master && monthOf()) ms.add(monthOf());
  for (const m of workMonths()) ms.add(m);
  return [...ms].sort((a, b) => monthKey(a) - monthKey(b));
}
/** Open a month: the working data when it is the month being worked on, else its latest saved calculation. */
function openMonth(month) {
  if (S.master && (month === monthOf() || workMonths().includes(month))) { switchMonth(month); ui.ov = null; return; }
  const g = byMonth().find((x) => x.month === month);
  ui.ov = g ? monthPick(g.list).id : null;
}
function ovPicker(ctx, statusHtml = '') {
  const cur = S.current;
  const v = ctx.meta;
  const month = v?.month || monthOf();
  const list = byMonth().find((g) => g.month === month)?.list || [];
  const isWorkMonth = S.master && month === monthOf();
  const when = (x) => new Date(x.savedAt).toLocaleString(LOCALE, { day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit' });
  const working = isWorkMonth ? `<option value="" ${!ui.ov ? 'selected' : ''}>Đang làm${cur ? ` · Lần ${cur.n}` : ''}${S.dirty || !cur ? ' (chưa lưu)' : ''}</option>` : '';
  const opts = list.map((x) => `<option value="${x.id}" ${ui.ov === x.id ? 'selected' : ''}>Lần ${x.n}${list[0] === x ? ' (mới nhất)' : ''} · ${when(x)}${x.note ? ` · ${esc(x.note.slice(0, 32))}` : ''}</option>`).join('');
  return `<div class="filter-bar">
    ${periodBarInline(month)}
    <div class="filter-right">
      <select class="input chip-sel" id="ovSel" aria-label="Chọn lần tính của tháng ${esc(month)}">${working}${opts}</select>
      ${v ? `${ctx.legacy ? '' : `<button class="ic-btn bordered" data-vexport="${v.id}" title="Tải Excel lần này" aria-label="Tải Excel lần này">${icon('download')}</button><button class="ic-btn bordered" data-vopen="${v.id}" title="Mở để sửa" aria-label="Mở để sửa">${icon('external')}</button>`}${S.master ? `<button class="ic-btn bordered" data-ov="" title="Về đang làm" aria-label="Về đang làm">${icon('x')}</button>` : ''}` : ''}
    </div>
  </div>
  ${statusHtml ? `<div class="action-banner" role="status"><div class="ab-lead">${icon('alert')}<span>Tình trạng tháng ${esc(month || '')}</span></div><div class="ab-pills">${statusHtml}</div></div>` : ''}
  ${v ? `<p class="ov-banner small"><b>Đang xem Lần ${v.n} của tháng ${esc(v.month)}</b>, lưu lúc ${new Date(v.savedAt).toLocaleString(LOCALE)}${v.note ? `, ${esc(v.note)}` : ''} (chỉ xem).</p>` : ''}`;
}

function peakNote(out, st) {
  if (!out.areas) return '';
  const xs = [...out.areas.values()].filter((r) => r.peakDate !== undefined).map((r) => ({ r, a: st?.master?.areas.find((x) => x.id === r.id) })).filter((x) => x.a);
  if (!xs.length) return '';
  const PROC = { ASS: 'Ráp', STT: 'May', STF: 'Dán' };
  xs.forEach((x) => { x.x = xuongOfArea(x.a); });
  // Ráp and May of one area share the same day and plan: one row "Ráp, May"
  for (let i = xs.length - 1; i >= 0; i--) {
    const j = xs.findIndex((y, k) => k < i && y.a.name === xs[i].a.name && y.r.peakDate === xs[i].r.peakDate && Math.round(y.r.plan) === Math.round(xs[i].r.plan));
    if (j >= 0) { xs[j].also = [...(xs[j].also || []), xs[i].a.proc]; xs.splice(i, 1); }
  }
  xs.sort((x, y) => (x.x < y.x ? -1 : x.x > y.x ? 1 : 0) || (x.a.order ?? 0) - (y.a.order ?? 0));
  const rows = xs.map(({ r, a }, i) => {
    const first = i === 0 || xs[i - 1].x !== xs[i].x;
    return `\u0001${xs[i].x}<tr${first && i ? ' class="grp"' : ''}><td class="l">${first ? `<b>${esc(PLANT_NAME[xs[i].x])}</b>` : ''}</td><td class="l">${esc(a.name)}</td><td class="l muted">${esc(xs[i].x === 'B' ? (/computer\s*stitching/i.test(a.name) ? 'Computer stitching' : /embroider/i.test(a.name) ? 'Embroider' : 'Pre-stitching') : a.kind === 'stockfit' ? 'Dán (theo KH ráp)' : a.planFrom ? `${/cutting/i.test(a.name) ? 'Cutting' : 'Khu'} (theo KH ráp)` 
      : /insole/i.test(a.name) ? 'Insole' : [a.proc, ...(xs[i].also || [])].map((p) => PROC[p]).filter(Boolean).join(', '))}</td><td>${r.peakDate ? `<b>${dm(r.peakDate)}</b>` : '<span class="muted">không có kế hoạch</span>'}</td><td>${r.peakDate ? fmt(Math.round(r.plan)) : '—'}</td></tr>`;
  }).join('');
  const have = new Set(xs.map((x) => x.x));
  const none = (out.xuongs || []).map((x) => x.xuong).filter((x) => !have.has(x));
  const noneRow = (x) => `<tr class="grp"><td class="l"><b>${esc(PLANT_NAME[x] || x)}</b></td><td class="l muted" colspan="4">Chưa có khu nào lấy kế hoạch theo ngày từ file planning.</td></tr>`;
  // one block per xưởng, in order A → E, the xưởng without a daily plan in its place
  const blocks = new Map([...have].map((x) => [x, '']));
  rows.split('\u0001').forEach((r) => { const k = r.slice(0, 1); if (blocks.has(k)) blocks.set(k, blocks.get(k) + r.slice(1)); });
  for (const x of none) blocks.set(x, noneRow(x));
  const body = [...blocks.keys()].sort().map((k) => blocks.get(k)).join('').replace(/^<tr class="grp">/, '<tr>');
  return `<details class="panel dash-fold peak-note"><summary>Ngày có kế hoạch cao nhất trong ${ui.week ? 'tuần' : 'tháng'} (${xs.length} khu)</summary>
    <div class="table-wrap"><table class="peak-table"><thead><tr><th class="l">Xưởng</th><th class="l">Khu</th><th class="l">Công đoạn</th><th>Ngày cao nhất</th><th>Kế hoạch ngày đó</th></tr></thead><tbody>${body}</tbody></table></div></details>`;
}

function viewOverview() {
  const ctx = ovCtx();
  if (ctx.loading) { loadOv(ctx.meta.id).then(render); return `${ovPicker(ctx)}<p class="muted">Đang mở Lần ${ctx.meta.n}…</p>`; }
  const { out, st, meta } = ctx;
  const t = out.total, c = out.checks;
  const d = t.diffT;
  const plan = t.plan;
  const base = meta ? prevOf(meta.month, meta.n)
    : (S.current ? (S.dirty ? VERS.find((v) => v.id === S.current.id) : prevOf(S.current.month, S.current.n)) : (byMonth().find((g) => g.month === monthOf())?.list[0] || null));
  const vs = (k, digits = 0) => {
    if (!base?.total || ui.week) return '';
    const x = t[k] - base.total[k];
    const who = base.month === (meta?.month || S.current?.month || monthOf()) ? `Lần ${base.n}` : `tháng ${base.month}`;
    return Math.abs(x) < 0.05 ? `= ${who}` : `${x > 0 ? '+' : '−'}${fmt(Math.abs(x), digits)} / ${who}`;
  };
  const files = st?.files || meta?.files || {};
  const fname = (f) => (typeof f === 'string' ? f : f?.name) || '';
  const statusHtml = c ? [
    `<span class="ab-pill ${fname(files.hr) ? 'ok' : 'bad'}" title="Nhân sự: ${esc(fname(files.hr) || 'chưa có')}">${icon(fname(files.hr) ? 'check' : 'x')}<span>${esc(fname(files.hr) ? fname(files.hr).replace(/\s*\(sheet.*\)$/i, '') : 'Chưa có HR')}</span></span>`,
    `<span class="ab-pill ${fname(files.plan) ? 'ok' : 'bad'}" title="Kế hoạch: ${esc(fname(files.plan) || 'chưa có')}">${icon(fname(files.plan) ? 'check' : 'x')}<span>${esc(fname(files.plan) ? fname(files.plan).replace(/\s*\(sheet.*\)$/i, '') : 'Chưa có KH')}</span></span>`,
    c.unassigned.length
      ? (meta ? `<span class="ab-pill bad">${icon('alert')}<span>${c.unassigned.length} chưa gán</span></span>` : `<button type="button" class="ab-pill bad clickable" data-go="hr">${icon('alert')}<span>${c.unassigned.length} chưa gán</span></button>`)
      : `<span class="ab-pill ok">${icon('check')}<span>${fmt(c.hrTotal.direct + c.hrTotal.indirect)} người</span></span>`,
  ].join('') : '';
  const plantList = (out.xuongs || out.plants).map((p) => ({ id: p.xuong || p.plant, label: PLANT_NAME[p.xuong || p.plant] || p.plant, r: p }));
  const shortPlants = plantList.filter((p) => (p.r.diffT || 0) < -0.5).length;
  const areaOf = (id) => st?.master?.areas.find((a) => a.id === id);
  const top = out.areas ? [...out.areas.values()].map((r) => ({ r, a: areaOf(r.id) })).filter((x) => x.a?.type === 'Direct') : [];
  const short = top.filter((x) => x.r.diffT <= -1).sort((a, b) => a.r.diffT - b.r.diffT).slice(0, 6);
  const over = top.filter((x) => x.r.diffT >= 1).sort((a, b) => b.r.diffT - a.r.diffT).slice(0, 6);
  const pphLine = t.pphLean || t.pphCur ? `${fmt(t.pphCur, 2) || '—'}<span class="s">Lean ${fmt(t.pphLean, 2) || '—'}</span>` : '—';

  return `
  ${ovPicker(ctx, statusHtml)}
  <section class="plants" aria-label="Theo xưởng">
    ${plantList.map(({ id, label, r }) => {
      const pd = r.diffT || 0;
      const isBad = pd < -0.5;
      const max = Math.max(r.curT || 0, r.leanT || 0, 1) * 1.08;
      const badge = Math.abs(pd) < 0.5 ? '0' : `${pd > 0 ? '+' : '−'}${fmt(Math.abs(pd), Number.isInteger(pd) ? 0 : 1)}`;
      return `<button type="button" class="p-card${isBad ? ' bad' : ''}" data-jump-plant="${esc(id)}" title="Mở chi tiết ${esc(label)}">
        <div class="pc-top"><span class="pc-name">${esc(label)}</span><span class="pc-diff">${badge}</span></div>
        <div class="pc-main"><span class="pc-val">${fmt(r.curT)}</span><span class="pc-lean">Lean ${n1(r.leanT) || '0'}</span></div>
        <div class="track"><span class="fill ${isBad ? 'bad' : 'ok'}" style="width:${((r.curT || 0) / max) * 100}%"></span><span class="marker" style="left:${((r.leanT || 0) / max) * 100}%"></span></div>
        <div class="pc-foot"><span>TT ${fmt(r.curD || 0)}/${n1(r.leanD || 0) || '0'}</span><span>GT ${fmt(r.curI || 0)}/${n1(r.leanI || 0) || '0'}</span></div>
      </button>`;
    }).join('')}
  </section>

  <section class="ov-mid">
    <div class="panel">
      <div class="panel-hd"><h2>Tổng hợp nhà máy</h2><span>${esc(monthOf() || '')}</span></div>
      <div class="sum-hero">
        <div>
          <div class="lbl">${d < 0 ? 'Thiếu so với Lean' : 'Dư so với Lean'}</div>
          <div class="val ${d < 0 ? 'short' : 'ok'}">${d < 0 ? '−' : '+'}${fmt(Math.abs(d))}</div>
          <div class="sub">TT ${diffTxt(t.diffD)} / GT ${diffTxt(t.diffI)}${vs('diffT', 1) ? ` · ${vs('diffT', 1)}` : ''}</div>
        </div>
        ${shortPlants ? `<span class="state-chip bad">${shortPlants} xưởng thiếu</span>` : '<span class="state-chip ok">Đủ người</span>'}
      </div>
      <div class="sum-list">
        <div class="sum-row"><span class="k">Tiêu chuẩn Lean</span><span class="v">${fmt(t.leanT, 0)}<span class="s">TT ${fmt(t.leanD)} / GT ${fmt(t.leanI)}</span></span></div>
        <div class="sum-row"><span class="k">Số người hiện tại</span><span class="v">${fmt(t.curT)}<span class="s">TT ${fmt(t.curD)} / GT ${fmt(t.curI)}</span></span></div>
        <div class="sum-row"><span class="k">Kế hoạch / ngày</span><span class="v">${fmt(plan)}<span class="s">${t.ratio ? `${pct(t.ratio)} capa` : 'Chưa có KH'}</span></span></div>
        <div class="sum-row"><span class="k">PPH</span><span class="v">${pphLine}</span></div>
      </div>
    </div>

    <div class="panel table-panel">
      <div class="panel-hd"><h2>Theo công đoạn</h2><span>Bảng 1 sheet 표지</span></div>
      ${summaryTable(out.groups.map((g) => ({ label: g.group, sub: PLANT_NAME[g.xuong || g.plant], r: g })))}
    </div>
  </section>

  ${out.areas ? `<section class="ov-bot">
    <div class="panel">
      <div class="panel-hd"><h2>Thiếu người nhiều nhất</h2><span>${short.length}</span></div>
      <div class="rk-body">${rankList(short, 'Không khu nào thiếu người.')}</div>
    </div>
    <div class="panel">
      <div class="panel-hd"><h2>Dư người nhiều nhất</h2><span>${over.length}</span></div>
      <div class="rk-body">${rankList(over, 'Không khu nào dư người.')}</div>
    </div>
    <div class="panel">
      <div class="panel-hd"><h2>So với các tháng trước</h2><button class="ic-btn sm" data-go="history" title="Xem lịch sử" aria-label="Xem lịch sử">${icon('arrowRight')}</button></div>
      ${recentMonthsMini()}
    </div>
  </section>` : ''}
  ${peakNote(out, st)}`;
}
function recentMonthsMini() {
  const months = byMonth().slice(0, 5).map(({ month, list }) => ({ month, v: monthPick(list) }));
  if (!months.length) return '<p class="muted small empty-mini">Chưa lưu lần tính nào.</p>';
  return `<div class="h-mini">${months.map(({ month, v }) => `<div class="h-row">
    <span><b>${esc(month)}</b> <span class="muted">Lần ${v.n}</span></span>
    <span>${diff(v.total.diffT)}</span>
    <span class="h-acts">${v.legacy ? '' : `<button class="ic-btn sm" data-vopen="${v.id}" title="Mở ${esc(month)}" aria-label="Mở ${esc(month)}">${icon('external')}</button><button class="ic-btn sm" data-vexport="${v.id}" title="Tải Excel ${esc(month)}" aria-label="Tải Excel ${esc(month)}">${icon('download')}</button>`}</span>
  </div>`).join('')}</div>`;
}
function monthsTable(limit = 0) {
  const months = byMonth().map(({ month, list }) => ({ month, v: monthPick(list), count: list.length }));
  const rows = (limit ? months.slice(0, limit) : months).map(({ month, v, count }, i, arr) => {
    const prev = months[months.indexOf(arr[i]) + 1]?.v;
    const ch = (k) => { const x = prev ? v.total[k] - prev.total[k] : null; return x === null || Math.abs(x) < 0.05 ? '' : `<div class="small muted">${x > 0 ? '+' : '−'}${fmt(Math.abs(x), 1)}</div>`; };
    return `<tr><td class="l"><b>${esc(month)}</b><div class="small muted">Lần ${v.n}, mới nhất${count > 1 ? ` trong ${count} lần` : ''}</div></td>
      <td>${fmt(v.total.plan)}${ch('plan')}</td><td>${n1(v.total.leanT)}${ch('leanT')}</td><td>${fmt(v.total.curT)}${ch('curT')}</td><td>${diff(v.total.diffT)}</td><td>${fmt(v.total.pphLean, 2)}</td><td>${fmt(v.total.pphCur, 2)}</td></tr>`;
  }).join('');
  return months.length ? `<div class="table-wrap"><table><thead><tr><th class="l">Tháng</th><th>KH/ngày</th><th>Lean</th><th>Hiện tại</th><th>Dư / thiếu</th><th>PPH Lean</th><th>PPH hiện tại</th></tr></thead><tbody>${rows}</tbody></table></div>` : '';
}
function historyView() {
  return `<div class="section">
    <div class="section-head"><div><h2>So với các tháng trước</h2><p class="muted small">Mỗi tháng lấy lần tính mới nhất.</p></div>
    <button class="btn" data-go="history">${icon('clock')}Xem lịch sử</button></div>
    ${monthsTable(6) || '<p class="muted small">Chưa lưu lần tính nào. Bấm <b>Lưu lần tính</b> ở góc trên khi số đã ổn.</p>'}
  </div>`;
}

function viewHistory() {
  const cur = S.current;
  const groups = byMonth();
  const side = `<aside class="hist-side">
    ${S.master ? `<div class="panel hist-cur">
      <div class="panel-hd"><h2>Đang làm: ${esc(monthOf() || '—')}</h2><button class="ic-btn sm" data-act="save-version" title="Lưu lần tính" aria-label="Lưu lần tính">${icon('save')}</button></div>
      <div class="hist-cur-body small muted">${cur ? `Lần ${cur.n} (${esc(cur.month)}) · ${new Date(cur.savedAt).toLocaleString(LOCALE)}.` : 'Chưa lưu lần tính.'} ${S.dirty || !cur ? '<b class="warn">Chưa lưu.</b>' : 'Đã lưu.'}</div>
    </div>` : ''}
    ${groups.length ? `<div class="panel"><div class="panel-hd"><h2>Tháng</h2><span>${groups.length}</span></div>
      <div class="h-nav">${groups.map((g) => `<a href="#hm-${esc(g.month.replace('/', '-'))}"><span>${esc(g.month)}</span><span class="muted">${g.list.length}</span></a>`).join('')}</div></div>` : ''}
  </aside>`;
  const block = ({ month, list }) => {
    const rows = list.map((v, i) => {
      const prev = list[i + 1];
      const ch = (k) => { const x = prev ? v.total[k] - prev.total[k] : null; return x === null || Math.abs(x) < 0.05 ? '' : `<div class="small muted">${x > 0 ? '+' : '−'}${fmt(Math.abs(x), 1)}</div>`; };
      const isCur = cur && cur.id === v.id;
      return `<tr><td class="l"><b>Lần ${v.n}</b>${i === 0 ? '<span class="tag">mới nhất</span>' : ''}${isCur ? '<span class="tag">đang mở</span>' : ''}
          <div class="small muted">${new Date(v.savedAt).toLocaleString(LOCALE)}</div></td>
        <td class="l small note-cell">${esc(v.note || '')}${v.files?.hr ? `<div class="muted">HR: ${esc(v.files.hr)}</div>` : ''}</td>
        <td>${fmt(v.total.plan)}${ch('plan')}</td><td>${n1(v.total.leanT)}${ch('leanT')}</td><td>${fmt(v.total.curT)}${ch('curT')}</td><td>${diff(v.total.diffT)}</td>
        <td class="l"><div class="h-acts">${v.legacy ? '<span class="small muted">tổng</span>' : `<button class="ic-btn" data-vopen="${v.id}" title="Mở Lần ${v.n}" aria-label="Mở Lần ${v.n}">${icon('external')}</button><button class="ic-btn" data-vexport="${v.id}" title="Tải Excel Lần ${v.n}" aria-label="Xuất Excel lần ${v.n}">${icon('download')}</button>`}
          <button class="ic-btn danger" data-vdel="${v.id}" title="Xoá Lần ${v.n} tháng ${esc(month)}" aria-label="Xoá lần ${v.n} tháng ${esc(month)}">${icon('trash')}</button></div></td></tr>`;
    }).join('');
    return `<div class="panel table-panel" id="hm-${esc(month.replace('/', '-'))}"><div class="panel-hd"><h2>Tháng ${esc(month)}</h2><span>${list.length} lần tính</span></div>
      <div class="table-wrap"><table><thead><tr><th class="l">Lần</th><th class="l">Ghi chú</th><th>KH/ngày</th><th>Lean</th><th>Hiện tại</th><th>Dư / thiếu</th><th class="l"></th></tr></thead><tbody>${rows}</tbody></table></div></div>`;
  };
  return groups.length
    ? `<div class="hist-layout">${side}<div class="hist-main"><div class="panel table-panel"><div class="panel-hd"><h2>So sánh các tháng</h2><span>Mỗi tháng lấy lần mới nhất</span></div>${monthsTable()}</div>${groups.map(block).join('')}</div></div>`
    : `<div class="panel empty"><h2>Chưa có lần tính nào</h2><p>Mỗi lần tính xong, bấm nút Lưu trên thanh công cụ để chốt số.</p></div>`;
}
const diffTxt = (x) => (Math.abs(x) < 0.05 ? '0' : `${x > 0 ? '+' : '−'}${fmt(Math.abs(x), 1)}`);

/** One card per xưởng: people now (bar) against the Lean standard (marker), direct and indirect apart. */
/** Areas as bars of their over / short against Lean. */
function rankList(xs, empty) {
  if (!xs.length) return `<p class="muted small">${empty}</p>`;
  const max = Math.max(...xs.map(({ r }) => Math.abs(r.diffT)));
  return `<ul class="rank">${xs.map(({ r, a }) => `<li>
    <div class="rank-top"><span class="rank-name">${esc(a.name)}</span><span class="rank-val">${diff(r.diffT)}</span></div>
    <div class="rank-bar ${r.diffT < 0 ? 'short' : 'over'}" aria-hidden="true"><i style="width:${(Math.abs(r.diffT) / max) * 100}%"></i></div>
    <div class="small muted">${esc(a.group)} · Lean ${n1(r.leanT)} → hiện tại ${fmt(r.curT)}</div></li>`).join('')}</ul>`;
}
/** People now (bar) against the Lean standard (mark). */
function bullet(label, cur, lean) {
    const max = Math.max(cur, lean, 1) * 1.08;
    const d = cur - lean;
    return `<div class="bl" role="img" aria-label="${label}: hiện tại ${fmt(cur)}, Lean ${n1(lean)}, ${Math.abs(d) < 0.05 ? 'đủ người' : `${d < 0 ? 'thiếu' : 'dư'} ${fmt(Math.abs(d), 1)}`}">
      <div class="bl-head"><span>${label}</span><span>${diff(d)}</span></div>
      <div class="bl-track"><i class="bl-cur ${d < -0.05 ? 'short' : ''}" style="width:${(cur / max) * 100}%"></i><b class="bl-lean" style="left:${(lean / max) * 100}%"></b></div>
      <div class="bl-foot"><span>Hiện tại <b>${fmt(cur)}</b></span><span>Lean <b>${n1(lean) || '0'}</b></span></div>
    </div>`;
}
function plantCards(rows) {
  return `<div class="plant-grid">${rows.map(({ label, r }) => {
    const d = r.diffT || 0;
    const state = Math.abs(d) < 0.5 ? 'Đủ người' : d < 0 ? `Thiếu ${fmt(Math.abs(d), Number.isInteger(d) ? 0 : 1)} người` : `Dư ${fmt(d, Number.isInteger(d) ? 0 : 1)} người`;
    return `<div class="card plant-card">
      <div class="pc-head"><h3>${esc(label)}</h3><div class="pc-state ${d < -0.5 ? 'short' : d > 0.5 ? 'over' : ''}">${state}</div></div>
      <div class="pc-total"><span class="pc-big">${fmt(r.curT)}</span><span class="muted"> / Lean ${n1(r.leanT)} người</span></div>
      ${bullet('Trực tiếp', r.curD || 0, r.leanD || 0)}
      ${bullet('Gián tiếp', r.curI || 0, r.leanI || 0)}
      <div class="pc-foot">
        ${r.plan ? `<div><span class="muted">Kế hoạch/ngày</span> <b>${fmt(r.plan)}</b> <span class="muted">· ${pct(r.ratio)} capa</span>
          <div class="st-meter wide${r.ratio > 1.001 ? ' over' : ''}" aria-hidden="true"><i style="width:${Math.min(1, r.ratio || 0) * 100}%"></i></div></div>` : '<div class="muted">Không có kế hoạch ráp</div>'}
        ${r.pphLean || r.pphCur ? `<div><span class="muted">PPH</span> <b>${fmt(r.pphLean, 2)}</b> <span class="muted">→</span> <b>${fmt(r.pphCur, 2)}</b></div>` : ''}
      </div>
    </div>`;
  }).join('')}</div>`;
}
function summaryTable(rows, total) {
  // one column per question (plan, Lean, people now, over/short, PPH); the split direct / indirect sits under each total
  const maxDiff = Math.max(1, ...rows.map(({ r }) => Math.abs(r.diffT || 0)));
  const split = (d, i, f = n1) => `<div class="st-sub"><span title="Trực tiếp">TT ${f(d) || '0'}</span> · <span title="Gián tiếp">GT ${f(i) || '0'}</span></div>`;
  const planCell = (r) => (r.plan
    ? `<div class="st-num">${fmt(r.plan)}</div>
      <div class="st-meter${r.ratio > 1.001 ? ' over' : ''}" role="img" aria-label="Kế hoạch bằng ${pct(r.ratio)} capa"><i style="width:${Math.min(1, r.ratio || 0) * 100}%"></i></div>
      <div class="st-sub">${pct(r.ratio)} của capa ${fmt(r.design)}</div>`
    : '<span class="muted small">Không có KH ráp</span>');
  const diffCell = (r, bar) => {
    const x = r.diffT || 0;
    const w = Math.min(50, (Math.abs(x) / maxDiff) * 50);
    return `<div class="st-diff">
      ${bar ? `<div class="st-dv" aria-hidden="true"><i class="${x < 0 ? 'short' : 'over'}" style="${x < 0 ? `right:50%;width:${w}%` : `left:50%;width:${w}%`}"></i></div>` : ''}
      <div class="st-num">${diff(x)}</div></div>
      <div class="st-sub"><span title="Trực tiếp">TT ${diffTxt(r.diffD)}</span> · <span title="Gián tiếp">GT ${diffTxt(r.diffI)}</span></div>`;
  };
  const tr = ({ label, sub, r }, cls = '') => `<tr class="${cls}"><td class="name">${esc(label)}${sub ? `<div class="small muted">${esc(sub)}</div>` : ''}</td>
    <td>${planCell(r)}</td>
    <td><div class="st-num">${n1(r.leanT) || '0'}</div>${split(r.leanD, r.leanI)}</td>
    <td><div class="st-num">${fmt(r.curT) || '0'}</div>${split(r.curD, r.curI, fmt)}</td>
    <td>${diffCell(r, cls !== 'total')}</td>
    <td>${r.pphLean || r.pphCur ? `<div class="st-num">${fmt(r.pphLean, 2) || '—'} <span class="muted">→</span> ${fmt(r.pphCur, 2) || '—'}</div>` : '<span class="muted">—</span>'}</td></tr>`;
  return `<div class="table-wrap"><table class="sum-table">
    <thead><tr><th class="l">Khu vực</th><th>Kế hoạch / ngày</th><th>Tiêu chuẩn Lean</th><th>Hiện tại</th><th>Dư / thiếu</th><th>PPH <span class="th-sub">Lean → hiện tại</span></th></tr></thead>
    <tbody>${rows.map((x) => tr(x)).join('')}${total ? tr(total, 'total') : ''}</tbody></table></div>`;
}

/** Head of Chi tiết khu vực: the chosen xưởng at a glance (its numbers, its stages, the areas furthest from Lean). */
function plantDash(x) {
  const t = (DV.out.xuongs || []).find((p) => p.xuong === x);
  if (!t) return '';
  const inX = (id) => xuongOfArea(dvArea(id)) === x;
  const stages = DV.out.groups.filter((g) => g.areas.some(inX)).map((g) => {
    const rs = g.areas.filter(inX).map((id) => DV.out.areas.get(id)).filter(Boolean);
    const s = (k) => rs.reduce((v, r) => v + (r[k] || 0), 0);
    return { g, cur: s('curD') + s('curI'), lean: s('leanD') + s('leanI') };
  }).filter((s) => s.cur || s.lean);
  const d = t.diffT || 0;
  const plans = t.plan ? [] : stagePlans(x);
  const areas = [...DV.out.areas.values()].map((r) => ({ r, a: dvArea(r.id) }))
    .filter(({ a, r }) => a?.type === 'Direct' && inX(a.id) && Math.abs(r.diffT) >= 1)
    .sort((p, q) => Math.abs(q.r.diffT) - Math.abs(p.r.diffT)).slice(0, 6);
  return `<div class="detail-bar">
    <div><span class="lbl">Lean</span><b>${n1(t.leanT) || '0'}</b><span class="muted">TT ${fmt(t.leanD)} / GT ${fmt(t.leanI)}</span></div>
    <div><span class="lbl">Hiện tại</span><b>${fmt(t.curT)}</b><span class="muted">TT ${fmt(t.curD)} / GT ${fmt(t.curI)}</span></div>
    <div class="${d < 0 ? 'bad' : 'ok'}"><span class="lbl">${d < 0 ? 'Thiếu' : 'Dư'}</span><b>${d < 0 ? '−' : '+'}${fmt(Math.abs(d))}</b><span class="muted">TT ${diffTxt(t.diffD)} / GT ${diffTxt(t.diffI)}</span></div>
    <div><span class="lbl">KH/ngày</span><b>${t.plan ? fmt(t.plan) : plans.length ? `${plans.length} loại` : '—'}</b><span class="muted">${t.plan ? `${pct(t.ratio)} capa` : ''}</span></div>
    <div><span class="lbl">PPH</span><b>${t.pphCur ? fmt(t.pphCur, 2) : '—'}</b><span class="muted">${t.pphLean ? `Lean ${fmt(t.pphLean, 2)}` : ''}</span></div>
  </div>
  <details class="panel dash-fold">
    <summary>Theo công đoạn và khu lệch Lean nhiều nhất</summary>
    <div class="dash-fold-body">
      ${plans.length ? planTiles(plans) : ''}
      <div class="grid cols-2">
        <div><h3>Theo công đoạn</h3><div class="dash-stages">${stages.map((s) => bullet(esc(s.g.group), s.cur, s.lean)).join('')}</div></div>
        <div><h3>Khu lệch Lean nhiều nhất</h3>${rankList(areas, 'Không khu nào lệch Lean.')}</div>
      </div>
    </div>
  </details>`;
}

/** Computer stitching machines of a xưởng (Computer Stitching 01…32_Plant B) and the plan of the COMP-STT-1 summary for them.
 *  P1/P3/P5 TOTAL is the plant table (A/C/E) the machines are listed in; the machines of the C table stand in xưởng B.
 *  Shown in the app only: the Excel export keeps its own numbers. */
function compSttOf(x) {
  const isCs = (a) => a.type === 'Direct' && /^computer\s*stitching\s*\d+/i.test(a.name.trim()) && xuongOfArea(a) === x;
  const areas = DV.st.master.areas.filter(isCs);
  if (!areas.length) return null;
  const t = (DV.st.deptPlans?.compStt || []).find((c) => areas.some((a) => a.plant === c.plant));
  if (!t) return null;
  const w = periodOf(DV.month);
  const xs = Object.entries(t.days).filter(([d, q]) => q > 0 && (!w || (d >= w.from && d <= w.to))).map(([, q]) => q);
  const plan = !xs.length ? 0 : w ? Math.max(...xs) : Math.round(xs.reduce((u, v) => u + v, 0) / xs.length);
  const rs = areas.map((a) => DV.out.areas.get(a.id)).filter(Boolean);
  const s = (k) => rs.reduce((u, r) => u + (r[k] || 0), 0);
  const running = s('running');
  return { plant: t.plant, ids: new Set(areas.map((a) => a.id)), plan, design: s('design'), running, ratio: running ? plan / running : 0,
    leanD: s('leanD'), leanI: s('leanI'), leanT: s('leanT'), curD: s('curD'), curI: s('curI'), curT: s('curT'), diffD: s('diffD'), diffI: s('diffI'), diffT: s('diffT') };
}

/** Plans of a xưởng without assembly: per stage (D: outsole, Phylon, insole), or else per kind of area
 *  (B: Computer Stitching 01…30 together, HF, Silk Screen…). */
function stagePlans(x) {
  const short = (g) => (/P\/L/.test(g) ? 'Phylon' : /O\/S/.test(g) ? 'Outsole' : /insole/i.test(g) ? 'Insole' : g);
  const gs = DV.out.groups.filter((g) => g.xuong === x && g.plan > 0);
  if (gs.length) return gs.map((g) => ({ name: short(g.group), plan: g.plan, ratio: g.ratio, n: 1 }));
  const stem = (n) => n.replace(/\(C2B\)/i, '').replace(/_?\s*Plant\s*[A-E]\b/i, '').replace(/[\s_]*\d+\s*$/, '').replace(/[\s_]+$/, '').trim();
  const m = new Map();
  for (const a of DV.st.master.areas) {
    if (a.type !== 'Direct' || xuongOfArea(a) !== x) continue;
    const r = DV.out.areas.get(a.id);
    if (!r?.plan) continue;
    // an area with a plan but no capa (Computer Stitching (C2B)_Plant C) stands alone: added in, it would inflate the % of the others
    const k = r.running ? stem(a.name) : a.name;
    const e = m.get(k) || m.set(k, { name: k, plan: 0, running: 0, n: 0 }).get(k);
    e.plan += r.plan; e.running += r.running || 0; e.n++;
  }
  const cs = compSttOf(x);
  if (cs) {
    // the machines take the plan of the summary; the computer stitching area with no capa is the same work, counted there
    for (const [k, e] of m) if (!e.running && /computer\s*stitching/i.test(k)) m.delete(k);
    const e = m.get('Computer Stitching') || m.set('Computer Stitching', { name: 'Computer Stitching', n: cs.ids.size }).get('Computer Stitching');
    Object.assign(e, { plan: cs.plan, running: cs.running, n: cs.ids.size, src: `COMP-STT-1 P${'ABCDEFGH'.indexOf(cs.plant) + 1} TOTAL` });
  }
  return [...m.values()].map((e) => ({ ...e, ratio: e.running ? e.plan / e.running : 0 })).sort((p, q) => !p.running - !q.running);
}
function planCard(list) {
  if (!list.length) return kpi('Kế hoạch / ngày', '—', 'Chưa có kế hoạch', 'purple');
  if (list.length > 4) return kpi('Kế hoạch / ngày', `${list.length} loại khu`, 'Kế hoạch từng loại khu ở ngay bên dưới', 'purple');
  return `<div class="card kpi k-purple"><div class="label">Kế hoạch / ngày</div><ul class="kpi-plans">${list.map((g) => `<li>
    <span class="kp-name">${esc(g.name)}</span><b>${fmt(g.plan)}</b><span class="kp-sub">${g.ratio ? `${pct(g.ratio)} capa` : ''}</span></li>`).join('')}</ul></div>`;
}
/** Many kinds of area (xưởng B): one tile each, plan and how much of the capa it takes. */
function planTiles(list) {
  if (list.length <= 4) return '';
  return `<div class="plan-tiles"><h3>Kế hoạch / ngày theo loại khu</h3><p class="muted small">Khu cùng loại có capa được cộng lại (Computer Stitching 01…30); khu chưa có capa đứng riêng. Thanh là kế hoạch so với running capa; màu hổ phách là vượt capa.</p>
    <ul>${list.map((g) => `<li><div class="pt-name">${esc(g.name)}${g.n > 1 ? ` <span class="muted">· </span><span class="muted">${g.n} khu</span>` : ''}</div>
      <div class="pt-num">${fmt(g.plan)}</div>
      <div class="st-meter wide${g.ratio > 1.001 ? ' over' : ''}" role="img" aria-label="Kế hoạch bằng ${pct(g.ratio)} capa"><i style="width:${Math.min(1, g.ratio || 0) * 100}%"></i></div>
      <div class="pt-sub">${g.ratio ? `${pct(g.ratio)} capa ${fmt(g.running)}` : 'Chưa có capa'}${g.src ? `<br>${esc(g.src)}` : ''}</div></li>`).join('')}</ul></div>`;
}

/** What Chi tiết khu vực shows: the working data, or a saved calculation of the month picked (read-only). */
let DV = null;
const dvArea = (id) => DV.byId.get(id);
/** Month, then the whole month / a week (busiest day of it) / one day. */
function periodBarInline(month) {
  const months = ovMonths();
  const year = month.slice(3);
  const years = [...new Set(months.map((m) => m.slice(3)))].sort();
  const weeks = weeksOf(month);
  const span = ui.week ? weeks[ui.week - 1] : monthSpan(month);
  const days = [];
  if (span) for (let t = Date.parse(`${span.from}T00:00:00Z`), end = Date.parse(`${span.to}T00:00:00Z`); t <= end; t += 86400000) {
    const d = new Date(t); if (d.getUTCDay() !== 0) days.push(d.toISOString().slice(0, 10));
  }
  const day = periodOf(month)?.day || '';
  const wd = (d) => ['CN', 'T2', 'T3', 'T4', 'T5', 'T6', 'T7'][new Date(`${d}T00:00:00Z`).getUTCDay()];
  const hint = day ? `Kế hoạch của ngày ${dm(day)}.` : ui.week ? 'Trung bình các ngày của tuần.' : 'Trung bình tháng; khu lẻ lấy ngày cao nhất.';
  return `${years.length > 1 && months.length > 12 ? `<div class="seg" role="group" aria-label="Chọn năm">${years.map((y) => `<button data-ovyear="${y}" aria-pressed="${y === year}">${y}</button>`).join('')}</div>` : ''}
    <div class="seg" role="group" aria-label="Chọn tháng">${monthBtns(months.length > 12 ? months.filter((m) => m.slice(3) === year) : months, month)}</div>
    ${weeks.length ? `<div class="seg" role="group" aria-label="Xem theo tháng hoặc tuần"><button data-week="0" aria-pressed="${!ui.week && !day}">Cả tháng</button>${weeks.map((w) => `<button data-week="${w.n}" aria-pressed="${ui.week === w.n && !day}" title="${dm(w.from)}–${dm(w.to)}" aria-label="Tuần ${w.n}">T${w.n}</button>`).join('')}</div>
    <select class="input chip-sel" id="daySel" aria-label="Chọn một ngày" title="${hint}">
      <option value="">${ui.week ? 'Cao nhất tuần' : 'Cao nhất tháng'}</option>${days.map((d) => `<option value="${d}" ${d === day ? 'selected' : ''}>${wd(d)} ${dm(d)}</option>`).join('')}</select>` : ''}`;
}
function periodBar(month, meta) {
  return `<div class="ribbon">${periodBarInline(month)}</div>
  ${meta ? `<p class="ov-banner small"><b>Đang xem Lần ${meta.n} của tháng ${esc(meta.month)}</b> (chỉ xem).${S.master ? ` <button class="ic-btn sm bordered" data-ov="" title="Về đang làm" aria-label="Về đang làm">${icon('x')}</button>` : ''}</p>` : ''}`;
}

function viewDetail() {
  const ctx = ovCtx();
  if (ctx.loading) { loadOv(ctx.meta.id).then(render); return `${periodBar(ctx.meta.month, ctx.meta)}<p class="muted">Đang mở Lần ${ctx.meta.n}…</p>`; }
  const month = ctx.meta?.month || monthOf();
  if (!ctx.st?.master) return `${periodBar(month, ctx.meta)}<p class="muted">Lần tính này chỉ lưu số tổng, không có chi tiết từng khu.</p>`;
  DV = { st: ctx.st, out: ctx.out, month, byId: new Map(ctx.st.master.areas.map((a) => [a.id, a])) };
  const plants = [...new Set(DV.st.master.areas.map(xuongOfArea))].sort();
  if (!plants.includes(ui.plant)) ui.plant = plants[0];
  const q = ui.detailSearch.trim().toLowerCase();
  const cs = compSttOf(ui.plant);
  const groups = DV.out.groups.filter((g) => g.areas.some((id) => xuongOfArea(dvArea(id)) === ui.plant));
  let body = '';
  for (const g of groups) {
    const items = g.areas.map((id) => ({ a: dvArea(id), r: DV.out.areas.get(id) }))
      .filter(({ a }) => xuongOfArea(a) === ui.plant)
      .filter(({ a, r }) => !q || `${a.group} ${a.name} ${r.lines.map((l) => `${l.label} ${l.model || ''}`).join(' ')}`.toLowerCase().includes(q));
    if (!items.length) continue;
    body += `<tr class="group"><td class="name" colspan="16">${esc(g.group)}</td></tr>`;
    for (const { a, r } of items) {
      const open = ui.open.has(a.id);
      const kindTag = { c2b: 'C2B', stockfit: 'Stockfit', os: a.group.includes('P/L') ? 'P/L' : 'O/S', c2bIndirect: '', manual: '' }[a.kind] || '';
      body += `<tr><td class="name">${r.lines.length ? `<button class="expander" data-open="${a.id}" aria-expanded="${open}" aria-label="${open ? 'Ẩn' : 'Xem'} ${r.lines.length} line">${icon('chevron')}</button>` : ''}${esc(a.name)}${a.type === 'Indirect' ? '<span class="tag">gián tiếp</span>' : ''}${kindTag ? `<span class="tag">${kindTag}</span>` : ''}</td>
        <td>${fmt(r.design)}</td><td>${fmt(r.running)}</td><td>${fmt(r.plan)}</td><td>${pct(r.ratio)}</td>
        <td>${n1(r.leanD)}</td><td>${n1(r.leanI)}</td><td><b>${n1(r.leanT)}</b></td>
        <td>${fmt(r.curD)}</td><td>${fmt(r.curI)}</td><td><b>${fmt(r.curT)}</b></td>
        <td>${diff(r.diffD)}</td><td>${diff(r.diffI)}</td><td>${diff(r.diffT)}</td><td>${fmt(r.pphLean, 2)}</td><td>${fmt(r.pphCur, 2)}</td></tr>`;
      if (open && r.lines.length) body += `<tr class="lines"><td colspan="16">${linesTable(a, r)}</td></tr>`;
    }
    if (cs && !q && g.areas.some((id) => cs.ids.has(id))) {
      body += `<tr class="cs-sum"><td class="name">Máy vi tính (${cs.ids.size} khu)<div class="small muted">KH theo COMP-STT-1 P${'ABCDEFGH'.indexOf(cs.plant) + 1} TOTAL, chỉ xem trên app</div></td>
        <td>${fmt(cs.design)}</td><td>${fmt(cs.running)}</td><td><b>${fmt(cs.plan)}</b></td><td>${pct(cs.ratio)}</td>
        <td>${n1(cs.leanD)}</td><td>${n1(cs.leanI)}</td><td><b>${n1(cs.leanT)}</b></td><td>${fmt(cs.curD)}</td><td>${fmt(cs.curI)}</td><td><b>${fmt(cs.curT)}</b></td>
        <td>${diff(cs.diffD)}</td><td>${diff(cs.diffI)}</td><td>${diff(cs.diffT)}</td><td></td><td></td></tr>`;
    }
    if (g.areas.some((id) => xuongOfArea(dvArea(id)) !== ui.plant)) { body += `<tr class="total"><td class="name muted" colspan="16">Nhóm này có khu thuộc xưởng khác; dòng cộng cả nhóm xem ở Tổng quan → Theo công đoạn.</td></tr>`; continue; }
    body += `<tr class="total"><td class="name">Cộng ${esc(g.group)}</td><td>${fmt(g.design)}</td><td>${fmt(g.running)}</td><td>${fmt(g.plan)}</td><td>${pct(g.ratio)}</td>
      <td>${n1(g.leanD)}</td><td>${n1(g.leanI)}</td><td>${n1(g.leanT)}</td><td>${fmt(g.curD)}</td><td>${fmt(g.curI)}</td><td>${fmt(g.curT)}</td>
      <td>${diff(g.diffD)}</td><td>${diff(g.diffI)}</td><td>${diff(g.diffT)}</td><td>${fmt(g.pphLean, 2)}</td><td>${fmt(g.pphCur, 2)}</td></tr>`;
  }
  return `${periodBar(month, ctx.meta)}
  <div class="toolbar">
    <div class="seg" role="group" aria-label="Xưởng">${plants.map((p) => `<button data-plant="${p}" aria-pressed="${ui.plant === p}">${PLANT_NAME[p] || p}</button>`).join('')}</div>
    <input class="input search" type="search" id="detailSearch" placeholder="Tìm khu, line, model…" value="${esc(ui.detailSearch)}" aria-label="Tìm khu, line hoặc model" />
  </div>
  ${plantDash(ui.plant)}
  <div class="panel table-panel"><div class="table-wrap"><table>
    <thead><tr class="band"><th class="l"></th><th colspan="4">Capa và kế hoạch</th><th colspan="3">Tiêu chuẩn Lean</th><th colspan="3">Hiện tại</th><th colspan="3">Dư / thiếu</th><th colspan="2">PPH</th></tr>
    <tr><th class="l">Khu vực</th><th>Design</th><th>Running</th><th>KH/ngày</th><th>KH/Capa</th><th>TT</th><th>GT</th><th>Tổng</th><th>TT</th><th>GT</th><th>Tổng</th><th>TT</th><th>GT</th><th>Tổng</th><th>Lean</th><th>Hiện tại</th></tr></thead>
    <tbody>${body || '<tr><td class="l muted" colspan="16">Không có khu nào khớp.</td></tr>'}</tbody></table></div></div>
  <p class="small muted foot-note">TT: trực tiếp · GT: gián tiếp · KH: kế hoạch. Bấm mũi tên cạnh tên khu để xem từng line.</p>`;
}

function linesTable(a, r) {
  const isC2B = a.kind === 'c2b';
  const isOs = a.kind === 'os';
  const head = `<tr><th class="l">Line</th><th class="l">Model</th>${isC2B ? '<th>Takt (s)</th>' : ''}<th>Design</th><th>Running</th>${isC2B ? '<th>KH 8h</th><th>KH tăng ca</th>' : ''}<th>KH tổng</th><th>KH/Capa</th>${isC2B ? '<th>CBD</th>' : ''}${isOs ? '<th>Ép</th><th>Cắt tỉa</th><th>Cắt</th>' : ''}<th>Lean TT</th><th>Lean GT</th>${isOs ? '' : '<th>Hiện tại TT</th><th>Hiện tại GT</th><th>Dư / thiếu</th>'}</tr>`;
  const rows = r.lines.map((l) => {
    const dd = (l.curD ?? 0) + (l.curI ?? 0) - (l.leanD || 0) - (l.leanI || 0);
    return `<tr><td class="l">${esc(l.label)}${l.added ? '<span class="tag">mới</span>' : ''}</td><td class="l">${esc(l.model || '')}${l.stdMissing ? ' <span class="tag" title="Chưa có tiêu chuẩn trong STF STANDARD">thiếu TC</span>' : ''}</td>
      ${isC2B ? `<td>${l.takt ? fmt(l.takt, 2) : ''}</td>` : ''}<td>${fmt(l.design)}</td><td>${fmt(l.running)}</td>
      ${isC2B ? `<td>${fmt(l.plan8)}</td><td>${fmt(l.planOT)}</td>` : ''}<td>${fmt(l.plan)}</td><td>${pct(l.ratio ?? (l.running ? l.plan / l.running : null))}</td>
      ${isC2B ? `<td>${l.cbd ?? ''}</td>` : ''}${isOs ? `<td>${n1(l.leanPress)}</td><td>${n1(l.leanTrim)}</td><td>${n1(l.leanCut)}</td>` : ''}
      <td>${n1(l.leanD)}</td><td>${n1(l.leanI)}</td>${isOs ? '' : `<td>${fmt(l.curD)}</td><td>${fmt(l.curI)}</td><td>${diff(dd)}</td>`}</tr>`;
  }).join('');
  const note = isOs ? `<p class="small muted" style="margin:6px 0 10px">${a.group.includes('P/L') ? 'Line ép Phylon' : 'Line ép outsole'} tính lại từ dữ liệu Cycle OS-Phy (sửa ở Danh mục). Số người đếm theo khu, không theo line.</p>` : '';
  const over = r.lineSum ? `<p class="small muted" style="margin:6px 0 10px">Tổng khu do IE đặt riêng: Capa ${fmt(r.design)}, KH ${fmt(r.plan)} (cộng các line ra Capa ${fmt(r.lineSum.design)}, KH ${fmt(r.lineSum.plan)}).</p>` : '';
  return `<table><thead>${head}</thead><tbody>${rows}</tbody></table>${note}${over}`;
}

const monthlyKey = 'chq-monthly-inputs';
let monthly = {};
try { monthly = JSON.parse(localStorage.getItem(monthlyKey)) || {}; } catch {}
let monthlyError = '';
async function importMonthly(kind, file) {
  busy(true); await nextFrame();
  try {
    const wb = await readWorkbook(file);
    const data = kind === 'hr' ? monthlyHR(wb) : monthlyPlan(wb);
    const next = { ...monthly, [kind]: { ...data, file: file.name } };
    localStorage.setItem(monthlyKey, JSON.stringify(next));
    monthly = next;
    monthlyError = '';
    ui.reviewOnly = false;
    ui.ov = null;
    go(monthly.hr && monthly.plan && !S.master ? 'overview' : 'import');
  } catch (e) {
    monthlyError = `${file.name}: ${e.message}`;
    render();
  } finally { busy(false); }
}

const monthlyHeaders = ['Công đoạn','Line','Plan tháng','Capa tháng','Ngày cao nhất','Lean','HR line','Dư / thiếu'];
async function exportMonthly(factory = false) {
  const { hr, plan } = monthly;
  const lines = monthlyCapacity(plan, hr);
  const original = monthly.baseline?.file;
  const filename = original && /^\d{1,2}(?=월)/.test(original)
    ? original.replace(/^\d{1,2}(?=월)/, String(Number(plan.month.slice(5))))
    : `Capacity-${plan.month}-DRAFT.xlsx`;
  if (factory) {
    const day = $('#planDay').value, regular = $('#regularDay').value;
    if (!day || !regular) { toast('Chọn ngày Plan và ngày 8H.'); return; }
    busy(true);
    try {
      if (!window.JSZip) await loadScript('vendor/jszip.min.js');
      const template = await store.getFile(monthly.baseline.templateKey);
      if (!template) throw Error('Nhập lại file Capacity HQ');
      const buffer = await buildMonthlyWorkbook(window.JSZip, template.bytes, { ...monthly, lines, day, regular });
      const url = URL.createObjectURL(new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
      Object.assign(document.createElement('a'), { href: url, download: filename }).click();
      setTimeout(() => URL.revokeObjectURL(url), 30000);
    } catch (e) { toast(e.message); }
    finally { busy(false); }
    return;
  }
  const x = XLSXlib(), wb = x.utils.book_new();
  const add = (name, rows) => x.utils.book_append_sheet(wb, x.utils.aoa_to_sheet(rows), name);
  add('Capacity', [monthlyHeaders, ...monthlySummary(lines), [],
    ['DRAFT', plan.month, `CTB ${ctbPeriod}`], ['HR', hr.file, hr.direct, hr.indirect], ['Plan', plan.file],
    ['Capa tháng = tổng target CTB × số ngày có kế hoạch của từng chuyền. Plan gồm cả OT.']]);
  add('ASS-STT', [['Khâu','Line','Model','Ngày chạy','Target','Capa tháng','Plan tháng','Lean TT','Lean GT','Lean','HR','Dư / thiếu','Kiểm tra'],
    ...lines.map(l => [l.proc,l.id,l.model || 'No Plan',l.workingDays,l.target,l.capacity,l.qty,l.direct,l.indirect,l.lean,l.actual,l.gap,l.review ? 'Kiểm tra' : ''])]);
  add('CTB', [['Khâu','Line','Model','Dòng CTB','Direct','Indirect','Total','Mã khác nhóm'],
    ...lines.flatMap(l => l.candidates.map(c => [l.proc,l.id,c.model,c.row,c.direct,c.indirect,c.lean,l.mismatch.join('; ')]))]);
  add('Baseline', [['Tháng','Line','Design','Running'],
    ...Object.entries(monthly.baseline?.lines || {}).map(([key, v]) => [monthly.baseline.month,key,v.design,v.running])]);
  x.writeFile(wb, monthly.baseline?.factory ? `Capacity-${plan.month}-summary.xlsx` : filename);
}

function monthlyView() {
  const { hr, plan, baseline } = monthly;
  const input = (kind, title, hint, meta) => {
    const data = monthly[kind];
    return `<div class="pipe-row drop-zone ${data ? 'done' : 'active'}" data-drop="monthly-${kind}">
      <span class="pipe-n">${kind === 'hr' ? 1 : 2}</span>
      <div class="pipe-info"><h3>${title}</h3><p class="muted small">${hint}</p></div>
      <div class="pipe-files">${data ? fileList([fileRow(data.file, meta, `data-act="clear-monthly-${kind}"`)]) : ''}</div>
      <div class="drop pipe-act"><button class="ic-btn bordered" data-act="monthly-${kind}" title="${title}" aria-label="${title}">${icon('upload')}</button></div></div>`;
  };
  const bar = `<div class="panel table-panel"><div class="panel-hd"><h2>Capacity tháng</h2><span>Database CTB ${ctbPeriod}</span></div>
    <div class="pipe">${input('hr', 'Danh sách nhân sự', 'HR · Worknm / TYPE', hr && `${fmt(hr.direct)} TT · ${fmt(hr.indirect)} GT`)}
    ${input('plan', 'Kế hoạch sản xuất', 'Plan · ASS / STT', plan && esc(plan.month))}
    ${baseline ? `<div class="pipe-row done"><span class="pipe-n">3</span><div class="pipe-info"><h3>Capacity HQ</h3><p class="small muted">Design / Running · ${esc(baseline.month)}</p></div>
    <div class="pipe-files">${fileList([fileRow(baseline.file, `${Object.keys(baseline.lines).length} ASS / STT`, 'data-act="clear-monthly-baseline"')])}</div></div>` : ''}</div>
    ${monthlyError ? `<p class="panel-body" role="alert"><strong>Không thể nhập file. Dữ liệu trước đó được giữ nguyên.</strong> ${esc(monthlyError)}</p>` : ''}
    </div>`;
  const legacy = CREATE_ONLY || !S.master ? `<button class="btn" data-act="pick-capa">${icon('upload')}Nhập file Capacity HQ tháng trước</button>` : '';
  const inputs = bar + legacy;
  if (!hr || !plan) return inputs;
  const lines = monthlyCapacity(plan, hr);
  const table = (headers, rows) => `<div class="table-wrap"><table><thead><tr>${headers.map(h => `<th>${h}</th>`).join('')}</tr></thead><tbody>${rows.map(r => `<tr>${r.map(v => `<td>${v}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`;
  const summary = monthlySummary(lines).map(row => row.map((v, i) => !i ? v : v == null ? '–' : fmt(v, 1)));
  const review = lines.filter(l => l.review);
  const checking = CREATE_ONLY ? ui.reviewOnly && review.length > 0 : ui.tab === 'checks';
  const detail = (checking ? review : lines).map(l => {
    const notes = l.mismatch.map(esc);
    if (l.tie) notes.push('Đồng hạng');
    if (l.actual == null) notes.push('Thiếu HR');
    for (const c of l.candidates) if (c.lean == null) notes.push(`CTB? ${esc(c.model)}`);
    const model = l.candidates.length ? `<details><summary>${esc(l.model)}</summary>${l.candidates.map(c =>
      `${esc(c.model)}: ${c.lean == null ? '?' : `${c.direct} + ${c.indirect} = ${c.lean} (CTB ${c.row})`}`).join('<br>')}</details>` : 'No Plan';
    const prior = baseline?.lines[`${l.proc}:${l.id}`];
    return [l.proc, esc(l.id), model, fmt(l.qty), fmt(l.capacity), l.workingDays, fmt(l.target), fmt(l.peak), fmt(l.direct, 1), fmt(l.indirect, 1), fmt(l.lean, 1), fmt(l.actual), fmt(l.gap, 1), notes.join('<br>'),
      ...(baseline ? [fmt(prior?.design), fmt(prior?.running)] : [])];
  });
  const dates = [...new Set(lines.flatMap(l => Object.keys(l.days)))].sort().map(d => `<option>${esc(d)}</option>`).join('');
  const factory = baseline?.templateKey ? `<p class="small">Mẫu 10 sheet giữ Design, Running và các khu vực ngoài ASS/STT từ file gốc. OT = Plan trừ 8H.</p>
    ${hr.groups ? `<div class="row"><label>Plan <select id="planDay"><option value="">...</option>${dates}</select></label>
      <label>8H <select id="regularDay"><option value="">...</option>${dates}</select></label>
      <button class="btn primary" data-act="monthly-factory">${icon('download')}Xuất mẫu 10 sheet</button></div>` : '<p>Nhập lại file HR để cập nhật bảng nhân sự.</p>'}` : '';
  return inputs + `<div class="panel table-panel"><div class="panel-hd"><h2>${esc(plan.month)} · ASS / STT</h2><span>HR: ${fmt(hr.direct + hr.indirect)} · DRAFT</span></div>
    ${table(monthlyHeaders, summary)}
    <div class="panel-body"><p class="small">Capa tháng ước tính theo target CTB và số ngày chạy từng chuyền. Plan gồm cả OT. Dư/thiếu = HR chuyền đang chạy trừ Lean.</p>
    ${factory}<button class="btn ${factory ? '' : 'primary'}" data-act="monthly-export">${icon('download')}Xuất tóm tắt 4 sheet</button></div></div>
    <div class="panel table-panel"><div class="panel-hd"><h2>Chi tiết chuyền</h2>
    ${(!CREATE_ONLY && S.master) || !review.length ? '' : `<button class="btn" ${CREATE_ONLY ? 'data-act="review-lines"' : `data-go="${checking ? 'detail' : 'checks'}"`}>${checking ? 'Tất cả' : 'Kiểm tra'} (${checking ? lines.length : review.length})</button>`}</div>
    ${table(['Công đoạn','Line','Model','Plan tháng','Capa tháng','Ngày chạy','CTB / ngày','Ngày cao nhất','Lean TT','Lean GT','Lean','HR','Dư / thiếu','Kiểm tra',
      ...(baseline ? [`Design ${esc(baseline.month)}`, `Running ${esc(baseline.month)}`] : [])], detail)}</div>`;
}

function viewImport() {
  const f = S.files || {};
  const when = (x) => (x?.at ? new Date(x.at).toLocaleString(LOCALE) : '');
  const hr = S.hr, pl = S.plans;
  return `
  <details class="panel dash-fold" ${monthly.hr || monthly.plan || monthly.baseline || monthlyError ? 'open' : ''}><summary>Capacity tháng</summary>${monthlyView()}</details>
  <div class="panel table-panel">
    <div class="panel-hd"><h2>Dữ liệu của tháng</h2>${S.master ? `<button class="ic-btn sm bordered" data-act="new-run" title="Tạo lần tính mới" aria-label="Tạo lần tính mới">${icon('plus')}</button>` : '<span></span>'}</div>
    <div class="pipe">
      <div class="pipe-row drop-zone ${S.master ? 'done' : 'active'}" data-drop="capa">
        <span class="pipe-n">1</span>
        <div class="pipe-info"><h3>File Capacity HQ tháng trước</h3><p class="muted small">Danh mục khu, line, tiêu chuẩn và cách gán nhân sự.</p></div>
        <div class="pipe-files">${S.master ? fileList([fileRow(f.capa?.name || '', `${S.master.areas.length} khu · ${Object.keys(S.master.hrMap).length} nhóm · ${when(f.capa)}`, null)]) : '<span class="muted small">Chưa nhập</span>'}</div>
        <div class="drop pipe-act"><button class="ic-btn bordered ${S.master ? '' : 'pri'}" data-act="pick-capa" title="${S.master ? 'Nhập lại file Capacity HQ' : 'Chọn file Capacity HQ'}" aria-label="${S.master ? 'Nhập lại' : 'Chọn file Capacity HQ'}">${icon('upload')}</button></div>
      </div>
      <div class="pipe-row drop-zone ${hr && !S.hrFromCapa ? 'done' : S.master ? 'active' : 'locked'}" data-drop="hr">
        <span class="pipe-n">2</span>
        <div class="pipe-info"><h3>Danh sách nhân sự</h3><p class="muted small">Đọc sheet List mới nhất (kể cả sheet ẩn), tự pivot.</p></div>
        <div class="pipe-files">${hr ? fileList([fileRow(f.hr?.name || '', `${fmt(hr.total.direct)} TT · ${fmt(hr.total.indirect)} GT · ${hr.rows.length} nhóm`, S.hrFromCapa ? null : 'data-act="del-hr"')]) : '<span class="muted small">Chưa nhập</span>'}</div>
        <div class="drop pipe-act"><button class="ic-btn bordered ${S.master && (!S.files?.hr || S.hrFromCapa) ? 'pri' : ''}" data-act="pick-hr" ${S.master ? '' : 'disabled'} title="Chọn file nhân sự HR" aria-label="Chọn file nhân sự">${icon('upload')}</button></div>
      </div>
      <div class="pipe-row drop-zone ${pl && !S.plansFromCapa ? 'done' : S.master ? 'active' : 'locked'}" data-drop="plan">
        <span class="pipe-n">3</span>
        <div class="pipe-info"><h3>Kế hoạch sản xuất</h3><p class="muted small">Production Plan (Lasting NB) và Plan D, chọn cùng lúc.</p></div>
        <div class="pipe-files">${pl ? fileList(S.planLog?.files?.length ? S.planLog.files.map((x) => fileRow(x.name, x.kind === 'nb' ? Object.values(S.monthPlans || {}).filter((m) => m.deptPlans?.file === x.name).map((m) => m.deptPlans.month).sort().map((ym) => `Tháng ${mOfYm(ym)}`).join(' · ') || (x.month ? `Tháng ${mOfYm(x.month)}` : '') : x.kind === 'd' ? `Plan D · sheet ${esc(x.sheet || '')}` : 'Sheet Capa C2B', `data-act="del-plan" data-file="${esc(x.name)}"`)) : [fileRow(f.plan?.name || '', when(f.plan), null)]) : '<span class="muted small">Chưa nhập</span>'}</div>
        <div class="drop pipe-act"><button class="ic-btn bordered ${S.plansFromCapa ? 'pri' : ''}" data-act="pick-plan" ${S.master ? '' : 'disabled'} title="Chọn 1 hoặc 2 file kế hoạch" aria-label="Chọn file kế hoạch">${icon('upload')}</button></div>
      </div>
      ${S.master ? `<div class="pipe-row drop-zone ${S.files?.pa || S.files?.side ? 'done' : ''}" data-drop="std">
        <span class="pipe-n">4</span>
        <div class="pipe-info"><h3>File PA và file data rời</h3><p class="muted small">Thư mục PA, file data rời và bảng chu kỳ khu tập trung.</p></div>
        <div class="pipe-files">${stdListView() || '<span class="muted small">Tuỳ chọn</span>'}</div>
        <div class="drop pipe-act"><div class="row"><button class="ic-btn bordered ${S.files?.pa || S.files?.side ? '' : 'pri'}" data-act="pick-std-dir" title="Chọn thư mục PA" aria-label="Chọn thư mục PA">${icon('folder')}</button><button class="ic-btn bordered" data-act="pick-std" title="Chọn file rời" aria-label="Chọn file rời">${icon('upload')}</button></div></div>
      </div>` : ''}
    </div>
  </div>
  ${S.master ? `${planLogView()}
  ${paLogView()}
  ${sideLogView()}
  ${procLogView()}
  <div class="panel backup-bar">
    <div><h2>Sao lưu</h2><p class="muted small">Dữ liệu chỉ lưu trong trình duyệt máy này (không có họ tên).</p></div>
    <div class="row">
      <button class="ic-btn bordered" data-act="backup" title="Lưu dữ liệu ra file JSON" aria-label="Lưu dữ liệu ra file">${icon('save')}</button>
      <button class="ic-btn bordered" data-act="restore" title="Mở dữ liệu đã lưu (JSON)" aria-label="Mở dữ liệu đã lưu">${icon('upload')}</button>
      <span class="mh-sep" aria-hidden="true"></span>
      <button class="ic-btn bordered danger" data-act="reset" title="Xoá dữ liệu trên máy này" aria-label="Xoá dữ liệu trên máy này">${icon('trash')}</button>
    </div>
  </div>` : ''}`;
}

function paLogView() {
  const L = S.paLog;
  if (!L) return '';
  const v = (x) => (x === null || x === undefined ? '—' : n1(x) || '0');
  const ch = new Map(L.changes.map((c) => [`${c.model.toUpperCase()}|${c.proc}|${c.level}`, c]));
  const cell = (r, k) => { const c = r.proc && ch.get(`${r.model.toUpperCase()}|${r.proc}|${r.target}`); const b = c?.before?.[k]; const a = k === 'd' ? r.direct : r.indirect || null; return c?.before && b !== a ? `<span class="muted">${v(b)} →</span> <b>${v(a)}</b>` : v(a); };
  const bad = L.files.filter((f) => !f.n);
  return `<div class="panel table-panel" id="paLog">
    <div class="panel-hd"><h2>Tiêu chuẩn đọc từ file PA</h2><span>${L.files.length} file, ${L.rows.length} tiêu chuẩn</span></div>
    <p class="muted small panel-note">${L.folder ? `Thư mục <b>${esc(L.folder)}</b> · ` : ''}Cùng model, công đoạn và target thì lấy bản cập nhật mới nhất (ô UPDATE DATE, nếu không có thì ngày ở tên file, rồi ngày sửa file). Dòng có cột “Ghi vào” đã được dùng để tính Lean; các công đoạn khác để tham khảo, nhập vào khu ở Danh mục nếu cần.</p>
    <div class="table-wrap" style="max-height:520px"><table><thead><tr><th class="l">Model</th><th class="l">Công đoạn</th><th>Target</th><th>Trực tiếp</th><th>Gián tiếp</th><th class="l">Ghi vào</th><th class="l">Cập nhật</th><th class="l">File</th></tr></thead><tbody>
    ${L.rows.map((r) => `<tr><td class="l"><b>${esc(r.model)}</b></td><td class="l">${esc(r.process)}</td><td>${fmt(r.target)}</td><td>${cell(r, 'd')}</td><td title="${esc(r.indirectParts)}">${cell(r, 'i')}</td><td class="l small">${r.applied ? esc(r.applied) : '<span class="muted">tham khảo</span>'}</td><td class="l small" title="${r.dateFrom ? `Theo ${esc(r.dateFrom)}` : ''}">${r.date ? esc(r.date.split('-').reverse().join('/')) : '<span class="muted">—</span>'}${r.older?.length ? `<br><span class="muted">bỏ ${r.older.length} bản cũ hơn</span>` : ''}</td><td class="l small muted"${r.older?.length ? ` title="${esc(r.older.map((o) => `${o.file} (${o.date || 'không rõ ngày'}): ${o.direct}/${o.indirect ?? '—'}`).join('\n'))}"` : ''}>${esc(r.path)} · ${esc(r.sheet)}</td></tr>`).join('')}
    </tbody></table></div>
    ${bad.length ? `<p class="small muted panel-note">Không thấy bảng PA trong ${bad.length} file: ${bad.slice(0, 8).map((f) => esc(f.name)).join(', ')}${bad.length > 8 ? '…' : ''}</p>` : ''}
  </div>`;
}

function procLogView() {
  const L = S.procLog;
  if (!L?.rows.length) return '';
  const v = (x) => (x === null || x === undefined ? '—' : n1(x) || '0');
  const chg = (a, b) => (a === b || (a ?? 0) === (b ?? 0) ? v(b) : `<span class="muted">${v(a)} →</span> <b>${v(b)}</b>`);
  return `<div class="panel table-panel" id="procLog">
    <div class="panel-hd"><h2>Khu tập trung tính từ bảng chu kỳ</h2><span>${L.rows.length} khu</span></div>
    <p class="muted small panel-note">Số người = kế hoạch từng model trong ngày cao nhất × thời gian chu kỳ ÷ thời gian làm việc, làm tròn lên. Painting và UV lấy số người có sẵn trong sheet.</p>
    <div class="table-wrap"><table><thead><tr><th class="l">Khu</th><th class="l">Xưởng</th><th>KH/ngày</th><th>Lean TT</th><th>Lean GT</th><th class="l">Lấy theo</th></tr></thead><tbody>
    ${L.rows.map((r) => `<tr><td class="name">${esc(r.name)}<div class="small muted">${esc(r.file)}</div></td><td class="l">${r.plant ? esc(PLANT_NAME[xuongOfArea(S.master.areas.find((a) => a.id === r.area) || { plant: r.plant, group: '', name: '' })] || r.plant) : ''}</td>
      ${r.after ? `<td>${chg(r.before.plan, r.after.plan)}</td><td>${chg(r.before.leanD, r.after.leanD)}</td><td>${chg(r.before.leanI, r.after.leanI)}</td>` : '<td colspan="3" class="muted">không đổi</td>'}
      <td class="l small">${esc(r.note || '')}${r.people !== undefined ? ` · ${n1(r.people)} người trước làm tròn` : ''}${r.missing?.length ? `<div class="warn-text">Model chưa có chu kỳ (tính 0 người): ${esc(r.missing.join(', '))}</div>` : ''}</td></tr>`).join('')}
    </tbody></table></div>
  </div>`;
}

function sideLogView() {
  const L = S.sideLog;
  if (!L) return '';
  const v = (x) => (x === null || x === undefined ? '—' : n1(x) || '0');
  const chg = (a, b) => (a === b || (a ?? 0) === (b ?? 0) ? v(b) : `<span class="muted">${v(a)} →</span> <b>${v(b)}</b>`);
  return `<div class="panel table-panel" id="sideLog">
    <div class="panel-hd"><h2>Kết quả lần nhập data gần nhất</h2><span>${L.changes.length} cập nhật</span></div>
    <p class="muted small panel-note">${L.files.map((f) => `${esc(f.name)}: ${f.rows ? `${f.matched}/${f.rows} dòng có khu` : 'không thấy bảng tổng hợp'}`).join(' · ')}</p>
    ${L.changes.length ? `<div class="table-wrap"><table><thead><tr><th class="l">Khu</th><th class="l">Xưởng</th><th>KH/ngày</th><th>Lean TT</th><th>Lean GT</th><th class="l">Ghi chú</th></tr></thead><tbody>
    ${L.changes.map((c) => `<tr><td class="name">${esc(c.name)}</td><td class="l">${esc(PLANT_NAME[c.plant] || c.plant)}</td><td>${chg(c.before.plan, c.after.plan)}</td><td>${chg(c.before.leanD, c.after.leanD)}</td><td>${chg(c.before.leanI, c.after.leanI)}</td><td class="l small muted">${c.sharedFrom ? `chia từ dòng tổng ${esc(c.sharedFrom)} theo tỉ lệ cũ` : c.adjusted !== null && c.adjusted !== undefined ? `IE chỉnh từ ${n1(c.adjusted)}` : ''}</td></tr>`).join('')}
    </tbody></table></div>` : ''}
    ${L.unmatched.length ? `<h3 style="margin-top:14px">Chưa có khu trong danh mục (${L.unmatched.length})</h3><p class="muted small">Các dòng này không được tính. Dòng tổng của các line đánh số (ví dụ Computer Stitching 01…32) app tự chia; các dòng còn lại hãy thêm khu ở Danh mục → Khu nhập tay.</p>
      <ul class="small" style="padding-left:18px">${L.unmatched.map((u) => `<li>${esc(u.name)}${u.plant ? ` · Plant ${esc(u.plant)}` : ''}: KH ${n1(u.plan)}, Lean ${n1(u.leanD)} <span class="muted">(${esc(u.sheet)})</span></li>`).join('')}</ul>` : ''}
  </div>`;
}

function viewHr() {
  const rows = (S.hr?.rows || []).map((r) => ({ ...r, t: S.master.hrMap[r.key] }));
  const nUn = rows.filter((r) => !r.t || !areaById(r.t.area)).length;
  const nAuto = rows.filter((r) => r.t?.auto).length;
  const q = ui.hrSearch.trim().toLowerCase();
  const shown = rows.filter((r) => (ui.hrFilter === 'un' ? !r.t || !areaById(r.t.area) : ui.hrFilter === 'auto' ? r.t?.auto : true))
    .filter((r) => !q || `${r.plant} ${r.dept} ${r.line} ${otherByKey(r.t?.other)?.dept || ''} ${areaLabel(areaById(r.t?.area))}`.toLowerCase().includes(q));
  const hasOthers = !!S.master.others?.length;
  const otherCell = (r) => {
    const o = otherByKey(r.t?.other);
    return `<td class="l" style="min-width:220px"><select class="input" data-hrother data-cur="${esc(o?.key || '')}" aria-label="Dòng sheet 기타인원"><option value="">— Không qua 기타인원 —</option>${o ? `<option value="${esc(o.key)}" selected>${esc(otherLabel(o))}</option>` : ''}</select></td>`;
  };
  const lineOpts = (areaId, cur) => {
    const res = OUT.areas.get(areaId);
    if (!res || !res.lines.length) return '';
    const a = areaById(areaId);
    if (!['c2b', 'stockfit'].includes(a.kind)) return '';
    return `<select class="input" data-hrline="${esc(areaId)}" aria-label="Line"><option value="">— cả khu —</option>${res.lines.map((l) => `<option ${l.label === cur ? 'selected' : ''}>${esc(l.label)}</option>`).join('')}</select>`;
  };
  const list = shown.slice(0, 400).map((r) => `<tr data-key="${esc(r.key)}">
      <td class="l">${esc(r.plant)}</td><td class="l">${esc(r.dept)}</td><td class="l">${esc(r.line)}</td><td>${fmt(r.direct)}</td><td>${fmt(r.indirect)}</td>
      ${hasOthers ? otherCell(r) : ''}<td class="l" style="min-width:280px"><select class="input" data-hrarea data-cur="${esc(r.t?.area || '')}" aria-label="Tính vào khu"${r.t?.other ? ' disabled title="Nhóm này đi qua sheet 기타인원: muốn đổi khu, hãy chọn dòng khác ở cột Sheet 기타인원."' : ''}><option value="">— Chưa gán —</option>${r.t?.area && areaById(r.t.area) ? `<option value="${esc(r.t.area)}" selected>${esc(areaLabel(areaById(r.t.area)))}</option>` : ''}</select></td>
      <td class="l" style="min-width:140px">${r.t?.area ? lineOpts(r.t.area, r.t.line) : ''}</td>
      <td class="l">${r.t?.auto ? `<button class="ic-btn sm bordered ok-btn" data-confirm-auto title="Xác nhận cách gán này" aria-label="Xác nhận">${icon('check')}</button>` : ''}</td></tr>`).join('');
  return `
  <div class="toolbar">
    <div class="seg" role="group" aria-label="Lọc">
      <button data-hrf="all" aria-pressed="${ui.hrFilter === 'all'}">Tất cả (${rows.length})</button>
      <button data-hrf="un" aria-pressed="${ui.hrFilter === 'un'}">Chưa gán (${nUn})</button>
      <button data-hrf="auto" aria-pressed="${ui.hrFilter === 'auto'}">Tự đoán (${nAuto})</button>
    </div>
    <input class="input search" type="search" id="hrSearch" placeholder="Tìm plant, dept, line, khu…" value="${esc(ui.hrSearch)}" aria-label="Tìm nhóm nhân sự" />
    <span class="spacer"></span>
    ${nAuto ? `<button class="btn small" data-act="confirm-all-auto" title="Xác nhận tất cả tự đoán" aria-label="Xác nhận tất cả tự đoán">${icon('check')}<span>${nAuto}</span></button>` : ''}
  </div>
  ${rows.length ? `<div class="panel table-panel"><div class="table-wrap"><table><thead><tr><th class="l">Plant</th><th class="l">Dept</th><th class="l">Line</th><th>Trực tiếp</th><th>Gián tiếp</th>${hasOthers ? '<th class="l">Sheet 기타인원</th>' : ''}<th class="l">Tính vào khu (표지)</th><th class="l">Line</th><th></th></tr></thead>
  <tbody>${list || `<tr><td class="l muted" colspan="${hasOthers ? 9 : 8}">Không có nhóm nào.</td></tr>`}</tbody></table></div></div>
  ${shown.length > 400 ? `<p class="small muted foot-note">Đang hiện 400 / ${shown.length} nhóm, hãy dùng ô tìm kiếm.</p>` : ''}` : `<div class="panel empty"><h2>Chưa có danh sách nhân sự</h2><p>Đưa file HR vào ở mục Nhập dữ liệu.</p><button class="btn primary" data-go="import">${icon('upload')}Nhập dữ liệu</button></div>`}`;
}
const otherByKey = (k) => (k ? (S.master?.others || []).find((o) => o.key === k) : null);
const otherLabel = (o) => `${o.group} · ${o.dept}`;
let _otherOpts = null;
function otherOptions() {
  if (_otherOpts?.m === S.master) return _otherOpts.html;
  const groups = new Map();
  for (const o of S.master.others || []) { if (!groups.has(o.group)) groups.set(o.group, []); groups.get(o.group).push(o); }
  const html = [...groups].map(([g, list]) => `<optgroup label="${esc(g)}">${list.map((o) => `<option value="${esc(o.key)}">${esc(o.dept)} → ${esc(areaLabel(areaById(o.area)))}${o.line ? ` · ${esc(o.line)}` : ''}</option>`).join('')}</optgroup>`).join('');
  _otherOpts = { m: S.master, html };
  return html;
}
let _opts = null;
function areaOptions() {
  if (_opts && _opts.m === S.master) return _opts.html;
  // xưởng A → E; inside a xưởng the groups and areas keep the order of sheet 표지
  const groups = new Map();
  for (const a of S.master.areas) {
    const x = xuongOfArea(a) || a.plant || '';
    const g = `${x}\u0000${PLANT_NAME[x] || a.plant} · ${a.group}`;
    (groups.get(g) || groups.set(g, []).get(g)).push(a);
  }
  const keys = [...groups.keys()].map((k, i) => ({ k, i })).sort((p, q) => (p.k.split('\u0000')[0] < q.k.split('\u0000')[0] ? -1 : p.k.split('\u0000')[0] > q.k.split('\u0000')[0] ? 1 : p.i - q.i));
  let html = '';
  for (const { k } of keys) {
    html += `<optgroup label="${esc(k.split('\u0000')[1])}">${groups.get(k).map((a) => `<option value="${esc(a.id)}">${esc(a.name + officeHint(a))}${a.type === 'Indirect' ? ' (gián tiếp)' : ''}</option>`).join('')}</optgroup>`;
  }
  _opts = { m: S.master, html };
  return html;
}

function numInput(path, v, label) {
  return `<input class="input num" inputmode="decimal" data-path="${esc(path)}" value="${v ?? ''}" aria-label="${esc(label)}" />`;
}
function viewMaster() {
  const M = S.master;
  const tabs = [['manual', 'Khu nhập tay', 'list'], ['c2b', 'Line C2B', 'chart'], ['stockfit', 'Dán (Stockfit)', 'folder'], ['cycle', 'Outsole, Phylon (cycle)', 'clock'], ['std', 'Tiêu chuẩn', 'book'], ['config', 'Thông số', 'sliders']];
  let body = '';
  if (ui.master === 'manual') {
    const rows = M.areas.map((a, i) => ({ a, i })).filter(({ a }) => a.kind === 'manual' && !a.mirrorD);
    body = `<p class="muted small">Các khu không có sheet tính riêng (Cutting, Computer Stitching, Pre-stitching, Insole…). Nhập KH và tiêu chuẩn Lean theo file data rời của tháng. Số người hiện tại vẫn lấy từ HR.</p>
    <div class="table-wrap"><table><thead><tr><th class="l">Khu vực</th><th>Design</th><th>Running</th><th>KH/ngày</th><th>Lean TT</th><th>Lean GT</th><th class="l">Ghi chú</th></tr></thead><tbody>
    ${rows.map(({ a, i }) => `<tr><td class="name">${esc(a.name)}<div class="small muted">${esc(PLANT_NAME[xuongOfArea(a)])} · ${esc(a.group)}</div></td>
      ${a.planFrom ? `<td colspan="3" class="muted small">Theo ${esc(areaById(a.planFrom)?.name || '')}</td>` : `<td>${numInput(`areas.${i}.manual.design`, a.manual.design, 'Design')}</td><td>${numInput(`areas.${i}.manual.running`, a.manual.running, 'Running')}</td><td>${numInput(`areas.${i}.manual.plan`, a.manual.plan, 'KH')}</td>`}
      <td>${numInput(`areas.${i}.manual.leanD`, a.manual.leanD, 'Lean trực tiếp')}</td><td>${a.mirrorI ? '<span class="muted small">= hiện tại</span>' : numInput(`areas.${i}.manual.leanI`, a.manual.leanI, 'Lean gián tiếp')}</td><td class="l small muted">${a.source ? `${esc(a.source.file)}<br>${new Date(a.source.at).toLocaleDateString(LOCALE)}` : ''}</td></tr>`).join('')}
    </tbody></table></div>`;
  } else if (ui.master === 'c2b') {
    body = `<p class="muted small">Design capa của từng line C2B (để trống: lấy theo KH 8h). Running capa = Design + Design/8 khi có tăng ca.</p><div class="grid cols-2">` +
      Object.entries(M.c2bLines).map(([k, lines]) => `<div class="panel table-panel"><div class="panel-hd"><h3>Xưởng ${k.split('|')[0]} · ${k.endsWith('ASS') ? 'Ráp (Assembly)' : 'May (Stitching)'}</h3></div>
      <div class="table-wrap"><table><thead><tr><th class="l">Line</th><th>Design capa</th><th>Running (gõ đè)</th></tr></thead><tbody>
      ${lines.map((l, i) => `<tr><td class="l">${esc(l.label)}</td><td>${numInput(`c2bLines.${k}.${i}.design`, l.design, `Design ${l.label}`)}</td><td>${numInput(`c2bLines.${k}.${i}.running`, l.running, `Running ${l.label}`)}</td></tr>`).join('')}
      </tbody></table></div></div>`).join('') + '</div>';
  } else if (ui.master === 'stockfit') {
    const rows = M.stockfitLines.map((l, i) => ({ l, i })).filter(({ l }) => !l.linked);
    body = `<p class="muted small">Line Stockfit chính lấy KH theo line ráp và tiêu chuẩn theo STF STANDARD. Các khu dưới đây (1st, MID WASH + UV, Washing, Buffing, Painting) nhập tay.</p>
    <div class="table-wrap"><table><thead><tr><th class="l">Khu</th><th class="l">Line</th><th class="l">Model</th><th>Design</th><th>Running</th><th>KH 8h</th><th>KH tăng ca</th><th>Lean TT</th><th>Lean GT</th></tr></thead><tbody>
    ${rows.map(({ l, i }) => `<tr><td class="l small">${esc(l.area)}</td><td class="l">${esc(l.label)}</td><td class="l small">${esc(l.model)}</td>
      <td>${numInput(`stockfitLines.${i}.design`, l.design, 'Design')}</td><td>${numInput(`stockfitLines.${i}.running`, l.running, 'Running')}</td><td>${numInput(`stockfitLines.${i}.plan8`, l.plan8, 'KH 8h')}</td><td>${numInput(`stockfitLines.${i}.planOT`, l.planOT, 'KH tăng ca')}</td>
      <td>${numInput(`stockfitLines.${i}.leanD`, l.leanD, 'Lean TT')}</td><td>${numInput(`stockfitLines.${i}.leanI`, l.leanI, 'Lean GT')}</td></tr>`).join('')}
    </tbody></table></div>`;
  } else if (ui.master === 'cycle') {
    const rows = (M.cycle || []).map((c, i) => ({ c, i })).filter(({ c }) => c.model || c.target);
    const f = [['moldDesign', 'Khuôn design'], ['moldRunning', 'Khuôn running'], ['cavity', 'Đôi/khuôn'], ['moldPerOp', 'Khuôn/người'], ['heatTime', 'Ép (s)'], ['opTime', 'Thao tác (s)'], ['target', 'Target/ngày'], ['outTrim', 'SL trimming/ca'], ['outHotTrim', 'SL hot trim/ca'], ['outCutRubber', 'SL cắt rubber/ca']];
    body = `<p class="muted small">Dữ liệu ép outsole (sheet Cycle OS-Phy). App tính lại số vòng, capa, số khuôn cần và số người ép / cắt tỉa: một ca = ${fmt(M.config.osShiftSeconds)} giây, running = ${pct(M.config.osRunFactor)}.</p>
    <div class="table-wrap"><table><thead><tr><th class="l">Line</th><th class="l">AG/CC</th><th class="l">Model</th>${f.map(([, l]) => `<th>${l}</th>`).join('')}<th>Người ép</th></tr></thead><tbody>
    ${rows.map(({ c, i }) => { const x = OUT.cycle[i]; return `<tr><td class="l">${esc(c.line)}</td><td class="l">${esc(c.region)}</td><td class="l">${esc(c.model)}</td>${f.map(([k, l]) => `<td>${numInput(`cycle.${i}.${k}`, c[k], l)}</td>`).join('')}<td>${n1(x?.press)}</td></tr>`; }).join('')}
    </tbody></table></div>
    ${(() => {
      const pr = (M.phylon || []).map((c, i) => ({ c, i })).filter(({ c }) => c.model || c.target);
      if (!pr.length) return '';
      const g = [['moldDesign', 'Khuôn design'], ['moldRunning', 'Khuôn running'], ['cavity', 'Đôi/khuôn'], ['moldPerOp', 'Khuôn/người'], ['totalTime', 'Chu kỳ (s)'], ['target', 'Target/ngày']];
      return `<h3 style="margin-top:18px">Phylon</h3><p class="muted small">Một ca = ${fmt(M.config.plShiftSeconds || 27000)} giây, running = ${pct(M.config.plRunFactor || 0.95)}. Target lấy theo Plan D (khối PHYLON) khi nhập kế hoạch.</p>
      <div class="table-wrap"><table><thead><tr><th class="l">Line</th><th class="l">AG/CC</th><th class="l">Model</th>${g.map(([, l]) => `<th>${l}</th>`).join('')}<th>Người ép</th><th>Người tỉa</th></tr></thead><tbody>
      ${pr.map(({ c, i }) => { const x = OUT.phylon?.[i]; return `<tr><td class="l">${esc(c.line)}</td><td class="l">${esc(c.region)}</td><td class="l">${esc(c.model)}</td>${g.map(([k, l]) => `<td>${numInput(`phylon.${i}.${k}`, c[k], l)}</td>`).join('')}<td>${n1(x?.press)}</td><td>${n1(x?.trim)}</td></tr>`; }).join('')}
      </tbody></table></div>`;
    })()}`;
  } else if (ui.master === 'std') {
    body = `<div class="grid cols-2"><div class="panel table-panel"><div class="panel-hd"><h3>DTB CBD — người theo model</h3></div><p class="muted small panel-note">Dùng khi kế hoạch không ghi sẵn số người. Đưa file PA ở Nhập dữ liệu → Bước 4 để cập nhật theo model và mức target.</p>
      <div class="table-wrap" style="max-height:520px"><table><thead><tr><th class="l">Model</th><th class="l">Công đoạn</th><th>Mức CBD</th><th>Trực tiếp</th><th>Gián tiếp</th><th class="l">Nguồn</th></tr></thead><tbody>
      ${M.cbd.flatMap((m, i) => ['STT', 'STF', 'ASS'].flatMap((p) => Object.entries(m.std[p] || {}).map(([lv, v]) => `<tr><td class="l">${esc(m.model)}${m.added ? ' <span class="tag">mới</span>' : ''}</td><td class="l">${{ STT: 'May', STF: 'Stockfit', ASS: 'Ráp' }[p]}</td><td>${lv}</td><td>${numInput(`cbd.${i}.std.${p}.${lv}`, v, `${m.model} ${p} ${lv}`)}</td><td>${m.added || (m.ind?.[p]?.[lv] !== undefined && m.ind?.[p]?.[lv] !== null) ? numInput(`cbd.${i}.ind.${p}.${lv}`, m.ind[p][lv], `${m.model} ${p} ${lv} gián tiếp`) : `<span class="small muted" title="Chưa có số gián tiếp: app dùng mặc định">${p === 'STT' ? 2 : p === 'ASS' ? 3 : 2}</span>`}</td><td class="l small muted">${m.pa?.[p]?.[lv] ? `PA · ${esc(m.pa[p][lv].file)}` : 'Capacity HQ'}</td></tr>`))).join('')}
      </tbody></table></div></div>
      <div class="panel table-panel"><div class="panel-hd"><h3>STF STANDARD — Stockfit theo model</h3></div><p class="muted small panel-note">Tiêu chuẩn Lean cho line Stockfit chính.</p>
      <div class="table-wrap" style="max-height:520px"><table><thead><tr><th class="l">Khu</th><th class="l">Model</th><th>Trực tiếp</th><th>Gián tiếp</th></tr></thead><tbody>
      ${M.stf.map((s, i) => `<tr><td class="l small">${esc(s.area)}</td><td class="l">${esc(s.model)}${s.added ? ' <span class="tag">mới</span>' : ''}</td><td>${numInput(`stf.${i}.direct`, s.direct, 'Trực tiếp')}</td><td>${numInput(`stf.${i}.indirect`, s.indirect, 'Gián tiếp')}</td></tr>`).join('')}
      </tbody></table></div></div></div>`;
  } else {
    const c = M.config;
    const f = [['workSeconds', 'Thời gian làm việc một ngày (giây)', 'Takt C2B = thời gian × hệ số / KH 8h'], ['taktFactor', 'Hệ số takt C2B', 'File gốc dùng 0,95'], ['hoursPerDay', 'Giờ tính PPH', 'PPH = KH / người / giờ'], ['otHours', 'Giờ tăng ca tính running capa', 'Running = Design + Design / 8 × giờ'], ['osShiftSeconds', 'Một ca ép outsole (giây)', 'Cycle OS-Phy, ô S2'], ['osRunFactor', 'Hệ số running outsole', 'Cycle OS-Phy, ô T2 (file dùng 0,87; slide ghi 90%)']];
    body = `<div class="panel" style="max-width:720px"><div class="panel-body"><ul class="facts">${f.map(([k, l, h]) => `<li><span>${l}<div class="small muted">${h}</div></span>${numInput(`config.${k}`, c[k], l)}</li>`).join('')}</ul></div></div>`;
  }
  return `<div class="master-layout">
    <nav class="subnav" aria-label="Loại danh mục">${tabs.map(([k, l, ic]) => `<button data-mt="${k}" aria-pressed="${ui.master === k}">${icon(ic)}<span>${l}</span></button>`).join('')}</nav>
    <div class="master-body">${body}</div>
  </div>`;
}

/** A model of DTB CBD that the plan name probably means: "U2010B" → "U2010", "MWKAIRS V2" → "MWKAIR V2", "NW574" → "574". */
function guessModel(name, names) {
  const k = (x) => String(x).toUpperCase().replace(/[^A-Z0-9]/g, '');
  const n = k(name);
  if (!n) return null;
  // share of the name that matches at the start and at the end: MWKAIRSV2 ~ MWKAIRV2 (8/9) beats MWKAIR (6/9)
  const score = (c) => {
    const m = k(c);
    if (!m || m === n) return 0;
    let a = 0; while (a < m.length && a < n.length && m[a] === n[a]) a++;
    let b = 0; while (b < m.length - a && b < n.length - a && m[m.length - 1 - b] === n[n.length - 1 - b]) b++;
    return (a + b) / Math.max(m.length, n.length);
  };
  const best = names.map((c) => [c, score(c)]).filter((x) => x[1] >= 0.6 && k(x[0]).length >= 3).sort((a, b) => b[1] - a[1])[0];
  return best ? best[0] : null;
}

function viewChecks() {
  const c = OUT.checks;
  const item = (cls, title, text, list = [], action = '') => `<div class="check ${cls}"><span class="ic">${icon(cls === 'ok' ? 'check' : cls === 'bad' ? 'x' : 'alert')}</span><div><b>${title}</b><p class="muted small">${text}</p>${list.length ? `<ul>${list.map((x) => `<li>${x}</li>`).join('')}</ul>` : ''}${action ? `<div class="check-act">${action}</div>` : ''}</div></div>`;
  const M = S.master;
  const cbdNames = [...new Set(M.cbd.map((x) => x.model.trim()).filter(Boolean))].sort((a, b) => a.localeCompare(b));
  const total = c.hrTotal.direct + c.hrTotal.indirect;
  const inTable = OUT.total.curT;
  const un = c.unassigned;
  const unPeople = un.reduce((s, r) => s + r.direct + r.indirect, 0);
  const autoN = (S.hr?.rows || []).filter((r) => S.master.hrMap[r.key]?.auto).length;
  const missingCbd = [...new Set((S.plans?.models || []).map((m) => m.model).filter((m) => m && !M.cbd.some((x) => x.model.toUpperCase() === modelAs(M.alias, m).toUpperCase())))];
  // models added on this screen whose numbers are still empty
  const emptyNew = M.cbd.filter((x) => x.added && !['ASS', 'STT', 'STF'].some((p) => Object.values(x.std[p] || {}).some((v) => v > 0)));
  const fixModel = (m) => {
    const g = guessModel(m, cbdNames);
    return `<div class="fix-row"><b>${esc(m)}</b>
      ${g ? `<button class="btn small" data-alias="${esc(m)}" data-to="${esc(g)}" title="Dùng tiêu chuẩn ${esc(g)}">${esc(g)}</button>` : ''}
      <select class="input small" data-alias-pick="${esc(m)}" aria-label="Chọn model có cùng tiêu chuẩn với ${esc(m)}"><option value="">Giống model khác…</option>${cbdNames.map((n) => `<option>${esc(n)}</option>`).join('')}</select>
      <button class="ic-btn sm bordered" data-addmodel="${esc(m)}" title="Thêm model mới" aria-label="Thêm model mới ${esc(m)}">${icon('plus')}</button></div>`;
  };
  const parts = [
    item(total === inTable ? 'ok' : 'bad', 'Tổng người khớp với HR', `File HR có ${fmt(total)} người; bảng tổng đang tính ${fmt(inTable)} người${total === inTable ? '. Khớp hoàn toàn.' : `, lệch ${fmt(total - inTable)}.`}`),
    item(un.length ? 'bad' : 'ok', un.length ? `${un.length} nhóm nhân sự chưa gán khu (${fmt(unPeople)} người)` : 'Mọi nhóm nhân sự đã có khu', un.length ? 'Chọn khu cho từng nhóm mới, app sẽ nhớ cho các tháng sau.' : 'Không còn dòng nào chưa khớp.', un.slice(0, 8).map((r) => `${esc(r.plant)} · ${esc(r.dept)} · ${esc(r.line)}: ${r.direct + r.indirect} người`), un.length ? `<button class="btn small primary" data-act="goto-unassigned" title="Gán khu cho ${un.length} nhóm" aria-label="Gán khu cho ${un.length} nhóm">${icon('arrowRight')}<span>${un.length}</span></button>` : ''),
    autoN ? item('warn', `${autoN} nhóm được app tự đoán khu`, 'Kiểm tra lại các nhóm gán tự động theo từ khoá.') : '',
    item(c.missingStd.length ? 'warn' : 'ok', c.missingStd.length ? `${c.missingStd.length} line thiếu tiêu chuẩn` : 'Line nào cũng có tiêu chuẩn người', c.missingStd.length ? 'Tạm lấy theo DTB CBD. Thêm vào STF STANDARD để lưu lại.' : 'Mọi model trong kế hoạch đều có tiêu chuẩn.', c.missingStd.slice(0, 8).map((x) => `<div class="fix-row"><span>${esc(x.line)} <b>${esc(x.model)}</b>${x.leanD !== null ? ` <span class="muted">(${fmt(x.leanD)} TT, ${fmt(x.leanI ?? 0)} GT)</span>` : ''}</span>${x.areaName && x.model ? `<button class="ic-btn sm bordered" data-addstf="${esc(JSON.stringify([x.areaName, x.model, x.leanD, x.leanI]))}" title="Thêm vào STF STANDARD" aria-label="Thêm vào STF STANDARD">${icon('plus')}</button>` : ''}</div>`)),
    missingCbd.length ? item('warn', `${missingCbd.length} model trong kế hoạch chưa có trong DTB CBD`, 'Chọn model dùng chung tiêu chuẩn hoặc thêm model mới.', missingCbd.slice(0, 12).map(fixModel)) : '',
    emptyNew.length ? item('warn', `${emptyNew.length} model mới chưa nhập số người`, 'Đang tính 0 người cho tới khi nhập tiêu chuẩn.', emptyNew.map((x) => esc(x.model)), `<button class="ic-btn sm bordered" data-act="goto-std" title="Nhập số người" aria-label="Nhập số người">${icon('arrowRight')}</button>`) : '',
    M.alias && Object.keys(M.alias).length ? item('ok', 'Model dùng chung tiêu chuẩn', 'Tên kế hoạch tính theo model bên phải.', Object.entries(M.alias).map(([k, v]) => `<div class="fix-row"><span>${esc(k)} → <b>${esc(v)}</b></span><button class="ic-btn sm bordered danger" data-unalias="${esc(k)}" title="Bỏ gộp ${esc(k)}" aria-label="Bỏ gộp ${esc(k)}">${icon('x')}</button></div>`)) : '',
    c.newLines.length ? item('warn', `${c.newLines.length} line mới trong kế hoạch`, 'App đã thêm và lấy Design capa theo KH 8h.', c.newLines.map((x) => esc(x.line))) : '',
  ];
  const nBad = (total !== inTable ? 1 : 0) + (un.length ? 1 : 0);
  const nWarn = (autoN ? 1 : 0) + (c.missingStd.length ? 1 : 0) + (missingCbd.length ? 1 : 0) + (emptyNew.length ? 1 : 0) + (c.newLines.length ? 1 : 0);
  const iss = (S.issues || []).filter((x) => !/SUM\(\s*OFFSET\(/i.test(x.bad || x.text || ''));
  return `<div class="detail-bar">
    <div class="${nBad ? 'bad' : 'ok'}"><span class="lbl">Lỗi</span><b>${nBad}</b></div>
    <div class="${nWarn ? 'warn' : ''}"><span class="lbl">Cảnh báo</span><b>${nWarn}</b></div>
    <div><span class="lbl">Công thức file cũ</span><b>${iss.length}</b></div>
  </div>
  <div class="checks-grid">
    <div class="panel"><div class="panel-hd"><h2>Kiểm tra tháng này</h2><span>${nBad + nWarn ? 'Cần xem lại' : 'Đạt'}</span></div><div class="panel-body">${parts.join('')}</div></div>
    <div class="panel"><div class="panel-hd"><h2>Lỗi công thức Excel cũ</h2><span>Tham khảo</span></div><div class="panel-body">
      ${iss.length ? `<ul class="fx-list small">${iss.map((x) => { if (x.bad !== undefined) return x; const m = /^(\S+): (.*) — các ô cùng cột dùng (.*)$/s.exec(x.text || ''); return m ? { ...x, cell: m[1], bad: m[2], common: m[3] } : x; }).map((x, i, arr) => x.bad !== undefined ? `${i === 0 || arr[i - 1].sheet !== x.sheet ? `</ul><h3 class="fx-sheet">${esc(x.sheet)}</h3><ul class="fx-list small">` : ''}<li class="fx-issue">Ô <b>${esc(x.cell)}</b><span class="fx-lab">Ô này</span><code class="fx">${esc(x.bad)}</code><span class="fx-lab">Các ô cùng cột</span><code class="fx">${esc(x.common)}</code></li>` : `<li class="fx-issue"><b>${esc(x.sheet)}</b>: ${esc(x.text)}</li>`).join('')}</ul>` : '<p class="muted small">Không thấy công thức lệch.</p>'}
    </div></div></div>`;
}

/* ------------------------------------------------------------------ events */
function setPath(obj, path, value) {
  const parts = path.split('.');
  let o = obj;
  for (let i = 0; i < parts.length - 1; i++) {
    const k = parts[i];
    // keys like "A|ASS" contain no dots, numbers index arrays
    o = o[k] ?? (o[k] = {});
  }
  o[parts.at(-1)] = value;
}

function bind(root) {
  $('#ovSel', root)?.addEventListener('change', (e) => { ui.ov = e.target.value ? Number(e.target.value) : null; render(); });
  root.querySelectorAll('[data-ovmonth]').forEach((b) => b.addEventListener('click', () => { openMonth(b.dataset.ovmonth); ui.day = ''; recompute(); render(); }));
  $('#daySel', root)?.addEventListener('change', (e) => { ui.day = e.target.value; recompute(); render(); });
  root.querySelectorAll('[data-ovyear]').forEach((b) => b.addEventListener('click', () => { const ms = ovMonths().filter((m) => m.slice(3) === b.dataset.ovyear); if (ms.length) openMonth(ms.at(-1)); render(); }));
  root.querySelectorAll('[data-week]').forEach((b) => b.addEventListener('click', () => { ui.week = Number(b.dataset.week); ui.day = ''; recompute(); render(); }));
  root.querySelectorAll('[data-ov]').forEach((b) => b.addEventListener('click', () => { ui.ov = null; render(); }));
  root.querySelectorAll('[data-go]').forEach((b) => b.addEventListener('click', () => go(b.dataset.go)));
  root.querySelectorAll('[data-act]').forEach((b) => b.addEventListener('click', () => act(b.dataset.act, b)));
  root.querySelectorAll('[data-plant]').forEach((b) => b.addEventListener('click', () => { ui.plant = b.dataset.plant; render(); }));
  root.querySelectorAll('[data-jump-plant]').forEach((b) => b.addEventListener('click', () => { ui.plant = b.dataset.jumpPlant; go('detail'); }));
  root.querySelectorAll('[data-open]').forEach((b) => b.addEventListener('click', () => { const id = b.dataset.open; ui.open.has(id) ? ui.open.delete(id) : ui.open.add(id); render(); $(`[data-open="${CSS.escape(id)}"]`)?.focus(); }));
  root.querySelectorAll('[data-hrf]').forEach((b) => b.addEventListener('click', () => { ui.hrFilter = b.dataset.hrf; render(); }));
  root.querySelectorAll('[data-vopen]').forEach((b) => b.addEventListener('click', () => openVersion(Number(b.dataset.vopen))));
  root.querySelectorAll('[data-vexport]').forEach((b) => b.addEventListener('click', () => exportVersion(Number(b.dataset.vexport))));
  root.querySelectorAll('[data-vdel]').forEach((b) => b.addEventListener('click', async () => {
    const v = VERS.find((x) => x.id === Number(b.dataset.vdel));
    if (!(await confirmDlg(`Xoá Lần ${v.n} của tháng ${v.month}?`, `Lần tính lưu lúc ${new Date(v.savedAt).toLocaleString(LOCALE)} sẽ bị xoá khỏi máy này. Không thể hoàn tác. Dữ liệu đang làm không bị ảnh hưởng.`, 'Xoá', true))) return;
    await store.deleteVersion(v.id); OV.delete(v.id); if (ui.ov === v.id) ui.ov = null;
    if (S.current?.id === v.id) { delete S.current; save(); }
    await refreshVersions(); render(); toast(`Đã xoá Lần ${v.n} của tháng ${v.month}.`);
  }));
  root.querySelectorAll('[data-mt]').forEach((b) => b.addEventListener('click', () => { ui.master = b.dataset.mt; render(); }));
  const ds = $('#detailSearch', root);
  ds?.addEventListener('input', () => { ui.detailSearch = ds.value; const pos = ds.selectionStart; render(); const n = $('#detailSearch'); n.focus(); n.setSelectionRange(pos, pos); });
  const hs = $('#hrSearch', root);
  hs?.addEventListener('input', () => { ui.hrSearch = hs.value; const pos = hs.selectionStart; render(); const n = $('#hrSearch'); n.focus(); n.setSelectionRange(pos, pos); });
  // the full list of ~150 areas is filled in only when a box is opened, so 500 rows stay light
  const fill = (sel) => {
    if (sel.dataset.filled) return;
    sel.dataset.filled = '1';
    sel.innerHTML = `<option value="">— Chưa gán —</option>${areaOptions()}`;
    sel.value = sel.dataset.cur;
  };
  root.querySelectorAll('select[data-hrarea]').forEach((sel) => { sel.addEventListener('pointerdown', () => fill(sel)); sel.addEventListener('focus', () => fill(sel)); sel.addEventListener('keydown', () => fill(sel)); });
  root.querySelectorAll('select[data-hrarea]').forEach((sel) => sel.addEventListener('change', () => {
    const key = sel.closest('tr').dataset.key;
    // a group sent through a 기타인원 row is counted where that row goes, in Excel too: it is changed in the 기타인원 column
    if (S.master.hrMap[key]?.other) { sel.value = S.master.hrMap[key].area; toast('Nhóm này đi qua sheet 기타인원: muốn đổi khu, hãy chọn dòng khác ở cột Sheet 기타인원.'); return; }
    if (sel.value) S.master.hrMap[key] = { area: sel.value }; else delete S.master.hrMap[key];   // a 표지 area chosen here: not through 기타인원
    save(); recompute(); render(); toast('Đã lưu cách gán.');
  }));
  const fillOther = (sel) => {
    if (sel.dataset.filled) return;
    sel.dataset.filled = '1';
    sel.innerHTML = `<option value="">— Không qua 기타인원 —</option>${otherOptions()}`;
    sel.value = sel.dataset.cur;
  };
  root.querySelectorAll('select[data-hrother]').forEach((sel) => {
    sel.addEventListener('pointerdown', () => fillOther(sel)); sel.addEventListener('focus', () => fillOther(sel)); sel.addEventListener('keydown', () => fillOther(sel));
    sel.addEventListener('change', () => {
      const key = sel.closest('tr').dataset.key;
      const o = otherByKey(sel.value);
      const prev = S.master.hrMap[key];
      if (!o && prev?.other && !prev.typed) {
        // the CT1 formula of the file itself sends this group through that row: Excel keeps counting it there
        sel.value = prev.other;
        toast('Công thức CT1 của file đưa nhóm này qua dòng 기타인원 này. Muốn đổi, hãy chọn một dòng khác.');
        return;
      }
      // the same row the formula already gives: keep the formula in the export (no typed code)
      if (o) S.master.hrMap[key] = { area: o.area, ...(o.line ? { line: o.line } : {}), other: o.key, ...(prev?.other === o.key && !prev.typed ? {} : { typed: true }) };
      else delete S.master.hrMap[key];   // Excel would not count it anywhere: back to "not assigned"
      save(); recompute(); render(); toast(o ? `Đã gán qua 기타인원: ${o.dept} → ${areaLabel(areaById(o.area))}.` : 'Đã bỏ dòng 기타인원: nhóm trở về Chưa gán.');
    });
  });
  root.querySelectorAll('select[data-hrline]').forEach((sel) => sel.addEventListener('change', () => {
    const key = sel.closest('tr').dataset.key;
    const t = S.master.hrMap[key];
    if (t) { if (sel.value) t.line = sel.value; else delete t.line; delete t.auto; }
    save(); recompute(); toast('Đã lưu line.');
  }));
  const setAlias = (from, to) => {
    if (!to) return;
    S.master.alias = { ...(S.master.alias || {}), [from.trim().toUpperCase()]: to };
    save(); recompute(); render(); toast(`${from} sẽ dùng tiêu chuẩn của ${to}.`);
  };
  root.querySelectorAll('[data-alias]').forEach((b) => b.addEventListener('click', () => setAlias(b.dataset.alias, b.dataset.to)));
  root.querySelectorAll('select[data-alias-pick]').forEach((sel) => sel.addEventListener('change', () => setAlias(sel.dataset.aliasPick, sel.value)));
  root.querySelectorAll('[data-unalias]').forEach((b) => b.addEventListener('click', () => {
    delete S.master.alias?.[b.dataset.unalias];
    save(); recompute(); render(); toast(`Đã bỏ gộp ${b.dataset.unalias}.`);
  }));
  root.querySelectorAll('[data-addmodel]').forEach((b) => b.addEventListener('click', () => {
    const model = b.dataset.addmodel;
    // the CBD level = design capa of a line that runs the model this month (nearest level is used anyway)
    const lines = [...(OUT.areas?.values?.() || [])].flatMap((x) => x.lines || []);
    const lv = lines.find((l) => String(l.model || '').includes(model))?.design || 1000;
    const blank = () => ({ ASS: { [lv]: null }, STT: { [lv]: null }, STF: { [lv]: null } });
    if (!S.master.cbd.some((x) => x.model.toUpperCase() === model.toUpperCase())) S.master.cbd.unshift({ category: 'Tay', model, type: '', target: null, added: true, std: blank(), ind: blank() });
    save(); recompute(); ui.master = 'std'; go('master');
    toast(`Đã thêm ${model}. Nhập số người trực tiếp, gián tiếp cho ráp, may, Stockfit.`);
  }));
  root.querySelectorAll('[data-addstf]').forEach((b) => b.addEventListener('click', () => {
    const [area, model, d, i] = JSON.parse(b.dataset.addstf);
    if (!S.master.stf.some((x) => x.area.trim() === area.trim() && x.model.toUpperCase() === model.toUpperCase())) S.master.stf.unshift({ area, model, direct: d ?? null, indirect: i ?? null, added: true });
    save(); recompute(); ui.master = 'std'; go('master');
    toast(`Đã thêm ${model} vào STF STANDARD với số đang tạm tính. Sửa lại nếu cần.`);
  }));
  root.querySelectorAll('[data-confirm-auto]').forEach((b) => b.addEventListener('click', () => {
    const t = S.master.hrMap[b.closest('tr').dataset.key]; if (t) delete t.auto;
    save(); recompute(); render();
  }));
  root.querySelectorAll('input[data-path]').forEach((inp) => inp.addEventListener('change', () => {
    const raw = inp.value.trim().replace(',', '.');
    const v = raw === '' ? null : Number(raw);
    if (raw !== '' && !Number.isFinite(v)) { inp.setCustomValidity('Hãy nhập một con số'); inp.reportValidity(); return; }
    inp.setCustomValidity('');
    setPath(S.master, inp.dataset.path, v);
    save(); recompute(); renderChrome(); toast('Đã lưu và tính lại.');
  }));
  root.querySelectorAll('.drop-zone').forEach((z) => {
    const drop = z.querySelector('.drop');
    z.addEventListener('dragover', (e) => { e.preventDefault(); drop.classList.add('over'); });
    z.addEventListener('dragleave', () => drop.classList.remove('over'));
    z.addEventListener('drop', (e) => {
      e.preventDefault(); drop.classList.remove('over');
      if (z.dataset.drop === 'std') { droppedFiles(e.dataTransfer).then((f) => f.length && importStd(f)); return; }
      const files = [...e.dataTransfer.files]; if (!files.length) return;
      if (z.dataset.drop.startsWith('monthly-')) return importMonthly(z.dataset.drop.slice(8), files[0]);
      if (z.dataset.drop === 'side') { importSide(files); return; }
      if (z.dataset.drop === 'plan') { importPlan(files); return; }
      ({ capa: importCapacity, hr: importHr })[z.dataset.drop](files[0]);
    });
  });
}

async function act(a, b) {
  if (a === 'monthly-factory') return exportMonthly(true);
  if (a === 'review-lines') {
    ui.reviewOnly = !ui.reviewOnly;
    render();
    $('[data-act="review-lines"]')?.focus({ preventScroll: true });
    return;
  }
  if (a === 'monthly-export') return exportMonthly();
  if (a.startsWith('monthly-')) {
    const file = await pickFile();
    if (file) await importMonthly(a.slice(8), file);
    return;
  }
  if (a.startsWith('clear-monthly-')) {
    delete monthly[a.slice(14)];
    localStorage.setItem(monthlyKey, JSON.stringify(monthly));
    monthlyError = '';
    go('import');
    return;
  }
  if (a === 'pick-capa') { const f = await pickFile(); if (f) importCapacity(f); }
  else if (a === 'pick-hr') { const f = await pickFile(); if (f) importHr(f); }
  else if (a === 'pick-plan') { const f = await pickFiles(); if (f.length) importPlan(f); }
  else if (a === 'pick-std-dir') { const f = await pickFolder(); if (f.length) importStd(f); }
  else if (a === 'pick-std') { const f = await pickFiles(); if (f.length) importStd(f); }
  else if (a === 'del-std') removeStdFile(b.dataset.kind, b.dataset.file);
  else if (a === 'del-hr') removeHrFile();
  else if (a === 'del-plan') removePlanFile(b.dataset.file);
  else if (a === 'save-version') askSaveVersion();
  else if (a === 'new-run') newRun();
  else if (a === 'goto-unassigned') { ui.hrFilter = 'un'; go('hr'); }
  else if (a === 'goto-std') { ui.master = 'std'; go('master'); }
  else if (a === 'template') downloadWorkbook(planTemplate(), 'Mau ke hoach C2B.xlsx');
  else if (a === 'confirm-all-auto') {
    for (const t of Object.values(S.master.hrMap)) delete t.auto;
    save(); recompute(); render(); toast('Đã xác nhận tất cả.');
  } else if (a === 'backup') {
    busy(true, 'Đang gom dữ liệu…'); await nextFrame();
    try {
      // working data + every saved calculation (templates stay out: they are the factory file itself)
      const versions = [];
      for (const v of VERS) versions.push({ ...v, state: await store.getState(v.id) || null });
      const blob = new Blob([JSON.stringify({ app: 'capacity-hq', format: 2, savedAt: new Date().toISOString(), work: S, versions })], { type: 'application/json' });
      const url = URL.createObjectURL(blob);
      Object.assign(document.createElement('a'), { href: url, download: `capacity-hq-${new Date().toISOString().slice(0, 10)}.json` }).click();
      setTimeout(() => URL.revokeObjectURL(url), 4000);
      toast(`Đã lưu ra file: dữ liệu đang làm và ${versions.length} lần tính.`);
    } finally { busy(false); }
  } else if (a === 'restore') {
    const f = await pickFile('.json'); if (!f) return;
    let data;
    try { data = JSON.parse(await f.text()); if (data.app !== 'capacity-hq') throw new Error(); } catch { toast('File này không phải bản lưu của Capacity HQ.'); return; }
    const work = data.format === 2 ? data.work : data;
    const incoming = data.format === 2 ? data.versions || [] : [];
    const isNew = (v) => !VERS.some((x) => x.month === v.month && x.savedAt === v.savedAt);
    const add = incoming.filter(isNew);
    if (!(await confirmDlg('Mở dữ liệu đã lưu?', `Dữ liệu đang làm trên máy này sẽ được thay bằng bản lưu lúc ${new Date(data.savedAt).toLocaleString(LOCALE)}. ${add.length ? `${add.length} lần tính chưa có trên máy này sẽ được thêm vào lịch sử; các lần tính sẵn có được giữ nguyên.` : 'Lịch sử trên máy này được giữ nguyên.'}`, 'Mở'))) return;
    busy(true, 'Đang mở…'); await nextFrame();
    try {
      for (const v of add.sort((a, b) => a.savedAt - b.savedAt)) {
        const { state, id, ...meta } = v;
        meta.n = Math.max(0, ...VERS.filter((x) => x.month === v.month).map((x) => x.n)) + 1;
        const row = await store.addVersion(meta, state);
        VERS.push(row);
      }
      await refreshVersions();
      if (work?.master) { delete work.app; delete work.savedAt; S = work; if (S.current && !VERS.some((v) => v.id === S.current.id)) delete S.current; save({ clean: !S.dirty }); }
      recompute(); go('overview'); toast(`Đã mở dữ liệu đã lưu${add.length ? `, thêm ${add.length} lần tính` : ''}.`);
    } catch (e) { console.error(e); toast(e.message || 'Không mở được file này.'); }
    finally { busy(false); }
  } else if (a === 'reset') {
    if (!(await confirmDlg('Xoá dữ liệu trên máy này?', `Danh mục, bảng gán nhân sự, số đã đếm và ${VERS.length} lần tính đã lưu sẽ bị xoá khỏi trình duyệt này. Không thể hoàn tác — hãy lưu ra file trước nếu cần.`, 'Xoá', true))) return;
    localStorage.removeItem(KEY); localStorage.removeItem(monthlyKey); monthly = {}; await store.clearAll().catch(() => {}); VERS = []; S = {}; recompute(); go('import'); toast('Đã xoá.');
  }
}

/* ------------------------------------------------------------------ start */
window.addEventListener('dragover', (e) => e.preventDefault());
window.addEventListener('drop', (e) => e.preventDefault());
document.addEventListener('click', (e) => {
  const a = e.target.closest('a[data-tab]'); if (!a || e.metaKey || e.ctrlKey) return;
  e.preventDefault(); go(a.dataset.tab);
});
$('#nav').addEventListener('click', (e) => { if (e.target.closest('[data-act=more]')) moreSheet(TOP); });
$('#tabbar').addEventListener('click', (e) => { if (e.target.closest('[data-act=more]')) moreSheet(); });
$('#guideLink').innerHTML = icon('book');
startTranslating();
$('#langSw').innerHTML = langSwitch();
if (CREATE_ONLY) {
  ui.tab = 'create';
  history.replaceState(null, '', '#create');
  window.addEventListener('hashchange', () => history.replaceState(null, '', '#create'));
} else {
  ui.tab = TABS.some(([id]) => id === location.hash.slice(1)) ? location.hash.slice(1) : S.master ? 'overview' : 'import';
  window.addEventListener('hashchange', () => { const h = location.hash.slice(1); if (h !== ui.tab && TABS.some(([id]) => id === h)) { ui.tab = h; render(); } });
}
recompute();
render();
// once: groups of the current HR that the newer auto rule can place (OFFICE · PRODUCTION CONTROL · PLANNING)
// once: drop the old PRE-STT plan of the xưởng B pre-stitching areas (they now keep the plan of their data file)
function migratePreStt() {
  const ad = S.deptPlans?.areaDays;
  if (!S.master || !ad || S.master.preSttOff) return;
  S.master.preSttOff = 1;
  let n = 0;
  for (const a of S.master.areas) if (ad[a.id] && /pre\s*stitching/i.test(a.group) && !/computer\s*stitching|embroider/i.test(a.name)) { delete ad[a.id]; n++; }
  if (n) { save({ clean: !S.dirty }); recompute(); }
}
/**
 * PA standards read before IE's 2026-12-21 rule summed the Water Spider table (QC included): set them to the
 * "Indirect labor / CN gián tiếp" column the PA files hold (ráp 3, may 2, dán 2), so the old data needs no new import.
 */
const PA_IND = { ASS: 3, STT: 2, STF: 2 };
function migratePaIndirect() {
  const M = S.master;
  if (!M || M.paIndV === 2) return;
  M.paIndV = 2;
  let n = 0;
  for (const r of S.paLog?.rows || []) {
    if (!r.applied || !PA_IND[r.proc] || /^CN gián tiếp/.test(r.indirectParts || '')) continue;
    const ind = PA_IND[r.proc];
    r.indirect = ind; r.indirectParts = `CN gián tiếp ${ind}`;
    const m = M.cbd.find((x) => x.model.trim().toUpperCase() === String(r.model).trim().toUpperCase());
    if (m?.pa?.[r.proc]?.[String(r.target)]) { ((m.ind ||= {})[r.proc] ||= {})[String(r.target)] = ind; n++; }
  }
  save({ clean: !S.dirty });
  if (n) recompute();
}
function migrateHrMap() {
  if (!S.master || S.master.hrAutoV3 || !S.hr?.rows) return;
  S.master.hrAutoV2 = S.master.hrAutoV3 = 1;
  if (autoMapHr(S.master, S.hr.rows)) { save({ clean: !S.dirty }); recompute(); }
}
refreshVersions().then(migrateHistory).then(migrateMaster).then(migrateOthers).then(migrateHrMap).then(migratePaIndirect).then(migratePreStt).then(() => { render(); watchCode(); });

/* ---------------------------------------------------------------- new code
 * When a new version of the app is put online (logic, screens, texts), an open page reloads by itself and
 * calculates again from the data kept on this computer. Checked every 2 minutes and when the tab comes back. */
const CODE_FILES = ['index.html', 'styles.css', ...['app', 'monthly', 'default-ctb', 'engine', 'planning', 'sidedata', 'importers', 'model', 'pa', 'process', 'full-export', 'exporter', 'xl', 'store', 'i18n', 'i18n-dict', 'i18n-guide'].map((f) => `js/${f}.js`)];
const CODE_KEY = 'capacity-hq-code';
async function codeSign() {
  const parts = await Promise.all(CODE_FILES.map(async (f) => {
    const r = await fetch(f, { method: 'HEAD', cache: 'no-store' });
    const tag = r.headers.get('etag') || r.headers.get('last-modified');
    if (tag) return tag;
    const t = await (await fetch(f, { cache: 'no-store' })).text();   // no tag (local server): the content itself
    let x = 0x811c9dc5;
    for (let i = 0; i < t.length; i++) { x ^= t.charCodeAt(i); x = Math.imul(x, 0x01000193) >>> 0; }
    return `${t.length}.${x.toString(36)}`;
  }));
  return parts.join('|');
}
function watchCode() {
  let sign = null;
  const first = localStorage.getItem(CODE_KEY);
  const check = async () => {
    if (document.hidden) return;
    let now;
    try { now = await codeSign(); } catch { return; }   // offline: try again later
    if (sign === null) {
      sign = now;
      if (first && first !== now) toast('App vừa được cập nhật, số liệu đã được tính lại theo cách tính mới.');
      localStorage.setItem(CODE_KEY, now);
      return;
    }
    if (now === sign) return;
    // the data is already kept on this computer; wait while a file is being read, a dialog is open or a number is being typed
    if ($('#busy') || document.querySelector('dialog[open]') || document.activeElement?.matches?.('input, textarea, select')) return;
    location.reload();
  };
  check();
  setInterval(check, 120000);
  document.addEventListener('visibilitychange', () => { if (!document.hidden) check(); });
}
// handle for browser tests (no data, only the import functions)
window.capacityHQ = { importCapacity, importHr, importPlan, importSide };

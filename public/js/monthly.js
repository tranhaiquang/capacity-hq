import { grid, norm, XLSXlib } from './xl.js';
import { standards } from './default-ctb.js';

// The compact NB template has plant headings in the line sheet, not area IDs on the cover.
export function monthlyBaseline(wb) {
  if (wb.Sheets.Baseline && wb.Sheets['ASS-STT'] && wb.Sheets.Capacity && wb.Sheets.CTB) {
    const [, ...data] = grid(wb.Sheets.Baseline);
    const month = data[0]?.[0];
    if (!/^\d{4}-\d{2}$/.test(month)) return null;
    const lines = {};
    for (const [period, key, design, running] of data) {
      if (period !== month || !/^(ASS|STT):P\d{3,4}$/.test(key) || !Number.isFinite(design)) return null;
      lines[key] = { design, running };
    }
    return { month, lines };
  }
  const sheet = wb.SheetNames.find(n => /NB.*Lasting-may/i.test(n));
  const date = /(\d{4})년\s*(\d{1,2})월/.exec(wb.Sheets['표지']?.E2?.v);
  if (!date || !sheet) return null;
  const lines = {};
  const rows = grid(wb.Sheets[sheet]);
  for (const [proc, offset] of [['ASS', 0], ['STT', 32]]) {
    let plant;
    for (const [index, r] of rows.entries()) {
      const heading = /\b(P\d+)\s+(?:Lasting|Stitching)/i.exec(r[offset + 1]);
      if (heading) plant = heading[1].toUpperCase();
      const number = /^\s*(\d+)반\s*line\s*$/i.exec(r[offset + 2]);
      if (!plant || !number || !Number.isFinite(r[offset + 4])) continue;
      const key = `${proc}:${plant}${number[1].padStart(2, '0')}`;
      if (Object.hasOwn(lines, key)) continue;
      lines[key] = { design: r[offset + 4], running: r[offset + 5] ?? null, row: index + 1 };
    }
  }
  const factory = wb.SheetNames.length === 10 && wb.SheetNames[0] === '표지' && wb.SheetNames[1] === sheet && /^HR_Cuong/.test(wb.SheetNames[7]);
  return Object.keys(lines).length ? { month: `${date[1]}-${date[2].padStart(2, '0')}`, lines, factory } : null;
}

// Keep only counts. TYPE excludes maternity even when Directyn says Direct.
export function monthlyHR(wb) {
  const sheets = wb.SheetNames.map(name => grid(wb.Sheets[name]));
  for (const raw of [true, false]) for (const rows of sheets) {
    const head = rows.find(r => r.map(norm).includes('WORKNM'));
    if (!head) continue;
    const cols = head.map(norm), work = cols.indexOf('WORKNM'), type = cols.indexOf('TYPE');
    const d = cols.indexOf('DIRECT'), i = cols.indexOf('INDIRECT');
    if (raw ? type < 0 : d < 0 || i < 0) continue;
    const hr = { direct: 0, indirect: 0, lines: {} };
    const groups = new Map();
    let dept = '', team = '';
    const department = cols.indexOf('DEPTNM'), section = cols.indexOf('TEAMNM'), maternity = cols.indexOf('MATERNITY');
    for (const r of rows.slice(rows.indexOf(head) + 1)) {
      if (norm(r[0]) === 'GRAND TOTAL') break;
      const status = norm(r[type]);
      if (raw && !status) continue;
      if (raw && !['DIRECT', 'INDIRECT', 'MATERNITY'].includes(status)) throw Error('HR: TYPE');
      const direct = raw ? Number(status === 'DIRECT') : Number(r[d] || 0);
      const indirect = raw ? Number(status === 'INDIRECT') : Number(r[i] || 0);
      if (![direct, indirect].every(v => Number.isInteger(v) && v >= 0)) throw Error('HR: Direct / Indirect');
      hr.direct += direct;
      hr.indirect += indirect;
      if (department >= 0 && section >= 0 && r[work]) {
        if (r[department]) { dept = r[department]; team = ''; }
        if (r[section]) team = r[section];
        const key = JSON.stringify([dept, team, r[work]]);
        const group = groups.get(key) || { dept, team, work: r[work], direct: 0, indirect: 0, maternity: 0 };
        group.direct += direct;
        group.indirect += indirect;
        group.maternity += raw ? Number(status === 'MATERNITY') : Number(r[maternity] || 0);
        groups.set(key, group);
      }
      const match = /^(P\d{3,4})\s*#\s*(LASTING|STITCHING)\b/.exec(norm(r[work]));
      if (match) {
        const key = `${match[2] === 'LASTING' ? 'ASS' : 'STT'}:${match[1]}`;
        hr.lines[key] = (hr.lines[key] || 0) + direct + indirect;
      }
    }
    if (hr.direct + hr.indirect) {
      if (groups.size) hr.groups = [...groups.values()].sort((a, b) =>
        a.dept.localeCompare(b.dept) || a.team.localeCompare(b.team) || a.work.localeCompare(b.work));
      return hr;
    }
  }
  throw Error('HR: Worknm, TYPE / Direct, Indirect');
}

export function monthlyPlan(wb) {
  const lines = [], months = new Set();
  for (const proc of ['ASS', 'STT']) {
    const rows = grid(wb.Sheets[wb.SheetNames.find(n => norm(n) === proc)]);
    const header = rows.findIndex(r => norm(r[5]) === 'TOT QTY');
    if (header < 0) throw Error(`Plan: ${proc} / Tot Qty`);
    const dates = [];
    rows[header].forEach((value, col) => {
      if (col < 6 || !Number.isInteger(value) || value < 36526 || value > 73050) return;
      const { y, m, d } = XLSXlib().SSF.parse_date_code(value);
      const month = `${y}-${String(m).padStart(2, '0')}`;
      months.add(month);
      dates.push({ col, day: `${month}-${String(d).padStart(2, '0')}` });
    });
    if (!dates.length || months.size !== 1) throw Error(`Plan: ${proc} / YYYY-MM`);
    let group = [], total = 0;
    for (const r of rows.slice(header + 1)) {
      if (norm(r[1]) === 'GRAND TOTAL') {
        if (total !== r[5]) throw Error(`${proc}: Grand Total`);
        break;
      }
      const id = /^(P\d{3,4}) TOTAL$/.exec(norm(r[2]))?.[1];
      if (!id) {
        if (norm(r[0]) === proc && r[5] > 0) group.push(r);
        continue;
      }
      const days = {};
      for (const { col, day } of dates) {
        const qty = group.reduce((s, t) => s + Number(t[col] || 0), 0);
        if (qty !== Number(r[col] || 0)) throw Error(`${proc} ${id}: ${day}`);
        if (qty) days[day] = qty;
      }
      const qty = Object.values(days).reduce((a, b) => a + b, 0);
      if (qty !== r[5] || lines.some(l => l.proc === proc && l.id === id)) throw Error(`${proc} ${id}: Total`);
      total += qty;
      const models = [...new Set(group.map(t => norm(t[4])))];
      const mismatch = group.filter(t => norm(t[2]) !== id).map(t => `${norm(t[4])}: ${norm(t[2])}`);
      lines.push({ proc, id, qty, days, models, mismatch });
      group = [];
    }
    if (!total || group.length) throw Error(`${proc}: Total`);
  }
  return { month: [...months][0], lines };
}

export function monthlyCapacity(plan, hr) {
  return plan.lines.map(line => {
    const { proc, id, models, mismatch } = line;
    const candidates = models.map(model => {
      const std = standards[proc][model];
      return { model, ...std, lean: std ? std.direct + std.indirect : null };
    }).sort((a, b) => (b.lean ?? -1) - (a.lean ?? -1));
    const best = candidates[0];
    const tie = candidates.length > 1 && best.lean === candidates[1].lean;
    const actual = hr.lines[`${proc}:${id}`];
    const review = mismatch.length || tie || candidates.some(c => c.lean == null) || actual == null;
    const workingDays = Object.keys(line.days).length;
    return { ...line, ...best, candidates, actual, tie, review: Boolean(review),
      workingDays, capacity: best?.target == null ? null : workingDays * best.target,
      peak: Math.max(0, ...Object.values(line.days)),
      gap: actual == null || best?.lean == null ? null : actual - best.lean };
  });
}

export function monthlySummary(lines) {
  return ['ASS', 'STT'].map(proc => {
    const active = lines.filter(l => l.proc === proc && l.qty);
    const sum = key => active.some(l => l[key] == null) ? null : active.reduce((n, l) => n + l[key], 0);
    const daily = {};
    for (const l of active) for (const [day, qty] of Object.entries(l.days)) daily[day] = (daily[day] || 0) + qty;
    return [proc, active.length, sum('qty'), sum('capacity'), Math.max(0, ...Object.values(daily)),
      sum('lean'), sum('actual'), sum('gap')];
  });
}

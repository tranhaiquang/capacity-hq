// Capacity calculation: the formulas of the Capacity HQ file, written once.
// Pure functions: master data + this month's inputs in, numbers out.

const sum = (xs, f = (x) => x) => xs.reduce((s, x) => s + (Number(f(x)) || 0), 0);
const r1 = (x) => Math.round(x * 10) / 10;
const avgNonZero = (xs) => { const v = xs.filter((x) => x > 0); return v.length ? sum(v) / v.length : 0; };
const maxOf = (xs) => xs.reduce((m, x) => (x > m ? x : m), 0);
const div = (a, b) => (b ? a / b : null);

/**
 * Xưởng of a 표지 group. 표지 keeps B, C and D under plant C; the group name tells them apart:
 * Pre Stitching B → B; O/S, P/L, Insole (기술부) → D; the rest of plant C → C.
 * An area whose name says _Plant B / _Plant D, or starts with "B " / "D ", goes to that xưởng.
 */
export function xuongOf(plant, group = '', name = '') {
  if (plant !== 'C') return plant;
  // the area name wins when it says the xưởng: "Cutting (INF)_Plant B", "D MID WASH + UV D (C2B)"
  const n = String(name).trim();
  // computer stitching and embroidery for the lines of C are done in xưởng B (HR: B - NB has COMPUTER STITCHING)
  if (/computer\s*stitching|embroider/i.test(n)) return 'B';
  const m = /_\s*Plant\s*([BCD])\b/i.exec(n) || /^([BCD])\s/.exec(n);
  if (m) return m[1].toUpperCase();
  if (/pre\s*stitching|\bB\s*$/i.test(group)) return 'B';
  if (/기술부|O\/S|P\/L|insole|phylon|outsole/i.test(group)) return 'D';
  return 'C';
}

/* --------------------------------------------------------------- weeks of the month */

const iso = (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
/**
 * Weeks of a month ('YYYY-MM'), Monday to Sunday, cut at the month's edges. Week 1 holds day 1.
 * A first "week" that is only a Sunday is joined to the next one (nobody works that day).
 */
export function monthWeeks(month) {
  const [y, m] = String(month || '').split('-').map(Number);
  if (!y || !m) return [];
  const last = new Date(y, m, 0).getDate();
  const weeks = [];
  let from = 1;
  for (let d = 1; d <= last; d++) {
    const dow = new Date(y, m - 1, d).getDay();
    if (dow === 0 || d === last) {
      if (!(from === 1 && d === 1 && dow === 0 && last > 1)) { weeks.push({ from: iso(new Date(y, m - 1, from)), to: iso(new Date(y, m - 1, d)) }); from = d + 1; }
    }
  }
  return weeks.map((w, i) => ({ n: i + 1, ...w }));
}

/* --------------------------------------------------------------- C2B lines */

/** The model name the standards use: a plan name the IE merged with another model ("U2010B" → "U2010"). */
export function modelAs(alias, model) {
  const k = String(model || '').trim().toUpperCase();
  return (alias && alias[k]) || String(model || '');
}

/** Man-power standard of a model for a process (ASS / STT / STF): its PA level if a PA file gave one, else the CBD level nearest the design capa. */
export function cbdStandard(cbd, model, proc, design, alias = null) {
  const name = modelAs(alias, model);
  const m = cbd.find((x) => x.model.trim().toUpperCase() === name.trim().toUpperCase());
  if (!m) return null;
  // a PA file is the model's latest standard: its level wins over the CBD table's (PZ530 "STT.1100 - ASS.1050":
  // stitching 58 at 1100 feeds the 1050 assembly line, IE 2026-12-19)
  const pa = Object.keys(m.pa?.[proc] || {}).filter((k) => m.std[proc]?.[k] != null).map(Number);
  const levels = pa.length ? pa : Object.keys(m.std[proc] || {}).map(Number);
  if (!levels.length) return null;
  const lv = levels.includes(design) ? design : levels.sort((a, b) => Math.abs(a - design) - Math.abs(b - design))[0];
  return { level: lv, direct: m.std[proc][lv], indirect: m.ind?.[proc]?.[lv] ?? null, pa: !!m.pa?.[proc]?.[lv] };
}

/**
 * One line of a C2B process for the month.
 * Daily line plan = sum of its models; daily head count = the largest need among models planned that day.
 * Lean = the largest daily head count of the month; plan 8h = average of the days that have a plan.
 */
export function computeC2BLine(cfg, lineCfg, models, std) {
  const dates = new Set();
  for (const m of models) for (const d of Object.keys(m.days)) dates.add(d);
  const days = [...dates].sort().map((date) => {
    let p8 = 0, pOT = 0, d8 = 0, i8 = 0, t8 = 0, dOT = 0, iOT = 0, tOT = 0;
    for (const m of models) {
      const x = m.days[date];
      if (!x) continue;
      p8 += x.p8 || 0; pOT += x.pOT || 0;
      const s = std(m.model);
      if (x.p8 > 0) {
        const dd = x.d8 ?? s?.direct ?? 0, ii = x.i8 ?? s?.indirect ?? 0;
        d8 = Math.max(d8, dd); i8 = Math.max(i8, ii); t8 = Math.max(t8, dd + ii);
      }
      if (x.pOT > 0) {
        const dd = x.dOT ?? s?.direct ?? 0, ii = x.iOT ?? s?.indirect ?? 0;
        dOT = Math.max(dOT, dd); iOT = Math.max(iOT, ii); tOT = Math.max(tOT, dd + ii);
      }
    }
    return { date, p8, pOT, d8, i8, t8, dOT, iOT, tOT };
  });

  // model shown on the line: the one that needs the most people (as the Excel VLOOKUP on the max total does)
  let model = '', best = -1;
  for (const m of models) {
    const need = maxOf(Object.values(m.days).filter((x) => x.p8 > 0).map((x) => (x.d8 ?? std(m.model)?.direct ?? 0) + (x.i8 ?? std(m.model)?.indirect ?? 0)));
    const qty = sum(Object.values(m.days), (x) => x.p8 + x.pOT);
    if (qty > 0 && need > best) { best = need; model = m.model; }
  }

  // each model's plan and people per day: the rows of the Capa C2B sheet (one row per model, then the line Total)
  const byModel = models.map((m) => {
    const s = std(m.model);
    const d = {};
    for (const [date, x] of Object.entries(m.days)) {
      const p8 = x.p8 || 0, pOT = x.pOT || 0;
      d[date] = { p8, pOT,
        d8: p8 > 0 ? x.d8 ?? s?.direct ?? 0 : null, i8: p8 > 0 ? x.i8 ?? s?.indirect ?? 0 : null,
        dOT: pOT > 0 ? x.dOT ?? s?.direct ?? 0 : null, iOT: pOT > 0 ? x.iOT ?? s?.indirect ?? 0 : null };
    }
    return { model: m.model, days: d };
  });

  const plan8 = avgNonZero(days.map((d) => d.p8));
  const planOT = avgNonZero(days.map((d) => d.pOT));
  const design = lineCfg.design ?? (plan8 ? Math.round(plan8) : 0);
  const run8 = design;
  const runOT = planOT > 0 ? (design / cfg.hoursPerDay) * cfg.otHours : 0;
  const running = lineCfg.running ?? run8 + runOT;
  const plan = plan8 + planOT;
  return {
    label: lineCfg.label, model, design: plan || lineCfg.design ? design : 0, running: plan || lineCfg.design ? running : 0,
    run8, runOT, plan, plan8, planOT,
    ratio: div(plan, running), ratio8: div(plan8, run8), ratioOT: div(planOT, runOT),
    takt: plan8 ? Math.round(((cfg.workSeconds * cfg.taktFactor) / plan8) * 100) / 100 : null,
    leanD: r1(maxOf(days.map((d) => d.d8))), leanI: r1(maxOf(days.map((d) => d.i8))), leanT: r1(maxOf(days.map((d) => d.t8))),
    leanOT: { d: r1(maxOf(days.map((d) => d.dOT))), i: r1(maxOf(days.map((d) => d.iOT))), t: r1(maxOf(days.map((d) => d.tOT))) },
    days, byModel,
  };
}

/** Standards learned from the plan sheet itself (per model, the head count typed for it). */
export function standardsFromPlans(models) {
  const out = {};
  for (const m of models) {
    for (const x of Object.values(m.days)) {
      if (x.p8 > 0 && x.d8 !== null) {
        const k = `${m.proc}|${m.model.toUpperCase()}`;
        const cur = out[k];
        if (!cur || x.d8 + (x.i8 || 0) > cur.direct + cur.indirect) out[k] = { direct: x.d8, indirect: x.i8 || 0 };
      }
    }
  }
  return out;
}

/* --------------------------------------------------------------- Outsole press (Cycle OS-Phy) */

export function computeCycleRow(cfg, r) {
  const total = (r.heatTime || 0) + (r.opTime || 0);
  const designCycle1 = total ? Math.round(cfg.osShiftSeconds / total) : 0;
  const runCycle1 = total ? Math.round((cfg.osShiftSeconds * cfg.osRunFactor) / total) : 0;
  const k = (r.layer || 1) * (r.cavity || 1);
  const design1 = designCycle1 * r.moldDesign * k, design3 = design1 * 3;
  const running1 = runCycle1 * r.moldRunning * k, running3 = running1 * 3;
  const t = r.target || 0;
  const moldNeed1 = runCycle1 && t ? Math.ceil(t / (k * runCycle1)) : 0;
  const moldNeed3 = runCycle1 && t ? Math.ceil(t / (k * runCycle1 * 3)) : 0;
  const pressShift = r.moldPerOp ? moldNeed3 / r.moldPerOp : 0;     // Operator Standard Press — mỗi ca
  const press = pressShift * 3;                                     // 3 ca
  const up = (out) => (out && t ? Math.ceil(t / out) : 0);
  const trim = up(r.outTrim), hotTrim = up(r.outHotTrim), cutRubber = up(r.outCutRubber), cut2 = up(r.out2ndCut);
  return { ...r, totalTime: total, designCycle1, runCycle1, design1, design3, running1, running3, moldNeed1, moldNeed3, pressShift, press, trim, hotTrim, cutRubber, cut2 };
}

/** One press row of the PHYLON block of Cycle OS-Phy, with the formulas of that sheet (BG…BU). */
export function computePhylonRow(cfg, r) {
  const t = r.totalTime || 0, k = (r.layer || 1) * (r.cavity || 1), q = r.target || 0;
  const shift = cfg.plShiftSeconds || 27000, rf = cfg.plRunFactor || 0.95;
  const designCycle1 = t ? Math.round(shift / t) : 0, runCycle1 = t ? Math.round((shift * rf) / t) : 0;
  const design3 = designCycle1 * (r.moldDesign || 0) * k * 3, running3 = runCycle1 * (r.moldRunning || 0) * k * 3;
  const moldNeed1 = runCycle1 && q ? Math.ceil(q / (runCycle1 * k)) : 0;
  const moldNeed3 = runCycle1 && q ? Math.ceil(q / (runCycle1 * 3 * k)) : 0;
  const press = r.moldPerOp ? Math.round((moldNeed3 / r.moldPerOp) * 3) : 0;
  const trim = r.perMachine ? Math.ceil(moldNeed1 / r.perMachine) : 0;
  return { ...r, designCycle1, runCycle1, design3, running3, moldNeed1, moldNeed3, press, trim };
}

/* --------------------------------------------------------------- everything */

/**
 * @param master  master data (areas, lines, standards, hrMap, config)
 * @param input   { hr: parseHrList result | null, plans: parseC2BPlans result | null,
 *                  week: { from:'YYYY-MM-DD', to } | null — capa of one week: each area takes its day with the largest plan }
 */
export function compute(master, input = {}) {
  const cfg = master.config;
  const areas = master.areas;
  const byId = new Map(areas.map((a) => [a.id, a]));
  const res = new Map(areas.map((a) => [a.id, { id: a.id, lines: [], curD: 0, curI: 0, design: 0, running: 0, plan: 0, leanD: 0, leanI: 0 }]));
  const lineCur = new Map();
  const unassigned = [];
  let hrTotal = { direct: 0, indirect: 0 };

  // 1. head count from HR
  for (const row of input.hr?.rows || []) {
    hrTotal.direct += row.direct; hrTotal.indirect += row.indirect;
    const t = master.hrMap[row.key];
    const r = t && res.get(t.area);
    if (!r) { unassigned.push(row); continue; }
    r.curD += row.direct; r.curI += row.indirect;
    if (t.line) {
      const k = `${t.area}#${t.line}`;
      const e = lineCur.get(k) || { d: 0, i: 0 };
      e.d += row.direct; e.i += row.indirect; lineCur.set(k, e);
    }
  }
  const cur = (areaId, label) => lineCur.get(`${areaId}#${label}`) || { d: 0, i: 0 };

  // 2. C2B lines
  const models = input.plans?.models || [];
  const planStd = standardsFromPlans(models);
  const week = input.week || null;
  const c2bOut = {};
  for (const a of areas.filter((x) => x.kind === 'c2b')) {
    const r = res.get(a.id);
    const cfgLines = master.c2bLines[`${a.c2bPlant}|${a.proc}`] || [];
    const labels = new Set(cfgLines.map((l) => l.label));
    // lines that appear in the plan but not yet in the master list
    for (const m of models) if (m.plant === a.c2bPlant && m.proc === a.proc && !labels.has(`${m.line}반 line`)) { labels.add(`${m.line}반 line`); cfgLines.push({ label: `${m.line}반 line`, design: null, running: null, added: true }); }
    const std = (model) => {
      const k = `${a.proc}|${String(model).toUpperCase()}`;
      if (planStd[k]) return planStd[k];
      const c = cbdStandard(master.cbd, model, a.proc, 1000, master.alias);
      return c ? { direct: c.direct, indirect: c.indirect ?? (a.proc === 'STT' ? 2 : 3) } : null;
    };
    let areaModels = models.filter((m) => m.plant === a.c2bPlant && m.proc === a.proc);
    if (week) {
      // only the days of the chosen week (or day), as the Capa C2B sheets of the export hold them: each line's plan is
      // the average of its days with a plan (column AVG of the sheet) and its Lean the largest daily need, as Lasting-may computes
      areaModels = areaModels.map((m) => ({ ...m, days: Object.fromEntries(Object.entries(m.days).filter(([d]) => d >= week.from && d <= week.to)) }));
    }
    for (const lc of cfgLines) {
      const n = Number((/^(\d+)/.exec(lc.label) || [])[1]);
      const lm = areaModels.filter((m) => m.line === n);
      const line = computeC2BLine(cfg, lc, lm, std);
      const c = cur(a.id, lc.label);
      line.curD = c.d; line.curI = c.i;
      const cbd = line.model ? cbdStandard(master.cbd, line.model, a.proc, line.design, master.alias) : null;
      line.cbd = cbd && cbd.level === line.design ? cbd.direct : null;
      line.added = !!lc.added;
      r.lines.push(line);
    }
    r.design = sum(r.lines, (l) => l.design); r.running = sum(r.lines, (l) => l.running); r.plan = sum(r.lines, (l) => l.plan);
    r.leanD = sum(r.lines, (l) => l.leanD); r.leanI = sum(r.lines, (l) => l.leanI);
    c2bOut[`${a.c2bPlant}|${a.proc}`] = r;
  }

  // 3. Stockfit
  for (const a of areas.filter((x) => x.kind === 'stockfit' && x.type === 'Direct')) {
    const r = res.get(a.id);
    for (const l of master.stockfitLines.filter((x) => x.area.trim() === a.name.trim())) {
      let line = { ...l };
      if (l.linked) {
        const ass = c2bOut[`${l.linkPlant}|ASS`]?.lines.find((x) => x.label === l.label);
        if (ass) {
          line.model = ass.model; line.design = ass.design; line.running = ass.run8; line.plan8 = ass.plan8; line.planOT = ass.planOT;
          const st = master.stf.find((s) => s.area.trim() === a.name.trim() && [String(ass.model).toUpperCase(), modelAs(master.alias, ass.model).toUpperCase()].includes(s.model.toUpperCase()));
          const paStd = ass.model ? cbdStandard(master.cbd, ass.model, 'STF', ass.design, master.alias) : null;
          if (paStd?.pa) { line.leanD = paStd.direct; line.leanI = paStd.indirect ?? st?.indirect ?? 2; line.stdFrom = 'PA'; }   // a PA file is newer than STF STANDARD
          else if (st) { line.leanD = st.direct; line.leanI = st.indirect; }
          else if (ass.model) {
            const c = cbdStandard(master.cbd, ass.model, 'STF', ass.design, master.alias);
            if (c) { line.leanD = c.direct; line.leanI = c.indirect ?? 2; line.stdMissing = 'STF STANDARD'; }
            else line.stdMissing = 'STF STANDARD';
          } else { line.leanD = 0; line.leanI = 0; }
        }
      }
      line.plan = (line.plan8 || 0) + (line.planOT || 0);
      line.ratio = div(line.plan, line.running);
      const c = cur(a.id, l.label); line.curD = c.d; line.curI = c.i;
      r.lines.push(line);
    }
    r.design = sum(r.lines, (l) => l.design); r.running = sum(r.lines, (l) => l.running); r.plan = sum(r.lines, (l) => l.plan);
    r.leanD = sum(r.lines, (l) => l.leanD); r.leanI = sum(r.lines, (l) => l.leanI);
    // IE sometimes types the capa of a sub-area over its total row; keep it, and show the line sum next to it
    const o = a.capaOverride;
    if (o) {
      r.lineSum = { design: r.design, running: r.running, plan: r.plan };
      if (o.design !== null && o.design !== undefined) r.design = o.design;
      if (o.running !== null && o.running !== undefined) r.running = o.running;
      // lines that follow the assembly plan change day by day: then the plan is theirs, not the typed total;
      // lines all typed by IE do not, so the typed total stands in every period (E MID WASH + UV = 5,550, IE 2026-12-19)
      if ((!week || !r.lines.some((l) => l.linked)) && o.plan !== null && o.plan !== undefined) r.plan = o.plan;
    }
  }

  // 4. Outsole / Phylon
  const cycle = (master.cycle || []).map((x) => computeCycleRow(cfg, x));
  const phylon = (master.phylon || []).map((x) => computePhylonRow(cfg, x));
  for (const a of areas.filter((x) => x.kind === 'os' && x.type === 'Direct')) {
    const part = a.group.includes('P/L') ? 'P/L' : 'O/S';
    const r = res.get(a.id);
    for (const l of master.osLines.filter((x) => x.part === part)) {
      const line = { ...l };
      if (l.fromPhylon && phylon.length) {
        const no = Number((/^(\d+)/.exec(l.label) || [])[1]);
        const rows = phylon.filter((c) => Number((/^(\d+)/.exec(c.line) || [])[1]) === no && (c.model || c.target));
        if (rows.length) {
          // 기술동 OS PHY: H, I, J, L, M of the line = SUM of its press rows (AG and CC)
          line.design = sum(rows, (c) => c.design3); line.running = sum(rows, (c) => c.running3); line.plan = sum(rows, (c) => c.target);
          line.leanPress = sum(rows, (c) => c.press); line.leanTrim = sum(rows, (c) => c.trim); line.leanCut = 0;
          line.leanD = line.leanPress + line.leanTrim;
          line.model = rows.filter((c) => c.model).map((c) => c.model).join(', ');
          line.cycle = rows;
        }
      }
      if (l.fromCycle) {
        const no = Number((/^(\d+)/.exec(l.label) || [])[1]);
        const rows = cycle.filter((c) => Number((/^(\d+)/.exec(c.line) || [])[1]) === no && (c.model || c.target));
        if (rows.length) {
          const ag = rows.filter((c) => c.region === 'AG');
          line.design = sum(ag, (c) => c.design3); line.running = sum(ag, (c) => c.running3); line.plan = sum(rows, (c) => c.target);
          line.leanPress = sum(rows, (c) => c.press); line.leanTrim = sum(rows, (c) => c.trim + c.hotTrim); line.leanCut = sum(rows, (c) => c.cutRubber + c.cut2);
          line.leanD = line.leanPress + line.leanTrim + line.leanCut;
          line.model = rows.filter((c) => c.model).map((c) => c.model).join(', ');
          line.cycle = rows;
        }
      }
      r.lines.push(line);
    }
    const capa = r.lines.filter((l) => l.capa);
    r.design = sum(capa, (l) => l.design); r.running = sum(capa, (l) => l.running); r.plan = sum(capa, (l) => l.plan);
    if (r.lines.some((l) => l.fromCycle) && cycle.length) {
      // capa of the press lines = every row of Cycle OS-Phy (AG and CC), as the total row of that sheet
      r.design = sum(cycle, (c) => c.design3); r.running = sum(cycle, (c) => c.running3); r.plan = sum(cycle, (c) => c.target);
    }
    r.leanD = sum(r.lines, (l) => l.leanD); r.leanI = sum(r.lines, (l) => l.leanI);
  }

  // 5. manual areas, mirrors, plan links
  for (const a of areas) {
    const r = res.get(a.id);
    if (a.kind === 'manual' || a.kind === 'c2bIndirect' || (a.kind === 'stockfit' && a.type === 'Indirect') || (a.kind === 'os' && a.type === 'Indirect')) {
      r.design = a.manual.design || 0; r.running = a.manual.running || 0; r.plan = a.manual.plan || 0;
      r.leanD = a.manual.leanD || 0; r.leanI = a.manual.leanI || 0;
      // plan of the department in the planning file: average of the days with a plan, or the busiest day of the week
      // an area from a side data file (TOTAL / Summary sheets) has one number, already its busiest week: it stays as it is
      // Insole of a C2B plant stays blank: insole is made in Xưởng D, its capa goes to NB 기술부 INSOLE (IE 2026-12-21)
      const c2bInsole = /^Insole\b.*\(C2B\)/i.test(a.name.trim());
      if (c2bInsole) r.plan = 0;
      const days = a.source?.sheet || c2bInsole ? null : input.areaDays?.[a.id];
      if (days) {
        // Insole, Buffing, Stockfit, O/S, P/L and Silk Screen work to the busiest day of the whole month, in a week too
        // (IE 2026-12-19: Insole 33,200 on 11/01; IE 2026-12-21: the others); every other area follows the week
        const wholeMonth = monthPeakArea(a);
        const xs = Object.entries(days).filter(([d, q]) => q > 0 && (!week || wholeMonth || (d >= week.from && d <= week.to)));
        if (week) { const top = xs.sort((x, y) => y[1] - x[1] || (x[0] < y[0] ? -1 : 1))[0]; r.plan = top ? top[1] : 0; r.peakDate = top ? top[0] : null; }
        else r.plan = Math.round(avgNonZero(xs.map((x) => x[1])));
        r.planFromFile = true;
      }
    }
  }
  for (const a of areas) {
    const r = res.get(a.id);
    if (a.planFrom && res.get(a.planFrom)) { const s = res.get(a.planFrom); r.design = s.design; r.running = s.running; r.plan = s.plan; if (week && s.peakDate !== undefined) r.peakDate = s.peakDate; }
    // main stockfit lines run on the plan of their assembly line: same busiest day as that assembly area
    if (week && a.kind === 'stockfit' && a.type === 'Direct' && r.peakDate === undefined) {
      const l = master.stockfitLines.find((x) => x.linked && x.area.trim() === a.name.trim());
      const s = l && c2bOut[`${l.linkPlant}|ASS`];
      if (s && s.peakDate !== undefined) r.peakDate = s.peakDate;
    }
    if (a.mirrorD) r.leanD = r.curD;
    if (a.mirrorI) r.leanI = r.curI;
  }

  // 6. derived numbers
  for (const r of res.values()) finish(r, cfg);

  // 7. groups and plants
  const groups = [];
  for (const a of areas) {
    let g = groups.find((x) => x.plant === a.plant && x.group === a.group);
    if (!g) groups.push((g = { plant: a.plant, xuong: xuongOf(a.plant, a.group), group: a.group, areas: [] }));
    g.areas.push(a.id);
  }
  for (const g of groups) {
    const rs = g.areas.map((id) => res.get(id));
    const main = byId.get(g.areas[0]);
    const usePlan = main.kind !== 'manual' || /insole|안창/i.test(g.group);
    Object.assign(g, {
      design: usePlan ? rs[0].design : 0, running: usePlan ? rs[0].running : 0, plan: usePlan ? rs[0].plan : 0,
      leanD: sum(rs, (r) => r.leanD), leanI: sum(rs, (r) => r.leanI), curD: sum(rs, (r) => r.curD), curI: sum(rs, (r) => r.curI),
    });
    finish(g, cfg);
  }
  const plants = [...new Set(areas.map((a) => a.plant))].map((p) => {
    const gs = groups.filter((g) => g.plant === p);
    const t = { plant: p, design: 0, running: 0, plan: 0, leanD: sum(gs, (g) => g.leanD), leanI: sum(gs, (g) => g.leanI), curD: sum(gs, (g) => g.curD), curI: sum(gs, (g) => g.curI) };
    const lasting = gs.find((g) => /lasting/i.test(g.group));
    if (lasting) { t.design = lasting.design; t.running = lasting.running; t.plan = lasting.plan; }
    return finish(t, cfg);
  });
  // the same totals per xưởng (A, B, C, D, E): plan and capa come from the lasting group of the xưởng
  const xOf = (a) => xuongOf(a.plant, a.group, a.name);
  const xuongs = [...new Set(areas.map(xOf))].sort().map((x) => {
    const gs = groups.filter((g) => g.xuong === x);
    const rs = areas.filter((a) => xOf(a) === x).map((a) => res.get(a.id));
    const t = { xuong: x, plant: areas.find((a) => xOf(a) === x).plant, design: 0, running: 0, plan: 0, leanD: sum(rs, (r) => r.leanD), leanI: sum(rs, (r) => r.leanI), curD: sum(rs, (r) => r.curD), curI: sum(rs, (r) => r.curI) };
    const lasting = gs.find((g) => /lasting/i.test(g.group));
    if (lasting) { t.design = lasting.design; t.running = lasting.running; t.plan = lasting.plan; }
    return finish(t, cfg);
  });
  const total = finish({
    design: sum(plants, (p) => p.design), running: sum(plants, (p) => p.running), plan: sum(plants, (p) => p.plan),
    leanD: sum(plants, (p) => p.leanD), leanI: sum(plants, (p) => p.leanI), curD: sum(plants, (p) => p.curD), curI: sum(plants, (p) => p.curI),
  }, cfg);

  // 8. checks the IE used to do by hand
  const assigned = { direct: hrTotal.direct - sum(unassigned, (u) => u.direct), indirect: hrTotal.indirect - sum(unassigned, (u) => u.indirect) };
  const checks = {
    hrTotal, assigned, unassigned,
    peopleMatch: total.curD + total.curI === assigned.direct + assigned.indirect,
    missingStd: [...res.values()].flatMap((r) => r.lines.filter((l) => l.stdMissing).map((l) => ({ area: r.id, areaName: areas.find((x) => x.id === r.id)?.name, line: l.label, model: l.model, design: l.design, leanD: l.leanD ?? null, leanI: l.leanI ?? null, std: l.stdMissing }))),
    newLines: [...res.values()].flatMap((r) => r.lines.filter((l) => l.added).map((l) => ({ area: r.id, line: l.label }))),
    noPlanModels: models.filter((m) => !Object.values(m.days).some((d) => d.p8 > 0 || d.pOT > 0)).length,
  };

  return { areas: res, groups, plants, xuongs, total, checks, cycle, phylon };
}

/** Areas whose plan is the busiest day of the month, even in a week (IE 2026-12-21). */
export function monthPeakArea(a) {
  const t = `${a.group} ${a.name}`;
  return a.kind === 'os' || /stockfit|제조준비/i.test(a.group) || /buffing|silk\s*screen|kéo lụa/i.test(t) || (/INSOLE/i.test(a.group) && /^Insole$/i.test(a.name.trim()));
}

function finish(r, cfg) {
  r.leanT = (r.leanD || 0) + (r.leanI || 0);
  r.curT = (r.curD || 0) + (r.curI || 0);
  r.diffD = (r.curD || 0) - (r.leanD || 0);
  r.diffI = (r.curI || 0) - (r.leanI || 0);
  r.diffT = r.curT - r.leanT;
  r.ratio = div(r.plan, r.running);
  r.pphLean = r.plan && r.leanT ? r.plan / r.leanT / cfg.hoursPerDay : null;
  r.pphCur = r.plan && r.curT ? r.plan / r.curT / cfg.hoursPerDay : null;
  r.pphDiff = r.pphLean !== null && r.pphCur !== null ? r.pphLean - r.pphCur : null;
  r.ppLean = r.plan && r.leanT ? r.plan / r.leanT : null;
  r.ppCur = r.plan && r.curT ? r.plan / r.curT : null;
  return r;
}

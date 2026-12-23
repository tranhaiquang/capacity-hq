// Shared server-side repository for normalized Turso snapshots.
// Strictly stores aggregate HR headcounts (plant/dept/line); never employee names.
import { getDb } from './client.mjs';

const num = (v) => (v === null || v === undefined || v === '' || Number.isNaN(Number(v)) ? null : Number(v));
const str = (v) => (v === null || v === undefined ? '' : String(v));
const bool = (v) => (v ? 1 : 0);

const TOT_COLS = ['design', 'running', 'plan', 'lean_d', 'lean_i', 'lean_t', 'cur_d', 'cur_i', 'cur_t', 'diff_d', 'diff_i', 'diff_t', 'pph_lean', 'pph_cur'];
const pickTotArr = (t = {}) => [
  num(t.design), num(t.running), num(t.plan),
  num(t.leanD), num(t.leanI), num(t.leanT),
  num(t.curD), num(t.curI), num(t.curT),
  num(t.diffD), num(t.diffI), num(t.diffT),
  num(t.pphLean), num(t.pphCur),
];
const rowToTot = (r) => ({
  design: r.design, running: r.running, plan: r.plan,
  leanD: r.lean_d, leanI: r.lean_i, leanT: r.lean_t,
  curD: r.cur_d, curI: r.cur_i, curT: r.cur_t,
  diffD: r.diff_d, diffI: r.diff_i, diffT: r.diff_t,
  pphLean: r.pph_lean, pphCur: r.pph_cur,
});

export async function pingDb() {
  const db = getDb();
  const r = await db.execute('SELECT COUNT(*) AS count FROM snapshots');
  return { ok: true, snapshots: Number(r.rows[0]?.count ?? 0) };
}

export async function listVersions() {
  const db = getDb();
  await db.execute('PRAGMA foreign_keys = ON');
  const [snaps, plants, groups] = await Promise.all([
    db.execute('SELECT * FROM snapshots ORDER BY saved_at DESC'),
    db.execute('SELECT * FROM snapshot_plant_totals'),
    db.execute('SELECT * FROM snapshot_group_totals'),
  ]);
  const pBy = new Map();
  for (const r of plants.rows) {
    const k = Number(r.snapshot_id);
    if (!pBy.has(k)) pBy.set(k, []);
    pBy.get(k).push({ plant: r.plant, ...rowToTot(r) });
  }
  const gBy = new Map();
  for (const r of groups.rows) {
    const k = Number(r.snapshot_id);
    if (!gBy.has(k)) gBy.set(k, []);
    gBy.get(k).push({ plant: r.plant, group: r.group_name, ...rowToTot(r) });
  }
  return snaps.rows.map((r) => ({
    id: Number(r.id),
    month: r.month,
    n: Number(r.version_no),
    savedAt: Number(r.saved_at),
    note: r.note || '',
    auto: Boolean(r.is_auto),
    legacy: Boolean(r.is_legacy),
    files: { hr: r.hr_file || '', plan: r.plan_file || '', side: r.side_file || '' },
    total: rowToTot(r),
    plants: pBy.get(Number(r.id)) || [],
    groups: gBy.get(Number(r.id)) || [],
  }));
}

export async function getVersionState(id) {
  const db = getDb();
  const sid = Number(id);
  if (!Number.isInteger(sid) || sid <= 0) return null;

  const snapRes = await db.execute({ sql: 'SELECT * FROM snapshots WHERE id = ?', args: [sid] });
  const snap = snapRes.rows[0];
  if (!snap) return null;

  const [
    areas, c2b, stfLines, osLines, cycle, phylon,
    cbdModels, cbdVals, stfStd, aliases,
    hrGroups, hrOthers, hrMap, planDays, areaDays, extras,
  ] = await Promise.all([
    db.execute({ sql: 'SELECT * FROM snapshot_areas WHERE snapshot_id = ? ORDER BY sort_order', args: [sid] }),
    db.execute({ sql: 'SELECT * FROM snapshot_c2b_lines WHERE snapshot_id = ?', args: [sid] }),
    db.execute({ sql: 'SELECT * FROM snapshot_stockfit_lines WHERE snapshot_id = ? ORDER BY id', args: [sid] }),
    db.execute({ sql: 'SELECT * FROM snapshot_os_lines WHERE snapshot_id = ? ORDER BY id', args: [sid] }),
    db.execute({ sql: 'SELECT * FROM snapshot_cycle_rows WHERE snapshot_id = ? ORDER BY id', args: [sid] }),
    db.execute({ sql: 'SELECT * FROM snapshot_phylon_rows WHERE snapshot_id = ? ORDER BY id', args: [sid] }),
    db.execute({ sql: 'SELECT * FROM snapshot_cbd_models WHERE snapshot_id = ?', args: [sid] }),
    db.execute({ sql: 'SELECT * FROM snapshot_cbd_values WHERE snapshot_id = ?', args: [sid] }),
    db.execute({ sql: 'SELECT * FROM snapshot_stf_standards WHERE snapshot_id = ?', args: [sid] }),
    db.execute({ sql: 'SELECT * FROM snapshot_model_aliases WHERE snapshot_id = ?', args: [sid] }),
    db.execute({ sql: 'SELECT * FROM snapshot_hr_groups WHERE snapshot_id = ?', args: [sid] }),
    db.execute({ sql: 'SELECT * FROM snapshot_hr_others WHERE snapshot_id = ?', args: [sid] }),
    db.execute({ sql: 'SELECT * FROM snapshot_hr_map WHERE snapshot_id = ?', args: [sid] }),
    db.execute({ sql: 'SELECT * FROM snapshot_plan_days WHERE snapshot_id = ?', args: [sid] }),
    db.execute({ sql: 'SELECT * FROM snapshot_area_days WHERE snapshot_id = ?', args: [sid] }),
    db.execute({ sql: 'SELECT payload_json FROM snapshot_extras WHERE snapshot_id = ?', args: [sid] }),
  ]);

  const extra = extras.rows[0]?.payload_json ? JSON.parse(String(extras.rows[0].payload_json)) : {};
  const c2bLines = {};
  for (const r of c2b.rows) {
    const k = `${r.plant}|${r.proc}`;
    (c2bLines[k] ||= []).push({ label: r.label, design: r.design, running: r.running_override });
  }

  const cbdBy = new Map();
  for (const m of cbdModels.rows) {
    cbdBy.set(m.model, {
      model: m.model, category: m.category, type: m.model_type, target: m.target,
      ...(m.is_added ? { added: true } : {}),
      std: { ASS: {}, STT: {}, STF: {} }, ind: { ASS: {}, STT: {}, STF: {} }, pa: { ASS: {}, STT: {}, STF: {} },
    });
  }
  for (const v of cbdVals.rows) {
    const m = cbdBy.get(v.model);
    if (!m) continue;
    if (v.direct_std !== null) m.std[v.proc][v.level_key] = v.direct_std;
    if (v.indirect_std !== null) m.ind[v.proc][v.level_key] = v.indirect_std;
    if (v.source_file) m.pa[v.proc][v.level_key] = { file: v.source_file };
  }

  const hrMapObj = {};
  for (const r of hrMap.rows) {
    hrMapObj[r.hr_key] = {
      area: r.area_id,
      ...(r.line_label ? { line: r.line_label } : {}),
      ...(r.other_key ? { other: r.other_key } : {}),
      ...(r.is_auto ? { auto: true } : {}),
      ...(r.is_typed ? { typed: true } : {}),
    };
  }

  const hrRows = hrGroups.rows.map((r) => ({
    key: r.hr_key, plant: r.plant, dept: r.dept, line: r.line,
    direct: Number(r.direct_count), indirect: Number(r.indirect_count),
  }));
  const hrTotal = hrRows.reduce((s, r) => ({ direct: s.direct + r.direct, indirect: s.indirect + r.indirect }), { direct: 0, indirect: 0 });

  const modelMap = new Map();
  for (const r of planDays.rows) {
    const k = `${r.plant}|${r.proc}|${r.line_label}|${r.model}`;
    if (!modelMap.has(k)) modelMap.set(k, { plant: r.plant, proc: r.proc, line: r.line_label, model: r.model, days: {} });
    modelMap.get(k).days[r.plan_date] = { p8: r.plan_8, pOT: r.plan_ot, direct: r.direct_std, indirect: r.indirect_std };
  }

  const areaDaysObj = {};
  for (const r of areaDays.rows) (areaDaysObj[r.area_id] ||= {})[r.plan_date] = r.plan_qty;

  const aliasObj = {};
  for (const r of aliases.rows) aliasObj[r.alias_model] = r.target_model;

  return {
    ...extra,
    master: {
      ...(extra.masterMeta || {}),
      version: 1,
      month: snap.month,
      config: {
        workSeconds: snap.work_seconds, taktFactor: snap.takt_factor, hoursPerDay: snap.hours_per_day,
        osShiftSeconds: snap.os_shift_seconds, osRunFactor: snap.os_run_factor,
        plShiftSeconds: snap.pl_shift_seconds, plRunFactor: snap.pl_run_factor, otHours: snap.ot_hours,
      },
      areas: areas.rows.map((r) => ({
        id: r.area_id, order: Number(r.sort_order), sheetRow: r.sheet_row,
        plant: r.plant, group: r.group_name, name: r.name, type: r.area_type, kind: r.kind,
        hrName: r.hr_name, c2bPlant: r.c2b_plant, proc: r.proc,
        mirrorD: Boolean(r.mirror_d), mirrorI: Boolean(r.mirror_i), planFrom: r.plan_from_area,
        ...(r.capa_override !== null ? { capaOverride: r.capa_override } : {}),
        manual: {
          design: r.manual_design, running: r.manual_running, plan: r.manual_plan,
          leanD: r.manual_lean_d, leanI: r.manual_lean_i,
        },
      })),
      c2bLines,
      stockfitLines: stfLines.rows.map((r) => ({
        area: r.area_name, label: r.label, model: r.model, linked: Boolean(r.linked), linkPlant: r.link_plant,
        design: r.design, running: r.running, plan8: r.plan_8, planOT: r.plan_ot, leanD: r.lean_d, leanI: r.lean_i,
      })),
      osLines: osLines.rows.map((r) => ({
        part: r.part, section: r.section, label: r.label, model: r.model,
        capa: Boolean(r.is_capa), fromCycle: Boolean(r.from_cycle), fromPhylon: Boolean(r.from_phylon),
        design: r.design, running: r.running, plan: r.plan, leanD: r.lean_d, leanI: r.lean_i,
      })),
      cycle: cycle.rows.map((r) => ({
        line: r.line, region: r.region, model: r.model,
        moldDesign: r.mold_design, moldRunning: r.mold_running, cavity: r.cavity, moldPerOp: r.mold_per_op,
        heatTime: r.heat_time, opTime: r.op_time, target: r.target,
        outTrim: r.out_trim, outHotTrim: r.out_hot_trim, outCutRubber: r.out_cut_rubber,
      })),
      phylon: phylon.rows.map((r) => ({
        line: r.line, region: r.region, model: r.model,
        moldDesign: r.mold_design, moldRunning: r.mold_running, cavity: r.cavity, moldPerOp: r.mold_per_op,
        totalTime: r.total_time, target: r.target,
      })),
      cbd: [...cbdBy.values()],
      stf: stfStd.rows.map((r) => ({
        area: r.area_name, model: r.model, direct: r.direct_std, indirect: r.indirect_std, ...(r.is_added ? { added: true } : {}),
      })),
      alias: aliasObj,
      others: hrOthers.rows.map((r) => ({
        key: r.other_key, row: r.sheet_row, side: r.side, group: r.group_name, dept: r.dept,
        label: r.label, area: r.area_id, ...(r.line_label ? { line: r.line_label } : {}),
      })),
      hrMap: hrMapObj,
    },
    hr: { sheet: extra.hrSheet || 'List', total: hrTotal, rows: hrRows },
    plans: { ...(extra.plansMeta || {}), models: [...modelMap.values()] },
    deptPlans: { ...(extra.deptPlansMeta || {}), areaDays: areaDaysObj },
  };
}

export async function saveVersion(meta, state) {
  const db = getDb();
  await db.execute('PRAGMA foreign_keys = ON');
  const month = str(meta.month);
  const cfg = state?.master?.config || {};

  // Pick next version number if not supplied or colliding
  const maxRes = await db.execute({ sql: 'SELECT COALESCE(MAX(version_no), 0) AS m FROM snapshots WHERE month = ?', args: [month] });
  const n = Number(meta.n) > 0 && Number(meta.n) > Number(maxRes.rows[0]?.m ?? 0)
    ? Number(meta.n)
    : Number(maxRes.rows[0]?.m ?? 0) + 1;
  const savedAt = Number(meta.savedAt) || Date.now();

  const ins = await db.execute({
    sql: `INSERT INTO snapshots (
      month, version_no, saved_at, note, is_auto, is_legacy, hr_file, plan_file, side_file,
      work_seconds, takt_factor, hours_per_day, os_shift_seconds, os_run_factor, pl_shift_seconds, pl_run_factor, ot_hours,
      ${TOT_COLS.join(', ')}
    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ${TOT_COLS.map(() => '?').join(', ')})`,
    args: [
      month, n, savedAt, str(meta.note), bool(meta.auto), bool(meta.legacy),
      str(meta.files?.hr), str(meta.files?.plan), str(meta.files?.side),
      num(cfg.workSeconds), num(cfg.taktFactor), num(cfg.hoursPerDay),
      num(cfg.osShiftSeconds), num(cfg.osRunFactor), num(cfg.plShiftSeconds), num(cfg.plRunFactor), num(cfg.otHours),
      ...pickTotArr(meta.total),
    ],
  });
  const sid = Number(ins.lastInsertRowid);
  const stmts = [];

  for (const p of meta.plants || []) {
    stmts.push({
      sql: `INSERT INTO snapshot_plant_totals (snapshot_id, plant, ${TOT_COLS.join(', ')}) VALUES (?, ?, ${TOT_COLS.map(() => '?').join(', ')})`,
      args: [sid, str(p.plant), ...pickTotArr(p)],
    });
  }
  for (const g of meta.groups || []) {
    stmts.push({
      sql: `INSERT INTO snapshot_group_totals (snapshot_id, plant, group_name, ${TOT_COLS.join(', ')}) VALUES (?, ?, ?, ${TOT_COLS.map(() => '?').join(', ')})`,
      args: [sid, str(g.plant), str(g.group), ...pickTotArr(g)],
    });
  }

  const M = state?.master;
  if (M) {
    const areaIds = new Set();
    for (const a of M.areas || []) {
      areaIds.add(a.id);
      stmts.push({
        sql: `INSERT INTO snapshot_areas (
          snapshot_id, area_id, sort_order, sheet_row, plant, group_name, name, area_type, kind,
          hr_name, c2b_plant, proc, mirror_d, mirror_i, plan_from_area,
          manual_design, manual_running, manual_plan, manual_lean_d, manual_lean_i, capa_override
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`,
        args: [
          sid, str(a.id), Number(a.order ?? 0), num(a.sheetRow), str(a.plant), str(a.group), str(a.name),
          a.type === 'Indirect' ? 'Indirect' : 'Direct',
          ['c2b', 'c2bIndirect', 'stockfit', 'os', 'manual'].includes(a.kind) ? a.kind : 'manual',
          a.hrName ?? null, a.c2bPlant ?? null, a.proc ?? null,
          bool(a.mirrorD), bool(a.mirrorI), a.planFrom ?? null,
          num(a.manual?.design), num(a.manual?.running), num(a.manual?.plan),
          num(a.manual?.leanD), num(a.manual?.leanI), num(a.capaOverride),
        ],
      });
    }
    for (const [k, lines] of Object.entries(M.c2bLines || {})) {
      const [plant, proc] = k.split('|');
      for (const l of lines || []) {
        stmts.push({
          sql: 'INSERT INTO snapshot_c2b_lines (snapshot_id, plant, proc, label, design, running_override) VALUES (?, ?, ?, ?, ?, ?)',
          args: [sid, str(plant), str(proc), str(l.label), num(l.design), num(l.running)],
        });
      }
    }
    for (const l of M.stockfitLines || []) {
      stmts.push({
        sql: 'INSERT INTO snapshot_stockfit_lines (snapshot_id, area_name, label, model, linked, link_plant, design, running, plan_8, plan_ot, lean_d, lean_i) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)',
        args: [sid, str(l.area), str(l.label), l.model ?? null, bool(l.linked), l.linkPlant ?? null, num(l.design), num(l.running), num(l.plan8), num(l.planOT), num(l.leanD), num(l.leanI)],
      });
    }
    for (const l of M.osLines || []) {
      stmts.push({
        sql: 'INSERT INTO snapshot_os_lines (snapshot_id, part, section, label, model, is_capa, from_cycle, from_phylon, design, running, plan, lean_d, lean_i) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)',
        args: [sid, str(l.part), l.section ?? null, str(l.label), l.model ?? null, bool(l.capa), bool(l.fromCycle), bool(l.fromPhylon), num(l.design), num(l.running), num(l.plan), num(l.leanD), num(l.leanI)],
      });
    }
    for (const c of M.cycle || []) {
      stmts.push({
        sql: 'INSERT INTO snapshot_cycle_rows (snapshot_id, line, region, model, mold_design, mold_running, cavity, mold_per_op, heat_time, op_time, target, out_trim, out_hot_trim, out_cut_rubber) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)',
        args: [sid, c.line ?? null, c.region ?? null, c.model ?? null, num(c.moldDesign), num(c.moldRunning), num(c.cavity), num(c.moldPerOp), num(c.heatTime), num(c.opTime), num(c.target), num(c.outTrim), num(c.outHotTrim), num(c.outCutRubber)],
      });
    }
    for (const c of M.phylon || []) {
      stmts.push({
        sql: 'INSERT INTO snapshot_phylon_rows (snapshot_id, line, region, model, mold_design, mold_running, cavity, mold_per_op, total_time, target) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)',
        args: [sid, c.line ?? null, c.region ?? null, c.model ?? null, num(c.moldDesign), num(c.moldRunning), num(c.cavity), num(c.moldPerOp), num(c.totalTime), num(c.target)],
      });
    }
    const seenCbd = new Set();
    for (const m of M.cbd || []) {
      const mKey = str(m.model);
      if (!mKey || seenCbd.has(mKey)) continue;
      seenCbd.add(mKey);
      stmts.push({
        sql: 'INSERT INTO snapshot_cbd_models (snapshot_id, model, category, model_type, target, is_added) VALUES (?, ?, ?, ?, ?, ?)',
        args: [sid, mKey, m.category ?? null, m.type ?? null, num(m.target), bool(m.added)],
      });
      for (const proc of ['ASS', 'STT', 'STF']) {
        const levels = new Set([...Object.keys(m.std?.[proc] || {}), ...Object.keys(m.ind?.[proc] || {})]);
        for (const lv of levels) {
          stmts.push({
            sql: 'INSERT INTO snapshot_cbd_values (snapshot_id, model, proc, level_key, direct_std, indirect_std, source_file) VALUES (?, ?, ?, ?, ?, ?, ?)',
            args: [sid, mKey, proc, lv, num(m.std?.[proc]?.[lv]), num(m.ind?.[proc]?.[lv]), m.pa?.[proc]?.[lv]?.file ?? null],
          });
        }
      }
    }
    for (const s of M.stf || []) {
      stmts.push({
        sql: 'INSERT OR REPLACE INTO snapshot_stf_standards (snapshot_id, area_name, model, direct_std, indirect_std, is_added) VALUES (?, ?, ?, ?, ?, ?)',
        args: [sid, str(s.area), str(s.model), num(s.direct), num(s.indirect), bool(s.added)],
      });
    }
    for (const [aliasModel, targetModel] of Object.entries(M.alias || {})) {
      stmts.push({
        sql: 'INSERT OR REPLACE INTO snapshot_model_aliases (snapshot_id, alias_model, target_model) VALUES (?, ?, ?)',
        args: [sid, str(aliasModel), str(targetModel)],
      });
    }
    for (const o of M.others || []) {
      stmts.push({
        sql: 'INSERT OR REPLACE INTO snapshot_hr_others (snapshot_id, other_key, sheet_row, side, group_name, dept, label, area_id, line_label) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)',
        args: [sid, str(o.key), num(o.row), o.side ?? null, o.group ?? null, o.dept ?? null, o.label ?? null, o.area ?? null, o.line ?? null],
      });
    }
    for (const [hrKey, t] of Object.entries(M.hrMap || {})) {
      if (!t?.area || !areaIds.has(t.area)) continue;
      stmts.push({
        sql: 'INSERT OR REPLACE INTO snapshot_hr_map (snapshot_id, hr_key, area_id, line_label, other_key, is_auto, is_typed) VALUES (?, ?, ?, ?, ?, ?, ?)',
        args: [sid, str(hrKey), str(t.area), t.line ?? null, t.other ?? null, bool(t.auto), bool(t.typed)],
      });
    }
  }

  for (const r of state?.hr?.rows || []) {
    stmts.push({
      sql: 'INSERT OR REPLACE INTO snapshot_hr_groups (snapshot_id, hr_key, plant, dept, line, direct_count, indirect_count) VALUES (?, ?, ?, ?, ?, ?, ?)',
      args: [sid, str(r.key), str(r.plant), str(r.dept), str(r.line), Number(r.direct || 0), Number(r.indirect || 0)],
    });
  }
  for (const m of state?.plans?.models || []) {
    for (const [date, d] of Object.entries(m.days || {})) {
      stmts.push({
        sql: 'INSERT OR REPLACE INTO snapshot_plan_days (snapshot_id, plant, proc, line_label, model, plan_date, plan_8, plan_ot, direct_std, indirect_std) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)',
        args: [sid, str(m.plant), str(m.proc), str(m.line), str(m.model), str(date), num(d.p8), num(d.pOT), num(d.direct), num(d.indirect)],
      });
    }
  }
  for (const [areaId, days] of Object.entries(state?.deptPlans?.areaDays || {})) {
    for (const [date, qty] of Object.entries(days || {})) {
      stmts.push({
        sql: 'INSERT OR REPLACE INTO snapshot_area_days (snapshot_id, area_id, plan_date, plan_qty) VALUES (?, ?, ?, ?)',
        args: [sid, str(areaId), str(date), num(qty)],
      });
    }
  }

  if (state) {
    const { master, hr, plans, deptPlans, ...rest } = state;
    const { areaDays: _ad, ...deptPlansMeta } = deptPlans || {};
    const { models: _ms, ...plansMeta } = plans || {};
    const extra = { ...rest, hrSheet: hr?.sheet || 'List', plansMeta, deptPlansMeta };
    stmts.push({
      sql: 'INSERT INTO snapshot_extras (snapshot_id, payload_json) VALUES (?, ?)',
      args: [sid, JSON.stringify(extra)],
    });
  }

  if (stmts.length) {
    await db.batch(stmts, 'write');
  }
  return { ...meta, id: sid, n, savedAt };
}

export async function deleteVersion(id) {
  const db = getDb();
  await db.execute('PRAGMA foreign_keys = ON');
  const sid = Number(id);
  if (!Number.isInteger(sid) || sid <= 0) return false;
  const r = await db.execute({ sql: 'DELETE FROM snapshots WHERE id = ?', args: [sid] });
  return Number(r.rowsAffected ?? 0) > 0;
}

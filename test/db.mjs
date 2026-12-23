// Self-check for normalized Turso schema + repo round-trip using an ephemeral local libSQL DB.
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { pathToFileURL } from 'node:url';

const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'chq-db-'));
const dbFile = path.join(tmpDir, 'test.db');
process.env.TURSO_DATABASE_URL = pathToFileURL(dbFile).href;

// Apply migrations
await import('../db/migrate.mjs');
const { pingDb, saveVersion, listVersions, getVersionState, deleteVersion } = await import('../db/repo.mjs');

const meta = {
  month: '12/2026',
  n: 1,
  savedAt: Date.now(),
  note: 'Seed check',
  auto: false,
  legacy: false,
  files: { hr: 'HR_12.xlsx', plan: 'Plan_12.xlsx', side: '' },
  total: { design: 1000, running: 1100, plan: 980, leanD: 80, leanI: 8, leanT: 88, curD: 78, curI: 8, curT: 86, diffD: -2, diffI: 0, diffT: -2, pphLean: 1.39, pphCur: 1.42 },
  plants: [{ plant: 'A', design: 1000, running: 1100, plan: 980, leanD: 80, leanI: 8, leanT: 88, curD: 78, curI: 8, curT: 86, diffD: -2, diffI: 0, diffT: -2, pphLean: 1.39, pphCur: 1.42 }],
  groups: [{ plant: 'A', group: 'ASSEMBLY LINE', design: 1000, running: 1100, plan: 980, leanD: 80, leanI: 8, leanT: 88, curD: 78, curI: 8, curT: 86, diffD: -2, diffI: 0, diffT: -2, pphLean: 1.39, pphCur: 1.42 }],
};

const state = {
  master: {
    config: { workSeconds: 28800, taktFactor: 0.95, hoursPerDay: 8, osShiftSeconds: 27000, osRunFactor: 0.87, plShiftSeconds: 27000, plRunFactor: 0.95, otHours: 1 },
    areas: [{ id: 'a1', order: 0, sheetRow: 6, plant: 'A', group: 'ASSEMBLY LINE', name: 'Assembly Plant A', type: 'Direct', kind: 'c2b', c2bPlant: 'A', proc: 'ASS', manual: {} }],
    c2bLines: { 'A|ASS': [{ label: 'Line A1', design: 1000, running: null }] },
    stockfitLines: [],
    osLines: [],
    cycle: [],
    phylon: [],
    cbd: [{ model: 'U2010', category: 'NB', type: 'Run', target: 1000, std: { ASS: { 1000: 60 } }, ind: { ASS: { 1000: 4 } }, pa: { ASS: { 1000: { file: 'PA_U2010.xlsx' } } } }],
    stf: [{ area: 'Stockfit A', model: 'U2010', direct: 30, indirect: 3 }],
    alias: { U2010B: 'U2010' },
    others: [],
    hrMap: { 'A|ASS|Line A1': { area: 'a1', line: 'Line A1' } },
  },
  hr: { sheet: 'List', total: { direct: 78, indirect: 8 }, rows: [{ key: 'A|ASS|Line A1', plant: 'A', dept: 'ASS', line: 'Line A1', direct: 78, indirect: 8 }] },
  plans: { models: [{ plant: 'A', proc: 'ASS', line: 'Line A1', model: 'U2010', days: { '2026-12-01': { p8: 980, pOT: 0, direct: 60, indirect: 4 } } }] },
  deptPlans: { month: '2026-12', areaDays: { a1: { '2026-12-01': 980 } } },
};

const saved = await saveVersion(meta, state);
assert.equal(saved.id > 0, true);

const list = await listVersions();
assert.equal(list.length, 1);
assert.equal(list[0].month, '12/2026');
assert.equal(list[0].plants[0].plant, 'A');
assert.equal(list[0].groups[0].group, 'ASSEMBLY LINE');

const roundtrip = await getVersionState(saved.id);
assert.equal(roundtrip.master.areas[0].id, 'a1');
assert.equal(roundtrip.master.c2bLines['A|ASS'][0].label, 'Line A1');
assert.equal(roundtrip.master.cbd[0].std.ASS['1000'], 60);
assert.equal(roundtrip.master.cbd[0].pa.ASS['1000'].file, 'PA_U2010.xlsx');
assert.equal(roundtrip.master.alias.U2010B, 'U2010');
assert.equal(roundtrip.hr.rows[0].direct, 78);
assert.equal(roundtrip.plans.models[0].days['2026-12-01'].p8, 980);
assert.equal(roundtrip.deptPlans.areaDays.a1['2026-12-01'], 980);

assert.equal((await pingDb()).snapshots, 1);
assert.equal(await deleteVersion(saved.id), true);
assert.equal((await pingDb()).snapshots, 0);

console.log('PASS: normalized Turso schema, migrate, round-trip, and cascade delete.');
try { fs.rmSync(tmpDir, { recursive: true, force: true }); } catch {}

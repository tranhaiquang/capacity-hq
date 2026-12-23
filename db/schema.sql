-- Capacity HQ normalized SQLite / libSQL (Turso) schema.
-- Privacy: aggregate HR headcounts only (plant / dept / line). NEVER store employee names or IDs.

PRAGMA foreign_keys = ON;

-- 1. Optional Excel template metadata (bytes stay in browser IndexedDB by default)
CREATE TABLE IF NOT EXISTS template_files (
  sha256     TEXT PRIMARY KEY,
  name       TEXT NOT NULL,
  created_at INTEGER NOT NULL,
  bytes      BLOB
);

-- 2. Saved calculation snapshots (1 row per saved version) + normalized config + plant-wide totals
CREATE TABLE IF NOT EXISTS snapshots (
  id               INTEGER PRIMARY KEY AUTOINCREMENT,
  month            TEXT NOT NULL,                  -- MM/YYYY (e.g. "12/2026")
  version_no       INTEGER NOT NULL CHECK (version_no >= 1),
  saved_at         INTEGER NOT NULL,               -- epoch ms
  note             TEXT NOT NULL DEFAULT '',
  is_auto          INTEGER NOT NULL DEFAULT 0 CHECK (is_auto IN (0, 1)),
  is_legacy        INTEGER NOT NULL DEFAULT 0 CHECK (is_legacy IN (0, 1)),
  hr_file          TEXT NOT NULL DEFAULT '',
  plan_file        TEXT NOT NULL DEFAULT '',
  side_file        TEXT NOT NULL DEFAULT '',
  template_sha256  TEXT REFERENCES template_files(sha256) ON DELETE SET NULL,
  -- Calculation config (1:1 with snapshot)
  work_seconds     REAL,
  takt_factor      REAL,
  hours_per_day    REAL,
  os_shift_seconds REAL,
  os_run_factor    REAL,
  pl_shift_seconds REAL,
  pl_run_factor    REAL,
  ot_hours         REAL,
  -- Aggregate totals
  design           REAL,
  running          REAL,
  plan             REAL,
  lean_d           REAL,
  lean_i           REAL,
  lean_t           REAL,
  cur_d            REAL,
  cur_i            REAL,
  cur_t            REAL,
  diff_d           REAL,
  diff_i           REAL,
  diff_t           REAL,
  pph_lean         REAL,
  pph_cur          REAL,
  UNIQUE (month, version_no)
);

CREATE INDEX IF NOT EXISTS idx_snapshots_month ON snapshots (month, version_no DESC);
CREATE INDEX IF NOT EXISTS idx_snapshots_saved_at ON snapshots (saved_at DESC);

-- 3. Per-plant summary totals
CREATE TABLE IF NOT EXISTS snapshot_plant_totals (
  snapshot_id INTEGER NOT NULL REFERENCES snapshots(id) ON DELETE CASCADE,
  plant       TEXT NOT NULL,
  design      REAL,
  running     REAL,
  plan        REAL,
  lean_d      REAL,
  lean_i      REAL,
  lean_t      REAL,
  cur_d       REAL,
  cur_i       REAL,
  cur_t       REAL,
  diff_d      REAL,
  diff_i      REAL,
  diff_t      REAL,
  pph_lean    REAL,
  pph_cur     REAL,
  PRIMARY KEY (snapshot_id, plant)
);

-- 4. Per-stage/group summary totals (Bảng 1 sheet 표지)
CREATE TABLE IF NOT EXISTS snapshot_group_totals (
  snapshot_id INTEGER NOT NULL REFERENCES snapshots(id) ON DELETE CASCADE,
  plant       TEXT NOT NULL,
  group_name  TEXT NOT NULL,
  design      REAL,
  running     REAL,
  plan        REAL,
  lean_d      REAL,
  lean_i      REAL,
  lean_t      REAL,
  cur_d       REAL,
  cur_i       REAL,
  cur_t       REAL,
  diff_d      REAL,
  diff_i      REAL,
  diff_t      REAL,
  pph_lean    REAL,
  pph_cur     REAL,
  PRIMARY KEY (snapshot_id, plant, group_name)
);

-- 5. Master areas per snapshot
CREATE TABLE IF NOT EXISTS snapshot_areas (
  snapshot_id      INTEGER NOT NULL REFERENCES snapshots(id) ON DELETE CASCADE,
  area_id          TEXT NOT NULL,
  sort_order       INTEGER NOT NULL,
  sheet_row        INTEGER,
  plant            TEXT NOT NULL,
  group_name       TEXT NOT NULL,
  name             TEXT NOT NULL,
  area_type        TEXT NOT NULL CHECK (area_type IN ('Direct', 'Indirect')),
  kind             TEXT NOT NULL CHECK (kind IN ('c2b', 'c2bIndirect', 'stockfit', 'os', 'manual')),
  hr_name          TEXT,
  c2b_plant        TEXT,
  proc             TEXT,
  mirror_d         INTEGER NOT NULL DEFAULT 0 CHECK (mirror_d IN (0, 1)),
  mirror_i         INTEGER NOT NULL DEFAULT 0 CHECK (mirror_i IN (0, 1)),
  plan_from_area   TEXT,
  manual_design    REAL,
  manual_running   REAL,
  manual_plan      REAL,
  manual_lean_d    REAL,
  manual_lean_i    REAL,
  capa_override    REAL,
  PRIMARY KEY (snapshot_id, area_id)
);

CREATE INDEX IF NOT EXISTS idx_snapshot_areas_plant ON snapshot_areas (snapshot_id, plant, sort_order);

-- 6. C2B lines
CREATE TABLE IF NOT EXISTS snapshot_c2b_lines (
  snapshot_id      INTEGER NOT NULL REFERENCES snapshots(id) ON DELETE CASCADE,
  plant            TEXT NOT NULL,
  proc             TEXT NOT NULL,
  label            TEXT NOT NULL,
  design           REAL,
  running_override REAL,
  PRIMARY KEY (snapshot_id, plant, proc, label)
);

-- 7. Stockfit lines
CREATE TABLE IF NOT EXISTS snapshot_stockfit_lines (
  id          INTEGER PRIMARY KEY AUTOINCREMENT,
  snapshot_id INTEGER NOT NULL REFERENCES snapshots(id) ON DELETE CASCADE,
  area_name   TEXT NOT NULL,
  label       TEXT NOT NULL,
  model       TEXT,
  linked      INTEGER NOT NULL DEFAULT 0 CHECK (linked IN (0, 1)),
  link_plant  TEXT,
  design      REAL,
  running     REAL,
  plan_8      REAL,
  plan_ot     REAL,
  lean_d      REAL,
  lean_i      REAL
);

CREATE INDEX IF NOT EXISTS idx_snapshot_stf_lines ON snapshot_stockfit_lines (snapshot_id, area_name);

-- 8. Outsole / Phylon lines
CREATE TABLE IF NOT EXISTS snapshot_os_lines (
  id          INTEGER PRIMARY KEY AUTOINCREMENT,
  snapshot_id INTEGER NOT NULL REFERENCES snapshots(id) ON DELETE CASCADE,
  part        TEXT NOT NULL,
  section     TEXT,
  label       TEXT NOT NULL,
  model       TEXT,
  is_capa     INTEGER NOT NULL DEFAULT 0 CHECK (is_capa IN (0, 1)),
  from_cycle  INTEGER NOT NULL DEFAULT 0 CHECK (from_cycle IN (0, 1)),
  from_phylon INTEGER NOT NULL DEFAULT 0 CHECK (from_phylon IN (0, 1)),
  design      REAL,
  running     REAL,
  plan        REAL,
  lean_d      REAL,
  lean_i      REAL
);

CREATE INDEX IF NOT EXISTS idx_snapshot_os_lines ON snapshot_os_lines (snapshot_id, part);

-- 9. Outsole press cycle parameters
CREATE TABLE IF NOT EXISTS snapshot_cycle_rows (
  id             INTEGER PRIMARY KEY AUTOINCREMENT,
  snapshot_id    INTEGER NOT NULL REFERENCES snapshots(id) ON DELETE CASCADE,
  line           TEXT,
  region         TEXT,
  model          TEXT,
  mold_design    REAL,
  mold_running   REAL,
  cavity         REAL,
  mold_per_op    REAL,
  heat_time      REAL,
  op_time        REAL,
  target         REAL,
  out_trim       REAL,
  out_hot_trim   REAL,
  out_cut_rubber REAL
);

CREATE INDEX IF NOT EXISTS idx_snapshot_cycle ON snapshot_cycle_rows (snapshot_id, model);

-- 10. Phylon press cycle parameters
CREATE TABLE IF NOT EXISTS snapshot_phylon_rows (
  id           INTEGER PRIMARY KEY AUTOINCREMENT,
  snapshot_id  INTEGER NOT NULL REFERENCES snapshots(id) ON DELETE CASCADE,
  line         TEXT,
  region       TEXT,
  model        TEXT,
  mold_design  REAL,
  mold_running REAL,
  cavity       REAL,
  mold_per_op  REAL,
  total_time   REAL,
  target       REAL
);

CREATE INDEX IF NOT EXISTS idx_snapshot_phylon ON snapshot_phylon_rows (snapshot_id, model);

-- 11. DTB CBD standards (normalized model header + proc/level values)
CREATE TABLE IF NOT EXISTS snapshot_cbd_models (
  snapshot_id INTEGER NOT NULL REFERENCES snapshots(id) ON DELETE CASCADE,
  model       TEXT NOT NULL,
  category    TEXT,
  model_type  TEXT,
  target      REAL,
  is_added    INTEGER NOT NULL DEFAULT 0 CHECK (is_added IN (0, 1)),
  PRIMARY KEY (snapshot_id, model)
);

CREATE TABLE IF NOT EXISTS snapshot_cbd_values (
  snapshot_id  INTEGER NOT NULL,
  model        TEXT NOT NULL,
  proc         TEXT NOT NULL CHECK (proc IN ('ASS', 'STT', 'STF')),
  level_key    TEXT NOT NULL,
  direct_std   REAL,
  indirect_std REAL,
  source_file  TEXT,
  PRIMARY KEY (snapshot_id, model, proc, level_key),
  FOREIGN KEY (snapshot_id, model) REFERENCES snapshot_cbd_models(snapshot_id, model) ON DELETE CASCADE
);

-- 12. STF STANDARD headcounts
CREATE TABLE IF NOT EXISTS snapshot_stf_standards (
  snapshot_id  INTEGER NOT NULL REFERENCES snapshots(id) ON DELETE CASCADE,
  area_name    TEXT NOT NULL,
  model        TEXT NOT NULL,
  direct_std   REAL,
  indirect_std REAL,
  is_added     INTEGER NOT NULL DEFAULT 0 CHECK (is_added IN (0, 1)),
  PRIMARY KEY (snapshot_id, area_name, model)
);

-- 13. Model name aliases
CREATE TABLE IF NOT EXISTS snapshot_model_aliases (
  snapshot_id  INTEGER NOT NULL REFERENCES snapshots(id) ON DELETE CASCADE,
  alias_model  TEXT NOT NULL,
  target_model TEXT NOT NULL,
  PRIMARY KEY (snapshot_id, alias_model)
);

-- 14. HR aggregate headcounts (STRICTLY NO employee names)
CREATE TABLE IF NOT EXISTS snapshot_hr_groups (
  snapshot_id    INTEGER NOT NULL REFERENCES snapshots(id) ON DELETE CASCADE,
  hr_key         TEXT NOT NULL,
  plant          TEXT NOT NULL,
  dept           TEXT NOT NULL,
  line           TEXT NOT NULL,
  direct_count   REAL NOT NULL DEFAULT 0,
  indirect_count REAL NOT NULL DEFAULT 0,
  PRIMARY KEY (snapshot_id, hr_key)
);

CREATE INDEX IF NOT EXISTS idx_snapshot_hr_plant ON snapshot_hr_groups (snapshot_id, plant, dept);

-- 15. 기타인원 (other personnel) routing definitions
CREATE TABLE IF NOT EXISTS snapshot_hr_others (
  snapshot_id INTEGER NOT NULL REFERENCES snapshots(id) ON DELETE CASCADE,
  other_key   TEXT NOT NULL,
  sheet_row   INTEGER,
  side        TEXT,
  group_name  TEXT,
  dept        TEXT,
  label       TEXT,
  area_id     TEXT,
  line_label  TEXT,
  PRIMARY KEY (snapshot_id, other_key)
);

-- 16. HR group → area/line mapping rules
CREATE TABLE IF NOT EXISTS snapshot_hr_map (
  snapshot_id INTEGER NOT NULL REFERENCES snapshots(id) ON DELETE CASCADE,
  hr_key      TEXT NOT NULL,
  area_id     TEXT NOT NULL,
  line_label  TEXT,
  other_key   TEXT,
  is_auto     INTEGER NOT NULL DEFAULT 0 CHECK (is_auto IN (0, 1)),
  is_typed    INTEGER NOT NULL DEFAULT 0 CHECK (is_typed IN (0, 1)),
  PRIMARY KEY (snapshot_id, hr_key),
  FOREIGN KEY (snapshot_id, area_id) REFERENCES snapshot_areas(snapshot_id, area_id) ON DELETE CASCADE
);

-- 17. Daily production plans by model/line
CREATE TABLE IF NOT EXISTS snapshot_plan_days (
  snapshot_id  INTEGER NOT NULL REFERENCES snapshots(id) ON DELETE CASCADE,
  plant        TEXT NOT NULL,
  proc         TEXT NOT NULL,
  line_label   TEXT NOT NULL,
  model        TEXT NOT NULL,
  plan_date    TEXT NOT NULL,
  plan_8       REAL,
  plan_ot      REAL,
  direct_std   REAL,
  indirect_std REAL,
  PRIMARY KEY (snapshot_id, plant, proc, line_label, model, plan_date)
);

CREATE INDEX IF NOT EXISTS idx_snapshot_plan_date ON snapshot_plan_days (snapshot_id, plan_date);

-- 18. Daily department plans per area (deptPlans.areaDays)
CREATE TABLE IF NOT EXISTS snapshot_area_days (
  snapshot_id INTEGER NOT NULL REFERENCES snapshots(id) ON DELETE CASCADE,
  area_id     TEXT NOT NULL,
  plan_date   TEXT NOT NULL,
  plan_qty    REAL,
  PRIMARY KEY (snapshot_id, area_id, plan_date)
);

-- 19. Lossless ancillary snapshot payload (logs/issues/monthPlans for exact browser state restore)
CREATE TABLE IF NOT EXISTS snapshot_extras (
  snapshot_id  INTEGER PRIMARY KEY REFERENCES snapshots(id) ON DELETE CASCADE,
  payload_json TEXT NOT NULL
);

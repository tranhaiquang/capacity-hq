# AGENTS.md

Capacity HQ (Capacity Analysis, An Giang Samho) is a zero-build static SPA (`public/`) with optional server-side Turso (libSQL) snapshot sync via Netlify Functions or `serve.mjs`.

## Commands

```bash
npm run serve                                # node serve.mjs (default http://localhost:5173)
node --env-file=.env.local serve.mjs 5179    # local preview + /api/capacity/* proxy (alternate port)
npm run db:migrate                           # apply db/schema.sql idempotently (needs TURSO_DATABASE_URL)
npm run test:db                              # test normalized schema & repo round-trip on ephemeral libSQL DB
npm run verify                               # runs Node checks against factory Excel fixtures
node test/i18n.mjs                           # i18n check (if fixtures not needed)
npm run vendor                               # copy xlsx.full.min.js and jszip.min.js into public/vendor/
npm run publish                              # rm -rf ../App/public/capacity && cp -R public ../App/public/capacity
```

`npm run verify` requires real factory Excel files (not stored in this repo because they contain HR data). Set `CAPA_FIXTURES`, `PA_DIR`, and `PLAN_DIR` before running. `node test/full.mjs <out.xlsx>` writes the exported 20-sheet workbook.

## Architecture & File Map

- `serve.mjs`: local static server for `public/` (handles Windows `\` path endings) and proxies `/api/capacity/*` when `TURSO_DATABASE_URL` is set.
- `netlify/functions/capacity-api.mjs` & `netlify.toml`: serverless API (`/api/capacity/health`, `/versions`, `/versions/:id`). Returns `200 { ok: false, configured: false }` when Turso env vars are absent.
- `db/schema.sql`: 3NF SQLite / libSQL (Turso) schema (20 tables: `snapshots`, totals, areas, C2B/Stockfit/OS lines, cycle/phylon, CBD/STF standards, aliases, aggregate `snapshot_hr_groups`, HR mappings, daily plans, extras, optional `template_files`).
- `db/client.mjs`, `db/migrate.mjs`, `db/repo.mjs`, `db/README.md`: server-side `@libsql/client` wrapper, migration script, transactional repository, and setup guide.
- `test/db.mjs`: offline self-check for schema migration, save/list/get round-trip, and cascade delete.
- `public/index.html`: Cobalt Blue Command Deck shell (`.deck > header.masthead` 68px bar, centered `#nav` tabs with icons, `#guideLink`, `#themeBtn`, `#langSw`, `#topActions`, `#main`, mobile `#tabbar`).
- `public/tokens.css`: single source of truth for all colors (OKLCH only: cobalt blue accent `hue 256-258`, cool alabaster Light, low-glare slate Dark, deep navy action banner, Andon green/red/amber semantics), `4px` spacing scale, typography (`IBM Plex Sans`, `13px-36px`), geometry, and z-index tokens (`data-mode="light|dark"` via `localStorage` key `chq-theme`).
- `public/base.css`: element resets, `overflow-x: clip`, `tabular-nums`, instant `:focus-visible`, `:active`, and `prefers-reduced-motion`.
- `public/styles.css`: layout and component styles for all views, centered enlarged topnav (`44px`, `15px`, `18px` icons; tighter below `1360px`), dark status `.action-banner`, 5-plant KPI strip with inset vertical edge bar, flat rounded panels, `.pipe` import rows + `.std-list`, master subnav with icons, history master-detail, checks triage, breakpoints (`1480px`, `1360px`, `1180px`, `1024px`, `960px`, `860px`, `560px`), and `@media print`.
- `public/huong-dan.html`: user guide synced with `tokens.css`, `base.css`, `styles.css`, and `IBM Plex Sans`.
- `public/js/app.js`: screens, hash routing, dialogs, theme toggle (`#themeBtn` + `[data-theme-sw]` in mobile sheet), event wiring, and `CODE_FILES` cache-bust check.
- `public/js/engine.js`: capacity and headcount calculations (mirrors Excel formulas).
- `public/js/importers.js`, `planning.js`, `pa.js`, `sidedata.js`, `process.js`: Excel readers.
- `public/js/full-export.js`, `exporter.js`: Excel export (20-sheet template XML editing and fallback).
- `public/js/model.js`, `store.js`, `xl.js`: data model, IndexedDB primary storage with silent optional `/api/capacity/*` Turso sync, Excel helpers.
- `public/js/i18n.js`, `i18n-dict.js`, `i18n-guide.js`: runtime VI / EN / KO translation.
- `tools/`: offline packaging utilities (`build-offline.mjs`, `offline-rules.mjs`, `guide-remap.json`).

## Guardrails

- **Privacy & secrets:** Never commit `.env`, `.env.local`, `*.db`, `.xlsx`, `test/fixtures/`, or HR files containing employee names. Never expose `TURSO_AUTH_TOKEN` inside `public/` browser JS. Only aggregate headcounts (`plant`/`dept`/`line`) are stored locally or in Turso.
- **API auth:** `/api/capacity/*` currently has no authentication layer; add auth before exposing a shared cloud Turso DB publicly.
- **No logic drift on UI edits:** When modifying layout/CSS/DOM, keep `engine.js`, importers, exporters, `model.js`, `data-*` hooks, and element IDs intact.
- **Localization:** Source UI text in `app.js` and `index.html` is Vietnamese; `i18n.js` translates by exact/pattern lookup. Keep Vietnamese labels consistent with `i18n-dict.js` unless updating translations too.
- **Domain terms:** `ASS` = Assembly (VI: ráp, KO: 제조), `STT` = Stitching (may, 재봉), `STF` = Stockfit (dán, 제조준비), `Xưởng` = Plant (동). Translate `ASS` as "Assembly" or keep the code.
- **Design system:**
  - Keep all colors and fonts inside `public/tokens.css` (no raw hex/rgb/oklch literals in CSS rules; inline SVG data-URI marks are acceptable).
  - Maintain WCAG AA (`>= 4.5:1`) contrast across both Light and Dark modes (in Dark mode, use `--color-accent-fill` with `--color-accent-ink` for primary buttons so fills stay low-glare, and keep `--color-accent` for text links/active states).
  - Do not place two `position: sticky; top: 0` elements on the same page (`.masthead` is sticky; table `th` stays `position: static`).
  - Prefer icon-only `.ic-btn` controls with `title` + `aria-label` for secondary actions; keep text on nav tabs, language switch, segmented filters, dialog confirms, and the single primary CTA (`Xuất Excel`).
  - Use `panel` / `table-panel` / `dash-fold` rather than nested bordered cards or drop shadows.
- **Publish hygiene:** Remove `public/.hallmark/` (if present locally) before running `npm run publish` so audit screenshots/reports are not copied to `../App/public/capacity`.

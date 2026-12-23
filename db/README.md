# Turso (libSQL) Setup

Capacity HQ keeps IndexedDB as primary local storage / offline fallback. When `TURSO_DATABASE_URL` is configured server-side, saved snapshots also sync to Turso via `/api/capacity/*` (`netlify/functions/capacity-api.mjs` or `serve.mjs` locally).

**Privacy:** Only aggregate headcounts (`plant`, `dept`, `line`, `direct_count`, `indirect_count`) are stored. Never store employee names or IDs. Excel template binaries stay in browser IndexedDB by default.

## 1. Local test (no Turso account needed)

```bash
$env:TURSO_DATABASE_URL = "file:./capacity-local.db"
npm run db:migrate
npm run test:db
node serve.mjs 5179
```

## 2. Production (Turso + Netlify)

```bash
turso db create capacity-hq
turso db show capacity-hq --url
turso db tokens create capacity-hq
```

Set in Netlify environment variables (or local `.env`, never committed):
- `TURSO_DATABASE_URL`
- `TURSO_AUTH_TOKEN`

Run migrations once against Turso:

```bash
$env:TURSO_DATABASE_URL = "libsql://<your-db>.turso.io"
$env:TURSO_AUTH_TOKEN = "<your-token>"
npm run db:migrate
```

Schema source of truth: [schema.sql](./schema.sql).

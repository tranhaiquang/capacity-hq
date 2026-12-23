// Applies db/schema.sql idempotently to Turso or a local libSQL file DB.
// Usage: TURSO_DATABASE_URL=file:./capacity-local.db node db/migrate.mjs
import { readFile } from 'node:fs/promises';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { getDb } from './client.mjs';

const schemaPath = join(fileURLToPath(new URL('.', import.meta.url)), 'schema.sql');
const sql = await readFile(schemaPath, 'utf8');

// Strip line comments and split on statement-ending semicolons.
const statements = sql
  .split('\n')
  .filter((line) => !line.trim().startsWith('--'))
  .join('\n')
  .split(';')
  .map((s) => s.trim())
  .filter(Boolean);

const db = getDb();
for (const stmt of statements) {
  await db.execute(stmt);
}
console.log(`Applied ${statements.length} schema statements.`);

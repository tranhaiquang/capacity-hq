// Server-side libSQL / Turso client. NEVER import this file from public/ browser JS.
import { createClient } from '@libsql/client';

let cached = null;

export function hasTursoConfig() {
  return Boolean(process.env.TURSO_DATABASE_URL);
}

export function getDb() {
  if (cached) return cached;
  const url = process.env.TURSO_DATABASE_URL;
  if (!url) {
    throw new Error('Missing TURSO_DATABASE_URL environment variable.');
  }
  const authToken = url.startsWith('file:') ? undefined : process.env.TURSO_AUTH_TOKEN;
  cached = createClient(authToken ? { url, authToken } : { url });
  return cached;
}

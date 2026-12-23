// Netlify Functions v2 API for Capacity HQ <-> Turso.
// Browser talks to /api/capacity/*; TURSO_AUTH_TOKEN stays strictly server-side.
import { hasTursoConfig } from '../../db/client.mjs';
import { pingDb, listVersions, getVersionState, saveVersion, deleteVersion } from '../../db/repo.mjs';

const json = (data, status = 200) => new Response(JSON.stringify(data), {
  status,
  headers: { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store' },
});

export default async (req) => {
  const url = new URL(req.url);
  const path = url.pathname.replace(/^\/api\/capacity\/?/, '').replace(/\/+$/, '');
  const parts = path ? path.split('/') : [];

  if (req.method === 'GET' && parts[0] === 'health') {
    if (!hasTursoConfig()) return json({ ok: false, configured: false });
    try {
      return json(await pingDb());
    } catch (e) {
      console.error('[capacity-api]', e);
      return json({ ok: false, configured: true, error: 'Database unreachable' }, 500);
    }
  }
  if (!hasTursoConfig()) return json({ error: 'Turso not configured' }, 503);

  try {
    if (parts[0] === 'versions' && parts.length === 1) {
      if (req.method === 'GET') return json(await listVersions());
      if (req.method === 'POST') {
        const body = await req.json();
        if (!body?.meta?.month) return json({ error: 'meta.month is required' }, 400);
        return json(await saveVersion(body.meta, body.state || null), 201);
      }
    }
    if (parts[0] === 'versions' && parts.length === 2) {
      const id = Number(parts[1]);
      if (!Number.isInteger(id) || id <= 0) return json({ error: 'Invalid version id' }, 400);
      if (req.method === 'GET') {
        const state = await getVersionState(id);
        return state ? json(state) : json({ error: 'Not found' }, 404);
      }
      if (req.method === 'DELETE') {
        const ok = await deleteVersion(id);
        return ok ? json({ deleted: true, id }) : json({ error: 'Not found' }, 404);
      }
    }
    return json({ error: 'Not found' }, 404);
  } catch (e) {
    console.error('[capacity-api]', e);
    return json({ error: 'Database request failed' }, 500);
  }
};

export const config = { path: '/api/capacity/*' };

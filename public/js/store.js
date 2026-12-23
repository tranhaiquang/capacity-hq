// Browser storage for things too big for localStorage: factory templates and saved calculations.
// IndexedDB stays primary/offline fallback; when /api/capacity/* is live (Turso configured server-side),
// saved versions also sync silently in the background (aggregate headcounts only, never employee names).
//   files    : templates, key "tpl:<sha256>" → {name, at, bytes}
//   versions : one row per saved calculation (light: month, number, note, totals) — listed often
//   states   : the full working data of that calculation, key = version id — read only to open or export

const DB = 'capacity-hq';
const API = '/api/capacity';
let dbp = null;
let remoteReady = null;

function db() {
  dbp ||= new Promise((res, rej) => {
    const r = indexedDB.open(DB, 2);
    r.onupgradeneeded = () => {
      const d = r.result;
      if (!d.objectStoreNames.contains('files')) d.createObjectStore('files');
      if (!d.objectStoreNames.contains('versions')) d.createObjectStore('versions', { keyPath: 'id', autoIncrement: true });
      if (!d.objectStoreNames.contains('states')) d.createObjectStore('states');
    };
    r.onsuccess = () => res(r.result);
    r.onerror = () => { dbp = null; rej(r.error); };
  });
  return dbp;
}

function tx(stores, mode, fn) {
  return db().then((d) => new Promise((res, rej) => {
    const t = d.transaction(stores, mode);
    let out;
    Promise.resolve(fn(...[].concat(stores).map((s) => t.objectStore(s)))).then((v) => { out = v; });
    t.oncomplete = () => res(out);
    t.onerror = () => rej(t.error);
    t.onabort = () => rej(t.error || new Error('Bộ nhớ trình duyệt từ chối lưu (có thể đã đầy).'));
  }));
}
const req = (r) => new Promise((res, rej) => { r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); });

async function apiJson(path, init) {
  if (remoteReady === false) return null;
  try {
    const res = await fetch(`${API}${path}`, {
      ...init,
      headers: { 'content-type': 'application/json', ...(init?.headers || {}) },
    });
    if (res.status === 404 || res.status === 503) {
      if (path === '/health') remoteReady = false;
      return null;
    }
    if (!res.ok) return null;
    const data = await res.json();
    if (path === '/health') {
      remoteReady = Boolean(data?.ok);
      return data;
    }
    remoteReady = true;
    return data;
  } catch {
    if (path === '/health') remoteReady = false;
    return null;
  }
}

export const getFile = (k) => tx('files', 'readonly', (s) => req(s.get(k)));
export const putFile = (k, v) => tx('files', 'readwrite', (s) => { s.put(v, k); });
export const delFile = (k) => tx('files', 'readwrite', (s) => { s.delete(k); });

/** Saves a template once per distinct file; returns its key. */
export async function putTemplate(name, bytes) {
  const hash = [...new Uint8Array(await crypto.subtle.digest('SHA-256', bytes))].slice(0, 12).map((b) => b.toString(16).padStart(2, '0')).join('');
  const key = `tpl:${hash}`;
  if (!(await getFile(key))) await putFile(key, { name, at: Date.now(), bytes });
  return key;
}

export const listVersions = async () => {
  const local = await tx('versions', 'readonly', (s) => req(s.getAll()));
  if (remoteReady === null) await apiJson('/health');
  if (!remoteReady) return local;
  const remote = await apiJson('/versions');
  return Array.isArray(remote) && remote.length ? remote : local;
};

export const getState = async (id) => {
  const local = await tx('states', 'readonly', (s) => req(s.get(id)));
  if (local) return local;
  if (!remoteReady) return null;
  return await apiJson(`/versions/${encodeURIComponent(id)}`);
};

/** Adds a calculation; stores in IndexedDB and mirrors to Turso when API is available. */
export async function addVersion(meta, state) {
  const row = { ...meta };
  delete row.id;
  if (remoteReady === null) await apiJson('/health');
  const savedRemote = remoteReady ? await apiJson('/versions', { method: 'POST', body: JSON.stringify({ meta: row, state: state || null }) }) : null;
  const localRow = savedRemote ? { ...row, remoteId: savedRemote.id } : row;
  const id = await tx(['versions', 'states'], 'readwrite', async (v, st) => {
    const newId = await req(v.add(localRow));
    if (state) st.put(state, newId);
    return newId;
  });
  return { ...localRow, id };
}

export const updateVersion = (row) => tx('versions', 'readwrite', (s) => { s.put(row); });

export const deleteVersion = async (id) => {
  const row = await tx('versions', 'readonly', (s) => req(s.get(id))).catch(() => null);
  await tx(['versions', 'states'], 'readwrite', (v, st) => { v.delete(id); st.delete(id); });
  if (remoteReady) {
    const target = row?.remoteId || id;
    await apiJson(`/versions/${encodeURIComponent(target)}`, { method: 'DELETE' });
  }
};

export const clearAll = () => tx(['files', 'versions', 'states'], 'readwrite', (f, v, st) => { f.clear(); v.clear(); st.clear(); });

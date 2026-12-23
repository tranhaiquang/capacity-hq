// Interface language: Vietnamese (the source text), English or Korean.
// The app writes its screens in Vietnamese; when another language is chosen, every text the page shows
// (text, aria-label, placeholder, title, label) is replaced from the dictionary, which Claude translated.
// Values inside a sentence ({0}, {1}…) are kept and translated on their own when they are text too.
// Data (area, model, file names) is not in the dictionary and stays as it is. The Excel export is not touched.
import DICT from './i18n-dict.js';

export const LANGS = [['vi', 'VI', 'Tiếng Việt'], ['en', 'EN', 'English'], ['ko', '한', '한국어']];
const saved = (() => { try { return localStorage.getItem('chq-lang'); } catch { return null; } })();
export const LANG = LANGS.some(([l]) => l === saved) ? saved : 'vi';
export const LOCALE = { vi: 'vi-VN', en: 'en-US', ko: 'ko-KR' }[LANG];

const exact = new Map();
const pats = [];
if (LANG !== 'vi') {
  const col = LANG === 'en' ? 0 : 1;
  const add = (k, v) => {
    if (!/\{\d+\}/.test(k)) { if (!exact.has(k)) exact.set(k, v); return; }
    const parts = k.split(/(\{\d+\})/);
    const re = parts.map((p) => (/^\{\d+\}$/.test(p) ? '(.*?)' : p.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'))).join('');
    pats.push({ re: new RegExp(`^${re}$`), tpl: v, lit: parts.filter((p) => !/^\{\d+\}$/.test(p)).join('').length });
  };
  for (const [k, tr] of Object.entries(DICT)) {
    add(k, tr[col]);
    // ", x" and "· x" pieces also show on their own
    const m = /^([,·]\s)(.+)$/.exec(k);
    if (m) add(m[2], tr[col].replace(/^[,·]\s?/, ''));
  }
  pats.sort((a, b) => b.lit - a.lit);
}
// last resort for text the app puts together from pieces: replace each known phrase inside it
const VI = /[àáảãạăằắẳẵặâầấẩẫậèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵđ]/i;
const phrases = LANG === 'vi' ? null : (() => {
  const ks = [...exact.keys()].filter((k) => VI.test(k) && k.length > 1 && k.length <= 40).sort((a, b) => b.length - a.length);
  if (!ks.length) return null;
  const esc = (k) => k.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  return new RegExp(`(?<![\\p{L}])(${ks.map(esc).join('|')})(?![\\p{L}])`, 'giu');
})();
const lower = new Map([...exact.keys()].map((k) => [k.toLowerCase(), k]));
function byPhrase(core) {
  // file names are data: leave them as they are
  if (!phrases || !VI.test(core) || /\.(xlsx|xlsm|xls|json)\b/i.test(core)) return null;
  let hit = false;
  const out = core.replace(phrases, (m) => {
    const k = exact.has(m) ? m : lower.get(m.toLowerCase());
    if (!k) return m;
    hit = true;
    const v = exact.get(k);
    return m[0] === m[0].toLowerCase() && LANG === 'en' ? v.charAt(0).toLowerCase() + v.slice(1) : v;
  });
  return hit ? out : null;
}

const cache = new Map();
const SEP = ' · ';
function matchPat(core, strict) {
  for (const p of pats) {
    const m = p.re.exec(core);
    if (!m) continue;
    if (strict && m.slice(1).some((g) => g.includes(SEP))) continue;
    if (!strict && p.lit < core.length * 0.3) continue;   // a short pattern must not swallow a long sentence
    // Vietnamese caught by a placeholder must itself be translatable, else the pattern is the wrong one
    if (m.slice(1).some((g) => VI.test(g) && tr(g.trim(), false) === null)) continue;
    return p.tpl.replace(/\{(\d+)\}/g, (_, i) => part(m[Number(i) + 1] ?? ''));
  }
  return null;
}
function part(x) {
  const core = x.trim();
  if (!core) return x;
  const t = tr(core);
  return t === null ? x : x.replace(core, t);
}
/** The translation of one text, or null when it has none. */
export function tr(s, loose = true) {
  if (LANG === 'vi' || !s) return null;
  const ck = (loose ? '1' : '0') + s;
  if (cache.has(ck)) return cache.get(ck);
  const core = s.replace(/\s+/g, ' ').trim();
  let out = null;
  if (/[^\d\s.,:%/()+\-−–→·]/.test(core)) {
    if (exact.has(core)) out = exact.get(core);
    if (out === null && lower.has(core.toLowerCase())) {
      const v = exact.get(lower.get(core.toLowerCase()));
      out = core[0] === core[0].toLowerCase() && LANG === 'en' ? v.charAt(0).toLowerCase() + v.slice(1) : v;
    }
    if (out === null) out = matchPat(core, true);
    const dash = out === null ? /^([—–-]\s+)(.+)$/.exec(core) : null;
    if (dash) { const t = tr(dash[2], loose); if (t !== null) out = dash[1] + t.trim(); }
    if (out === null && core.includes(SEP)) {
      const bits = core.split(SEP).map((b) => tr(b, loose));
      if (loose ? bits.some((b) => b !== null) : bits.every((b, i) => b !== null || !VI.test(core.split(SEP)[i]))) out = core.split(SEP).map((b, i) => bits[i]?.trim() ?? b).join(SEP);
    }
    if (out === null) {
      const sents = core.split(/(?<=[.!?…])\s+(?=\p{Lu})/u);
      if (sents.length > 1) {
        const bits = sents.map((b) => tr(b, loose));
        if (loose ? bits.some((b) => b !== null) : bits.every((b, i) => b !== null || !VI.test(sents[i]))) out = sents.map((b, i) => bits[i]?.trim() ?? b).join(' ');
      }
    }
    if (out === null && core.includes(', ') && !core.includes(SEP)) {
      const bits = core.split(', ').map((b) => tr(b, false));
      if (bits.every((b) => b !== null)) out = bits.map((b) => b.trim()).join(', ');
    }
    if (out === null) out = matchPat(core, false);
    if (out === null && loose) out = byPhrase(core);
  }
  if (out !== null) {
    // keep the spaces around the text, they separate it from the bold or linked words next to it
    const lead = /^\s*/.exec(s)[0], trail = /\s*$/.exec(s)[0];
    out = out === '' ? lead || trail ? ' ' : '' : `${lead ? ' ' : ''}${out}${trail ? ' ' : ''}`;
  }
  cache.set(ck, out);
  return out;
}

const ATTRS = ['aria-label', 'placeholder', 'title', 'label'];
const SKIP = new Set(['SCRIPT', 'STYLE', 'TEXTAREA', 'CODE']);
function doText(n) {
  if (!n.nodeValue || !n.nodeValue.trim()) return;
  if (n.parentElement && (SKIP.has(n.parentElement.tagName) || n.parentElement.closest('[translate="no"]'))) return;
  const t = tr(n.nodeValue);
  if (t !== null && t !== n.nodeValue) n.nodeValue = t;
}
function doEl(el) {
  if (SKIP.has(el.tagName) || el.closest?.('[translate="no"]')) return;
  for (const a of ATTRS) {
    const v = el.getAttribute(a);
    if (!v) continue;
    const t = tr(v);
    if (t !== null && t !== v) el.setAttribute(a, t.trim());
  }
}
function walk(root) {
  if (root.nodeType === 3) { doText(root); return; }
  if (root.nodeType !== 1 && root.nodeType !== 9) return;
  if (root.nodeType === 1) doEl(root);
  const w = document.createTreeWalker(root, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT);
  for (let n = w.nextNode(); n; n = w.nextNode()) (n.nodeType === 3 ? doText : doEl)(n);
}

/** Swaps whole blocks of a static page (the guide) for their translation, keyed by a hash of the
 * Vietnamese innerHTML, so bold text, links and button names stay inside the sentence. */
const fnv = (t) => { let x = 0x811c9dc5; for (let i = 0; i < t.length; i++) { x ^= t.charCodeAt(i); x = Math.imul(x, 0x01000193) >>> 0; } return x.toString(36); };
export function translateBlocks(map, sel = 'p,li,h1,h2,h3,h4,td,th,summary,figcaption,dt,dd,caption,text,desc,div,a.btn,span.pm-sub,span.ui') {
  if (LANG === 'vi') return;
  const i = LANG === 'en' ? 0 : 1;
  for (const el of document.body.querySelectorAll(sel)) {
    if (!el.isConnected || el.closest('[translate="no"]')) continue;
    const t = map[fnv(el.innerHTML.replace(/\s+/g, ' ').trim())];
    if (t) el.innerHTML = t[i];
  }
}

/** Translates the page now and every change after it. */
export function startTranslating() {
  document.documentElement.lang = LANG;
  if (LANG === 'vi') return;
  walk(document.documentElement);
  new MutationObserver((recs) => {
    for (const r of recs) {
      if (r.type === 'childList') r.addedNodes.forEach(walk);
      else if (r.type === 'characterData') doText(r.target);
      else if (r.type === 'attributes') doEl(r.target);
    }
  }).observe(document.documentElement, { subtree: true, childList: true, characterData: true, attributes: true, attributeFilter: ATTRS });
}

/** The VI / EN / 한 switch; choosing reloads the page so numbers and dates follow the language too. */
export const langSwitch = () => LANGS.map(([l, short, name]) => `<button type="button" data-lang="${l}" aria-pressed="${l === LANG}" aria-label="${name}" translate="no">${short}</button>`).join('');
document.addEventListener('click', (e) => {
  const b = e.target.closest('[data-lang]');
  if (!b || b.dataset.lang === LANG) return;
  try { localStorage.setItem('chq-lang', b.dataset.lang); } catch {}
  location.reload();
});

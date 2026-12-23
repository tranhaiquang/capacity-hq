// A dictionary key with {0}… must not match its own translation: the page translates text it has just
// translated again, so such a key grows the text forever and freezes the page.
import DICT from '../public/js/i18n-dict.js';
const bad = [];
for (const [k, tr] of Object.entries(DICT)) {
  if (!/\{\d+\}/.test(k)) continue;
  const re = new RegExp(`^${k.split(/(\{\d+\})/).map((x) => (/^\{\d+\}$/.test(x) ? '(.*?)' : x.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'))).join('')}$`);
  for (const v of tr) if (re.test(v.replace(/\{\d+\}/g, 'x'))) bad.push(`${k} → ${v}`);
}
console.log(bad.length ? `FAIL self-matching keys:\n${bad.join('\n')}` : `ok ${Object.keys(DICT).length} keys, none matches its own translation`);
process.exit(bad.length ? 1 : 0);

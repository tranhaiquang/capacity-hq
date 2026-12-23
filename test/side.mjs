// Phase 3 check: reading the separate data workbooks fills the manual areas with the numbers IE typed into 표지.
import { read, capaPath } from './load.mjs';
import { parseCapacityFile } from '../public/js/importers.js';
import { buildMaster } from '../public/js/model.js';
import { parseSideData, matchSideData, applySideData } from '../public/js/sidedata.js';
const FIX = process.env.CAPA_FIXTURES || '/private/tmp/claude-501/s/674759033510/scratchpad/pptx_src/x/ppt/embeddings';
const cap = parseCapacityFile(read(capaPath, { cellFormula: true }));
const xl = new Map(cap.areas.map((a, i) => [i, a]));
let same = 0, diff = 0;
for (const f of ['Microsoft_Excel_Worksheet3.xlsx', 'Microsoft_Excel_Worksheet2.xlsx']) {
  const master = buildMaster(cap);
  const items = parseSideData(read(`${FIX}/${f}`));
  const { matches, unmatched } = matchSideData(master, items);
  const ch = applySideData(master, matches, { file: f });
  console.log(`\n${f}: ${items.length} rows, ${matches.length} matched, ${unmatched.length} not matched`);
  for (const c of ch) {
    const a = master.areas.find((x) => x.id === c.area);
    const x = xl.get(a.order).xl || {};
    const ok = (c.after.plan ?? 0) === (x.plan ?? 0) && Math.abs((c.after.leanD ?? 0) - (x.leanD ?? 0)) < 0.05;
    ok ? same++ : diff++;
    console.log(`${ok ? '✓' : '·'} ${a.plant} ${a.group} | ${a.name}: plan ${c.after.plan} (표지 ${x.plan}), lean ${c.after.leanD}/${c.after.leanI} (표지 ${x.leanD}/${x.leanI})${c.adjusted !== null ? ` — IE chỉnh từ ${c.adjusted}` : ''}`);
  }
  for (const u of unmatched) console.log(`  ? ${u.plant} ${u.name} (plan ${u.plan}, lean ${u.leanD})`);
}
console.log(`\nsame as 표지: ${same}, different: ${diff}`);

import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import XLSX from 'xlsx';
import { useXLSX } from '../public/js/xl.js';
import { monthlyHR, monthlyPlan, monthlyCapacity, monthlySummary, monthlyBaseline } from '../public/js/monthly.js';

useXLSX(XLSX);
const sheet = XLSX.utils.aoa_to_sheet;
const baseline = sheet([['Tháng','Line','Design','Running'],['2026-12','ASS:P101',1008,1128]]);
assert.deepEqual(monthlyBaseline({ Sheets: { Capacity:{}, 'ASS-STT':{}, CTB:{}, Baseline:baseline } }),
  { month:'2026-12', lines:{'ASS:P101':{ design:1008, running:1128 }} });
const grouped = sheet([['Deptnm','Teamnm','Worknm','TYPE','Full Name'],
  ['P1','P101','P101 # LASTING 1','Direct','private'], ['P1','P101','P101 # LASTING 1','Maternity','private']]);
assert.deepEqual(monthlyHR({ SheetNames:['raw'], Sheets:{raw:grouped} }).groups,
  [{dept:'P1',team:'P101',work:'P101 # LASTING 1',direct:1,indirect:0,maternity:1}]);
const raw = sheet([['Worknm','TYPE','Full Name'], ['P211 # LASTING 11','Direct','private'],
  ['P211 # LASTING 11','Maternity','private'], ['P211 # STITCHING 11','Indirect','private']]);
const hr = monthlyHR({ SheetNames: ['raw'], Sheets: { raw } });
assert.deepEqual(hr, { direct: 1, indirect: 1, lines: { 'ASS:P211': 1, 'STT:P211': 1 } });
const deps = ['ASS','STT'];
const wb = { SheetNames: deps, Sheets: Object.fromEntries(deps.map(proc => [proc, sheet([
  [null,null,null,null,null,'Tot Qty',46388,46389],
  [proc,null,'P211',null,'GR740',900,900,0],
  [proc,null,'P211',null,'MWELPS',10,0,10],
  [null,null,'P211 Total',null,null,910,900,10],
  [null,'Grand Total',null,null,null,910,900,10],
])])) };
const plan = monthlyPlan(wb);
assert.equal(plan.month, '2027-01');
const lines = monthlyCapacity(plan, hr);
assert.deepEqual(lines.map(l => [l.model,l.lean,l.actual]), [['MWELPS',47,1],['GR740',53,1]]);
assert.deepEqual(monthlySummary(lines)[0], ['ASS',1,910,2000,900,47,1,-46]);
plan.lines[0].models = ['UNKNOWN'];
assert.equal(monthlyCapacity(plan, hr)[0].review, true);
assert.equal(monthlySummary(monthlyCapacity(plan, hr))[0][3], null);
wb.Sheets.ASS.G4.v++;
assert.throws(() => monthlyPlan(wb), /P211/);
console.log('PASS: HR privacy, maternity, separate ASS/STT selection, capacity, missing CTB, inconsistent totals');
if (process.argv[2]) {
  const read = path => XLSX.read(readFileSync(path));
  const realHR = monthlyHR(read(process.argv[2]));
  const realPlan = monthlyPlan(read(process.argv[3]));
  const result = monthlyCapacity(realPlan, realHR);
  console.log(realPlan.month, realHR.direct, realHR.indirect, 'review:', result.filter(l => l.review).length);
  console.table(monthlySummary(result));
}

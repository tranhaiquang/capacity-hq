// Text swaps for the offline build: proper names out of everything a viewer sees.
// Codes the app matches against the factory's own files (region AG / CC, vendor ANGIANG, plan key INSOLE-AG)
// stay in the logic; only labels, comments and demo file names change.
const MAIN = 'Capacity Analysis.html', GUIDE = 'Huong dan su dung.html';
export const FILES = { MAIN, GUIDE };

// the guide page, Vietnamese source
export const GUIDE_VI = [
  ['Capacity Analysis · An Giang Samho', 'Capacity Analysis'],
  ['Mở app tại <a href="./">wework-samho.netlify.app/capacity</a>, dùng', `Mở file <a href="${MAIN}">${MAIN}</a> bằng`],
  [' Giao diện giống app WeWork Samho.', ''],
  ['HR_An Giang', 'HR'], ['HR_AnGiang', 'HR'],
  ['VENDOR là ANGIANG', 'VENDOR là nhà máy tự làm'],
  [', An Giang và Củ Chi,', ', theo từng vùng,'],
  ['chia mã hàng AG và CC', 'chia mã hàng theo vùng'],
  ['href="./#', `href="${MAIN}#`],
  ['same rule as WeWork', 'same rule as the app'],
];
// the guide's English / Korean blocks
export const GUIDE_TR = [
  // (inside the JS source the quotes are escaped)
  ['Open the app at <a href=\\"./\\">wework-samho.netlify.app/capacity</a> with', `Open the file <a href=\\"${MAIN}\\">${MAIN}</a> with`],
  ['<a href=\\"./\\">wework-samho.netlify.app/capacity</a>를 여세요', `<a href=\\"${MAIN}\\">${MAIN}</a> 파일을 여세요`],
  [' The look matches the WeWork Samho app.', ''], [' 디자인은 WeWork Samho 앱과 같습니다.', ''],
  ['HR_An Giang', 'HR'], ['HR_AnGiang', 'HR'],
  ['whose VENDOR is ANGIANG', 'whose VENDOR is the in-house factory'], ['VENDOR가 ANGIANG인', 'VENDOR가 자체 공장인'],
  [', An Giang and Cu Chi,', ', per region,'], ['(안장, 꾸찌)', '(지역별)'],
  ['split into AG and CC models', 'split models by region'], ['AG, CC 모델로 구분', '지역별 모델 구분'],
];
// app code, dictionary, page shell, styles
export const APP = [
  ['Capacity Analysis — An Giang Samho', 'Capacity Analysis'],
  ['<small>An Giang Samho</small>', '<small>Bản offline</small>'],
  ['<p class="sub" id="sub">An Giang Samho</p>', '<p class="sub" id="sub"></p>'],
  [": 'An Giang Samho'}", ": ''}"],
  ['Toàn nhà máy An Giang', 'Toàn nhà máy'], ['Whole An Giang factory', 'Whole factory'], ['안장 공장 전체', '공장 전체'],
  ['HR_AnGiang', 'HR'],
  ['KH Insole ANGIANG', 'KH Insole tự làm'], ['ANGIANG Insole plan', 'In-house Insole plan'], ['ANGIANG Insole 계획', '자체 Insole 계획'],
  ["plant: 'ANGIANG'", "plant: ''"],
  ['<th class="l">AG/CC</th>', '<th class="l">Vùng</th>'], ["'AG/CC'", "'Vùng'"],
  ['${esc(c.region)}', '${esc(regName(c.region))}'],
  ['[c.line, c.region, c.model', '[c.line, regName(c.region), c.model'],
  ['Nhà máy: AN GIANG · ', ''], ['Total All An Giang', 'Total All'], ['사내 합계 Total Samho', '사내 합계 Total'],
  ['href="huong-dan.html"', `href="${GUIDE}"`],
  // comments
  ['WeWork Samho (Lean Team Tasks)', 'the team task app'], ['WeWork', 'the team app'],
  ['AG or Củ Chi', 'per region'], ['(a block with no Củ Chi part leaves the Củ Chi presses as they are)', '(a region the block does not plan keeps its presses as they are)'],
  ['VENDOR (ANGIANG = made in the factory', 'VENDOR (in-house = made in the factory'],
  ['gives to vendor ANGIANG', 'gives to the in-house vendor'], ['rows of vendor ANGIANG', 'rows of the in-house vendor'],
  ['vendor ANGIANG only', 'in-house vendor only'], ['(AG and CC)', '(both regions)'], ['(HR 25.11.xlsx, HR 25-11…)', '(HR 25.11.xlsx…)'],
];
// demo data (file names written in the saved state)
export const DATA = [[' AG capa', ' capa'], [' (An Giang)', ''], ['An Giang', ''], ['"plant":"ANGIANG"', '"plant":""']];

export const sub = (t, rules) => rules.reduce((s, [a, b]) => s.split(a).join(b), t);
// what must not be left anywhere a viewer can read
export const LEAK = /Samho|samho|An ?Giang|AnGiang|AN GIANG|Củ Chi|Cu Chi|안장|꾸찌|wework/;

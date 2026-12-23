# Capacity HQ (Capacity Analysis · An Giang Samho)

Web app that builds the monthly Capacity HQ Excel file for the Samho An Giang factory:
capa, Lean head-count standard, people now, over/short and PPH per area, line and plant,
then exports the factory's own Capacity HQ workbook (20 sheets) with the new data.

Live: https://wework-samho.netlify.app/capacity/ (published as a copy inside the `wework-samho` repo, folder `public/capacity/`).

## Stack

- Static single-page app, plain ES modules, no build step. Everything runs in the browser.
- SheetJS (`public/vendor/xlsx.full.min.js`) reads Excel; JSZip (`public/vendor/jszip.min.js`) writes the export by editing the template workbook's XML.
- Data is kept in the browser (localStorage / IndexedDB). HR files contain employee names: they are read in the browser only and only head counts are stored. Never commit HR files or other factory data.

## Run

```bash
npm install          # only needed for the Node tests
npm run serve        # http://localhost:5173
```

Any static server pointed at `public/` also works.

## Files

| File | What it does |
|---|---|
| `public/index.html`, `public/styles.css` | App shell and styles |
| `public/js/app.js` | Screens, routing, events |
| `public/js/engine.js` | Calculation (C2B lines, Stockfit, outsole, totals) — mirrors the Excel formulas |
| `public/js/importers.js`, `planning.js`, `pa.js`, `sidedata.js`, `process.js` | Readers for the Capacity HQ, planning, PA and data files |
| `public/js/full-export.js`, `exporter.js` | Excel export (full template / simple fallback) |
| `public/js/model.js`, `store.js`, `xl.js` | Data model, storage, Excel helpers |
| `public/js/i18n.js`, `i18n-dict.js`, `i18n-guide.js` | VI / EN / KO translation of the UI and the guide (source text is Vietnamese) |
| `public/huong-dan.html` | User guide |
| `test/*.mjs` | Node checks against real factory files |

## Tests

`npm run verify` compares the app's numbers with a real Capacity HQ workbook (expected: 146/146 areas, 154/154 C2B lines).
The factory files are not in this package (they hold HR data): ask the Samho Lean/IE team for them.
Point the tests at them with environment variables:

- `CAPA_FIXTURES`: folder with the sample Capacity HQ workbook and data files (`test/load.mjs`, `test/side.mjs`)
- `PA_DIR`: folder with PA files (`test/pa.mjs`)
- `PLAN_DIR`: folder with the 2 planning files (`test/planning.mjs`)
- `node test/full.mjs <out.xlsx>` writes the full export to the path given

## Terms

ASS = Assembly (VI: ráp, KO: 제조), STT = Stitching (may, 재봉), STF = Stockfit (dán, 제조준비).
Xưởng = Plant (동). Translate ASS as "Assembly" or keep the code; never anything else.

import fs from 'node:fs';
import * as XLSX from 'xlsx';
import { useXLSX } from '../public/js/xl.js';
useXLSX(XLSX);
const FIX = process.env.CAPA_FIXTURES || '/private/tmp/claude-501/s/674759033510/scratchpad/pptx_src/x/ppt/embeddings';
export const capaPath = `${FIX}/Microsoft_Excel_Worksheet.xlsx`;
export const hrPath = `${FIX}/Microsoft_Excel_Worksheet1.xlsx`;
export function read(p, opts = {}) { return XLSX.read(fs.readFileSync(p), { cellDates: false, ...opts }); }
export { XLSX };

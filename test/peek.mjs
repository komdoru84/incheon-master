import JSZip from 'jszip';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { readFileSync } from 'node:fs';
globalThis.JSZip = JSZip; globalThis.DOMParser = DOMParser; globalThis.XMLSerializer = XMLSerializer;
const { Workbook } = await import('../src/xlsx.js');
const wb = await Workbook.load(readFileSync(process.argv[2]));
const s = await wb.sheet('변경내역');
for (let r = 1; r <= Number(process.argv[3] || 25); r++) { const v = []; for (let c = 1; c <= 10; c++) v.push(s.text(r, c)); console.log(r, v.join(' | ')); }

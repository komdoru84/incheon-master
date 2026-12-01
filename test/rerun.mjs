// 어제 결과(변경내역 시트 있음)를 다시 넣는 상황: 시트가 하나만 유지되고 변경 0건이어야 함
import JSZip from 'jszip';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
globalThis.JSZip = JSZip; globalThis.DOMParser = DOMParser; globalThis.XMLSerializer = XMLSerializer;
const { stage1 } = await import('../src/pipeline.js');
const { Workbook } = await import('../src/xlsx.js');
const dir = process.argv[2];
const internalName = '내부공유_양품화_Master_v2.9_261201.xlsx';
const r = await stage1({ internal: readFileSync(join(dir, 'web_' + internalName)), internalName, download: readFileSync('G:/KSM_claude/incheon-master/작업/전산_Master_20261130.xlsx'), downloadName: '전산_Master_20261130.xlsx', date: new Date(2026, 11, 2) });
const wb = await Workbook.load(r.bytes);
console.log('결과', r.outName, '변경 셀', r.changes.length, '시트', wb.sheetNames().join(','));
const wbXml = await wb.zip.file('xl/workbook.xml').async('string');
console.log('변경내역 필터 이름 수', (wbXml.match(/localSheetId="6"/g) || []).length, '워크시트 파트 수', Object.keys(wb.zip.files).filter((n) => /^xl\/worksheets\/sheet\d+\.xml$/.test(n)).length);
writeFileSync(join(dir, 'rerun_' + r.outName), r.bytes);

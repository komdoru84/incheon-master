// 실제 파일로 1·2단계 실행 (Node). 사용: node test/real.mjs <작업폴더>
import JSZip from 'jszip';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
globalThis.JSZip = JSZip; globalThis.DOMParser = DOMParser; globalThis.XMLSerializer = XMLSerializer;
const { stage1, stage2 } = await import('../src/pipeline.js');

const dir = process.argv[2], date = new Date(2026, 10, 30), outDir = process.argv[3] || dir;
const internalName = '내부공유_양품화_Master_v2.9_261127.xlsx', reportName = '교육청보고_TGS_양품화_Master_261127.xlsx';
const r1 = await stage1({ internal: readFileSync(join(dir, internalName)), internalName, download: readFileSync(join(dir, '전산_Master_20261130.xlsx')), downloadName: '전산_Master_20261130.xlsx', date });
writeFileSync(join(outDir, 'web_' + r1.outName), r1.bytes);
console.log('1단계', r1.outName, '변경 학교', r1.schoolCount, '변경 셀', r1.changes.length, '증가', JSON.stringify(r1.increase), '경고', r1.warnings.length);
const r2 = await stage2({ internal: r1.bytes, report: readFileSync(join(dir, reportName)), reportName, date });
writeFileSync(join(outDir, 'web_' + r2.outName), r2.bytes);
console.log('2단계', r2.outName, '변경 학교', r2.schoolCount, '변경 셀', r2.written, '일치', r2.match, r2.internalTotal);
for (const p of r2.progress) console.log(p.name, p.target, p.schools, p.collected, p.remain, (p.rate * 100).toFixed(1) + '%');

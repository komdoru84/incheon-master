import JSZip from 'jszip';
import { readFileSync } from 'node:fs';
const f = process.argv[2];
const zip = await JSZip.loadAsync(readFileSync(f));
const names = Object.keys(zip.files);
console.log('parts:', names.filter((n) => !n.startsWith('xl/worksheets/_rels')).join(' '));
const wb = await zip.file('xl/workbook.xml').async('string');
console.log('sheets:', [...wb.matchAll(/<sheet [^>]*>/g)].map((m) => m[0]).join('\n'));
console.log('calcPr:', wb.match(/<calcPr[^>]*>/)?.[0], 'definedNames:', (wb.match(/<definedName [^>]*>[^<]*/g) || []).join(' | '));
for (const n of names.filter((n) => /^xl\/worksheets\/sheet\d+\.xml$/.test(n))) {
  const x = await zip.file(n).async('string');
  const shared = (x.match(/<f t="shared"[^>]*>/g) || []).length;
  const fcount = (x.match(/<f[ >]/g) || []).length;
  const types = {}; for (const m of x.matchAll(/<c r="[A-Z]+\d+"(?: s="\d+")?(?: t="(\w+)")?/g)) types[m[1] || 'n'] = (types[m[1] || 'n'] || 0) + 1;
  console.log(n, 'len', x.length, 'formulas', fcount, 'shared', shared, 'types', JSON.stringify(types), 'autoFilter', /<autoFilter/.test(x));
}
for (const n of names.filter((n) => /pivotCacheDefinition\d+\.xml$/.test(n))) {
  const x = await zip.file(n).async('string');
  console.log(n, x.match(/<pivotCacheDefinition[^>]*>/)[0].slice(0, 200), x.match(/<worksheetSource[^>]*>/)?.[0]);
}

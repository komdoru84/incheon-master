import { test } from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
globalThis.DOMParser = DOMParser; globalThis.XMLSerializer = XMLSerializer;
const { setPivotPageDate } = await import('../src/xlsx.js');

const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
function makeZip({ page = '<pageField fld="1" hier="-1"/>', shared = '<d v="2026-12-07T00:00:00"/><d v="2026-11-30T00:00:00"/>', count = 2 } = {}) {
  const zip = new JSZip();
  zip.file('xl/pivotCache/pivotCacheDefinition1.xml', `<pivotCacheDefinition ${NS}><cacheFields count="2">`
    + `<cacheField name="학교명"><sharedItems/></cacheField>`
    + `<cacheField name="1차 회수일정" numFmtId="14"><sharedItems containsDate="1" count="${count}">${shared}</sharedItems></cacheField>`
    + `</cacheFields></pivotCacheDefinition>`);
  zip.file('xl/pivotTables/_rels/pivotTable1.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="x/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition1.xml"/></Relationships>');
  zip.file('xl/pivotTables/pivotTable1.xml', `<pivotTableDefinition ${NS} name="피벗5"><pivotFields count="2">`
    + `<pivotField axis="axisRow" showAll="0"/>`
    + `<pivotField axis="axisPage" showAll="0" multipleItemSelectionAllowed="1"><items count="${count}">${Array.from({ length: count }, (_, i) => `<item x="${count - 1 - i}" h="1"/>`).join('')}</items></pivotField>`
    + `</pivotFields><pageFields count="1">${page}</pageFields></pivotTableDefinition>`);
  // 같은 필드에 연결된 슬라이서(엑셀은 필터 선택을 여기서 가져옴)
  zip.file('xl/slicerCaches/slicerCache1.xml', `<slicerCacheDefinition xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" name="슬라이서_1차_회수일정" sourceName="1차 회수일정"><pivotTables><pivotTable tabId="4" name="피벗5"/></pivotTables><data><tabular pivotCacheId="1"><items count="${count}">${Array.from({ length: count }, (_, i) => `<i x="${count - 1 - i}" s="1"/>`).join('')}</items></tabular></data></slicerCacheDefinition>`);
  return zip;
}
const slicer = async (zip) => zip.file('xl/slicerCaches/slicerCache1.xml').async('string');
const pt = async (zip) => zip.file('xl/pivotTables/pivotTable1.xml').async('string');
const cache = async (zip) => zip.file('xl/pivotCache/pivotCacheDefinition1.xml').async('string');

test('setPivotPageDate: 기준일이 캐시에 있으면 그 항목으로 필터', async () => {
  const zip = makeZip();
  const n = await setPivotPageDate(zip, '1차 회수일정', new Date(2026, 10, 30));
  assert.equal(n, 1);
  const x = await pt(zip);
  // 공유항목 1(11/30)은 pivotField items에서 0번째(x="1")
  assert.match(x, /<pageField fld="1" hier="-1" item="0"\/>|<pageField fld="1" item="0" hier="-1"\/>/);
  assert.doesNotMatch(x, /multipleItemSelectionAllowed|h="1"/);
  // 슬라이서도 11/30(x=1)만 선택
  const sl = await slicer(zip);
  assert.match(sl, /<i x="1" s="1"\/>/);
  assert.match(sl, /<i x="0"\/>/);
});

test('setPivotPageDate: 새 날짜는 슬라이서에도 추가해 선택, null이면 전부 선택', async () => {
  const zip = makeZip();
  await setPivotPageDate(zip, '1차 회수일정', new Date(2026, 11, 1));
  const sl = await slicer(zip);
  assert.match(sl, /count="3"/);
  assert.match(sl, /<i x="2" s="1"\/><\/items>/);
  assert.equal((sl.match(/s="1"/g) || []).length, 1);
  await setPivotPageDate(zip, '1차 회수일정', null);
  assert.equal(((await slicer(zip)).match(/s="1"/g) || []).length, 3);
});

test('setPivotPageDate: 캐시에 없는 날짜는 항목을 추가하고 필터', async () => {
  const zip = makeZip();
  await setPivotPageDate(zip, '1차 회수일정', new Date(2026, 11, 1));
  const c = await cache(zip);
  assert.match(c, /count="3"/);
  assert.match(c, /<d v="2026-12-01T00:00:00"\/><\/sharedItems>/);
  const x = await pt(zip);
  assert.match(x, /<items count="3">.*<item x="2"\/><\/items>/);
  assert.match(x, /item="2"/);
});

test('setPivotPageDate: date가 null이면 (모두)로 되돌림', async () => {
  const zip = makeZip({ page: '<pageField fld="1" item="1" hier="-1"/>' });
  const n = await setPivotPageDate(zip, '1차 회수일정', null);
  assert.equal(n, 1);
  assert.doesNotMatch(await pt(zip), /item="/);
});

test('setPivotPageDate: 해당 필드가 페이지 필터가 아니면 건드리지 않음', async () => {
  const zip = makeZip({ page: '<pageField fld="0" hier="-1"/>' });
  const before = await pt(zip);
  assert.equal(await setPivotPageDate(zip, '1차 회수일정', new Date(2026, 10, 30)), 0);
  assert.equal(await pt(zip), before);
});

// 캐시 속성 규칙(엑셀이 실제로 저장한 파일과 맞춘 것)
const { sharedAttrs } = await import('../src/pivot.js');
const N = (v) => ({ k: 'n', v }), D = (v) => ({ k: 'd', v }), M = { k: 'm' }, S = (v) => ({ k: 's', v });
test('sharedAttrs: 정수만 → 숫자·정수·최소/최대', () => {
  assert.deepEqual(sharedAttrs([N(0), N(404), N(3)]), { containsSemiMixedTypes: '0', containsString: '0', containsNumber: '1', containsInteger: '1', minValue: '0', maxValue: '404' });
});
test('sharedAttrs: 정수+빈칸', () => {
  assert.deepEqual(sharedAttrs([N(1), M]), { containsString: '0', containsBlank: '1', containsNumber: '1', containsInteger: '1', minValue: '1', maxValue: '1' });
});
test('sharedAttrs: 날짜+빈칸 → 최대 날짜는 하루 뒤', () => {
  assert.deepEqual(sharedAttrs([D(46337), M, D(46358)]), { containsNonDate: '0', containsDate: '1', containsString: '0', containsBlank: '1', minDate: '2026-11-11T00:00:00', maxDate: '2026-12-03T00:00:00' });
});
test('sharedAttrs: 빈칸만, 글자만, 섞임', () => {
  assert.deepEqual(sharedAttrs([M, M]), { containsNonDate: '0', containsString: '0', containsBlank: '1' });
  assert.deepEqual(sharedAttrs([S('가'), S('나')]), {});
  assert.equal(sharedAttrs([S('가'), N(1)]), null);
});

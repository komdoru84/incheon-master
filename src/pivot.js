// 엑셀 없이 피벗 표 칸과 요약 수식 결과를 미리 채운다(내려받아 '보호된 보기'로 열어도 최신 숫자가 보이게).
// 엑셀에서 [편집 사용]을 누르면 원래대로 피벗 새로고침·수식 재계산이 다시 일어난다(refreshOnLoad·fullCalcOnLoad 유지).
// 지원: 행 필드 1~3개(여러 개면 테이블 형식·부분합 없음) × (값 여러 개 | 열 필드 1개 + 값 1개), 합계·개수,
//       보고서 필터(한 항목 선택). 그 밖의 피벗은 건드리지 않음.
import { colNum, colName } from './xlsx.js';

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NS_PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
const parse = (s) => new DOMParser().parseFromString(s, 'application/xml');
const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const serialize = (doc) => { const s = new XMLSerializer().serializeToString(doc); return s.startsWith('<?xml') ? s : DECL + s; };
const kids = (el, name) => (el ? Array.from(el.childNodes).filter((n) => n.nodeType === 1 && n.localName === name) : []);
const kid = (el, name) => kids(el, name)[0] || null;
const elems = (el) => Array.from(el.childNodes).filter((n) => n.nodeType === 1);
const resolve = (base, t) => (t.startsWith('/') ? t.slice(1) : (base + t).split('/').reduce((a, s) => (s === '..' ? a.slice(0, -1) : s === '.' ? a : [...a, s]), []).join('/'));
// OOXML 이름의 _x000a_ 같은 이스케이프를 풀고 공백을 없앤 비교용 문자열
export const normName = (s) => String(s ?? '').replace(/_x([0-9A-Fa-f]{4})_/g, (_, h) => String.fromCharCode(parseInt(h, 16))).replace(/\s+/g, '');
const splitRef = (ref) => { const m = /^\$?([A-Z]+)\$?(\d+)$/.exec(ref); return { r: Number(m[2]), c: colNum(m[1]) }; };
const rangeOf = (ref) => { const [a, b = a] = ref.split(':'); return { s: splitRef(a), e: splitRef(b) }; };

const isoToSerial = (iso) => { const [y, m, d] = iso.slice(0, 10).split('-').map(Number); return Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000); };
const serialToIso = (n) => { const d = new Date(Date.UTC(1899, 11, 30) + n * 86400000); return d.toISOString().slice(0, 10) + 'T00:00:00'; };
const keyOf = (v) => (v === null || v === undefined || (typeof v === 'string' && v.trim() === '') ? null : typeof v === 'string' ? v.trim() : v);
const sharedVal = (el) => {
  const v = el.getAttribute('v');
  if (el.localName === 'd') return isoToSerial(v);
  if (el.localName === 'n') return Number(v);
  if (el.localName === 'b') return v === '1';
  if (el.localName === 'm') return null;
  return keyOf(v);
};

// 시트별로 피벗 정의를 모은다
async function findPivots(wb) {
  const zip = wb.zip, out = [];
  for (const name of wb.sheetNames()) {
    const el = wb._sheetEls().find((s) => s.getAttribute('name') === name);
    const path = wb._target(el.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id'));
    const relPath = path.replace(/([^/]+)$/, '_rels/$1.rels');
    if (!zip.file(relPath)) continue;
    const rels = parse(await zip.file(relPath).async('string'));
    for (const r of Array.from(rels.getElementsByTagNameNS(NS_PKG, 'Relationship'))) {
      if (!/pivotTable$/.test(r.getAttribute('Type'))) continue;
      const ptPath = resolve(path.replace(/[^/]+$/, ''), r.getAttribute('Target'));
      const ptRelFile = zip.file(ptPath.replace(/([^/]+)$/, '_rels/$1.rels'));
      if (!ptRelFile) continue;
      const ptRels = parse(await ptRelFile.async('string'));
      const cRel = Array.from(ptRels.getElementsByTagNameNS(NS_PKG, 'Relationship')).find((x) => /pivotCacheDefinition$/.test(x.getAttribute('Type')));
      if (!cRel) continue;
      out.push({ sheet: name, ptPath, cachePath: resolve(ptPath.replace(/[^/]+$/, ''), cRel.getAttribute('Target')) });
    }
  }
  return out;
}

// 원본 범위의 행(레코드)
async function recordsOf(wb, cdoc) {
  const ws = kid(kid(cdoc.documentElement, 'cacheSource'), 'worksheetSource');
  if (!ws || !ws.getAttribute('sheet') || !ws.getAttribute('ref') || !wb.hasSheet(ws.getAttribute('sheet'))) return null;
  const sh = await wb.sheet(ws.getAttribute('sheet'));
  const { s, e } = rangeOf(ws.getAttribute('ref'));
  const rows = [];
  for (let r = s.r + 1; r <= e.r; r++) { const row = []; for (let c = s.c; c <= e.c; c++) row.push(sh.value(r, c)); rows.push(row); }
  return rows;
}

// 피벗 하나를 계산해 칸을 채운다. 결과(GETPIVOTDATA용)를 돌려줌, 지원하지 않는 모양이면 null
async function renderOne(wb, p, cache) {
  const zip = wb.zip;
  const pdoc = parse(await zip.file(p.ptPath).async('string')), root = pdoc.documentElement;
  const cdoc = cache.doc, fields = kids(kid(cdoc.documentElement, 'cacheFields'), 'cacheField');
  const rowF = kids(kid(root, 'rowFields'), 'field').map((f) => Number(f.getAttribute('x')));
  const colF = kids(kid(root, 'colFields'), 'field').map((f) => Number(f.getAttribute('x')));
  const dfs = kids(kid(root, 'dataFields'), 'dataField').map((d) => ({ name: d.getAttribute('name'), fld: Number(d.getAttribute('fld')), sub: d.getAttribute('subtotal') || 'sum' }));
  if (!rowF.length || rowF.length > 3 || rowF.includes(-2) || !dfs.length || dfs.some((d) => !['sum', 'count'].includes(d.sub))) return null;
  const colField = colF.find((x) => x !== -2);
  if (colF.length > 1 || (colField !== undefined && dfs.length !== 1)) return null;
  if ([...rowF, colField, ...dfs.map((d) => d.fld)].some((f) => f !== undefined && f >= cache.width)) return null;
  const loc = kid(root, 'location'), L = rangeOf(loc.getAttribute('ref'));
  const fhr = Number(loc.getAttribute('firstHeaderRow')), fdr = Number(loc.getAttribute('firstDataRow')), fdc = Number(loc.getAttribute('firstDataCol'));
  const pfs = kids(kid(root, 'pivotFields'), 'pivotField');
  if (fdc !== rowF.length) return null;
  if (rowF.length > 1 && (root.getAttribute('compact') !== '0' || rowF.slice(0, -1).some((f) => pfs[f].getAttribute('defaultSubtotal') !== '0' || pfs[f].getAttribute('outline') !== '0'))) return null;

  let recs = cache.records;
  if (!recs) return null;
  const sharedOf = (f, x) => sharedVal(elems(kid(fields[f], 'sharedItems'))[Number(x)]);
  // 보고서 필터(한 항목 선택)
  const pages = [];
  for (const pg of kids(kid(root, 'pageFields'), 'pageField')) {
    const f = Number(pg.getAttribute('fld'));
    if (!pg.hasAttribute('item')) { pages.push({ f, label: '(모두)' }); continue; }
    const it = kids(kid(pfs[f], 'items'), 'item')[Number(pg.getAttribute('item'))];
    if (!it) return null;
    const want = sharedOf(f, it.getAttribute('x'));
    recs = recs.filter((r) => keyOf(r[f]) === want);
    pages.push({ f, label: want });
  }
  // 숨긴 항목은 빼고 계산
  for (const f of [...rowF, ...(colField !== undefined ? [colField] : [])]) {
    const hid = new Set(kids(kid(pfs[f], 'items'), 'item').filter((it) => it.getAttribute('h') === '1').map((it) => sharedOf(f, it.getAttribute('x'))));
    if (hid.size) recs = recs.filter((r) => !hid.has(keyOf(r[f])));
  }

  // 축 필드의 항목 순서(피벗 항목 목록 순서 그대로, 새 값은 끝에 추가 — 엑셀 새로고침과 같음)
  const axis = (f) => {
    const shared = kid(fields[f], 'sharedItems'), items = kid(pfs[f], 'items');
    if (!items || !shared) return null;   // 항목 목록이 없는 필드는 지원 안 함
    const sv = () => elems(shared).map(sharedVal);
    const present = [...new Set(recs.map((r) => keyOf(r[f])))];
    for (const v of present) {
      if (sv().some((x) => x === v)) continue;
      let n;   // 캐시 공유 항목에 새 값 추가(기존 번호는 그대로)
      if (v === null) { n = cdoc.createElementNS(NS, 'm'); shared.setAttribute('containsBlank', '1'); }
      else if (typeof v === 'number' && shared.getAttribute('containsDate') === '1') { n = cdoc.createElementNS(NS, 'd'); n.setAttribute('v', serialToIso(v)); }
      else if (typeof v === 'number') { n = cdoc.createElementNS(NS, 'n'); n.setAttribute('v', String(v)); }
      else { n = cdoc.createElementNS(NS, 's'); n.setAttribute('v', v); }
      shared.appendChild(n); shared.setAttribute('count', String(elems(shared).length));
      cache.dirty = true;
    }
    if (shared.getAttribute('containsDate') === '1') {
      const ds = elems(shared).filter((x) => x.localName === 'd').map((x) => x.getAttribute('v')).sort();
      if (ds.length && shared.hasAttribute('minDate')) shared.setAttribute('minDate', ds[0]);
      if (ds.length && shared.hasAttribute('maxDate')) shared.setAttribute('maxDate', serialToIso(isoToSerial(ds.at(-1)) + 1));
    }
    const vals = sv();
    let list = kids(items, 'item');
    for (const v of present) {
      const si = vals.findIndex((x) => x === v);
      if (list.some((it) => !it.hasAttribute('t') && Number(it.getAttribute('x')) === si)) continue;
      const it = pdoc.createElementNS(NS, 'item'); it.setAttribute('x', String(si));
      items.insertBefore(it, list.find((x) => x.hasAttribute('t')) || null);
      list = kids(items, 'item'); items.setAttribute('count', String(list.length));
    }
    // 화면에 나오는 항목: 숨김 아닌 것 중 데이터가 있는 것(showAll=0)
    return list.map((it, pos) => ({ it, pos })).filter(({ it }) => !it.hasAttribute('t') && it.getAttribute('h') !== '1')
      .map(({ it, pos }) => ({ pos, v: vals[Number(it.getAttribute('x'))] })).filter((x) => present.includes(x.v));
  };
  const axes = rowF.map(axis);
  const cols = colField !== undefined ? axis(colField) : null;
  if (axes.some((a) => !a) || (colField !== undefined && !cols)) return null;
  // 행: 실제로 있는 조합만, 각 필드 항목 순서대로
  const rank = axes.map((a) => new Map(a.map((x, i) => [x.v, i])));
  const seen = new Map();
  for (const r of recs) { const t = rowF.map((f) => keyOf(r[f])); const k = JSON.stringify(t); if (!seen.has(k)) seen.set(k, t); }
  const rows = [...seen.values()].filter((t) => t.every((v, l) => rank[l].has(v)))
    .sort((a, b) => { for (let l = 0; l < a.length; l++) { const d = rank[l].get(a[l]) - rank[l].get(b[l]); if (d) return d; } return 0; })
    .map((t) => ({ vals: t, pos: t.map((v, l) => axes[l][rank[l].get(v)].pos) }));
  const rowKey = (t) => (t.length === 1 ? t[0] : JSON.stringify(t));

  const agg = (rs, d) => (d.sub === 'count' ? rs.filter((r) => keyOf(r[d.fld]) !== null).length : rs.reduce((t, r) => t + (typeof r[d.fld] === 'number' ? r[d.fld] : 0), 0));
  const grandRow = root.getAttribute('rowGrandTotals') !== '0', grandCol = !!cols && root.getAttribute('colGrandTotals') !== '0';

  // 표 칸 구성
  const sh = await wb.sheet(p.sheet);
  const r0 = L.s.r, c0 = L.s.c, bodyR = r0 + fdr, dataC = c0 + fdc;
  const oldEndR = L.e.r, oldEndC = L.e.c;
  const nCols = cols ? cols.length + (grandCol ? 1 : 0) : dfs.length;
  const endR = bodyR + rows.length + (grandRow ? 1 : 0) - 1, endC = dataC + nCols - 1;
  // 표가 커질 때 아래·오른쪽 칸이 비어 있지 않으면 건드리지 않음(엑셀 새로고침에 맡김)
  for (let r = r0; r <= endR; r++) for (let c = c0; c <= endC; c++) {
    if ((r > oldEndR || c > oldEndC) && sh.text(r, c) !== '') return null;
  }
  const styleRow = (r) => Array.from({ length: endC - c0 + 1 }, (_, i) => sh.style(r, c0 + i));
  const bodyStyle = styleRow(bodyR), grandStyle = grandRow ? styleRow(oldEndR) : null;
  const grandLabel = grandRow ? sh.value(oldEndR, c0) : null;
  const colGrandLabel = grandCol ? sh.value(r0 + fhr, oldEndC) : null;
  for (let r = bodyR; r <= Math.max(oldEndR, endR); r++) for (let c = c0; c <= Math.max(oldEndC, endC); c++) if (sh.has(r, c)) sh.set(r, c, null);

  const result = { sheet: p.sheet, range: { s: { r: r0, c: c0 }, e: { r: endR, c: endC } }, rowFields: rowF.map((f) => fields[f].getAttribute('name')),
    colField: cols ? fields[colField].getAttribute('name') : null, dataFields: dfs.map((d) => ({ name: d.name, field: fields[d.fld].getAttribute('name') })), cells: [] };
  const put = (r, c, v, st) => { sh.set(r, c, v); if (st) sh.setStyle(r, c, st); };
  const label = (v) => (v === null ? '(비어 있음)' : v);
  const writeValues = (r, rs, st, key) => {
    if (cols) {
      cols.forEach((cv, j) => {
        const sub = rs.filter((x) => keyOf(x[colField]) === cv.v);
        const v = sub.length ? agg(sub, dfs[0]) : null;
        put(r, dataC + j, v, st?.[dataC + j - c0]);
        result.cells.push({ row: key, col: cv.v, data: 0, v });
      });
      if (grandCol) { const v = agg(rs, dfs[0]); put(r, endC, v, st?.[endC - c0]); result.cells.push({ row: key, col: undefined, data: 0, v }); }
    } else {
      dfs.forEach((d, j) => { const v = agg(rs, d); put(r, dataC + j, v, st?.[dataC + j - c0]); result.cells.push({ row: key, col: undefined, data: j, v }); });
    }
  };
  rows.forEach((row, i) => {
    const r = bodyR + i, prev = rows[i - 1];
    row.from = prev ? row.vals.findIndex((v, l) => v !== prev.vals[l]) : 0;   // 앞 행과 같은 상위 항목 이름은 비워 둠(테이블 형식)
    for (let l = 0; l < rowF.length; l++) put(r, c0 + l, l >= row.from ? label(row.vals[l]) : null, bodyStyle[l]);
    writeValues(r, recs.filter((x) => rowF.every((f, l) => keyOf(x[f]) === row.vals[l])), bodyStyle, rowKey(row.vals));
  });
  if (grandRow) {
    put(endR, c0, grandLabel ?? '총합계', grandStyle[0]);
    for (let l = 1; l < rowF.length; l++) put(endR, c0 + l, null, grandStyle[l]);
    writeValues(endR, recs, grandStyle, undefined);
  }
  if (cols) {   // 열 머리글(열 필드 항목)
    const hr = r0 + fhr;
    for (let c = dataC; c <= Math.max(oldEndC, endC); c++) if (sh.has(hr, c)) sh.set(hr, c, null);
    cols.forEach((cv, j) => sh.set(hr, dataC + j, label(cv.v)));
    if (grandCol) sh.set(hr, endC, colGrandLabel ?? '총합계');
  }
  // 보고서 필터 칸(표 위, 한 열로 쌓인 경우): 선택한 값 또는 (모두)
  const rpc = Number(loc.getAttribute('rowPageCount') || 0), cpc = Number(loc.getAttribute('colPageCount') || 0);
  if (pages.length && cpc <= 1 && rpc === pages.length) {
    pages.forEach((pg, i) => { const r = r0 - 1 - rpc + i; if (sh.text(r, c0) !== '') sh.set(r, c0 + 1, label(pg.label)); });
  }

  // 피벗 정의(위치·행/열 항목 목록)를 새 모양에 맞춤 — 엑셀이 새로고침할 때 같은 크기라 겹침 경고가 나지 않게
  loc.setAttribute('ref', `${colName(c0)}${r0}:${colName(endC)}${endR}`);
  const items = (el, list, grand) => {
    if (!el) return;
    for (const n of elems(el)) el.removeChild(n);
    for (const x of list) {
      const i = pdoc.createElementNS(NS, 'i');
      if (x.from) i.setAttribute('r', String(x.from));
      for (const pos of x.pos.slice(x.from || 0)) { const xe = pdoc.createElementNS(NS, 'x'); if (pos) xe.setAttribute('v', String(pos)); i.appendChild(xe); }
      el.appendChild(i);
    }
    if (grand) { const i = pdoc.createElementNS(NS, 'i'); i.setAttribute('t', 'grand'); i.appendChild(pdoc.createElementNS(NS, 'x')); el.appendChild(i); }
    el.setAttribute('count', String(elems(el).length));
  };
  items(kid(root, 'rowItems'), rows, grandRow);
  if (cols) items(kid(root, 'colItems'), cols.map((c) => ({ pos: [c.pos] })), grandCol);
  zip.file(p.ptPath, serialize(pdoc));
  return result;
}

// 모든 피벗을 채운다. 반환: 채운 피벗 결과 목록(GETPIVOTDATA 계산용)
export async function renderPivots(wb) {
  const results = [], caches = new Map();
  for (const p of await findPivots(wb)) {
    if (!caches.has(p.cachePath)) {
      const doc = parse(await wb.zip.file(p.cachePath).async('string'));
      const records = await recordsOf(wb, doc);
      const ws = kid(kid(doc.documentElement, 'cacheSource'), 'worksheetSource');
      const width = ws && ws.getAttribute('ref') ? (() => { const g = rangeOf(ws.getAttribute('ref')); return g.e.c - g.s.c + 1; })() : 0;
      caches.set(p.cachePath, { doc, records, width, dirty: false });   // width 밖의 필드(날짜 그룹 등)를 쓰는 피벗은 건너뜀
    }
    const r = await renderOne(wb, p, caches.get(p.cachePath));
    if (r) results.push(r);
  }
  for (const [path, c] of caches) if (c.dirty) wb.zip.file(path, serialize(c.doc));
  return results;
}

// GETPIVOTDATA(값 이름, 피벗 칸, [필드, 항목]...) 결과. 못 찾으면 undefined
export function pivotData(results, sheet, cell, dataName, pairs) {
  const p = results.find((x) => x.sheet === sheet && cell.r >= x.range.s.r && cell.r <= x.range.e.r && cell.c >= x.range.s.c && cell.c <= x.range.e.c);
  if (!p) return undefined;
  const di = p.dataFields.findIndex((d) => normName(d.name) === normName(dataName) || normName(d.field) === normName(dataName));
  if (di < 0) return undefined;
  const t = p.rowFields.map(() => undefined); let col;
  for (const [f, v] of pairs) {
    const key = typeof v === 'string' ? v.trim() : v;
    const l = p.rowFields.findIndex((n) => normName(n) === normName(f));
    if (l >= 0) t[l] = key; else if (p.colField && normName(f) === normName(p.colField)) col = key; else return undefined;
  }
  let row;
  if (t.every((x) => x === undefined)) row = undefined;
  else if (t.some((x) => x === undefined)) return undefined;   // 일부 필드만 지정(부분합)은 계산 안 함
  else row = t.length === 1 ? t[0] : JSON.stringify(t);
  const hit = p.cells.find((x) => x.row === row && x.col === col && x.data === (p.colField ? 0 : di));
  return hit ? (hit.v ?? 0) : undefined;
}

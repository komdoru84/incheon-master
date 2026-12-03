// 엑셀 없이 피벗 표 칸과 요약 수식 결과를 미리 채운다(내려받아 '보호된 보기'로 열어도 최신 숫자가 보이게).
// 피벗 캐시 레코드도 원본으로 다시 써서, 다 채운 캐시는 '열 때 새로고침'을 끈다(열고 그냥 닫으면 저장을 묻지 않음).
// 지원하지 않는 피벗·캐시가 하나라도 있으면 그 캐시는 예전처럼 열 때 새로고침(refreshOnLoad). 수식 재계산(fullCalcOnLoad)은 유지.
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

  // 더할 값(개수는 빈칸 아닌 값)이 하나도 없으면 엑셀처럼 빈칸
  const agg = (rs, d) => {
    if (d.sub === 'count') { const n = rs.filter((r) => keyOf(r[d.fld]) !== null).length; return n || null; }
    const ns = rs.filter((r) => typeof r[d.fld] === 'number');
    return ns.length ? ns.reduce((t, r) => t + r[d.fld], 0) : null;
  };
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
// wb.freshCaches: 피벗을 모두 채우고 캐시도 다시 쓴 캐시 경로 → 저장할 때 '열 때 새로고침'을 켜지 않음
export async function renderPivots(wb) {
  const results = [], caches = new Map();
  for (const p of await findPivots(wb)) {
    if (!caches.has(p.cachePath)) {
      const doc = parse(await wb.zip.file(p.cachePath).async('string'));
      const records = await recordsOf(wb, doc);
      const ws = kid(kid(doc.documentElement, 'cacheSource'), 'worksheetSource');
      const width = ws && ws.getAttribute('ref') ? (() => { const g = rangeOf(ws.getAttribute('ref')); return g.e.c - g.s.c + 1; })() : 0;
      caches.set(p.cachePath, { doc, records, width, dirty: false, pts: [], ok: true });   // width 밖의 필드(날짜 그룹 등)를 쓰는 피벗은 건너뜀
    }
    const c = caches.get(p.cachePath);
    c.pts.push(p.ptPath);
    const r = await renderOne(wb, p, c);
    if (r) results.push(r); else c.ok = false;
  }
  wb.freshCaches = new Set();
  for (const [path, c] of caches) {
    if (c.ok && await rewriteCache(wb, path, c, c.pts)) wb.freshCaches.add(path);
    else if (c.dirty) wb.zip.file(path, serialize(c.doc));
  }
  return results;
}

// ── 캐시 레코드(피벗 안에 저장된 원본 사본)를 지금 원본 범위로 다시 씀 ──
// 이렇게 하면 엑셀이 열 때 새로고침하지 않아도 슬라이서·필터를 바꿨을 때 최신 데이터로 계산되고,
// 열자마자 '변경됨'이 되지 않아 그냥 닫을 때 저장 여부를 묻지 않는다.
const DATE_FMTS = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 45, 46, 47]);
const ATTRS = ['containsSemiMixedTypes', 'containsNonDate', 'containsDate', 'containsString', 'containsBlank', 'containsMixedTypes', 'containsNumber', 'containsInteger', 'minValue', 'maxValue', 'minDate', 'maxDate', 'longText'];

// 칸 하나를 캐시 값으로: { k: 'm'|'s'|'n'|'d'|'b', v }. 오류값 등 다룰 수 없으면 null
function typedOf(sh, r, c, isDate) {
  const el = sh._cell(r, c);
  if (el && el.getAttribute('t') === 'e') return null;
  const v = sh.value(r, c);
  if (v === null || v === undefined || v === '') return { k: 'm' };
  if (typeof v === 'boolean') return { k: 'b', v };
  if (typeof v === 'number') return isDate ? { k: 'd', v } : { k: 'n', v };
  return { k: 's', v: String(v) };
}

// 값 목록으로 sharedItems 속성을 엑셀과 같은 규칙으로 다시 정함. 섞인 형식이면 null(지원 안 함)
export function sharedAttrs(vals) {
  const has = { s: false, n: false, d: false, b: false, m: false }; let int = true, long = false;
  for (const x of vals) { has[x.k] = true; if (x.k === 'n' && !Number.isInteger(x.v)) int = false; if (x.k === 's' && x.v.length > 255) long = true; }
  if (['s', 'n', 'd', 'b'].filter((k) => has[k]).length > 1) return null;
  const a = {};
  if (!has.s && !has.m) a.containsSemiMixedTypes = '0';
  if (!has.s && !has.n && !has.b) a.containsNonDate = '0';
  if (has.d) a.containsDate = '1';
  if (!has.s) a.containsString = '0';
  if (has.m) a.containsBlank = '1';
  if (has.n) { a.containsNumber = '1'; if (int) a.containsInteger = '1'; const ns = vals.filter((x) => x.k === 'n').map((x) => x.v); a.minValue = String(Math.min(...ns)); a.maxValue = String(Math.max(...ns)); }
  if (has.d) { const ds = vals.filter((x) => x.k === 'd').map((x) => x.v); a.minDate = serialToIso(Math.min(...ds)); a.maxDate = serialToIso(Math.max(...ds) + 1); }
  if (long) a.longText = '1';
  return a;
}

async function relTarget(zip, partPath, rid) {
  const f = zip.file(partPath.replace(/([^/]+)$/, '_rels/$1.rels'));
  if (!f || !rid) return null;
  const rel = Array.from(parse(await f.async('string')).getElementsByTagNameNS(NS_PKG, 'Relationship')).find((x) => x.getAttribute('Id') === rid);
  return rel ? resolve(partPath.replace(/[^/]+$/, ''), rel.getAttribute('Target')) : null;
}

// 성공하면 true. 지원하지 않는 모양이면 레코드·피벗·슬라이서 파트를 바꾸지 않고 false(엑셀 새로고침에 맡김)
async function rewriteCache(wb, cachePath, cache, ptPaths) {
  const zip = wb.zip, cdoc = cache.doc, root = cdoc.documentElement;
  if (root.getAttribute('saveData') === '0') return false;
  const ws = kid(kid(root, 'cacheSource'), 'worksheetSource');
  if (!ws || !ws.getAttribute('sheet') || !ws.getAttribute('ref') || !wb.hasSheet(ws.getAttribute('sheet'))) return false;
  const recPath = await relTarget(zip, cachePath, root.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id'));
  if (!recPath || !zip.file(recPath)) return false;
  const fields = kids(kid(root, 'cacheFields'), 'cacheField');
  const dbFields = fields.filter((f) => f.getAttribute('databaseField') !== '0' && !f.hasAttribute('formula'));
  const { s, e } = rangeOf(ws.getAttribute('ref'));
  if (dbFields.length !== e.c - s.c + 1 || fields.indexOf(dbFields.at(-1)) !== dbFields.length - 1) return false;   // 원본 열 = 앞쪽 필드
  const sh = await wb.sheet(ws.getAttribute('sheet'));

  // 열별 값 계산(아직 아무것도 안 바꿈)
  const cols = [];
  for (let i = 0; i < dbFields.length; i++) {
    const f = dbFields[i], si = kid(f, 'sharedItems');
    if (!si || kid(f, 'fieldGroup')?.hasAttribute('base')) return false;
    const isDate = si.getAttribute('containsDate') === '1' || DATE_FMTS.has(Number(f.getAttribute('numFmtId')));
    const vals = [];
    for (let r = s.r + 1; r <= e.r; r++) { const t = typedOf(sh, r, s.c + i, isDate); if (!t) return false; vals.push(t); }
    const attrs = sharedAttrs(vals);
    if (!attrs) return false;
    const listed = elems(si).length > 0;
    if (listed && elems(si).some((x) => !['s', 'n', 'd', 'b', 'm'].includes(x.localName))) return false;
    cols.push({ si, vals, attrs, listed });
  }

  // 여기부터 바꿈: 항목 목록이 있는 필드는 새 값만 끝에 추가(기존 번호 유지), 속성은 다시 계산
  const recDoc = parse(await zip.file(recPath).async('string')), recRoot = recDoc.documentElement;
  const mk = (doc, x) => { const n = doc.createElementNS(NS, x.k); if (x.k === 'd') n.setAttribute('v', serialToIso(x.v)); else if (x.k === 'b') n.setAttribute('v', x.v ? '1' : '0'); else if (x.k !== 'm') n.setAttribute('v', String(x.v)); return n; };
  const keyOfT = (x) => (x.k === 'm' ? null : x.k === 's' ? keyOf(x.v) : x.v);
  for (const col of cols) {
    for (const a of ATTRS) col.si.removeAttribute(a);
    for (const [a, v] of Object.entries(col.attrs)) col.si.setAttribute(a, v);
    if (!col.listed) continue;
    const sv = elems(col.si).map(sharedVal);
    col.index = col.vals.map((x) => {
      const key = keyOfT(x);
      let at = sv.findIndex((y) => y === key);
      if (at < 0) { col.si.appendChild(mk(cdoc, x)); sv.push(key); at = sv.length - 1; }
      return at;
    });
    col.si.setAttribute('count', String(sv.length));
  }
  for (const n of kids(recRoot, 'r')) recRoot.removeChild(n);
  const ext = kid(recRoot, 'extLst');
  for (let k = 0; k < e.r - s.r; k++) {
    const r = recDoc.createElementNS(NS, 'r');
    for (const col of cols) {
      if (col.listed) { const x = recDoc.createElementNS(NS, 'x'); x.setAttribute('v', String(col.index[k])); r.appendChild(x); }
      else r.appendChild(mk(recDoc, col.vals[k]));
    }
    recRoot.insertBefore(r, ext);
  }
  recRoot.setAttribute('count', String(e.r - s.r));
  root.setAttribute('recordCount', String(e.r - s.r));

  // 이 캐시를 쓰는 모든 피벗의 항목 목록에 빠진 항목 추가(엑셀 새로고침과 같이 끝에)
  const names = [];
  for (const pt of ptPaths) {
    const pdoc = parse(await zip.file(pt).async('string'));
    names.push(pdoc.documentElement.getAttribute('name'));
    const pfs = kids(kid(pdoc.documentElement, 'pivotFields'), 'pivotField');
    let changed = false;
    cols.forEach((col, i) => {
      const items = kid(pfs[i], 'items'); if (!col.listed || !items) return;
      const have = new Set(kids(items, 'item').filter((it) => !it.hasAttribute('t')).map((it) => Number(it.getAttribute('x'))));
      for (let x = 0; x < elems(col.si).length; x++) {
        if (have.has(x)) continue;
        const it = pdoc.createElementNS(NS, 'item'); it.setAttribute('x', String(x));
        items.insertBefore(it, kids(items, 'item').find((y) => y.hasAttribute('t')) || null);
        changed = true;
      }
      items.setAttribute('count', String(kids(items, 'item').length));
    });
    if (changed) zip.file(pt, serialize(pdoc));
  }
  // 이 캐시의 슬라이서 목록에도 새 항목 추가(전부 선택된 슬라이서면 새 항목도 선택)
  for (const sp of Object.keys(zip.files).filter((n) => /^xl\/slicerCaches\/slicerCache\d+\.xml$/.test(n))) {
    const sdoc = parse(await zip.file(sp).async('string')), sr = sdoc.documentElement;
    const pts = Array.from(sr.getElementsByTagNameNS('*', 'pivotTable')).map((x) => x.getAttribute('name'));
    if (!pts.length || !pts.every((n) => names.includes(n))) continue;
    const i = dbFields.findIndex((f) => normName(f.getAttribute('name')) === normName(sr.getAttribute('sourceName')));
    const list = sr.getElementsByTagNameNS('*', 'items')[0];
    if (i < 0 || !list || !cols[i].listed) continue;
    const its = elems(list), have = new Set(its.map((x) => Number(x.getAttribute('x'))));
    const allSel = its.length > 0 && its.every((x) => x.getAttribute('s') === '1');
    let changed = false;
    for (let x = 0; x < elems(cols[i].si).length; x++) {
      if (have.has(x)) continue;
      const it = sdoc.createElementNS(list.namespaceURI, 'i'); it.setAttribute('x', String(x)); if (allSel) it.setAttribute('s', '1');
      list.appendChild(it); changed = true;
    }
    if (changed) { list.setAttribute('count', String(elems(list).length)); zip.file(sp, serialize(sdoc)); }
  }
  zip.file(recPath, serialize(recDoc));
  zip.file(cachePath, serialize(cdoc));
  return true;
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

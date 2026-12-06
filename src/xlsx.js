// xlsx 파일을 압축 해제해 XML에서 셀 값만 읽고 바꾼다. 서식·피벗·슬라이서 등 나머지 부분은 그대로 둔다.
// 브라우저: 전역 JSZip / DOMParser / XMLSerializer 사용. Node 테스트: globalThis에 주입.
const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
const NS_XML = 'http://www.w3.org/XML/1998/namespace';
const T_WS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet';
const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';

const parse = (s) => new DOMParser().parseFromString(s, 'application/xml');
const serialize = (doc) => {
  const s = new XMLSerializer().serializeToString(doc);
  return s.startsWith('<?xml') ? s : DECL + s;
};
const kids = (el, name) => Array.from(el.childNodes).filter((n) => n.nodeType === 1 && n.localName === name);
const kid = (el, name) => kids(el, name)[0] || null;
const textOf = (el) => (el ? el.textContent : '');
const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

export function colNum(letters) { let n = 0; for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64); return n; }
export function colName(c) { let s = ''; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = (c - m - 1) / 26; } return s; }
const splitRef = (ref) => { const m = /^([A-Z]+)(\d+)$/.exec(ref); return [Number(m[2]), colNum(m[1])]; };

// 피벗 '보고서 필터'(페이지 필드) 중 fieldName 필드를 date 하루로 맞춘다. date가 null이면 (모두).
// 캐시에 그 날짜가 아직 없으면(열 때 새로고침 전) 공유 항목을 끝에 추가한다 — 기존 인덱스는 그대로.
// 반환: 바꾼 피벗 수
export async function setPivotPageDate(zip, fieldName, date) {
  const norm = (s) => String(s ?? '').replace(/\s+/g, '');
  const iso = date ? `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}-${String(date.getDate()).padStart(2, '0')}T00:00:00` : null;
  let changed = 0;
  for (const ptPath of Object.keys(zip.files).filter((n) => /^xl\/pivotTables\/pivotTable\d+\.xml$/.test(n)).sort()) {
    const relFile = zip.file(ptPath.replace(/pivotTables\/(pivotTable\d+\.xml)$/, 'pivotTables/_rels/$1.rels'));
    if (!relFile) continue;
    const rel = parse(await relFile.async('string'));
    const target = Array.from(rel.getElementsByTagNameNS(NS_PKG, 'Relationship')).map((r) => r.getAttribute('Target')).find((t) => /pivotCacheDefinition\d+\.xml$/.test(t));
    if (!target) continue;
    const cachePath = target.startsWith('/') ? target.slice(1) : 'xl/pivotTables/' + target;
    const cp = cachePath.split('/').reduce((a, s) => (s === '..' ? a.slice(0, -1) : [...a, s]), []).join('/');
    const cdoc = parse(await zip.file(cp).async('string'));
    const fields = kids(cdoc.getElementsByTagNameNS(NS, 'cacheFields')[0], 'cacheField');
    const fld = fields.findIndex((f) => norm(f.getAttribute('name')) === norm(fieldName));
    if (fld < 0) continue;
    const pdoc = parse(await zip.file(ptPath).async('string'));
    const pages = pdoc.getElementsByTagNameNS(NS, 'pageFields')[0];
    const page = pages && kids(pages, 'pageField').find((p) => p.getAttribute('fld') === String(fld));
    if (!page) continue;
    const pf = kids(pdoc.getElementsByTagNameNS(NS, 'pivotFields')[0], 'pivotField')[fld];
    pf.removeAttribute('multipleItemSelectionAllowed');
    let items = kid(pf, 'items');
    if (items) for (const it of kids(items, 'item')) it.removeAttribute('h');
    let selX = null;   // 선택한 공유 항목 번호(null = 모두)
    if (!iso) {
      page.removeAttribute('item');
    } else {
      const shared = kid(fields[fld], 'sharedItems');
      const all = Array.from(shared.childNodes).filter((n) => n.nodeType === 1);
      let si = all.findIndex((n) => n.localName === 'd' && n.getAttribute('v') === iso);
      if (si < 0) {
        const d = cdoc.createElementNS(NS, 'd'); d.setAttribute('v', iso); shared.appendChild(d);
        si = all.length; shared.setAttribute('count', String(si + 1));
        zip.file(cp, serialize(cdoc));
      }
      if (!items) { items = pdoc.createElementNS(NS, 'items'); pf.appendChild(items); }
      const list = kids(items, 'item');
      let pos = list.findIndex((it) => it.getAttribute('x') === String(si));
      if (pos < 0) {
        const it = pdoc.createElementNS(NS, 'item'); it.setAttribute('x', String(si));
        const firstT = list.find((x) => x.hasAttribute('t'));
        items.insertBefore(it, firstT || null);
        pos = kids(items, 'item').indexOf(it);
        items.setAttribute('count', String(kids(items, 'item').length));
      }
      page.setAttribute('item', String(pos));
      selX = si;
    }
    zip.file(ptPath, serialize(pdoc));
    // 같은 피벗·필드에 연결된 슬라이서: 엑셀은 열 때 필터 선택을 슬라이서 캐시에서 가져온다
    const ptName = pdoc.documentElement.getAttribute('name');
    for (const sp of Object.keys(zip.files).filter((n) => /^xl\/slicerCaches\/slicerCache\d+\.xml$/.test(n))) {
      const sdoc = parse(await zip.file(sp).async('string'));
      const root = sdoc.documentElement;
      if (norm(root.getAttribute('sourceName')) !== norm(fieldName)) continue;
      const linked = Array.from(sdoc.getElementsByTagNameNS('*', 'pivotTable')).some((p) => p.getAttribute('name') === ptName);
      if (!linked) continue;
      const itemsEl = sdoc.getElementsByTagNameNS('*', 'items')[0];
      if (!itemsEl) continue;
      const si = selX;
      let list = Array.from(itemsEl.childNodes).filter((n) => n.nodeType === 1 && n.localName === 'i');
      if (si !== null && !list.some((i) => i.getAttribute('x') === String(si))) {
        const i = sdoc.createElementNS(itemsEl.namespaceURI, 'i'); i.setAttribute('x', String(si));
        itemsEl.appendChild(i); list.push(i); itemsEl.setAttribute('count', String(list.length));
      }
      for (const i of list) {
        i.removeAttribute('nd');
        if (si === null || i.getAttribute('x') === String(si)) i.setAttribute('s', '1'); else i.removeAttribute('s');
      }
      zip.file(sp, serialize(sdoc));
    }
    changed++;
  }
  return changed;
}

export class Sheet {
  constructor(wb, name, path, doc) {
    this.wb = wb; this.name = name; this.path = path; this.doc = doc; this.dirty = false;
    this.data = doc.getElementsByTagNameNS(NS, 'sheetData')[0];
    this.rows = new Map();
    for (const r of kids(this.data, 'row')) this.rows.set(Number(r.getAttribute('r')), { el: r, cells: null });
  }

  _cells(rowObj) {
    if (!rowObj.cells) {
      rowObj.cells = new Map();
      for (const c of kids(rowObj.el, 'c')) rowObj.cells.set(splitRef(c.getAttribute('r'))[1], c);
    }
    return rowObj.cells;
  }

  _cell(r, c) { const ro = this.rows.get(r); return ro ? this._cells(ro).get(c) || null : null; }

  value(r, c) {
    const el = this._cell(r, c);
    if (!el) return null;
    const t = el.getAttribute('t');
    const v = kid(el, 'v');
    if (t === 's') return v ? this.wb.sst[Number(textOf(v))] : null;
    if (t === 'inlineStr') { const is = kid(el, 'is'); return is ? Array.from(is.getElementsByTagNameNS(NS, 't')).map(textOf).join('') : null; }
    if (t === 'str' || t === 'e') return v ? textOf(v) : null;
    if (t === 'b') return v ? textOf(v) === '1' : null;
    if (!v || textOf(v) === '') return null;
    return Number(textOf(v));
  }

  text(r, c) { const v = this.value(r, c); return v === null || v === undefined ? '' : String(v); }

  lastRow(col) {
    let last = 0;
    for (const r of this.rows.keys()) if (r > last && this.text(r, col).trim() !== '') last = r;
    return last;
  }

  // startRow부터 학교명(E열) 마지막 행까지 A~AT 값을 읽는다. E열이 빈 행은 건너뜀.
  readBlock(startRow, nameCol = 5, lastCol = 46) {
    const last = this.lastRow(nameCol), out = [];
    for (let r = startRow; r <= last; r++) {
      if (this.text(r, nameCol).trim() === '') continue;
      const data = []; for (let c = 1; c <= lastCol; c++) data.push(this.value(r, c));
      out.push({ row: r, data });
    }
    return out;
  }

  _row(r) {
    let ro = this.rows.get(r);
    if (ro) return ro;
    const el = this.doc.createElementNS(NS, 'row');
    el.setAttribute('r', String(r));
    const after = [...this.rows.keys()].filter((k) => k > r).sort((a, b) => a - b)[0];
    this.data.insertBefore(el, after ? this.rows.get(after).el : null);
    ro = { el, cells: new Map() };
    this.rows.set(r, ro);
    return ro;
  }

  set(r, c, value) {
    const ro = this._row(r), cells = this._cells(ro);
    let el = cells.get(c);
    if (!el) {
      el = this.doc.createElementNS(NS, 'c');
      el.setAttribute('r', colName(c) + r);
      const after = [...cells.keys()].filter((k) => k > c).sort((a, b) => a - b)[0];
      ro.el.insertBefore(el, after ? cells.get(after) : null);
      cells.set(c, el);
      ro.el.removeAttribute('spans');
    }
    const f = kid(el, 'f');
    if (f) {
      if (f.getAttribute('t') === 'shared' && f.getAttribute('ref')) throw new Error(`${this.name}!${colName(c)}${r}은 다른 셀이 함께 쓰는 수식이라 바꿀 수 없습니다.`);
      this.wb.formulaRemoved = true;
    }
    for (const n of Array.from(el.childNodes)) el.removeChild(n);
    el.removeAttribute('t');
    if (value === null || value === undefined || value === '') { /* 빈 셀(서식 유지) */ }
    else if (typeof value === 'number') {
      const v = this.doc.createElementNS(NS, 'v'); v.textContent = String(value); el.appendChild(v);
    } else {
      el.setAttribute('t', 'inlineStr');
      const is = this.doc.createElementNS(NS, 'is'), t = this.doc.createElementNS(NS, 't');
      t.setAttributeNS(NS_XML, 'xml:space', 'preserve'); t.textContent = String(value);
      is.appendChild(t); el.appendChild(is);
    }
    this.dirty = true;
  }

  clearRow(r, fromCol, toCol) { for (let c = fromCol; c <= toCol; c++) if (this._cell(r, c)) this.set(r, c, null); }

  // 수식 넣기(앞의 = 없이). cached: 저장해 둘 결과값. 서식(s)은 유지
  setFormula(r, c, text, cached) {
    this.set(r, c, null);
    const el = this._cell(r, c), f = this.doc.createElementNS(NS, 'f');
    f.textContent = text; el.appendChild(f);
    if (typeof cached === 'number') { const v = this.doc.createElementNS(NS, 'v'); v.textContent = String(cached); el.appendChild(v); }
    this.dirty = true;
  }

  // 수식 글자(공유 수식의 딸린 칸은 '', 수식 없으면 null)
  formula(r, c) { const el = this._cell(r, c), f = el && kid(el, 'f'); return f ? textOf(f) : null; }

  // 칸을 서식까지 통째로 지움
  removeCell(r, c) {
    const ro = this.rows.get(r), el = ro && this._cells(ro).get(c);
    if (!el) return;
    if (kid(el, 'f')?.getAttribute('ref')) throw new Error(`${this.name}!${colName(c)}${r}은 다른 셀이 함께 쓰는 수식이라 지울 수 없습니다.`);
    ro.el.removeChild(el); ro.cells.delete(c); ro.el.removeAttribute('spans'); this.dirty = true;
  }

  // 조건부 서식(데이터 막대 등) 복사: sqref가 from인 서식을 to 범위에 하나 더 만듦. to와 같은 열에서 시작하던 예전 복사본은 지움
  copyConditionalFormat(from, to) {
    const ws = this.doc.documentElement, X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main', XM = 'http://schemas.microsoft.com/office/excel/2006/main';
    const startCol = to.match(/^[A-Z]+\d+/)[0];
    const x14s = Array.from(ws.getElementsByTagNameNS(X14, 'conditionalFormatting'));
    const sq = (e) => textOf(e.getElementsByTagNameNS(XM, 'sqref')[0]);
    for (const e of kids(ws, 'conditionalFormatting')) if (e.getAttribute('sqref').startsWith(startCol + ':') || e.getAttribute('sqref') === startCol) ws.removeChild(e);
    for (const e of x14s) if (sq(e).startsWith(startCol + ':') || sq(e) === startCol) e.parentNode.removeChild(e);
    const src = kids(ws, 'conditionalFormatting').find((e) => e.getAttribute('sqref') === from);
    if (!src) return false;
    const cf = src.cloneNode(true); cf.setAttribute('sqref', to);
    const used = new Set(); for (const e of Array.from(ws.getElementsByTagNameNS(NS, 'cfRule'))) used.add(Number(e.getAttribute('priority')));
    let pr = 1; for (const r of kids(cf, 'cfRule')) { while (used.has(pr)) pr++; r.setAttribute('priority', String(pr)); used.add(pr); }
    for (const idEl of Array.from(cf.getElementsByTagNameNS(X14, 'id'))) {
      const oldId = textOf(idEl), hex = () => Math.floor(Math.random() * 16).toString(16).toUpperCase();
      const newId = '{' + 'xxxxxxxx-xxxx-4xxx-8xxx-xxxxxxxxxxxx'.replace(/x/g, hex) + '}';
      idEl.textContent = newId;
      const ext = x14s.find((e) => Array.from(e.getElementsByTagNameNS(X14, 'cfRule')).some((r) => r.getAttribute('id') === oldId));
      if (ext) {
        const c2 = ext.cloneNode(true);
        for (const r of Array.from(c2.getElementsByTagNameNS(X14, 'cfRule'))) if (r.getAttribute('id') === oldId) r.setAttribute('id', newId); else r.parentNode.removeChild(r);
        c2.getElementsByTagNameNS(XM, 'sqref')[0].textContent = to;
        ext.parentNode.appendChild(c2);
      }
    }
    src.parentNode.insertBefore(cf, src.nextSibling);
    this.dirty = true; return true;
  }

  // 열 너비(기존 <col> 범위는 쪼개서 그 열만 바꿈)
  setColWidth(c, width) {
    const ws = this.doc.documentElement;
    let cols = kid(ws, 'cols');
    if (!cols) { cols = this.doc.createElementNS(NS, 'cols'); ws.insertBefore(cols, this.data); }
    const mk = (min, max, src) => {
      const e = src ? src.cloneNode(false) : this.doc.createElementNS(NS, 'col');
      e.setAttribute('min', String(min)); e.setAttribute('max', String(max)); return e;
    };
    for (const e of kids(cols, 'col')) {
      const a = Number(e.getAttribute('min')), b = Number(e.getAttribute('max'));
      if (c < a || c > b) continue;
      if (a < c) cols.insertBefore(mk(a, c - 1, e), e);
      if (c < b) cols.insertBefore(mk(c + 1, b, e), e.nextSibling);
      e.setAttribute('min', String(c)); e.setAttribute('max', String(c));
      e.setAttribute('width', String(width)); e.setAttribute('customWidth', '1'); e.removeAttribute('bestFit');
      this.dirty = true; return;
    }
    const e = mk(c, c); e.setAttribute('width', String(width)); e.setAttribute('customWidth', '1');
    const after = kids(cols, 'col').find((x) => Number(x.getAttribute('min')) > c);
    cols.insertBefore(e, after || null); this.dirty = true;
  }

  has(r, c) { return !!this._cell(r, c); }
  style(r, c) { const el = this._cell(r, c); return el ? el.getAttribute('s') : null; }
  setStyle(r, c, s) { const el = this._cell(r, c); if (el && s) { el.setAttribute('s', s); this.dirty = true; } }

  // 수식 칸 목록: { r, c, text, shared:{si, master:{r,c}} } — 공유 수식은 원본 칸 기준
  formulas() {
    const out = [], masters = new Map();
    for (const [r, ro] of this.rows) for (const [c, el] of this._cells(ro)) {
      const f = kid(el, 'f'); if (!f) continue;
      const t = f.getAttribute('t');
      if (t === 'array' || t === 'dataTable') continue;
      const item = { r, c, text: textOf(f), si: t === 'shared' ? f.getAttribute('si') : null };
      if (item.si !== null && item.text) masters.set(item.si, { r, c, text: item.text });
      out.push(item);
    }
    for (const it of out) if (it.si !== null && !it.text) { const m = masters.get(it.si); if (m) it.base = m; else it.skip = true; }
    return out.filter((x) => !x.skip);
  }

  // 수식은 그대로 두고 저장된 결과값만 바꿈
  setCached(r, c, value) {
    const el = this._cell(r, c); if (!el || !kid(el, 'f')) return;
    let v = kid(el, 'v');
    if (!v) { v = this.doc.createElementNS(NS, 'v'); el.appendChild(v); }
    if (typeof value === 'number') { el.removeAttribute('t'); v.textContent = String(value); }
    else { el.setAttribute('t', 'str'); v.textContent = String(value); }
    this.dirty = true;
  }
}

export class Workbook {
  static async load(bytes) {
    const wb = new Workbook();
    wb.zip = await JSZip.loadAsync(bytes);
    if (!wb.zip.file('xl/workbook.xml')) throw new Error('엑셀(xlsx) 파일이 아닙니다.');
    wb.wbDoc = parse(await wb.zip.file('xl/workbook.xml').async('string'));
    wb.relDoc = parse(await wb.zip.file('xl/_rels/workbook.xml.rels').async('string'));
    wb.sst = [];
    const sstFile = wb.zip.file('xl/sharedStrings.xml');
    if (sstFile) {
      const d = parse(await sstFile.async('string'));
      for (const si of kids(d.documentElement, 'si')) {
        // 윗주(rPh) 제외한 텍스트
        wb.sst.push(Array.from(si.getElementsByTagNameNS(NS, 't')).filter((t) => t.parentNode.localName !== 'rPh').map(textOf).join(''));
      }
    }
    wb.sheets = new Map(); wb.formulaRemoved = false;
    return wb;
  }

  _sheetEls() { return kids(this.wbDoc.getElementsByTagNameNS(NS, 'sheets')[0], 'sheet'); }
  sheetNames() { return this._sheetEls().map((s) => s.getAttribute('name')); }
  hasSheet(name) { return this.sheetNames().includes(name); }

  _target(rid) {
    const rel = Array.from(this.relDoc.getElementsByTagNameNS(NS_PKG, 'Relationship')).find((x) => x.getAttribute('Id') === rid);
    const t = rel.getAttribute('Target');
    return t.startsWith('/') ? t.slice(1) : 'xl/' + t;
  }

  async sheet(name) {
    if (this.sheets.has(name)) return this.sheets.get(name);
    const el = this._sheetEls().find((s) => s.getAttribute('name') === name);
    if (!el) throw new Error(`'${name}' 시트가 없습니다. 파일을 맞게 넣었는지 확인해 주세요.`);
    const path = this._target(el.getAttributeNS(NS_R, 'id'));
    const sh = new Sheet(this, name, path, parse(await this.zip.file(path).async('string')));
    this.sheets.set(name, sh);
    return sh;
  }

  async _boldStyle() {
    const p = 'xl/styles.xml', d = parse(await this.zip.file(p).async('string'));
    const fonts = d.getElementsByTagNameNS(NS, 'fonts')[0], xfs = d.getElementsByTagNameNS(NS, 'cellXfs')[0];
    const f = kid(fonts, 'font').cloneNode(true);
    if (!kid(f, 'b')) f.insertBefore(d.createElementNS(NS, 'b'), f.firstChild);
    fonts.appendChild(f);
    const fontId = kids(fonts, 'font').length - 1;
    fonts.setAttribute('count', String(fontId + 1));
    const xf = d.createElementNS(NS, 'xf');
    for (const [k, v] of [['numFmtId', '0'], ['fontId', String(fontId)], ['fillId', '0'], ['borderId', '0'], ['xfId', '0'], ['applyFont', '1']]) xf.setAttribute(k, v);
    xfs.appendChild(xf);
    const id = kids(xfs, 'xf').length - 1;
    xfs.setAttribute('count', String(id + 1));
    this.zip.file(p, serialize(d));
    return id;
  }

  // 새 시트(있으면 내용 교체). rows: 2차원 배열(문자열/숫자/null). opts: { boldRows:[행번호], filterRow, widths:[..] }
  async putSheet(name, rows, opts = {}) {
    const bold = opts.boldRows?.length ? await this._boldStyle() : null;
    const ncol = Math.max(1, ...rows.map((r) => r.length));
    const cols = (opts.widths || []).map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('');
    const body = rows.map((r, i) => {
      const rn = i + 1, s = bold !== null && opts.boldRows.includes(rn) ? ` s="${bold}"` : '';
      const cells = r.map((v, j) => {
        const ref = colName(j + 1) + rn;
        if (v === null || v === undefined || v === '') return s ? `<c r="${ref}"${s}/>` : '';
        if (typeof v === 'number') return `<c r="${ref}"${s}><v>${v}</v></c>`;
        return `<c r="${ref}"${s} t="inlineStr"><is><t xml:space="preserve">${esc(v)}</t></is></c>`;
      }).join('');
      return `<row r="${rn}">${cells}</row>`;
    }).join('');
    const last = rows.length;
    const filter = opts.filterRow ? `<autoFilter ref="A${opts.filterRow}:${colName(ncol)}${Math.max(last, opts.filterRow + 1)}"/>` : '';
    const xml = DECL + `<worksheet xmlns="${NS}" xmlns:r="${NS_R}"><dimension ref="A1:${colName(ncol)}${Math.max(last, 1)}"/>`
      + `<sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="16.5"/>`
      + (cols ? `<cols>${cols}</cols>` : '') + `<sheetData>${body}</sheetData>${filter}`
      + `<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>`;

    let el = this._sheetEls().find((s) => s.getAttribute('name') === name);
    if (el) {
      this.zip.file(this._target(el.getAttributeNS(NS_R, 'id')), xml);
      this.sheets.delete(name);
    } else {
      let n = 1; while (this.zip.file(`xl/worksheets/sheet${n}.xml`)) n++;
      const path = `xl/worksheets/sheet${n}.xml`;
      this.zip.file(path, xml);
      const rels = this.relDoc.documentElement;
      const ids = Array.from(rels.getElementsByTagNameNS(NS_PKG, 'Relationship')).map((x) => x.getAttribute('Id'));
      let k = 1; while (ids.includes(`rId${k}`)) k++;
      const rel = this.relDoc.createElementNS(NS_PKG, 'Relationship');
      rel.setAttribute('Id', `rId${k}`); rel.setAttribute('Type', T_WS); rel.setAttribute('Target', `worksheets/sheet${n}.xml`);
      rels.appendChild(rel);
      const sheetsEl = this.wbDoc.getElementsByTagNameNS(NS, 'sheets')[0];
      const maxId = Math.max(...this._sheetEls().map((s) => Number(s.getAttribute('sheetId'))));
      el = this.wbDoc.createElementNS(NS, 'sheet');
      el.setAttribute('name', name); el.setAttribute('sheetId', String(maxId + 1)); el.setAttributeNS(NS_R, 'r:id', `rId${k}`);
      sheetsEl.appendChild(el);
      const ct = parse(await this.zip.file('[Content_Types].xml').async('string'));
      const ov = ct.createElementNS(ct.documentElement.namespaceURI, 'Override');
      ov.setAttribute('PartName', '/' + path);
      ov.setAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml');
      ct.documentElement.appendChild(ov);
      this.zip.file('[Content_Types].xml', serialize(ct));
    }
    // 필터용 이름(_FilterDatabase) 갱신
    const idx = this._sheetEls().indexOf(el);
    let dns = this.wbDoc.getElementsByTagNameNS(NS, 'definedNames')[0];
    if (dns) for (const dn of kids(dns, 'definedName')) {
      if (dn.getAttribute('name') === '_xlnm._FilterDatabase' && dn.getAttribute('localSheetId') === String(idx)) dns.removeChild(dn);
    }
    if (opts.filterRow) {
      if (!dns) { dns = this.wbDoc.createElementNS(NS, 'definedNames'); this.wbDoc.documentElement.insertBefore(dns, kid(this.wbDoc.documentElement, 'calcPr')); }
      const dn = this.wbDoc.createElementNS(NS, 'definedName');
      dn.setAttribute('name', '_xlnm._FilterDatabase'); dn.setAttribute('localSheetId', String(idx)); dn.setAttribute('hidden', '1');
      dn.textContent = `'${name.replace(/'/g, "''")}'!$A$${opts.filterRow}:$${colName(ncol)}$${Math.max(last, opts.filterRow + 1)}`;
      dns.appendChild(dn);
    }
  }

  // 저장: 바뀐 시트 기록, 열 때 수식 재계산·피벗 새로고침 설정, calcChain 제거
  async save() {
    for (const sh of this.sheets.values()) if (sh.dirty) this.zip.file(sh.path, serialize(sh.doc));
    let calcPr = this.wbDoc.getElementsByTagNameNS(NS, 'calcPr')[0];
    if (!calcPr) { calcPr = this.wbDoc.createElementNS(NS, 'calcPr'); this.wbDoc.documentElement.appendChild(calcPr); }
    calcPr.setAttribute('fullCalcOnLoad', '1');
    if (this.zip.file('xl/calcChain.xml')) {
      this.zip.remove('xl/calcChain.xml');
      for (const r of Array.from(this.relDoc.getElementsByTagNameNS(NS_PKG, 'Relationship'))) {
        if (/calcChain$/.test(r.getAttribute('Type'))) r.parentNode.removeChild(r);
      }
      const ct = parse(await this.zip.file('[Content_Types].xml').async('string'));
      for (const o of Array.from(ct.documentElement.childNodes)) if (o.nodeType === 1 && o.getAttribute('PartName') === '/xl/calcChain.xml') ct.documentElement.removeChild(o);
      this.zip.file('[Content_Types].xml', serialize(ct));
    }
    for (const p of Object.keys(this.zip.files).filter((n) => /^xl\/pivotCache\/pivotCacheDefinition\d+\.xml$/.test(n))) {
      // 웹이 피벗과 캐시를 모두 최신으로 채운 캐시는 열 때 새로고침하지 않음(열고 그냥 닫을 때 저장 여부를 묻지 않게)
      const d = parse(await this.zip.file(p).async('string'));
      if (this.freshCaches?.has(p)) d.documentElement.removeAttribute('refreshOnLoad');
      else d.documentElement.setAttribute('refreshOnLoad', '1');
      this.zip.file(p, serialize(d));
    }
    this.zip.file('xl/workbook.xml', serialize(this.wbDoc));
    this.zip.file('xl/_rels/workbook.xml.rels', serialize(this.relDoc));
    return this.zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 6 } });
  }
}

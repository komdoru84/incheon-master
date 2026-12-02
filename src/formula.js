// 간단한 수식만 계산해 저장된 결과값을 최신으로(보호된 보기에서도 맞는 숫자가 보이게).
// 지원: 숫자, 문자열, 칸 참조(다른 시트 포함), + - * /, 괄호, SUM(범위·값), GETPIVOTDATA. 그 밖의 수식은 건드리지 않음.
import { colNum, colName } from './xlsx.js';
import { pivotData } from './pivot.js';

function tokenize(s) {
  const out = []; let i = 0;
  while (i < s.length) {
    const ch = s[i];
    if (/\s/.test(ch)) { i++; continue; }
    if (ch === '"') { let j = i + 1, t = ''; for (;;) { if (j >= s.length) throw 0; if (s[j] === '"') { if (s[j + 1] === '"') { t += '"'; j += 2; continue; } break; } t += s[j++]; } out.push({ k: 'str', v: t }); i = j + 1; continue; }
    if ('+-*/(),:'.includes(ch)) { out.push({ k: ch }); i++; continue; }
    let m = /^(?:'((?:[^']|'')+)'|([^\s'!(),:+\-*/"]+))!/.exec(s.slice(i));
    let sheet = null;
    if (m) { sheet = (m[1] ?? m[2]).replace(/''/g, "'"); i += m[0].length; }
    m = /^\$?([A-Z]{1,3})\$?(\d+)/.exec(s.slice(i));
    if (m && !/^[A-Z0-9_.(]/i.test(s.slice(i + m[0].length, i + m[0].length + 1))) {
      out.push({ k: 'ref', sheet, text: m[0] }); i += m[0].length; continue;
    }
    if (sheet) throw 0;
    m = /^\d+(\.\d+)?(E[+-]?\d+)?/i.exec(s.slice(i));
    if (m) { out.push({ k: 'num', v: Number(m[0]) }); i += m[0].length; continue; }
    m = /^[A-Z][A-Z0-9.]*(?=\()/i.exec(s.slice(i));
    if (m) { out.push({ k: 'fn', v: m[0].toUpperCase() }); i += m[0].length; continue; }
    throw 0;
  }
  return out;
}

// 공유 수식: 원본 칸에서 상대 참조를 옮김
function shift(text, dr, dc) {
  if (!dr && !dc) return text;
  return text.replace(/("(?:[^"]|"")*")|(\$?)([A-Z]{1,3})(\$?)(\d+)(?![A-Z0-9_(])/g, (all, str, d1, col, d2, row) => {
    if (str) return str;
    const c = d1 ? col : colName(colNum(col) + dc), r = d2 ? row : String(Number(row) + dr);
    return `${d1}${c}${d2}${r}`;
  });
}

const cellOf = (text) => { const m = /^\$?([A-Z]+)\$?(\d+)$/.exec(text); return { r: Number(m[2]), c: colNum(m[1]) }; };

// 계산: 실패하면 throw
function evaluate(tokens, ctx) {
  let p = 0;
  const peek = () => tokens[p], take = (k) => { const t = tokens[p]; if (!t || (k && t.k !== k)) throw 0; p++; return t; };
  const num = (v) => { if (typeof v === 'number') return v; if (v === null || v === undefined || v === '') return 0; throw 0; };
  const refVal = (t) => ctx.value(t.sheet, cellOf(t.text));
  function primary() {
    const t = take();
    if (t.k === 'num' || t.k === 'str') return t.v;
    if (t.k === '-') return -num(primary());
    if (t.k === '+') return num(primary());
    if (t.k === '(') { const v = expr(); take(')'); return v; }
    if (t.k === 'ref') {
      if (peek()?.k === ':') { take(':'); const e = take('ref'); return { range: [t, e] }; }
      return refVal(t);
    }
    if (t.k === 'fn') {
      take('(');
      const args = [];
      if (peek()?.k !== ')') { for (;;) { if (t.v === 'GETPIVOTDATA' && args.length === 1) { const r = take('ref'); args.push(r); } else args.push(expr()); if (peek()?.k === ',') { take(','); continue; } break; } }
      take(')');
      // 범위 값(있는 행만 훑음). skipHidden: 숨긴 행(필터) 제외
      const rangeVals = (a, skipHidden) => { const [x, y] = a.range.map((q) => cellOf(q.text)); return ctx.range(a.range[0].sheet, Math.min(x.r, y.r), Math.min(x.c, y.c), Math.max(x.r, y.r), Math.max(x.c, y.c), skipHidden); };
      if (t.v === 'SUM') {
        let s = 0;
        for (const a of args) { if (a && a.range) { for (const v of rangeVals(a, false)) if (typeof v === 'number') s += v; } else s += num(a); }
        return s;
      }
      if (t.v === 'SUBTOTAL') {
        const [k, ...rs] = args; const fn = num(k) % 100;
        if (![2, 3, 9].includes(fn) || !rs.length || rs.some((a) => !a || !a.range)) throw 0;
        const vs = rs.flatMap((a) => rangeVals(a, true));
        if (fn === 9) return vs.reduce((t2, v) => t2 + (typeof v === 'number' ? v : 0), 0);
        if (fn === 2) return vs.filter((v) => typeof v === 'number').length;
        return vs.filter((v) => v !== null && v !== '').length;
      }
      if (t.v === 'GETPIVOTDATA') {
        const [name, ref, ...rest] = args;
        if (rest.length % 2) throw 0;
        const pairs = []; for (let i = 0; i < rest.length; i += 2) pairs.push([rest[i], rest[i + 1]]);
        const v = pivotData(ctx.pivots, ref.sheet ?? ctx.sheet, cellOf(ref.text), name, pairs);
        if (v === undefined) throw 0;
        return v;
      }
      throw 0;
    }
    throw 0;
  }
  function term() { let v = primary(); while (peek() && '*/'.includes(peek().k)) { const op = take().k, b = num(primary()); v = op === '*' ? num(v) * b : (b === 0 ? (() => { throw 0; })() : num(v) / b); } return v; }
  function expr() { let v = term(); while (peek() && '+-'.includes(peek().k)) { const op = take().k, b = num(term()); v = op === '+' ? num(v) + b : num(v) - b; } return v; }
  const v = expr();
  if (p !== tokens.length || (v && v.range)) throw 0;
  return v;
}

// 통합 문서의 수식 결과값을 갱신. sheets: 계산할 시트 이름(없으면 전체). 반환: 바꾼 칸 수
export async function refreshFormulas(wb, pivots, sheets = wb.sheetNames()) {
  const loaded = new Map();
  for (const n of wb.sheetNames()) if (sheets.includes(n) || wb.sheets.has(n)) loaded.set(n, await wb.sheet(n));
  const getSheet = async (n) => { if (!loaded.has(n) && wb.hasSheet(n)) loaded.set(n, await wb.sheet(n)); return loaded.get(n); };
  // 미리 참조하는 다른 시트도 불러둠
  const jobs = [];
  for (const n of sheets) {
    const sh = loaded.get(n); if (!sh) continue;
    for (const f of sh.formulas()) {
      const text = f.base ? shift(f.base.text, f.r - f.base.r, f.c - f.base.c) : f.text;
      let tokens; try { tokens = tokenize(text); } catch { continue; }
      for (const t of tokens) if (t.k === 'ref' && t.sheet) await getSheet(t.sheet);
      jobs.push({ sh, r: f.r, c: f.c, tokens });
    }
  }
  let changed = 0;
  for (let pass = 0; pass < 5; pass++) {
    let any = false;
    for (const j of jobs) {
      const ctx = { sheet: j.sh.name, pivots, value: (s, { r, c }) => (s ? loaded.get(s) : j.sh)?.value(r, c) ?? null,
        range: (s, r1, c1, r2, c2, skipHidden) => { const sh = s ? loaded.get(s) : j.sh; if (!sh) throw 0; const out = []; for (const [r, ro] of sh.rows) { if (r < r1 || r > r2 || (skipHidden && ro.el.getAttribute('hidden') === '1')) continue; for (let c = c1; c <= c2; c++) out.push(sh.value(r, c)); } return out; } };
      let v; try { v = evaluate(j.tokens, ctx); } catch { continue; }
      if (typeof v === 'number' && !Number.isFinite(v)) continue;
      const old = j.sh.value(j.r, j.c);
      if (old === v || (typeof old === 'number' && typeof v === 'number' && Math.abs(old - v) < 1e-9)) continue;
      j.sh.setCached(j.r, j.c, v); any = true; changed++;
    }
    if (!any) break;
  }
  return changed;
}

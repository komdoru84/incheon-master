// 처리 규칙(브라우저·Node 공용). 열 번호는 1-based(A=1 … AT=46), 행 배열은 0-based(열 c → index c-1).
export const LAST_COL = 46;
export const COL = { NAME: 5, CONSORTIUM: 41, CODE: 46 };
export const DATE_COLS = [11, 12, 18, 24];

export function outputName(name, date) {
  const yy = String(date.getFullYear()).slice(2);
  const stamp = yy + String(date.getMonth() + 1).padStart(2, '0') + String(date.getDate()).padStart(2, '0');
  if (/_\d{6}(?=\.xlsx$)/i.test(name)) return name.replace(/_\d{6}(?=\.xlsx$)/i, `_${stamp}`);
  return name.replace(/\.xlsx$/i, `_${stamp}.xlsx`);
}

const isNum = (v) => typeof v === 'number' && Number.isFinite(v);

function comparable(v) {
  if (v === null || v === undefined) return '';
  if (isNum(v)) return v === 0 ? '' : String(v);
  const s = String(v).trim();
  return s === '-' || s === '0' ? '' : s;
}

export const sameValue = (a, b) => comparable(a) === comparable(b);

export function stage1Columns() {
  // F~AT 중 AD~AH(30~34 총 회수 수식)와 AO(41 담당 컨소시엄) 제외
  const r = [];
  for (let c = 6; c <= 46; c++) if ((c < 30 || c > 34) && c !== 41) r.push(c);
  return r;
}

export function stage2Columns() {
  // 일정(K, L, R, X) + 1·2·3차 수량 + 기존 회수
  const range = (a, b) => Array.from({ length: b - a + 1 }, (_, i) => a + i);
  return [11, 12, 18, 24, ...range(13, 17), ...range(19, 23), ...range(25, 29), ...range(36, 40)];
}

const toNum = (v) => (v === null || v === undefined || String(v).trim() === '' || String(v).trim() === '-') ? 0 : (isNum(v) ? v : null);

export function changeList(oldRows, newRows, columns, headers) {
  const cols = [...columns].sort((a, b) => a - b);
  const out = [];
  for (const school of [...newRows.keys()].sort()) {
    if (!oldRows.has(school)) continue;
    const o = oldRows.get(school), n = newRows.get(school);
    for (const c of cols) {
      const ov = o[c - 1], nv = n[c - 1];
      if (sameValue(ov, nv)) continue;
      const on = toNum(ov);
      const delta = isNum(nv) && on !== null ? nv - on : null;
      out.push({ school, col: c, item: headers[c - 1], before: ov ?? null, after: nv ?? null, delta });
    }
  }
  return out;
}

export function colLetter(c) {
  let s = '';
  while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = (c - m - 1) / 26; }
  return s;
}

export function headerMismatch(expected, actual) {
  const n = Math.max(expected.length, actual.length), out = [];
  const norm = (v) => String(v ?? '').replace(/\s+/g, '');
  for (let i = 0; i < n; i++) {
    if (norm(expected[i]) !== norm(actual[i])) out.push(`${colLetter(i + 1)}: '${expected[i] ?? ''}' → '${actual[i] ?? ''}'`);
  }
  return out;
}

export function duplicateNames(names) {
  const seen = new Map();
  for (const raw of names) { const k = String(raw ?? '').trim(); if (k) seen.set(k, (seen.get(k) || 0) + 1); }
  return [...seen].filter(([, n]) => n > 1).map(([k]) => k).sort();
}

export const rowCountOk = (oldCount, newCount) => newCount > 0 && newCount >= Math.ceil(oldCount * 0.9);

export function schoolDiff(oldRows, newRows) {
  return {
    onlyNew: [...newRows.keys()].filter((k) => !oldRows.has(k)).sort(),
    onlyOld: [...oldRows.keys()].filter((k) => !newRows.has(k)).sort(),
  };
}

export function totalsFor(r) {
  // AD~AH(30~34) = (c-17) + (c-11) + (c-5) 열 합
  const n = (v) => toNum(v) ?? 0;
  return [30, 31, 32, 33, 34].map((c) => n(r[c - 18]) + n(r[c - 12]) + n(r[c - 6]));
}

export function excelDateText(v) {
  if (!isNum(v)) return v;
  const ms = Math.round((v - 25569) * 86400000);
  return new Date(ms).toISOString().slice(0, 10);
}

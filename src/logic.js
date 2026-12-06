// 처리 규칙(브라우저·Node 공용). 열 번호는 1-based(A=1 … AT=46), 행 배열은 0-based(열 c → index c-1).
export const LAST_COL = 46;
export const COL = { NAME: 5, CONSORTIUM: 41, CODE: 46 };
export const DATE_COLS = [11, 12, 18, 24];

// 대한민국 공휴일(대체공휴일 포함). 사업 기간에 맞춰 2026-12 ~ 2027. 필요하면 여기에 추가.
export const HOLIDAYS = new Set([
  '2026-12-25',
  '2027-01-01', '2027-02-06', '2027-02-07', '2027-02-08', '2027-02-09', '2027-03-01', '2027-05-05', '2027-05-13',
  '2027-06-06', '2027-08-15', '2027-08-16', '2027-09-14', '2027-09-15', '2027-09-16', '2027-10-03', '2027-10-04',
  '2027-10-09', '2027-10-11', '2027-12-25', '2027-12-27',
]);

const ymdKey = (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;

// 보고 기준일: 오늘 기준 직전 근무일(주말·공휴일 건너뜀)
export function previousWorkday(today, holidays = HOLIDAYS) {
  const d = new Date(today.getFullYear(), today.getMonth(), today.getDate());
  do { d.setDate(d.getDate() - 1); } while (d.getDay() === 0 || d.getDay() === 6 || holidays.has(ymdKey(d)));
  return d;
}

// v2.9 → v3.0, v3.0 → v3.1 (소수점 뒤가 9면 앞자리 올림)
export function bumpVersion(v) {
  const [maj, min] = v.split('.').map(Number);
  return min >= 9 ? `${maj + 1}.0` : `${maj}.${min + 1}`;
}

// 파일명: 마지막 _yymmdd를 기준일로 바꾸고, _vX.Y가 있으면 버전업
export function outputName(name, date) {
  const yy = String(date.getFullYear()).slice(2);
  const stamp = yy + String(date.getMonth() + 1).padStart(2, '0') + String(date.getDate()).padStart(2, '0');
  // 버전 앞은 '_' 또는 띄어쓰기(실제 파일명: "… Master v2.9_261127.xlsx")
  let out = name.replace(/([ _])v(\d+\.\d+)(?=_)/i, (_, sep, v) => `${sep}v${bumpVersion(v)}`);
  if (/_\d{6}(?=\.xlsx$)/i.test(out)) return out.replace(/_\d{6}(?=\.xlsx$)/i, `_${stamp}`);
  return out.replace(/\.xlsx$/i, `_${stamp}.xlsx`);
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
  // F~AT 중 AD~AH(30~34 총 회수 수식), AI(35 비고), AO(41 담당 컨소시엄), AQ(43 담당센터) 제외
  // 비고·담당센터는 수기 작업처럼 내부공유용 값을 그대로 둠
  const r = [];
  for (let c = 6; c <= 46; c++) if ((c < 30 || c > 34) && ![35, 41, 43].includes(c)) r.push(c);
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

// 차수별 [회수일정 열, 노트북·마우스·어댑터·케이블·가방 열]
export const ROUNDS = [
  { round: 1, dateCol: 12, cols: [13, 14, 15, 16, 17] },
  { round: 2, dateCol: 18, cols: [19, 20, 21, 22, 23] },
  { round: 3, dateCol: 24, cols: [25, 26, 27, 28, 29] },
];
export const ITEMS = ['노트북', '마우스', '어댑터', '케이블', '가방'];

// 확인서(학교당 1장) 대조용: 학교·차수당 1행. 수량 외 변경은 other 한 칸에 모음.
export function schoolRows(changes, newRows, consortiumOf, { skipItems = [] } = {}) {
  const bySchool = new Map();
  for (const c of changes) {
    if (skipItems.includes(c.item)) continue;
    if (!bySchool.has(c.school)) bySchool.set(c.school, []);
    bySchool.get(c.school).push(c);
  }
  const fmt = (col, v) => (v === null || v === undefined || v === '' ? '(빈칸)' : DATE_COLS.includes(col) ? excelDateText(v) : v);
  const out = [];
  for (const [school, list] of [...bySchool].sort((a, b) => a[0].localeCompare(b[0], 'ko'))) {
    const qtyCols = new Set(ROUNDS.flatMap((r) => r.cols));
    const other = list.filter((c) => !qtyCols.has(c.col)).map((c) => `${c.item}: ${fmt(c.col, c.before)} → ${fmt(c.col, c.after)}`).join(' / ');
    const nr = newRows.get(school) || [];
    const rounds = ROUNDS.filter((r) => list.some((c) => r.cols.includes(c.col)));
    const base = { school, consortium: consortiumOf(school), target: typeof nr[5] === 'number' ? nr[5] : null };
    if (!rounds.length) { out.push({ ...base, round: null, date: null, delta: null, total: null, other }); continue; }
    rounds.forEach((r, i) => {
      const delta = r.cols.map((col) => list.find((c) => c.col === col)?.delta ?? 0);
      const total = r.cols.map((col) => (typeof nr[col - 1] === 'number' ? nr[col - 1] : 0));
      out.push({ ...base, round: r.round, date: nr[r.dateCol - 1] ?? null, delta, total, other: i === 0 ? other : '' });
    });
  }
  // 수량 변동 학교 먼저, 그다음 수량 외 변경만 있는 학교(각각 가나다순 유지)
  return [...out.filter((x) => x.round), ...out.filter((x) => !x.round)];
}

export function excelDateText(v) {
  if (!isNum(v)) return v;
  const ms = Math.round((v - 25569) * 86400000);
  return new Date(ms).toISOString().slice(0, 10);
}

// 파일 이름으로 칸 추측. 내부공유용·보고용 모두 '교육청'이 들어가므로 버전 표기(v3.0)로 내부공유용을 먼저 가림
export function guessSlot(name) {
  if (/Master_20\d{6}\.xlsx$/i.test(name)) return 'download';
  if (/v\d+\.\d+/i.test(name)) return 'internal';
  if (/TGS|교육청|보고/i.test(name)) return 'report';
  return 'internal';
}

// 보고용 Master AD~AH(30~34) 총 회수 수식: 1·2·3차 같은 품목 열의 합 (예: AD5 → M5+S5+Y5)
export function totalFormula(c, row) {
  return [c - 17, c - 11, c - 5].map((x) => colLetter(x) + row).join('+');
}

// 수거율 저조 학교: 1대 이상 회수했고 총 회수 노트북(AD)/대상수량(F) < 기준, 특수학교(D열) 제외. 수거율 낮은 순
export const LOW_RATE = 0.7;
export function lowRateSchools(rows, threshold = LOW_RATE) {
  const out = [];
  for (const r of rows) {
    const name = String(r[COL.NAME - 1] ?? '').trim(), target = r[5], got = r[29];
    if (!name || String(r[3] ?? '').trim() === '특수학교') continue;
    if (!isNum(target) || target <= 0 || !isNum(got) || got <= 0) continue;
    const rate = got / target;
    if (rate < threshold) out.push({ name, consortium: String(r[COL.CONSORTIUM - 1] ?? '').trim(), target, collected: got, remain: target - got, rate });
  }
  return out.sort((a, b) => a.rate - b.rate || a.name.localeCompare(b.name, 'ko'));
}

import { test } from 'node:test';
import assert from 'node:assert/strict';
import {
  outputName, sameValue, stage1Columns, stage2Columns, changeList,
  headerMismatch, duplicateNames, rowCountOk, schoolDiff, colLetter, totalsFor,
  bumpVersion, previousWorkday, schoolRows, totalFormula, lowRateSchools,
} from '../src/logic.js';

const row = (cells) => { const r = new Array(46).fill(null); for (const [c, v] of Object.entries(cells)) r[c - 1] = v; return r; };
const d = new Date(2026, 11, 1);

test('outputName: 날짜 바꾸고 버전업(v2.9→v3.0, v3.0→v3.1)', () => {
  assert.equal(outputName('x_Master_v2.9_261127.xlsx', d), 'x_Master_v3.0_261201.xlsx');
  assert.equal(outputName('x_Master_v3.0_261201.xlsx', new Date(2026, 11, 2)), 'x_Master_v3.1_261202.xlsx');
});
test('outputName: 실제 파일명처럼 버전 앞이 띄어쓰기여도 버전업', () => {
  assert.equal(outputName('인천교육청 2027년 리뉴얼 양품화 Master v2.9_261127.xlsx', new Date(2026, 10, 30)), '인천교육청 2027년 리뉴얼 양품화 Master v3.0_261130.xlsx');
});
test('outputName: 버전 없으면 날짜만(보고용)', () => {
  assert.equal(outputName('TGS_Master_261127.xlsx', d), 'TGS_Master_261201.xlsx');
});
test('outputName: 날짜 없으면 _yymmdd 추가', () => {
  assert.equal(outputName('Master.xlsx', d), 'Master_261201.xlsx');
});
test('bumpVersion', () => {
  assert.equal(bumpVersion('2.9'), '3.0');
  assert.equal(bumpVersion('3.0'), '3.1');
  assert.equal(bumpVersion('3.8'), '3.9');
});
test('previousWorkday: 평일은 전날, 월요일은 금요일, 공휴일 건너뜀', () => {
  const ymd = (x) => `${x.getFullYear()}-${x.getMonth() + 1}-${x.getDate()}`;
  assert.equal(ymd(previousWorkday(new Date(2026, 11, 1))), '2026-11-30');   // 화 → 월
  assert.equal(ymd(previousWorkday(new Date(2026, 10, 30))), '2026-11-27');  // 월 → 금
  assert.equal(ymd(previousWorkday(new Date(2026, 11, 28))), '2026-12-24');  // 월 → 금(12/25 공휴일) → 목
  assert.equal(ymd(previousWorkday(new Date(2027, 0, 4))), '2026-12-31');    // 월 → 1/1 공휴일 건너뜀 → 목
});

test('schoolRows: 학교당 1행(차수별 품목 증가량), 기타 변경은 한 칸에', () => {
  const headers = Array.from({ length: 46 }, (_, i) => `H${i + 1}`);
  const changes = [
    { school: '가좌', col: 13, item: 'H13', before: 0, after: 263, delta: 263 },
    { school: '가좌', col: 14, item: 'H14', before: 0, after: 214, delta: 214 },
    { school: '가좌', col: 43, item: '담당센터', before: null, after: 'A센터', delta: null },
    { school: '가림', col: 35, item: '비고', before: null, after: '현장 확인 완료', delta: null },
  ];
  const newRows = new Map([['가좌', row({ 6: 269, 12: 46356, 13: 263, 14: 214, 15: 195, 16: 190, 17: 192 })], ['가림', row({})]]);
  const r = schoolRows(changes, newRows, (k) => (k === '가좌' ? 'ATEC' : 'ATEC'), { skipItems: ['담당센터'] });
  assert.equal(r.length, 2);
  assert.equal(r[0].school, '가좌');           // 수량 변동 학교가 먼저('가림'보다 가나다순 뒤여도)
  const g = r.find((x) => x.school === '가좌');
  assert.equal(g.target, 269);
  assert.equal(g.round, 1);
  assert.equal(g.date, 46356);
  assert.deepEqual(g.delta, [263, 214, 0, 0, 0]);
  assert.deepEqual(g.total, [263, 214, 195, 190, 192]);
  assert.equal(g.other, '');
  assert.equal(r.find((x) => x.school === '가림').other, '비고: (빈칸) → 현장 확인 완료');
});

test('sameValue: 빈값·하이픈·0은 같음, 공백 무시, 대소문자 구분', () => {
  assert.equal(sameValue(null, 0), true);
  assert.equal(sameValue('', '-'), true);
  assert.equal(sameValue('-', 0), true);
  assert.equal(sameValue(' A ', 'A'), true);
  assert.equal(sameValue('Atec', 'ATEC'), false);
  assert.equal(sameValue(0, 263), false);
  assert.equal(sameValue(46353, 46356), false);
  assert.equal(sameValue(308, 308.0), true);
});

test('열 목록', () => {
  const s1 = stage1Columns();
  assert.equal(s1.length, 33);
  assert.ok(!s1.includes(30) && !s1.includes(41) && !s1.includes(35) && !s1.includes(43));
  assert.ok(s1.includes(36) && s1.includes(46));
  const exp = [11, 12, 18, 24, 13, 14, 15, 16, 17, 19, 20, 21, 22, 23, 25, 26, 27, 28, 29, 36, 37, 38, 39, 40].sort((a, b) => a - b);
  assert.deepEqual([...stage2Columns()].sort((a, b) => a - b), exp);
});

test('changeList: 숫자 증감, 텍스트는 증감 없음, 한쪽에만 있는 학교 제외', () => {
  const headers = Array.from({ length: 46 }, (_, i) => `H${i + 1}`);
  const old = new Map([['가좌', row({ 13: 0, 35: null })], ['B', row({ 13: 1 })]]);
  const neu = new Map([['가좌', row({ 13: 263, 35: '현장 확인 완료' })], ['C', row({ 13: 9 })]]);
  const r = changeList(old, neu, [13, 35], headers);
  assert.equal(r.length, 2);
  assert.deepEqual([r[0].school, r[0].col, r[0].item, r[0].delta], ['가좌', 13, 'H13', 263]);
  assert.equal(r[1].delta, null);
});

test('headerMismatch: 공백 무시, 밀린 열 보고', () => {
  assert.equal(headerMismatch(['학교명', '대상수량\n(26.11.02)'], ['학교명', '대상수량 (26.11.02)']).length, 0);
  const r = headerMismatch(['순번', '지역', '학교명'], ['순번', '신규열', '지역']);
  assert.equal(r.length, 2);
  assert.match(r[0], /^B/);
});

test('duplicateNames / rowCountOk / schoolDiff / colLetter', () => {
  assert.deepEqual(duplicateNames(['A', 'B', 'A', 'C', ' B ']), ['A', 'B']);
  assert.equal(rowCountOk(137, 0), false);
  assert.equal(rowCountOk(137, 100), false);
  assert.equal(rowCountOk(137, 125), true);
  const sd = schoolDiff(new Map([['A', 1], ['B', 1]]), new Map([['B', 1], ['C', 1]]));
  assert.deepEqual(sd, { onlyNew: ['C'], onlyOld: ['A'] });
  assert.equal(colLetter(1), 'A'); assert.equal(colLetter(46), 'AT');
});

test('totalsFor: AD~AH = 1+2+3차 합(빈값·하이픈은 0)', () => {
  const r = row({ 13: 10, 19: '-', 25: 5, 17: 3, 23: null, 29: 1 });
  assert.deepEqual(totalsFor(r), [15, 0, 0, 0, 4]);
});

test('총 회수 수식: AD~AH = 1·2·3차 같은 품목 합', () => {
  assert.equal(totalFormula(30, 5), 'M5+S5+Y5');
  assert.equal(totalFormula(34, 141), 'Q141+W141+AC141');
});

test('수거율 저조 학교: 70% 미만, 특수학교·미회수·대상 0 제외, 낮은 순', () => {
  const row = (lv, name, f, ad, cons = 'TGS') => { const r = Array(46).fill(null); r[3] = lv; r[4] = name; r[5] = f; r[29] = ad; r[40] = cons; return r; };
  const out = lowRateSchools([
    row('고등학교', 'A고', 100, 69), row('고등학교', 'B고', 100, 70), row('특수학교', 'C학교', 4, 2),
    row('고등학교', 'D고', 100, 0), row('고등학교', 'E고', 0, 5), row('고등학교', 'F고', 200, 60, 'ATEC'),
  ]);
  assert.deepEqual(out.map((x) => [x.name, x.consortium, x.remain]), [['F고', 'ATEC', 140], ['A고', 'TGS', 31]]);
});

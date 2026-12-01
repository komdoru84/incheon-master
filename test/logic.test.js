import { test } from 'node:test';
import assert from 'node:assert/strict';
import {
  outputName, sameValue, stage1Columns, stage2Columns, changeList,
  headerMismatch, duplicateNames, rowCountOk, schoolDiff, colLetter, totalsFor,
} from '../src/logic.js';

const row = (cells) => { const r = new Array(46).fill(null); for (const [c, v] of Object.entries(cells)) r[c - 1] = v; return r; };
const d = new Date(2026, 11, 1);

test('outputName: 마지막 6자리 날짜를 오늘로', () => {
  assert.equal(outputName('x_Master_v2.9_261127.xlsx', d), 'x_Master_v2.9_261201.xlsx');
});
test('outputName: 날짜 없으면 _yymmdd 추가', () => {
  assert.equal(outputName('Master.xlsx', d), 'Master_261201.xlsx');
});
test('outputName: 이미 오늘 날짜여도 같은 이름(브라우저는 새 파일로 내려받음)', () => {
  assert.equal(outputName('M_261201.xlsx', d), 'M_261201.xlsx');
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
  assert.equal(s1.length, 35);
  assert.ok(!s1.includes(30) && !s1.includes(41) && s1.includes(43) && s1.includes(46));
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

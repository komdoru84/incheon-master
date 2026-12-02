import { test } from 'node:test';
import assert from 'node:assert/strict';
import { guessSlot } from '../src/logic.js';
import { mailLines, rateText, zipName } from '../src/mail.js';

test('guessSlot: 실제 파일명 세 개를 각 칸으로', () => {
  assert.equal(guessSlot('인천교육청 2027년 리뉴얼 양품화 Master v3.0_261201.xlsx'), 'internal');   // '교육청'이 있어도 버전이 있으면 내부공유용
  assert.equal(guessSlot('(TGS) 인천교육청 2027년 리뉴얼 양품화 Master_261130.xlsx'), 'report');
  assert.equal(guessSlot('사업Master_20261130.xlsx'), 'download');
  assert.equal(guessSlot('Master_20261130.xlsx'), 'download');
  assert.equal(guessSlot('내부공유_양품화_Master_v2.9_261201.xlsx'), 'internal');
  assert.equal(guessSlot('교육청보고_TGS_양품화_Master_261201.xlsx'), 'report');
});

test('mailLines: 기준일·보내는 사람·특이사항', () => {
  const l = mailLines({ sender: 'TGS DX영업팀 홍길동', date: new Date(2026, 10, 30), note: '' });
  assert.equal(l[0], '안녕하세요. TGS DX영업팀 홍길동 입니다.');
  assert.ok(l.includes('「2026학년도 고3 학생 노트북 양품화 사업」에 대한 학교 수거 회수진척률 Master 자료 송부 드립니다. (기준 : 2026-11-30)'));
  assert.ok(l.includes('[표]'));
  assert.equal(l.at(-1), '감사합니다. 좋은 하루 되세요.');
  const n = mailLines({ sender: 'A', date: new Date(2026, 10, 30), note: '가좌고 2차 회수 예정\n문일여고 완료' });
  const i = n.indexOf('※  특이사항 공유');
  assert.deepEqual(n.slice(i + 1, i + 3), ['가좌고 2차 회수 예정', '문일여고 완료']);
});

test('rateText: 엑셀 0% 서식처럼 반올림', () => {
  assert.equal(rateText(7085 / 12276), '58%');
  assert.equal(rateText(7220 / 12587), '57%');
  assert.equal(rateText(14305 / 24863), '58%');
});

test('zipName: 수거확인서_YYYYMMDD.zip', () => {
  assert.equal(zipName(new Date(2026, 10, 30)), '수거확인서_20261130.zip');
});

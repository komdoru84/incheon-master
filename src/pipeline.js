// 1단계(내부공유용)·2단계(교육청 보고용) 처리. PowerShell 도구(incheon-master)와 같은 규칙.
import { Workbook, setPivotPageDate } from './xlsx.js';
import { renderPivots } from './pivot.js';
import { refreshFormulas } from './formula.js';

// 엑셀 없이도 숫자가 맞게: Master 수식 결과 → 피벗 칸 → 요약 수식(GETPIVOTDATA 등) 순서로 미리 계산
async function refreshCached(wb) {
  if (wb.hasSheet('Master')) await refreshFormulas(wb, [], ['Master']);
  const pv = await renderPivots(wb);
  await refreshFormulas(wb, pv);
}
import {
  COL, DATE_COLS, outputName, sameValue, stage1Columns, stage2Columns, changeList,
  headerMismatch, duplicateNames, rowCountOk, schoolDiff, totalsFor, excelDateText, schoolRows, ITEMS, totalFormula, lowRateSchools, LOW_RATE,
} from './logic.js';

const LOG_SHEET = '변경내역';

function toMap(block, label) {
  const dup = duplicateNames(block.map((x) => x.data[COL.NAME - 1]));
  if (dup.length) throw new Error(`${label}에 같은 학교명이 두 번 이상 있습니다: ${dup.join(', ')}`);
  const rows = new Map(), idx = new Map();
  for (const x of block) { const k = String(x.data[COL.NAME - 1]).trim(); rows.set(k, x.data); idx.set(k, x.row); }
  return { rows, idx };
}

const headersOf = (sheet, row) => Array.from({ length: 46 }, (_, i) => sheet.text(row, i + 1));
const show = (col, v) => (DATE_COLS.includes(col) ? excelDateText(v) : v);

export async function stage1({ internal, internalName, download, downloadName, date = new Date() }) {
  const iwb = await Workbook.load(internal), dwb = await Workbook.load(download);
  const ws = await iwb.sheet('Master'), mu = await iwb.sheet('master update용'), src = await dwb.sheet('Master');

  const mism = headerMismatch(headersOf(mu, 4), headersOf(src, 2));
  if (mism.length) throw new Error('전산 파일의 열 배치가 다릅니다. 아무것도 바꾸지 않았습니다.\n' + mism.slice(0, 8).join('\n'));

  const headers = headersOf(ws, 4).map((h) => h.replace(/\s+/g, ' ').trim());
  const srcBlock = src.readBlock(3);
  const nw = toMap(srcBlock, '전산 파일'), old = toMap(ws.readBlock(5), '내부공유용 Master');
  if (!rowCountOk(old.rows.size, nw.rows.size)) throw new Error(`전산 파일 학교 수가 ${nw.rows.size}개로 마스터(${old.rows.size}개)보다 너무 적습니다. 파일을 다시 내려받아 주세요.`);

  // 날짜 열은 증감(일수)을 표시하지 않음
  const changes = changeList(old.rows, nw.rows, stage1Columns(), headers).map((c) => (DATE_COLS.includes(c.col) ? { ...c, delta: null } : c));
  for (const ch of changes) ws.set(old.idx.get(ch.school), ch.col, ch.after);

  const warnings = [];
  const sd = schoolDiff(old.rows, nw.rows);
  if (sd.onlyNew.length) warnings.push(`전산에만 있는 학교(마스터에 행 없음, 반영 안 됨): ${sd.onlyNew.join(', ')}`);
  if (sd.onlyOld.length) warnings.push(`마스터에만 있는 학교(전산에 없음): ${sd.onlyOld.join(', ')}`);
  for (const [k, r] of nw.rows) {
    const o = old.rows.get(k);
    if (o && !sameValue(o[COL.CODE - 1], r[COL.CODE - 1])) warnings.push(`학교코드 불일치: ${k} (마스터 ${o[COL.CODE - 1]} / 전산 ${r[COL.CODE - 1]})`);
  }

  // 요약 시트 피벗의 '1차 회수일정' 필터를 보고 기준일로(그날 회수한 학교만 보이게). 그날 회수 학교가 없으면 (모두)
  const serial = Math.round((Date.UTC(date.getFullYear(), date.getMonth(), date.getDate()) - Date.UTC(1899, 11, 30)) / 86400000);
  const hasDay = [...nw.rows.values()].some((r) => r[11] === serial);
  const pivotFiltered = await setPivotPageDate(iwb.zip, '1차 회수일정', hasDay ? date : null);
  if (pivotFiltered && !hasDay) warnings.push(`보고 기준일(${ymd(date)})에 1차 회수한 학교가 없어 요약 피벗 필터를 (모두)로 두었습니다.`);

  // master update용: 전산 원본 값으로 교체
  const muLast = mu.lastRow(COL.NAME);
  srcBlock.forEach((x, i) => { for (let c = 1; c <= 46; c++) if (!sameValueStrict(mu.value(5 + i, c), x.data[c - 1])) mu.set(5 + i, c, x.data[c - 1]); });
  for (let r = 5 + srcBlock.length; r <= muLast; r++) mu.clearRow(r, 1, 46);

  const cons = (k) => String(old.rows.get(k)[COL.CONSORTIUM - 1] ?? '').trim();
  const increase = {};
  for (const ch of changes) if ([13, 19, 25].includes(ch.col) && ch.delta !== null) increase[cons(ch.school)] = (increase[cons(ch.school)] || 0) + ch.delta;
  const schools = new Set(changes.map((c) => c.school));
  const perSchool = schoolRows(changes, nw.rows, cons, { skipItems: ['담당센터'] });
  const qty = perSchool.filter((s) => s.round), etc = perSchool.filter((s) => !s.round);
  const cumNote = (s) => (s.delta && s.total.some((t, i) => t !== s.delta[i]) ? `차수 누적 ${s.total.join('/')}` : '');
  const sum = ITEMS.map((_, i) => qty.reduce((t, s) => t + s.delta[i], 0));
  // 전체 목록도 학교별로: 수량 변동 학교 먼저, 같은 학교 안에서는 열 순서
  const rank = new Map(perSchool.map((s, i) => [s.school, i]));
  const ordered = [...changes].sort((a, b) => (rank.get(a.school) ?? 1e9) - (rank.get(b.school) ?? 1e9) || a.school.localeCompare(b.school, 'ko') || a.col - b.col);
  const rows = [
    [`변경내역 (보고 기준일: ${ymd(date)}, 전산 파일: ${downloadName})`],
    ['변경 학교 수', schools.size],
    ['변경 셀 수', changes.length],
    ['TGS 총 회수 노트북 증가', increase.TGS || 0],
    ['ATEC 총 회수 노트북 증가', increase.ATEC || 0],
    ...warnings.map((w) => [`경고: ${w}`]),
    [],
    [`■ 1. 수량 변동 학교 ${qty.length}곳 (확인서 대조용 · 수량은 이번에 늘어난 수)`],
    ['학교명', '컨소시엄', '차수', '회수일', '대상수량', ...ITEMS, '참고'],
    ...qty.map((s) => [s.school, s.consortium, `${s.round}차`, s.date ? excelDateText(s.date) : '', s.target, ...s.delta, [cumNote(s), s.other].filter(Boolean).join(' / ')]),
    ...(qty.length ? [['합계', '', '', '', '', ...sum]] : [['(없음)']]),
    [],
    [`■ 2. 수량 외 변경 학교 ${etc.length}곳 (회수일정 등, 비고·담당센터는 옮기지 않음)`],
    ['학교명', '컨소시엄', '변경 내용'],
    ...(etc.length ? etc.map((s) => [s.school, s.consortium, s.other]) : [['(없음)']]),
    [],
    ['■ 3. 전체 변경 목록 (칸 단위 · 학교별, 수량 변동 학교 먼저)'],
    ['학교명', '컨소시엄', '항목', '이전 값', '새 값', '증감'],
    ...ordered.map((c) => [c.school, cons(c.school), c.item, show(c.col, c.before), show(c.col, c.after), c.delta]),
  ];
  const hdr3 = rows.length - ordered.length;
  const hdr2 = hdr3 - 3 - Math.max(etc.length, 1);
  const hdr1 = hdr2 - 3 - Math.max(qty.length, 0) - 1;
  const bold = [1, hdr1 - 1, hdr1, hdr2 - 1, hdr2, hdr3 - 1, hdr3];
  if (qty.length) bold.push(hdr1 + qty.length + 1);
  await iwb.putSheet(LOG_SHEET, rows, { boldRows: bold, filterRow: hdr3, widths: [26, 10, 26, 12, 10, 8, 8, 8, 8, 8, 50] });

  return {
    bytes: (await refreshCached(iwb), await iwb.save()), outName: outputName(internalName, date),
    changes: ordered.map((c) => ({ ...c, consortium: cons(c.school), before: show(c.col, c.before), after: show(c.col, c.after) })),
    perSchool: perSchool.map((s) => ({ ...s, date: s.date ? excelDateText(s.date) : '', note: cumNote(s) })),
    warnings, schoolCount: schools.size, increase,
  };
}

function sameValueStrict(a, b) {
  const n = (v) => (v === undefined || v === '' ? null : v);
  return n(a) === n(b);
}

const ymd = (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;

export async function stage2({ internal, report, reportName, date = new Date() }) {
  const iwb = await Workbook.load(internal), rwb = await Workbook.load(report);
  const is = await iwb.sheet('Master'), ws = await rwb.sheet('Master');
  const mism = headerMismatch(headersOf(ws, 4), headersOf(is, 4));
  if (mism.length) throw new Error('내부공유용과 보고용 Master의 열 배치가 다릅니다. 아무것도 바꾸지 않았습니다.\n' + mism.slice(0, 8).join('\n'));
  if (!iwb.hasSheet(LOG_SHEET)) throw new Error('내부공유용 파일에 변경내역 시트가 없습니다. 1단계 결과 파일을 넣어 주세요.');

  const src = toMap(is.readBlock(5), '내부공유용 Master'), cur = toMap(ws.readBlock(5), '보고용 Master');
  if (!rowCountOk(cur.rows.size, src.rows.size)) throw new Error(`내부공유용 학교 수(${src.rows.size})가 보고용(${cur.rows.size})보다 너무 적습니다.`);

  let written = 0; const schools = new Set();
  for (const [k, s] of src.rows) {
    if (!cur.idx.has(k)) continue;
    const row = cur.idx.get(k), c0 = cur.rows.get(k);
    for (const c of stage2Columns()) if (!sameValue(c0[c - 1], s[c - 1])) { ws.set(row, c, s[c - 1]); c0[c - 1] = s[c - 1]; written++; schools.add(k); }
    totalsFor(s).forEach((sum, i) => { const c = 30 + i; if (!sameValue(c0[c - 1], sum)) { c0[c - 1] = sum; written++; schools.add(k); } });
  }
  // AD~AH(총 회수)는 값 대신 1+2+3차 합계 수식으로(모든 학교 행)
  for (const [k, row] of cur.idx) {
    const c0 = cur.rows.get(k), sums = totalsFor(c0);
    for (let i = 0; i < 5; i++) { const c = 30 + i, f = totalFormula(c, row); if (ws.formula(row, c) !== f || c0[c - 1] !== sums[i]) { ws.setFormula(row, c, f, sums[i]); c0[c - 1] = sums[i]; } }
  }
  const sd = schoolDiff(cur.rows, src.rows), warnings = [];
  if (sd.onlyNew.length) warnings.push(`내부공유용에만 있는 학교(반영 안 됨): ${sd.onlyNew.join(', ')}`);
  if (sd.onlyOld.length) warnings.push(`보고용에만 있는 학교: ${sd.onlyOld.join(', ')}`);

  // 진척률(보고용 요약 피벗과 같은 기준: 담당 컨소시엄별 대상수량 F, 총 회수 노트북 AD)
  const num = (v) => (typeof v === 'number' ? v : 0);
  const agg = {};
  for (const r of cur.rows.values()) {
    const k = String(r[COL.CONSORTIUM - 1] ?? '').trim();
    agg[k] ??= { name: k, target: 0, schools: 0, collected: 0 };
    agg[k].target += num(r[5]); agg[k].schools += 1; agg[k].collected += num(r[29]);
  }
  const order = ['TGS', 'ATEC', ...Object.keys(agg).filter((k) => k !== 'TGS' && k !== 'ATEC')];
  const progress = order.filter((k) => agg[k]).map((k) => agg[k]);
  const total = progress.reduce((t, p) => ({ name: '합계', target: t.target + p.target, schools: t.schools + p.schools, collected: t.collected + p.collected }), { name: '합계', target: 0, schools: 0, collected: 0 });
  for (const p of [...progress, total]) { p.remain = p.target - p.collected; p.rate = p.target ? p.collected / p.target : 0; }
  let internalTotal = 0; for (const s of src.rows.values()) internalTotal += totalsFor(s)[0];

  // 요약 N2~: 수거율 저조 학교 표(회수 현황 G2:L6 표 서식을 그대로 씀)
  const low = lowRateSchools(cur.rows.values());
  if (rwb.hasSheet('요약')) await writeLowTable(await rwb.sheet('요약'), low);
  else warnings.push('보고용 파일에 요약 시트가 없어 수거율 저조 학교 표를 넣지 못했습니다.');

  await refreshCached(rwb);
  return { low, bytes: await rwb.save(), outName: outputName(reportName, date), written, schoolCount: schools.size, warnings, progress: [...progress, total], match: internalTotal === total.collected, internalTotal };
}

// 요약 시트 N2부터: 제목, 머리글, 학교별 행. 서식은 회수 현황 표(G2 제목, G3:L3 머리글, G4:L4 본문, G6:L6 마지막 줄)에서 가져옴
const LOW_COL = 14; // N
async function writeLowTable(y, list) {
  let end = 3; while (y.text(end + 1, LOW_COL) !== '') end++;   // 지난번 표(N열이 이어지는 데까지) 지우기
  for (let r = 2; r <= end; r++) for (let c = LOW_COL; c < LOW_COL + 6; c++) y.removeCell(r, c);
  // 학교명·컨소시엄은 글자 칸(G), 대상 수량은 숫자 칸(H), 제품 수거~진척률은 빨간 테두리 칸(J~L)
  const st = (r, cols) => cols.map((c) => y.style(r, c));
  const hdr = st(3, [7, 8, 8, 10, 11, 12]), body = st(4, [7, 7, 8, 10, 11, 12]), last = st(6, [7, 7, 8, 10, 11, 12]);
  const put = (r, c, v, s) => { y.set(r, c, v); y.setStyle(r, c, s); };
  put(2, LOW_COL, `■ 수거율 저조 학교 (${Math.round(LOW_RATE * 100)}% 미만, 특수학교 제외)`, y.style(2, 7));
  ['학교명', '컨소시엄', '대상 수량', '제품 수거', '잔여수량', '진척률'].forEach((h, i) => put(3, LOW_COL + i, h, hdr[i]));
  if (!list.length) { ['해당 학교 없음', null, null, null, null, null].forEach((v, i) => put(4, LOW_COL + i, v, last[i])); y.copyConditionalFormat('-', 'S4'); return; }
  list.forEach((x, n) => {
    const r = 4 + n, s = n === list.length - 1 ? last : body, P = `P${r}`, Q = `Q${r}`;
    [x.name, x.consortium, x.target, x.collected, null, null].forEach((v, i) => put(r, LOW_COL + i, v, s[i]));
    y.setFormula(r, LOW_COL + 4, `${P}-${Q}`, x.remain);
    y.setFormula(r, LOW_COL + 5, `${Q}/${P}`, x.rate);
  });
  y.setColWidth(LOW_COL, 22);
  // 진척률 데이터 막대도 회수 현황 표(L4:L6)와 같게
  y.copyConditionalFormat('L4:L6', `S4:S${3 + list.length}`);
}

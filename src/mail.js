// 교육청 보고 메일 본문(맑은 고딕 10pt)과 진척률 표 이미지(엑셀 보고용 요약 G3:L6 모양)
const pad = (n) => String(n).padStart(2, '0');
const ymd = (d) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;

export const rateText = (r) => `${Math.round(r * 100)}%`;
export const zipName = (d) => `수거확인서_${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}.zip`;

// 본문 줄 목록. '[표]' 자리에 표 이미지가 들어감, ''는 빈 줄
export function mailLines({ sender, date, note }) {
  const notes = String(note || '').split(/\r?\n/).map((s) => s.trimEnd()).filter((s) => s.trim());
  return [
    `안녕하세요. ${sender || '(소속·이름)'} 입니다.`, '',
    '주무관님!',
    `「2026학년도 고3 학생 노트북 양품화 사업」에 대한 학교 수거 회수진척률 Master 자료 송부 드립니다. (기준 : ${ymd(date)})`, '',
    '■ 회수 현황', '[표]', '',
    '※  특이사항 공유', ...notes, '',
    '감사합니다. 좋은 하루 되세요.',
  ];
}

const FONT = '"맑은 고딕", "Malgun Gothic", sans-serif';
const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

export function mailHtml(lines, img) {
  const p = (inner) => `<p style="margin:0;font-family:${esc(FONT)};font-size:10pt">${inner}</p>`;
  return `<div style="font-family:${esc(FONT)};font-size:10pt">` + lines.map((l) => {
    if (l === '[표]') return p(`<img src="${img.src}" width="${img.width}" height="${img.height}" alt="회수 현황">`);
    if (l === '') return p('&nbsp;');
    if (l.startsWith('■')) return p(`<b>${esc(l)}</b>`);
    return p(esc(l));
  }).join('') + '</div>';
}

// 진척률 표를 캔버스에 그림(엑셀 요약 시트와 같은 모양: 연한 남색 머리글, 회색 테두리, 진척률 데이터 막대, 수거~진척률 빨간 굵은 테두리)
export const TABLE = { colW: 92, rowH: 32, head: ['구분', '대상 수량', '대상 학교', '제품 수거', '잔여수량', '진척률'] };

export function drawTable(canvas, progress, scale = 1) {
  const { colW, rowH, head } = TABLE, m = 3;            // 여백(빨간 굵은 테두리가 잘리지 않게)
  const W = colW * 6, H = rowH * (progress.length + 1);
  canvas.width = (W + m * 2) * scale; canvas.height = (H + m * 2) * scale;
  const g = canvas.getContext('2d');
  g.scale(scale, scale); g.translate(m, m);
  g.fillStyle = '#fff'; g.fillRect(-m, -m, W + m * 2, H + m * 2);
  g.fillStyle = '#dce6f2'; g.fillRect(0, 0, W, rowH);
  g.textBaseline = 'middle';
  const num = (v) => (v ? v.toLocaleString('en-US') : '-');
  const cell = (text, c, r, align, bold) => {
    g.font = `${bold ? 'bold ' : ''}13.33px ${FONT}`; g.fillStyle = '#000';
    const y = r * rowH + rowH / 2 + 1;
    if (align === 'center') { g.textAlign = 'center'; g.fillText(text, c * colW + colW / 2, y); }
    else { g.textAlign = 'right'; g.fillText(text, (c + 1) * colW - 8, y); }
  };
  head.forEach((h, c) => cell(h, c, 0, 'center', true));
  progress.forEach((p, i) => {
    const r = i + 1;
    // 데이터 막대(0~100%, 왼쪽 진한 하늘색 → 오른쪽 흰색, 테두리 #638EC6)
    const x = 5 * colW + 2, y = r * rowH + 2, w = Math.max(0, Math.min(1, p.rate)) * (colW - 4), h = rowH - 4;
    if (w > 0) {
      const gr = g.createLinearGradient(x, 0, x + w, 0); gr.addColorStop(0, '#9ad9f5'); gr.addColorStop(1, '#ffffff');
      g.fillStyle = gr; g.fillRect(x, y, w, h);
      g.strokeStyle = '#638ec6'; g.lineWidth = 1; g.strokeRect(x + 0.5, y + 0.5, w - 1, h - 1);
    }
    cell(p.name, 0, r, 'center');
    cell(num(p.target), 1, r); cell(num(p.schools), 2, r); cell(num(p.collected), 3, r); cell(num(p.remain), 4, r);
    cell(rateText(p.rate), 5, r, 'center');
  });
  // 회색 격자
  g.strokeStyle = '#808080'; g.lineWidth = 1; g.beginPath();
  for (let c = 0; c <= 6; c++) { g.moveTo(c * colW + 0.5, 0); g.lineTo(c * colW + 0.5, H); }
  for (let r = 0; r <= progress.length + 1; r++) { g.moveTo(0, r * rowH + 0.5); g.lineTo(W, r * rowH + 0.5); }
  g.stroke();
  // 제품 수거~진척률 빨간 굵은 테두리
  g.strokeStyle = '#ff0000'; g.lineWidth = 2.5; g.strokeRect(3 * colW + 0.5, 0.5, colW * 3, H);
  return { width: W + m * 2, height: H + m * 2 };
}

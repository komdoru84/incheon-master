import { stage1, stage2 } from './src/pipeline.js';
import { previousWorkday } from './src/logic.js';

const $ = (s) => document.querySelector(s);
const files = { internal: null, download: null, report: null };
let result1 = null, result2 = null;

const pad = (n) => String(n).padStart(2, '0');
const base = previousWorkday(new Date());
$('#date').value = `${base.getFullYear()}-${pad(base.getMonth() + 1)}-${pad(base.getDate())}`;
const pickedDate = () => { const [y, m, d] = $('#date').value.split('-').map(Number); return y ? new Date(y, m - 1, d) : new Date(); };

// 파일 이름으로 칸 추측: TGS/교육청/보고 → 보고용, Master_YYYYMMDD → 전산, 나머지 → 내부공유용
function guessSlot(name) {
  if (/TGS|교육청|보고/i.test(name)) return 'report';
  if (/Master_20\d{6}\.xlsx$/i.test(name)) return 'download';
  return 'internal';
}

function setFile(slot, file) {
  if (!/\.xlsx$/i.test(file.name)) { showError(`'${file.name}'은 엑셀(.xlsx) 파일이 아닙니다.`); return; }
  files[slot] = file;
  const el = document.querySelector(`.slot[data-slot="${slot}"]`);
  el.classList.add('filled');
  el.querySelector('.slot-file').textContent = '✔ ' + file.name;
  if (slot !== 'report') { result1 = null; result2 = null; $('#out1').hidden = true; $('#out2').hidden = true; $('#confirmed').checked = false; }
  if (slot === 'report') { result2 = null; $('#out2').hidden = true; }
  refresh();
}

function refresh() {
  $('#run1').disabled = !(files.internal && files.download);
  $('#run2').disabled = !(result1 && files.report && $('#confirmed').checked);
}

for (const slot of document.querySelectorAll('.slot')) {
  const input = slot.querySelector('input');
  input.addEventListener('change', () => {
    const fs = [...input.files];
    if (fs.length === 1) setFile(slot.dataset.slot, fs[0]); else fs.forEach((f) => setFile(guessSlot(f.name), f));
    input.value = '';
  });
  slot.addEventListener('dragover', (e) => { e.preventDefault(); slot.classList.add('drag'); });
  slot.addEventListener('dragleave', () => slot.classList.remove('drag'));
  slot.addEventListener('drop', (e) => {
    e.preventDefault(); slot.classList.remove('drag');
    const fs = [...e.dataTransfer.files];
    if (fs.length === 1) setFile(slot.dataset.slot, fs[0]); else fs.forEach((f) => setFile(guessSlot(f.name), f));
  });
}
// 칸 밖에 떨어뜨려도 브라우저가 파일을 열지 않게
window.addEventListener('dragover', (e) => e.preventDefault());
window.addEventListener('drop', (e) => { e.preventDefault(); [...e.dataTransfer.files].forEach((f) => setFile(guessSlot(f.name), f)); });

function showError(msg) { const el = $('#error'); el.textContent = '⚠ ' + msg; el.hidden = false; el.scrollIntoView({ behavior: 'smooth', block: 'center' }); }
const clearError = () => { $('#error').hidden = true; };

function download(bytes, name) {
  const url = URL.createObjectURL(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
  const a = document.createElement('a'); a.href = url; a.download = name; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 10000);
}

const fmt = (v) => (v === null || v === undefined ? '' : typeof v === 'number' ? v.toLocaleString('ko-KR') : String(v));
const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

async function busy(btn, label, fn) {
  const old = btn.textContent; btn.disabled = true; btn.textContent = label;
  try { clearError(); await fn(); } catch (e) { console.error(e); showError(e.message || String(e)); } finally { btn.textContent = old; refresh(); }
}

function renderSchools() {
  const qty = result1.perSchool.filter((s) => s.round), etc = result1.perSchool.filter((s) => !s.round);
  const n = (v) => `<td class="n">${v === null || v === undefined ? '' : fmt(v)}</td>`;
  const sum = [0, 1, 2, 3, 4].map((i) => qty.reduce((t, s) => t + s.delta[i], 0));
  $('#qtyTitle').firstChild.textContent = `① 수량 변동 학교 ${qty.length}곳 `;
  $('#etcTitle').firstChild.textContent = `② 수량 외 변경 학교 ${etc.length}곳 `;
  $('#tblSchool tbody').innerHTML = qty.length
    ? qty.map((s) => `<tr><td>${esc(s.school)}</td><td>${esc(s.consortium)}</td><td>${s.round}차</td><td>${esc(s.date || '')}</td>${n(s.target)}`
      + s.delta.map(n).join('') + `<td class="other">${esc([s.note, s.other].filter(Boolean).join(' / '))}</td></tr>`).join('')
      + `<tr class="sum"><td>합계</td><td></td><td></td><td></td><td></td>${sum.map(n).join('')}<td></td></tr>`
    : '<tr><td colspan="11" class="hint">수량이 바뀐 학교가 없습니다.</td></tr>';
  $('#tblEtc tbody').innerHTML = etc.map((s) => `<tr><td>${esc(s.school)}</td><td>${esc(s.consortium)}</td><td class="other">${esc(s.other)}</td></tr>`).join('')
    || '<tr><td colspan="3" class="hint">없습니다.</td></tr>';
}

function renderChanges() {
  if (!result1) return;
  const hide = $('#hideCenter').checked;
  const rows = result1.changes.filter((c) => !(hide && c.item === '담당센터'));
  $('#count1').textContent = `${rows.length}건 표시 / 전체 ${result1.changes.length}건`;
  $('#tbl1 tbody').innerHTML = rows.map((c) => `<tr><td>${esc(c.school)}</td><td>${esc(c.consortium)}</td><td>${esc(c.item)}</td>`
    + `<td>${esc(fmt(c.before))}</td><td>${esc(fmt(c.after))}</td><td class="n ${c.delta > 0 ? 'up' : ''}">${c.delta === null ? '' : (c.delta > 0 ? '+' : '') + fmt(c.delta)}</td></tr>`).join('')
    || '<tr><td colspan="6" class="hint">바뀐 내용이 없습니다.</td></tr>';
}

$('#run1').addEventListener('click', () => busy($('#run1'), '처리 중…', async () => {
  const r = await stage1({
    internal: await files.internal.arrayBuffer(), internalName: files.internal.name,
    download: await files.download.arrayBuffer(), downloadName: files.download.name, date: pickedDate(),
  });
  result1 = r; result2 = null; $('#out2').hidden = true; $('#confirmed').checked = false;
  $('#sum1').innerHTML = `<span>변경 학교 <b>${r.schoolCount}</b>곳</span><span>변경 칸 <b>${r.changes.length}</b>개</span>`
    + `<span>TGS 회수 노트북 <b>+${fmt(r.increase.TGS || 0)}</b></span><span>ATEC 회수 노트북 <b>+${fmt(r.increase.ATEC || 0)}</b></span>`;
  $('#warn1').hidden = !r.warnings.length; $('#warn1').textContent = r.warnings.map((w) => '⚠ ' + w).join('\n');
  $('#name1').textContent = r.outName;
  renderSchools();
  renderChanges();
  $('#out1').hidden = false;
  download(r.bytes, r.outName);
}));

$('#hideCenter').addEventListener('change', renderChanges);
$('#confirmed').addEventListener('change', refresh);
$('#dl1').addEventListener('click', () => result1 && download(result1.bytes, result1.outName));

$('#run2').addEventListener('click', () => busy($('#run2'), '처리 중…', async () => {
  const r = await stage2({ internal: result1.bytes, report: await files.report.arrayBuffer(), reportName: files.report.name, date: pickedDate() });
  result2 = r;
  $('#warn2').hidden = !r.warnings.length; $('#warn2').textContent = r.warnings.map((w) => '⚠ ' + w).join('\n');
  $('#tbl2 tbody').innerHTML = r.progress.map((p) => `<tr><td>${esc(p.name)}</td><td>${fmt(p.target)}</td><td>${fmt(p.schools)}</td><td>${fmt(p.collected)}</td><td>${fmt(p.remain)}</td><td>${Math.round(p.rate * 100)}%</td></tr>`).join('');
  const m = $('#match2');
  m.className = 'check ' + (r.match ? 'ok' : 'bad');
  m.textContent = r.match ? `✔ 내부공유용 총 회수(${fmt(r.internalTotal)})와 일치 · 변경 학교 ${r.schoolCount}곳, 변경 칸 ${r.written}개`
    : `✖ 내부공유용 총 회수(${fmt(r.internalTotal)})와 다릅니다. 파일을 확인해 주세요.`;
  $('#name2').textContent = r.outName;
  $('#out2').hidden = false;
  download(r.bytes, r.outName);
}));

$('#dl2').addEventListener('click', () => result2 && download(result2.bytes, result2.outName));
$('#copy2').addEventListener('click', async () => {
  if (!result2) return;
  const lines = [['구분', '대상 수량', '대상 학교', '제품 수거', '잔여 수량', '진척률'].join('\t'),
    ...result2.progress.map((p) => [p.name, fmt(p.target), p.schools, fmt(p.collected), fmt(p.remain), Math.round(p.rate * 100) + '%'].join('\t'))];
  try { await navigator.clipboard.writeText(lines.join('\n')); $('#copy2').textContent = '✔ 복사됨'; setTimeout(() => { $('#copy2').textContent = '📋 진척률 표 복사'; }, 1500); }
  catch { showError('복사하지 못했습니다. 표를 직접 드래그해서 복사해 주세요.'); }
});

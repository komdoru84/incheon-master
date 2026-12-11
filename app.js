import { stage1, stage2 } from './src/pipeline.js';
import { previousWorkday, guessSlot } from './src/logic.js';
import { mailLines, mailHtml, drawTable, zipName } from './src/mail.js';
import { folderSupported, folderReady, writeToFolder, loadFolder, rememberFolder, pickFolder } from './src/folder.js';

const $ = (s) => document.querySelector(s);
const files = { internal: null, download: null, report: null };
let result1 = null, result2 = null;

const pad = (n) => String(n).padStart(2, '0');
const base = previousWorkday(new Date());
$('#date').value = `${base.getFullYear()}-${pad(base.getMonth() + 1)}-${pad(base.getDate())}`;
const pickedDate = () => { const [y, m, d] = $('#date').value.split('-').map(Number); return y ? new Date(y, m - 1, d) : new Date(); };

function setFile(slot, file) {
  if (!/\.xlsx$/i.test(file.name)) { showError(`'${file.name}'은 엑셀(.xlsx) 파일이 아닙니다.`); return; }
  files[slot] = file;
  const el = document.querySelector(`.slot[data-slot="${slot}"]`);
  el.classList.add('filled');
  el.querySelector('.slot-file').textContent = '✔ ' + file.name;
  if (slot !== 'report') { result1 = null; result2 = null; $('#out1').hidden = true; $('#out2').hidden = true; $('#step4').hidden = true; $('#confirmed').checked = false; }
  if (slot === 'report') { result2 = null; $('#out2').hidden = true; $('#step4').hidden = true; }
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
    e.preventDefault(); e.stopPropagation(); slot.classList.remove('drag');   // 칸에 놓은 파일이 창 전체 드롭으로 한 번 더 들어가지 않게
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
  const rows = result1.changes;
  $('#count1').textContent = `${rows.length}건`;
  $('#tbl1 tbody').innerHTML = rows.map((c) => `<tr><td>${esc(c.school)}</td><td>${esc(c.consortium)}</td><td>${esc(c.item)}</td>`
    + `<td>${esc(fmt(c.before))}</td><td>${esc(fmt(c.after))}</td><td class="n ${c.delta > 0 ? 'up' : ''}">${c.delta === null ? '' : (c.delta > 0 ? '+' : '') + fmt(c.delta)}</td></tr>`).join('')
    || '<tr><td colspan="6" class="hint">바뀐 내용이 없습니다.</td></tr>';
}

// 1단계 결과를 바로 저장할 폴더(구글 드라이브 폴더 등) — 크롬·엣지에서만
let saveDir = null;
function showFolder() {
  $('#folderName').textContent = saveDir ? saveDir.name : '지정 안 됨 (내려받기 폴더로 저장)';
  $('#pickFolder').textContent = saveDir ? '바꾸기' : '폴더 지정';
  $('#clearFolder').hidden = !saveDir;
}
if (folderSupported()) {
  $('#folderRow').hidden = false;
  loadFolder().then((d) => { saveDir = d; showFolder(); });
  $('#pickFolder').addEventListener('click', async () => {
    try { saveDir = await pickFolder(); await rememberFolder(saveDir); showFolder(); }
    catch (e) { if (e.name !== 'AbortError') showError('폴더를 지정하지 못했습니다: ' + (e.message || e)); }
  });
  $('#clearFolder').addEventListener('click', async () => { saveDir = null; await rememberFolder(null); showFolder(); });
}

$('#run1').addEventListener('click', () => busy($('#run1'), '처리 중…', async () => {
  const dir = saveDir && await folderReady(saveDir).catch(() => false) ? saveDir : null;   // 버튼 누른 직후에 물어야 허락 창이 뜸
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
  download(r.bytes, r.outName);   // PC 다운로드 폴더에는 늘 받고, 저장 폴더를 지정했으면 거기에도 저장
  const saved = $('#saved1');
  saved.hidden = !saveDir;
  if (!saveDir) return;
  saved.className = 'check bad';
  if (!dir) { saved.textContent = `✖ '${saveDir.name}' 폴더 사용을 허락하지 않아 PC 다운로드로만 받았습니다`; return; }
  try {
    await writeToFolder(dir, r.bytes, r.outName);
    saved.className = 'check ok'; saved.textContent = `✔ PC 다운로드와 '${dir.name}' 폴더에 저장했습니다 — 구글 드라이브 앱이 곧 올립니다`;
  } catch (e) { console.error(e); saved.textContent = `✖ '${dir.name}' 폴더에 저장하지 못해 PC 다운로드로만 받았습니다 (${e.message || e})`; }
}));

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
  showMail();
}));

$('#dl2').addEventListener('click', () => result2 && download(result2.bytes, result2.outName));
// 4) 보고 메일 본문(맑은 고딕 10pt + 진척률 표 이미지)과 첨부 파일
const store = {
  get: (k) => { try { return localStorage.getItem(k) || ''; } catch { return ''; } },
  set: (k, v) => { try { localStorage.setItem(k, v); } catch { /* 저장 못 해도 동작에는 지장 없음 */ } },
};
$('#sender').value = store.get('mailSender');
let mailImg = null;
const scans = new Map();

const lines = () => mailLines({ sender: $('#sender').value.trim(), date: pickedDate(), note: $('#note').value });
function renderMail() {
  if (!result2) return;
  $('#mailPreview').innerHTML = mailHtml(lines(), mailImg);
  $('#zipName').textContent = zipName(pickedDate());
}
function showMail() {
  const c = document.createElement('canvas'), size = drawTable(c, result2.progress, 2);   // 2배로 그리고 원래 크기로 표시(선명하게)
  mailImg = { src: c.toDataURL('image/png'), width: size.width, height: size.height };
  $('#repName').textContent = result2.outName;
  renderMail();
  $('#step4').hidden = false;
  $('#step4').scrollIntoView({ behavior: 'smooth', block: 'start' });
}
$('#sender').addEventListener('input', () => { store.set('mailSender', $('#sender').value.trim()); renderMail(); });
$('#note').addEventListener('input', renderMail);
$('#date').addEventListener('change', renderMail);

const flash = (btn, text) => { const old = btn.textContent; btn.textContent = text; setTimeout(() => { btn.textContent = old; }, 2000); };
const tablePng = () => new Promise((ok) => { const c = document.createElement('canvas'); drawTable(c, result2.progress, 1); c.toBlob(ok, 'image/png'); });
function saveBlob(blob, name) {
  const url = URL.createObjectURL(blob), a = document.createElement('a');
  a.href = url; a.download = name; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 10000);
}

$('#copyMail').addEventListener('click', async () => {
  if (!result2) return;
  const html = $('#mailPreview').innerHTML, text = lines().map((l) => (l === '[표]' ? '(회수 현황 표)' : l)).join('\n');
  try {
    await navigator.clipboard.write([new ClipboardItem({ 'text/html': new Blob([html], { type: 'text/html' }), 'text/plain': new Blob([text], { type: 'text/plain' }) })]);
    flash($('#copyMail'), '✔ 복사됨 — 메일 본문에 Ctrl+V');
  } catch { showError('복사하지 못했습니다. 미리보기를 드래그해서 복사해 주세요.'); }
});
$('#copyImg').addEventListener('click', async () => {
  if (!result2) return;
  try { await navigator.clipboard.write([new ClipboardItem({ 'image/png': tablePng() })]); flash($('#copyImg'), '✔ 표 이미지 복사됨'); }
  catch { showError('이미지를 복사하지 못했습니다. [표 이미지 저장]으로 내려받아 넣어 주세요.'); }
});
$('#saveImg').addEventListener('click', async () => {
  if (!result2) return;
  const d = pickedDate();
  saveBlob(await tablePng(), `회수현황_${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}.png`);
});
$('#dl3').addEventListener('click', () => result2 && download(result2.bytes, result2.outName));

// 수거확인서 스캔본을 zip 하나로(메일 첨부용)
function addScans(list) {
  for (const f of list) if (/\.(pdf|jpe?g|png)$/i.test(f.name)) scans.set(f.name, f);
  $('#scanList').textContent = scans.size ? [...scans.keys()].join(', ') : '';
  $('#scanCount').textContent = scans.size ? `${scans.size}개` : '비어 있음';
  $('#scanDrop').classList.toggle('filled', scans.size > 0);
  $('#makeZip').disabled = !scans.size;
}
const scanInput = $('#scanDrop input');
scanInput.addEventListener('change', () => { addScans([...scanInput.files]); scanInput.value = ''; });
$('#scanDrop').addEventListener('dragover', (e) => { e.preventDefault(); $('#scanDrop').classList.add('drag'); });
$('#scanDrop').addEventListener('dragleave', () => $('#scanDrop').classList.remove('drag'));
$('#scanDrop').addEventListener('drop', (e) => { e.preventDefault(); e.stopPropagation(); $('#scanDrop').classList.remove('drag'); addScans([...e.dataTransfer.files]); });
$('#clearScans').addEventListener('click', () => { scans.clear(); addScans([]); });
$('#makeZip').addEventListener('click', () => busy($('#makeZip'), '묶는 중…', async () => {
  const zip = new window.JSZip();
  for (const [name, f] of scans) zip.file(name, await f.arrayBuffer());
  saveBlob(await zip.generateAsync({ type: 'blob' }), zipName(pickedDate()));
}).then(() => addScans([])));   // busy가 끈 버튼을 다시 켬

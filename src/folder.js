// 결과 파일을 지정한 폴더(예: 구글 드라이브 데스크톱 앱의 H:\내 드라이브\양품화 수거확인서)에 바로 저장.
// 크롬·엣지의 폴더 접근 기능(showDirectoryPicker)을 쓰고, 고른 폴더는 이 PC 브라우저(IndexedDB)에 기억한다.

export const folderSupported = () => typeof window !== 'undefined' && 'showDirectoryPicker' in window;

// 허락이 풀렸으면(브라우저를 다시 켠 뒤 등) 한 번 더 묻는다. 버튼을 누른 직후에 불러야 창이 뜬다.
export async function folderReady(dir) {
  if (!dir) return false;
  const opt = { mode: 'readwrite' };
  if (await dir.queryPermission(opt) === 'granted') return true;
  return (await dir.requestPermission(opt)) === 'granted';
}

// 같은 이름이 있으면 덮어쓴다(같은 날 다시 실행한 결과).
export async function writeToFolder(dir, bytes, name) {
  const w = await (await dir.getFileHandle(name, { create: true })).createWritable();
  await w.write(bytes);
  await w.close();
}

// ── 고른 폴더 기억하기 (IndexedDB · 실패해도 동작에는 지장 없음)
const DB = 'incheon-master', STORE = 'kv', KEY = 'saveFolder';
function db() {
  return new Promise((ok, no) => {
    const r = indexedDB.open(DB, 1);
    r.onupgradeneeded = () => r.result.createObjectStore(STORE);
    r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error);
  });
}
async function kv(mode, fn) {
  const d = await db();
  return new Promise((ok, no) => {
    const t = d.transaction(STORE, mode), req = fn(t.objectStore(STORE));
    t.oncomplete = () => ok(req.result); t.onerror = () => no(t.error);
  });
}
export async function loadFolder() { try { return (await kv('readonly', (s) => s.get(KEY))) || null; } catch { return null; } }
export async function rememberFolder(dir) { try { await kv('readwrite', (s) => dir ? s.put(dir, KEY) : s.delete(KEY)); } catch { /* 기억 못 해도 이번엔 동작 */ } }

export async function pickFolder() {
  return window.showDirectoryPicker({ id: 'incheon-master-save', mode: 'readwrite' });
}

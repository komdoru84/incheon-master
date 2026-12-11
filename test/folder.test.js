import { test } from 'node:test';
import assert from 'node:assert/strict';
import { writeToFolder, folderReady } from '../src/folder.js';

// 브라우저의 폴더 핸들(FileSystemDirectoryHandle)을 흉내 낸 가짜
function fakeDir(perm = 'granted', afterRequest = perm) {
  const files = {};
  return {
    name: '양품화 수거확인서', files, requested: 0,
    async queryPermission() { return perm; },
    async requestPermission() { this.requested++; perm = afterRequest; return perm; },
    async getFileHandle(name, opt) {
      assert.deepEqual(opt, { create: true });
      return { async createWritable() { const chunks = []; return { async write(b) { chunks.push(b); }, async close() { files[name] = chunks; } }; } };
    },
  };
}

test('writeToFolder: 폴더에 같은 이름으로 내용을 씀', async () => {
  const d = fakeDir();
  const bytes = new Uint8Array([1, 2, 3]);
  await writeToFolder(d, bytes, 'Master v3.9_261211.xlsx');
  assert.deepEqual(d.files['Master v3.9_261211.xlsx'], [bytes]);
});

test('folderReady: 허락돼 있으면 묻지 않고 true', async () => {
  const d = fakeDir('granted');
  assert.equal(await folderReady(d), true);
  assert.equal(d.requested, 0);
});

test('folderReady: 허락이 풀렸으면 다시 묻고, 거절하면 false', async () => {
  const ok = fakeDir('prompt', 'granted');
  assert.equal(await folderReady(ok), true);
  assert.equal(ok.requested, 1);
  const no = fakeDir('prompt', 'denied');
  assert.equal(await folderReady(no), false);
  assert.equal(await folderReady(null), false);
});

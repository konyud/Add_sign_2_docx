import test from 'node:test';
import assert from 'node:assert/strict';
import { reserveUniqueFilePath, siblingOutputFolderName, writeFileToDirectory } from '../src/output.js';

function fakeDirectory() {
  const directories = new Map();
  const files = new Map();
  return {
    directories,
    files,
    async getDirectoryHandle(name, options = {}) {
      if (!directories.has(name)) {
        if (!options.create) throw Object.assign(new Error('Not found'), { name: 'NotFoundError' });
        directories.set(name, fakeDirectory());
      }
      return directories.get(name);
    },
    async getFileHandle(name, options = {}) {
      if (!files.has(name)) {
        if (!options.create) throw Object.assign(new Error('Not found'), { name: 'NotFoundError' });
        files.set(name, { bytes: null });
      }
      const entry = files.get(name);
      return {
        async createWritable() {
          let pendingBytes;
          return {
            async write(bytes) {
              pendingBytes = bytes instanceof Uint8Array ? bytes.slice() : new Uint8Array(bytes);
            },
            async close() {
              entry.bytes = pendingBytes;
            },
            async abort() {
              pendingBytes = null;
            },
          };
        },
      };
    },
  };
}

test('names the direct output folder as a safe sibling of the source folder', () => {
  assert.equal(siblingOutputFolderName('Документы'), 'Документы_доб');
  assert.equal(siblingOutputFolderName('Client: Contracts.'), 'Client_ Contracts_доб');
});

test('reserves case-insensitive unique paths for direct folder output', () => {
  const paths = new Set();
  assert.equal(reserveUniqueFilePath(paths, 'Reports/Letter.DOCX', 'DOCX'), 'Reports/Letter.DOCX');
  assert.equal(reserveUniqueFilePath(paths, 'reports/letter.docx', 'DOCX'), 'reports/letter (DOCX).docx');
  assert.equal(reserveUniqueFilePath(paths, 'reports/letter.docx', 'DOCX'), 'reports/letter (DOCX 2).docx');
});

test('writes output bytes into a nested directory without creating an archive', async () => {
  const root = fakeDirectory();
  const bytes = new Uint8Array([0, 7, 128, 255]);
  await writeFileToDirectory(root, 'Contracts/2026/signed.docx', bytes);
  assert.deepEqual(root.directories.get('Contracts').directories.get('2026').files.get('signed.docx').bytes, bytes);
});

test('rejects absolute or parent-traversal paths when saving directly', async () => {
  const root = fakeDirectory();
  await assert.rejects(writeFileToDirectory(root, '../outside.docx', new Uint8Array()), /результата/i);
  await assert.rejects(writeFileToDirectory(root, 'C:\\outside.docx', new Uint8Array()), /результата/i);
  assert.equal(root.directories.size, 0);
});

import test from 'node:test';
import assert from 'node:assert/strict';
import { copyFilesToDirectory, reserveUniqueFilePath, reserveUniqueFilePathInDirectory, writeFileToDirectory } from '../src/output.js';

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
              pendingBytes = bytes instanceof Blob
                ? new Uint8Array(await bytes.arrayBuffer())
                : bytes instanceof Uint8Array ? bytes.slice() : new Uint8Array(bytes);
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

test('reserves case-insensitive unique paths for direct folder output', () => {
  const paths = new Set();
  assert.equal(reserveUniqueFilePath(paths, 'Reports/Letter.DOCX', 'DOCX'), 'Reports/Letter.DOCX');
  assert.equal(reserveUniqueFilePath(paths, 'reports/letter.docx', 'DOCX'), 'reports/letter (DOCX).docx');
  assert.equal(reserveUniqueFilePath(paths, 'reports/letter.docx', 'DOCX'), 'reports/letter (DOCX 2).docx');
});

test('avoids overwriting files already present in the chosen output folder', async () => {
  const root = fakeDirectory();
  const existingBytes = new Uint8Array([1, 2, 3]);
  await writeFileToDirectory(root, 'Reports/letter.docx', existingBytes);
  await writeFileToDirectory(root, 'Reports/letter (DOCX).docx', existingBytes);

  const paths = new Set();
  assert.equal(
    await reserveUniqueFilePathInDirectory(root, paths, 'Reports/letter.docx', 'DOCX'),
    'Reports/letter (DOCX 2).docx',
  );
  assert.equal(
    await reserveUniqueFilePathInDirectory(root, paths, 'Reports/letter.docx', 'DOCX'),
    'Reports/letter (DOCX 3).docx',
  );
  await writeFileToDirectory(root, 'Slides/Deck (PowerPoint).pdf', existingBytes);
  assert.equal(
    await reserveUniqueFilePathInDirectory(root, paths, 'Slides/Deck (PowerPoint).pdf', 'PowerPoint'),
    'Slides/Deck (PowerPoint 2).pdf',
  );
  assert.deepEqual(root.directories.get('Reports').files.get('letter.docx').bytes, existingBytes);
});

test('writes output bytes into a nested directory without creating an archive', async () => {
  const root = fakeDirectory();
  const bytes = new Uint8Array([0, 7, 128, 255]);
  await writeFileToDirectory(root, 'Contracts/2026/signed.docx', bytes);
  assert.deepEqual(root.directories.get('Contracts').directories.get('2026').files.get('signed.docx').bytes, bytes);
});

test('copies failed source files into nested folders and avoids overwriting a destination collision', async () => {
  const root = fakeDirectory();
  const existingBytes = new Uint8Array([1, 1, 1]);
  const firstBytes = new Uint8Array([2, 3, 4]);
  const secondBytes = new Uint8Array([5, 6, 7]);
  await writeFileToDirectory(root, 'Scans/2026/letter.docx', existingBytes);
  const sources = [
    { file: new Blob([firstBytes]), path: 'Scans/2026/letter.docx' },
    { file: new Blob([secondBytes]), path: 'Slides/Q4/summary.odp' },
  ];
  const result = await copyFilesToDirectory(root, sources);

  assert.equal(result.copied.length, 2);
  assert.deepEqual(result.failed, []);
  assert.deepEqual(result.copied.map(({ outputPath }) => outputPath), [
    'Scans/2026/letter (копия).docx',
    'Slides/Q4/summary.odp',
  ]);
  assert.deepEqual(root.directories.get('Scans').directories.get('2026').files.get('letter.docx').bytes, existingBytes);
  assert.deepEqual(root.directories.get('Scans').directories.get('2026').files.get('letter (копия).docx').bytes, firstBytes);
  assert.deepEqual(root.directories.get('Slides').directories.get('Q4').files.get('summary.odp').bytes, secondBytes);
});

test('rejects absolute or parent-traversal paths when saving directly', async () => {
  const root = fakeDirectory();
  await assert.rejects(writeFileToDirectory(root, '../outside.docx', new Uint8Array()), /результата/i);
  await assert.rejects(writeFileToDirectory(root, 'C:\\outside.docx', new Uint8Array()), /результата/i);
  assert.equal(root.directories.size, 0);
});

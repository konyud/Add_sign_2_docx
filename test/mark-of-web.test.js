import test from 'node:test';
import assert from 'node:assert/strict';
import { isSameOriginLocalRequest, normalizeOfficeFileManifest } from '../vite.config.js';

const exampleFiles = [
  { path: 'Letters/Contract.DOCX', size: 1024, lastModified: 1700000000000 },
  { path: 'letters/contract.docx', size: 1024, lastModified: 1700000000000 },
  { path: 'Slides/Brief.PPTX', size: 2048, lastModified: 1700000001000 },
];

test('normalizes and deduplicates selected Office paths for the local unblock helper', () => {
  const manifest = normalizeOfficeFileManifest({
    rootName: 'Source folder',
    rootPath: 'D:\\Work\\Source folder',
    files: exampleFiles,
  });

  assert.deepEqual(manifest, {
    rootName: 'Source folder',
    rootPath: 'D:\\Work\\Source folder',
    files: [
      { path: 'Letters/Contract.DOCX', size: 1024, lastModified: 1700000000000 },
      { path: 'Slides/Brief.PPTX', size: 2048, lastModified: 1700000001000 },
    ],
  });
});

test('allows a manifest without a path for browser fallback folder selection', () => {
  const manifest = normalizeOfficeFileManifest({
    rootName: 'Source',
    files: [{ path: 'Docs/File.docx', size: 20, lastModified: 0 }],
  });
  assert.equal(manifest.rootPath, '');
});

test('rejects unsafe, ADS, and unsupported paths before invoking the unblock helper', () => {
  const base = { rootName: 'Source', files: [{ path: 'Docs/File.docx', size: 20, lastModified: 0 }] };
  for (const unsafePath of ['../escape.docx', 'C:/outside.docx', 'Docs/File.docx:Zone.Identifier', '/absolute.docx', 'Docs//File.docx']) {
    assert.throws(() => normalizeOfficeFileManifest({ ...base, files: [{ ...base.files[0], path: unsafePath }] }), /путь/i, unsafePath);
  }
  assert.throws(() => normalizeOfficeFileManifest({ ...base, files: [{ ...base.files[0], path: 'Docs/File.xlsx' }] }), /тип файла/i);
  for (const rootPath of ['relative/folder', 'C:relative', '\\\\?\\C:\\Device', 'C:\\unsafe\npath']) {
    assert.throws(() => normalizeOfficeFileManifest({ ...base, rootPath }), /путь к выбранной папке/i, rootPath);
  }
});

test('requires a valid selected folder name and file metadata', () => {
  assert.throws(() => normalizeOfficeFileManifest({ rootName: '../bad', files: [{ path: 'File.docx', size: 1, lastModified: 0 }] }), /папку/i);
  assert.throws(() => normalizeOfficeFileManifest({ rootName: 'Source', files: [{ path: 'File.docx', size: -1, lastModified: 0 }] }), /размер/i);
  assert.throws(() => normalizeOfficeFileManifest({ rootName: 'Source', files: [{ path: 'File.docx', size: 1, lastModified: -1 }] }), /дату/i);
});

test('limits the destructive helper endpoint to same-origin loopback requests', () => {
  assert.equal(isSameOriginLocalRequest({ headers: { origin: 'http://127.0.0.1:5173', host: '127.0.0.1:5173' } }), true);
  assert.equal(isSameOriginLocalRequest({ headers: { origin: 'http://localhost:5173', host: 'localhost:5173' } }), true);
  assert.equal(isSameOriginLocalRequest({ headers: { origin: 'https://example.com', host: 'example.com' } }), false);
  assert.equal(isSameOriginLocalRequest({ headers: { origin: 'http://127.0.0.1:5173', host: 'localhost:5173' } }), false);
  assert.equal(isSameOriginLocalRequest({ headers: { host: '127.0.0.1:5173' } }), false);
});

import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, mkdir, readFile, rm, symlink } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import {
  createOutputDirectoryRecord,
  readOutputFile,
  reserveOutputPath,
  writeOutputFile,
} from '../desktop/output-directory.mjs';

test('reserves unique output paths and reads and writes only within the selected directory', async () => {
  const tempRoot = await mkdtemp(path.join(os.tmpdir(), 'docx-sign-output-'));
  const root = path.join(tempRoot, 'results');
  await mkdir(root);

  try {
    const directory = await createOutputDirectoryRecord(root);
    const first = await reserveOutputPath(directory, 'Nested/report.pdf', 'PDF');
    const second = await reserveOutputPath(directory, 'Nested/report.pdf', 'PDF');
    const third = await reserveOutputPath(directory, 'Nested/report (PDF).pdf', 'PDF');

    assert.equal(first, 'Nested/report.pdf');
    assert.equal(second, 'Nested/report (PDF).pdf');
    assert.equal(third, 'Nested/report (PDF 2).pdf');
    await writeOutputFile(directory, first, new TextEncoder().encode('PDF bytes'));
    assert.equal(Buffer.from(await readOutputFile(directory, first)).toString(), 'PDF bytes');
    assert.equal(await readFile(path.join(root, first), 'utf8'), 'PDF bytes');
    await assert.rejects(writeOutputFile(directory, '../outside.txt', new Uint8Array()), /безопасным относительным путём/);
    await assert.rejects(readOutputFile(directory, 'C:/outside.txt'), /безопасным относительным путём/);
  } finally {
    await rm(tempRoot, { recursive: true, force: true });
  }
});

test('rejects output paths that traverse a symlink outside the selected directory', { skip: process.platform === 'win32' }, async () => {
  const tempRoot = await mkdtemp(path.join(os.tmpdir(), 'docx-sign-output-link-'));
  const root = path.join(tempRoot, 'results');
  const outside = path.join(tempRoot, 'outside');
  await Promise.all([mkdir(root), mkdir(outside)]);

  try {
    await symlink(outside, path.join(root, 'linked'), 'dir');
    const directory = await createOutputDirectoryRecord(root);
    await assert.rejects(reserveOutputPath(directory, 'linked/escape.txt', 'копия'), /выходит за пределы выбранной папки/);
    await assert.rejects(writeOutputFile(directory, 'linked/escape.txt', new Uint8Array()), /выходит за пределы выбранной папки/);
  } finally {
    await rm(tempRoot, { recursive: true, force: true });
  }
});

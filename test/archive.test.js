import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { createArchiveStream } from '../src/archive.js';

test('streams a valid ZIP and reports progress from data chunk metadata', async () => {
  const zip = new JSZip();
  zip.file('folder/result.txt', 'Conditional image selection completed.');
  const progress = [];
  const { stream, promise } = createArchiveStream(zip, (metadata) => progress.push(metadata.percent));

  assert.ok(stream);
  const archive = await promise;
  assert.ok(archive instanceof Blob);
  assert.ok(archive.size > 0);
  assert.ok(progress.length > 0);
  assert.ok(progress.at(-1) >= 99);

  const parsed = await JSZip.loadAsync(await archive.arrayBuffer());
  assert.equal(await parsed.file('folder/result.txt').async('string'), 'Conditional image selection completed.');
});

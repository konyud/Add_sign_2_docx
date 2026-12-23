import test from 'node:test';
import assert from 'node:assert/strict';
import { isCompletePdf, chunkPdfJobs, MAX_PDF_BATCH_BYTES, MAX_PDF_BATCH_FILES } from '../src/pdf-batch.js';

function jobs(sizes) {
  return sizes.map((size, index) => ({ index, bytes: new Uint8Array(size) }));
}

test('groups PDF jobs by file count and byte budget', () => {
  const source = jobs([4, 4, 4, 4, 4]);
  const batches = chunkPdfJobs(source, 3, 9);
  assert.deepEqual(batches.map((batch) => batch.map(({ index }) => index)), [[0, 1], [2, 3], [4]]);
  assert.equal(batches.flat().length, source.length);
});

test('keeps a single oversized file in its own batch', () => {
  const batches = chunkPdfJobs(jobs([5, 12, 3]), 8, 10);
  assert.deepEqual(batches.map((batch) => batch.map(({ index }) => index)), [[0], [1], [2]]);
});

test('uses a bounded default batch size for LibreOffice invocations', () => {
  assert.equal(MAX_PDF_BATCH_FILES, 8);
  assert.equal(MAX_PDF_BATCH_BYTES, 80 * 1024 * 1024);
  assert.equal(chunkPdfJobs(jobs(Array(18).fill(1))).map((batch) => batch.length).join(','), '8,8,2');
});

test('recognises a truncated or foreign file instead of a PDF', () => {
  const pdf = Buffer.from(`%PDF-1.7\n${'x'.repeat(5000)}\n%%EOF\n`);
  assert.equal(isCompletePdf(pdf), true);
  assert.equal(isCompletePdf(pdf.subarray(0, 3000)), false);
  assert.equal(isCompletePdf(Buffer.alloc(5000)), false);
  assert.equal(isCompletePdf(null), false);
});

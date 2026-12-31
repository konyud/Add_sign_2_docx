import test from 'node:test';
import assert from 'node:assert/strict';
import { degrees, PDFDocument } from 'pdf-lib';
import { inspectPdfImages, movePdfImages } from '../src/pdf-image-editor.js';

const PNG_1PX = Uint8Array.from(Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/g0cAAAAASUVORK5CYII=',
  'base64',
));

async function makePdf() {
  const document = await PDFDocument.create();
  const page = document.addPage([600, 800]);
  const image = await document.embedPng(PNG_1PX);
  page.drawImage(image, { x: 50, y: 60, width: 100, height: 40 });
  page.drawImage(image, { x: 220, y: 260, width: 30, height: 18 });
  return document.save({ useObjectStreams: false });
}

test('finds direct image XObjects and their page coordinates', async () => {
  const images = await inspectPdfImages(await makePdf());
  assert.equal(images.length, 2);
  assert.deepEqual(images.map((image) => image.bounds), [
    { x0: 50, y0: 60, x1: 150, y1: 100 },
    { x0: 220, y0: 260, x1: 250, y1: 278 },
  ]);
  assert.equal(images[0].pageIndex, 0);
  assert.notEqual(images[0].resourceName, images[1].resourceName);
  assert.deepEqual(images.map((image) => image.occurrence), [0, 0]);
});

test('moves only the selected image operation while preserving other page content', async () => {
  const original = await makePdf();
  const images = await inspectPdfImages(original);
  const moved = await movePdfImages(original, [
    { image: images[0], deltaX: 15, deltaY: -10 },
  ]);
  const after = await inspectPdfImages(moved);

  assert.deepEqual(after[0].bounds, { x0: 65, y0: 50, x1: 165, y1: 90 });
  assert.deepEqual(after[1].bounds, images[1].bounds);
});

test('moves an image through an existing scaled and translated graphics matrix', async () => {
  const document = await PDFDocument.create();
  const page = document.addPage([600, 800]);
  const image = await document.embedPng(PNG_1PX);
  page.drawImage(image, { x: 0, y: 0, width: 100, height: 50, rotate: degrees(90) });
  const original = await document.save({ useObjectStreams: false });
  const before = await inspectPdfImages(original);
  const after = await inspectPdfImages(await movePdfImages(original, [
    { image: before[0], deltaX: 12, deltaY: 7 },
  ]));

  assert.equal(after.length, 1);
  assert.ok(Math.abs((after[0].bounds.x0 - before[0].bounds.x0) - 12) < 1e-4);
  assert.ok(Math.abs((after[0].bounds.y0 - before[0].bounds.y0) - 7) < 1e-4);
  assert.ok(Math.abs((after[0].bounds.x1 - before[0].bounds.x1) - 12) < 1e-4);
  assert.ok(Math.abs((after[0].bounds.y1 - before[0].bounds.y1) - 7) < 1e-4);
});

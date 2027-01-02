import test from 'node:test';
import assert from 'node:assert/strict';
import {
  closePath,
  clip,
  degrees,
  endPath,
  lineTo,
  moveTo,
  PDFDocument,
  popGraphicsState,
  pushGraphicsState,
  rectangle,
  translate,
} from 'pdf-lib';
import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf.mjs';
import {
  addPdfImage,
  deletePdfImages,
  inspectPdfImages,
  movePdfImages,
  resizePdfImages,
} from '../src/pdf-image-editor.js';

const PNG_1PX = Uint8Array.from(Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/g0cAAAAASUVORK5CYII=',
  'base64',
));
const JPG_1PX = Uint8Array.from(Buffer.from(
  '/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAUDBAQEAwUEBAQFBQUGBwwIBwcHBw8LCwkMEQ8SEhEPERETFhwXExQaFRERGCEYGh0dHx8fExciJCIeJBweHx7/wAALCAABAAEBAREA/8QAFAABAAAAAAAAAAAAAAAAAAAACP/EABQQAQAAAAAAAAAAAAAAAAAAAAD/2gAIAQEAAD8AZb//2Q==',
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

async function makeClippedPdf(clipRect, pageOffset = { x: 0, y: 0 }) {
  const document = await PDFDocument.create();
  const page = document.addPage([600, 800]);
  const image = await document.embedPng(PNG_1PX);
  if (pageOffset.x || pageOffset.y) page.pushOperators(translate(pageOffset.x, pageOffset.y));
  page.pushOperators(
    pushGraphicsState(),
    rectangle(clipRect.x, clipRect.y, clipRect.width, clipRect.height),
    clip(),
    endPath(),
  );
  page.drawImage(image, { x: 50, y: 60, width: 100, height: 40 });
  page.pushOperators(popGraphicsState());
  return document.save({ useObjectStreams: false });
}

async function makeComplexClippedPdf() {
  const document = await PDFDocument.create();
  const page = document.addPage([600, 800]);
  const image = await document.embedPng(PNG_1PX);
  page.pushOperators(
    pushGraphicsState(),
    moveTo(40, 50),
    lineTo(150, 50),
    lineTo(140, 120),
    lineTo(50, 110),
    closePath(),
    clip(),
    endPath(),
  );
  page.drawImage(image, { x: 50, y: 60, width: 100, height: 40 });
  page.pushOperators(popGraphicsState());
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
  page.drawImage(image, { x: 100, y: 100, width: 100, height: 50, rotate: degrees(90) });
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

test('resizes only the selected image around its center', async () => {
  const original = await makePdf();
  const before = await inspectPdfImages(original);
  const after = await inspectPdfImages(await resizePdfImages(original, [
    { image: before[0], scaleX: 1.5, scaleY: 1.5 },
  ]));

  assert.deepEqual(after[0].bounds, { x0: 25, y0: 50, x1: 175, y1: 110 });
  assert.deepEqual(after[1].bounds, before[1].bounds);
});

test('moves an image outside its original PDF clipping rectangle without clipping it in the saved result', async () => {
  const original = await makeClippedPdf({ x: 50, y: 60, width: 100, height: 40 });
  const images = await inspectPdfImages(original);
  assert.deepEqual(images[0].clipBounds, { x0: 50, y0: 60, x1: 150, y1: 100 });

  const editedBytes = await movePdfImages(original, [{ image: images[0], deltaX: 10, deltaY: 0 }]);
  const after = await inspectPdfImages(editedBytes);
  assert.deepEqual(after[0].bounds, { x0: 60, y0: 60, x1: 160, y1: 100 });
  assert.equal(after[0].clipBounds, null);
  assert.equal(after[0].clipUnknown, false);
});

test('resizes an image outside its original PDF clipping rectangle without losing the image', async () => {
  const original = await makeClippedPdf({ x: 50, y: 60, width: 100, height: 40 });
  const images = await inspectPdfImages(original);
  const editedBytes = await resizePdfImages(original, [{ image: images[0], scaleX: 1.5, scaleY: 1.5 }]);
  const after = await inspectPdfImages(editedBytes);

  assert.deepEqual(after[0].bounds, { x0: 25, y0: 50, x1: 175, y1: 110 });
  assert.equal(after[0].clipBounds, null);
});

test('reapplies the transformed image in page coordinates when the page has an outer matrix', async () => {
  const original = await makeClippedPdf(
    { x: 50, y: 60, width: 100, height: 40 },
    { x: 10, y: 20 },
  );
  const images = await inspectPdfImages(original);
  assert.deepEqual(images[0].bounds, { x0: 60, y0: 80, x1: 160, y1: 120 });

  const editedBytes = await movePdfImages(original, [{ image: images[0], deltaX: 10, deltaY: 0 }]);
  const after = await inspectPdfImages(editedBytes);
  assert.deepEqual(after[0].bounds, { x0: 70, y0: 80, x1: 170, y1: 120 });
});

test('allows a clipped image to move while keeping its full bounds inside the clip and remains parseable by PDF.js', async () => {
  const original = await makeClippedPdf({ x: 40, y: 50, width: 130, height: 60 });
  const before = await inspectPdfImages(original);
  const editedBytes = await movePdfImages(original, [{ image: before[0], deltaX: 5, deltaY: 5 }]);
  const after = await inspectPdfImages(editedBytes);

  assert.deepEqual(after[0].bounds, { x0: 55, y0: 65, x1: 155, y1: 105 });
  const pdf = await pdfjsLib.getDocument({ data: new Uint8Array(editedBytes) }).promise;
  try {
    const operatorList = await (await pdf.getPage(1)).getOperatorList();
    assert.equal(operatorList.fnArray.filter((operator) => operator === pdfjsLib.OPS.paintImageXObject).length, 1);
  } finally {
    await pdf.destroy();
  }
});

test('moves an image out of a complex clipping path and keeps the saved PDF image readable', async () => {
  const original = await makeComplexClippedPdf();
  const images = await inspectPdfImages(original);

  assert.equal(images[0].clipUnknown, true);
  const editedBytes = await resizePdfImages(original, [{ image: images[0], scaleX: 1.5, scaleY: 1.5 }]);
  const after = await inspectPdfImages(editedBytes);
  assert.deepEqual(after[0].bounds, { x0: 25, y0: 50, x1: 175, y1: 110 });
  assert.equal(after[0].clipUnknown, false);
  const pdf = await pdfjsLib.getDocument({ data: new Uint8Array(editedBytes) }).promise;
  try {
    const operatorList = await (await pdf.getPage(1)).getOperatorList();
    assert.equal(operatorList.fnArray.filter((operator) => operator === pdfjsLib.OPS.paintImageXObject).length, 1);
  } finally {
    await pdf.destroy();
  }
});

test('cancels a move that would cross the visible page boundary', async () => {
  const original = await makePdf();
  const images = await inspectPdfImages(original);

  assert.deepEqual(images[0].pageBounds, { x0: 0, y0: 0, x1: 600, y1: 800 });
  await assert.rejects(
    movePdfImages(original, [{ image: images[0], deltaX: 470, deltaY: 0 }]),
    /границы страницы/,
  );
});

test('supports repeated edits against the updated PDF bytes', async () => {
  const original = await makePdf();
  const firstImages = await inspectPdfImages(original);
  const firstEdit = await movePdfImages(original, [{ image: firstImages[0], deltaX: 10, deltaY: 5 }]);
  const secondImages = await inspectPdfImages(firstEdit);
  const secondEdit = await resizePdfImages(firstEdit, [{ image: secondImages[0], scaleX: 2, scaleY: 2 }]);
  const after = await inspectPdfImages(secondEdit);

  assert.deepEqual(after[0].bounds, { x0: 10, y0: 45, x1: 210, y1: 125 });
  assert.deepEqual(after[1].bounds, firstImages[1].bounds);
});

test('deletes only the selected image operation', async () => {
  const original = await makePdf();
  const before = await inspectPdfImages(original);
  const after = await inspectPdfImages(await deletePdfImages(original, [before[0]]));

  assert.equal(after.length, 1);
  assert.deepEqual(after[0].bounds, before[1].bounds);
});

test('adds a PNG to the selected page with a centered default size', async () => {
  const originalDocument = await PDFDocument.create();
  originalDocument.addPage([600, 800]);
  const original = await originalDocument.save({ useObjectStreams: false });
  const updated = await addPdfImage(original, {
    pageIndex: 0,
    imageBytes: PNG_1PX,
    mimeType: 'image/png',
  });
  const images = await inspectPdfImages(updated);

  assert.equal(images.length, 1);
  assert.deepEqual(images[0].bounds, { x0: 228, y0: 328, x1: 372, y1: 472 });
});

test('adds a JPG to the selected page', async () => {
  const originalDocument = await PDFDocument.create();
  originalDocument.addPage([600, 800]);
  const original = await originalDocument.save({ useObjectStreams: false });
  const updated = await addPdfImage(original, {
    pageIndex: 0,
    imageBytes: JPG_1PX,
    mimeType: 'image/jpeg',
  });
  const images = await inspectPdfImages(updated);

  assert.equal(images.length, 1);
  assert.deepEqual(images[0].bounds, { x0: 228, y0: 328, x1: 372, y1: 472 });
});

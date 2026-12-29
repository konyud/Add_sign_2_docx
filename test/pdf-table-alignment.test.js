import test from 'node:test';
import assert from 'node:assert/strict';
import { fitPdfTableOverlayAlignment } from '../src/pdf-table-alignment.js';

const pageSize = { width: 595.32, height: 841.92 };

test('aligns each table independently using its own PDF text anchors', () => {
  const sources = [80, 140, 225, 310, 420, 560];
  const xResiduals = [0.5, -0.6, 0.4, -0.3, 0.2, 30];
  const yResiduals = [0.6, -0.5, 0.4, -0.2, 0.1, -35];
  const anchors = sources.map((source, index) => ({
    sourceX: source,
    targetX: 1.03 * source + 9 + xResiduals[index],
    sourceY: source + 40,
    targetY: 0.97 * (source + 40) - 6 + yResiduals[index],
  }));

  const fit = fitPdfTableOverlayAlignment(anchors, pageSize);
  assert.equal(fit.anchorCount, 6);
  assert.ok(fit.x);
  assert.ok(fit.y);
  assert.equal(fit.x.inlierCount, 5);
  assert.equal(fit.y.inlierCount, 5);
  assert.equal(fit.x.method, 'affine');
  assert.equal(fit.y.method, 'affine');
  assert.ok(Math.abs(fit.x.slope - 1.03) < 0.01);
  assert.ok(Math.abs(fit.x.offset - 9) < 2);
  assert.ok(Math.abs(fit.y.slope - 0.97) < 0.01);
  assert.ok(Math.abs(fit.y.offset + 6) < 2);

  const secondTable = fitPdfTableOverlayAlignment(anchors.map((anchor) => ({
    ...anchor,
    targetX: anchor.targetX + 18,
    targetY: anchor.targetY - 11,
  })), pageSize);
  assert.ok(secondTable.x);
  assert.ok(secondTable.y);
  assert.ok(Math.abs(secondTable.x.offset - fit.x.offset - 18) < 2);
  assert.ok(Math.abs(secondTable.y.offset - fit.y.offset + 11) < 2);
});

test('uses translation-only alignment when a table is too narrow to estimate scale', () => {
  const anchors = [
    { sourceX: 200, targetX: 214, sourceY: 300, targetY: 306 },
    { sourceX: 201, targetX: 215, sourceY: 340, targetY: 346 },
    { sourceX: 199, targetX: 213, sourceY: 380, targetY: 386 },
  ];
  const fit = fitPdfTableOverlayAlignment(anchors, pageSize);
  assert.equal(fit.x.method, 'translation');
  assert.equal(fit.y.method, 'translation');
  assert.equal(fit.x.slope, 1);
  assert.equal(fit.y.slope, 1);
  assert.equal(fit.x.offset, 14);
  assert.equal(fit.y.offset, 6);
});

test('rejects a single text anchor as insufficient evidence for a table translation', () => {
  const fit = fitPdfTableOverlayAlignment([
    { sourceX: 100, targetX: 112, sourceY: 140, targetY: 151 },
  ], pageSize);
  assert.equal(fit.anchorCount, 1);
  assert.equal(fit.x, null);
  assert.equal(fit.y, null);
});

test('rejects a table axis when its text anchors disagree instead of guessing', () => {
  const anchors = [
    { sourceX: 100, targetX: 100, sourceY: 100, targetY: 100 },
    { sourceX: 160, targetX: 190, sourceY: 160, targetY: 190 },
    { sourceX: 220, targetX: 280, sourceY: 220, targetY: 280 },
    { sourceX: 280, targetX: 370, sourceY: 280, targetY: 370 },
  ];
  const fit = fitPdfTableOverlayAlignment(anchors, pageSize);
  assert.equal(fit.x, null);
  assert.equal(fit.y, null);
});

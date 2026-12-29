import test from 'node:test';
import assert from 'node:assert/strict';
import {
  buildPdfTextAnchorIndex,
  findUniqueTextBounds,
  fitAffineOverlayAlignment,
  normalizeOverlayAnchorText,
} from '../src/pdf-overlay-alignment.js';

test('normalizes preview and PDF text anchors consistently', () => {
  assert.equal(normalizeOverlayAnchorText(' А.И. Иванов — Ёлкин! '), 'аиивановёлкин');
});

test('maps PDF text runs into page coordinates for exact anchor lookup', () => {
  const index = buildPdfTextAnchorIndex([
    { str: 'А.Я', transform: [1, 0, 0, 10, 5, 20], width: 30 },
  ], { transform: [1, 0, 0, -1, 0, 100], scale: 1 });
  assert.equal(index.text, 'ая');
  assert.deepEqual(index.characterBounds, [
    { left: 5, top: 70, right: 35, bottom: 80 },
    { left: 5, top: 70, right: 35, bottom: 80 },
  ]);
});

test('matches PDF geometry only for one exact normalized text occurrence', () => {
  const text = 'приветивановтекст';
  const characterBounds = Array.from(text, (_, index) => ({
    left: index,
    top: index + 10,
    right: index + 1,
    bottom: index + 12,
  }));
  assert.deepEqual(findUniqueTextBounds(text, characterBounds, 'Иванов', 6), {
    left: 6,
    top: 16,
    right: 12,
    bottom: 23,
  });
  assert.equal(findUniqueTextBounds('ивановиванов', characterBounds, 'Иванов', 6), null);
  assert.equal(findUniqueTextBounds(text, characterBounds, 'Иванов', 8), null);
});

test('fits a page-coordinate transform robustly and rejects one bad text match', () => {
  const points = [
    { source: 0, target: 10 },
    { source: 100, target: 88 },
    { source: 200, target: 166 },
    { source: 300, target: 244 },
    { source: 400, target: 322 },
    { source: 500, target: 480 },
  ];
  const fit = fitAffineOverlayAlignment(points, { minSourceRange: 200, maxRmse: 1 });
  assert.ok(fit);
  assert.ok(Math.abs(fit.slope - 0.78) < 0.001);
  assert.ok(Math.abs(fit.offset - 10) < 0.1);
  assert.equal(fit.pointCount, 6);
  assert.equal(fit.inlierCount, 5);
  assert.ok(fit.rmse < 0.01);
});

test('rejects sparse, clustered, or visibly inconsistent anchors rather than guessing', () => {
  assert.equal(fitAffineOverlayAlignment([
    { source: 0, target: 10 },
    { source: 100, target: 88 },
    { source: 200, target: 166 },
  ]), null);
  assert.equal(fitAffineOverlayAlignment([
    { source: 100, target: 100 },
    { source: 105, target: 104 },
    { source: 108, target: 108 },
    { source: 110, target: 111 },
  ], { minSourceRange: 100 }), null);
  assert.equal(fitAffineOverlayAlignment([
    { source: 0, target: 0 },
    { source: 100, target: 20 },
    { source: 200, target: 210 },
    { source: 300, target: 250 },
    { source: 400, target: 430 },
  ], { minSourceRange: 100, maxRmse: 1 }), null);
});

import test from 'node:test';
import assert from 'node:assert/strict';
import {
  filterPdfEditorImages,
  findPdfEditorImageByTransform,
  getPdfEditorMetadata,
  pdfImageMatchesAssetAspectRatio,
} from '../src/pdf-editor-selection.js';

const assets = [
  { id: 'signature', name: 'Подпись.png', aspectRatio: 3 },
  { id: 'stamp', name: 'Печать.png', aspectRatio: 1 },
  { id: 'unused', name: 'Другая.png', aspectRatio: 2 },
];

test('offers coordinate-placement PDFs and stores only assets used by the result', () => {
  const result = getPdfEditorMetadata({
    placements: [
      { id: 'page', assetId: 'signature', mode: 'always', cellAnchor: null },
      { id: 'cell', assetId: 'unused', mode: 'always', cellAnchor: { tableIndex: 0 } },
    ],
    conditionSelections: [],
    assets,
  });

  assert.equal(result.eligible, true);
  assert.equal(result.reason, 'размещение по координатам');
  assert.deepEqual(result.assets.map((asset) => asset.id), ['signature', 'unused']);
});

test('offers a table-only PDF when a FIO value used the default image', () => {
  const result = getPdfEditorMetadata({
    placements: [{ id: 'cell', assetId: 'signature', mode: 'condition', cellAnchor: { tableIndex: 0 } }],
    conditionSelections: [{ placementId: 'cell', assetId: 'stamp', usedFallback: true }],
    assets,
  });

  assert.equal(result.eligible, true);
  assert.equal(result.reason, 'применён файл по умолчанию');
  assert.deepEqual(result.assets.map((asset) => asset.id), ['stamp']);
});

test('does not offer a table-only PDF when the conditional rule matched', () => {
  const result = getPdfEditorMetadata({
    placements: [{ id: 'cell', assetId: 'signature', mode: 'condition', cellAnchor: { tableIndex: 0 } }],
    conditionSelections: [{ placementId: 'cell', assetId: 'stamp', usedFallback: false }],
    assets,
  });

  assert.equal(result.eligible, false);
});

test('offers missing-cell fallback PDFs and uses every inserted placement asset', () => {
  const result = getPdfEditorMetadata({
    placements: [{ id: 'cell', assetId: 'signature', mode: 'always', cellAnchor: { tableIndex: 0 } }],
    conditionSelections: [],
    assets,
    fallbackUsed: true,
  });

  assert.equal(result.eligible, true);
  assert.equal(result.reason, 'резервное размещение по координатам');
  assert.deepEqual(result.assets.map((asset) => asset.id), ['signature']);
});

test('filters batch images to inserted image proportions and tolerates page rotation', () => {
  const wide = { id: 'wide', bounds: { x0: 0, y0: 0, x1: 300, y1: 100 } };
  const rotated = { id: 'rotated', bounds: { x0: 0, y0: 0, x1: 100, y1: 300 } };
  const unrelated = { id: 'unrelated', bounds: { x0: 0, y0: 0, x1: 210, y1: 100 } };
  const item = { kind: 'batch', editorAssets: [{ id: 'signature', aspectRatio: 3 }] };

  assert.equal(pdfImageMatchesAssetAspectRatio(wide, item.editorAssets[0]), true);
  assert.equal(pdfImageMatchesAssetAspectRatio(rotated, item.editorAssets[0]), true);
  assert.deepEqual(filterPdfEditorImages([wide, rotated, unrelated], item).map((image) => image.id), ['wide', 'rotated']);
});

test('keeps the external-PDF picker independent from batch signature filtering', () => {
  const images = [
    { id: 'first', bounds: { x0: 0, y0: 0, x1: 20, y1: 20 } },
    { id: 'second', bounds: { x0: 0, y0: 0, x1: 200, y1: 70 } },
  ];

  assert.equal(filterPdfEditorImages(images, { kind: 'external' }), images);
});

test('keeps the moved occurrence selected when the same image XObject is reused on a page', () => {
  const images = [
    { id: '0:Im0:0', pageIndex: 0, resourceName: 'Im0', bounds: { x0: 20, y0: 30, x1: 40, y1: 50 } },
    { id: '0:Im0:1', pageIndex: 0, resourceName: 'Im0', bounds: { x0: 100, y0: 120, x1: 200, y1: 160 } },
  ];

  const selected = findPdfEditorImageByTransform(images, {
    pageIndex: 0,
    resourceName: 'Im0',
    bounds: { x0: 100.001, y0: 120, x1: 200, y1: 160 },
  });
  assert.equal(selected?.id, '0:Im0:1');
});

test('shows images explicitly added in the editor without exposing other batch images', () => {
  const images = [
    { id: 'signature', bounds: { x0: 0, y0: 0, x1: 300, y1: 100 } },
    { id: 'unrelated', bounds: { x0: 0, y0: 0, x1: 100, y1: 100 } },
    { id: 'added', bounds: { x0: 0, y0: 0, x1: 100, y1: 100 } },
  ];
  const item = { kind: 'batch', editorAssets: [{ id: 'signature-source', aspectRatio: 3 }] };

  assert.deepEqual(filterPdfEditorImages(images, item, { includeIds: ['added'] }).map((image) => image.id), ['signature', 'added']);
});

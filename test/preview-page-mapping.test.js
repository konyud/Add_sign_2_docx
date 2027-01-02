import test from 'node:test';
import assert from 'node:assert/strict';
import {
  pageCountForStructuralSection,
  resolveStructuralPageCandidatesForPageIndex,
  resolveStructuralPageForPageIndex,
} from '../src/preview-page-mapping.js';

test('counts overflow pages from structural section content height', () => {
  assert.equal(pageCountForStructuralSection({ height: 1000, contentHeight: 990 }), 1);
  assert.equal(pageCountForStructuralSection({ height: 1000, contentHeight: 1005 }), 1);
  assert.equal(pageCountForStructuralSection({ height: 1000, contentHeight: 1010 }), 2);
  assert.equal(pageCountForStructuralSection({ height: 1000, contentHeight: 2000 }), 2);
  assert.equal(pageCountForStructuralSection({ height: 1000, contentHeight: 3000 }), 3);
});

test('maps each following physical page to the correct structural section and overflow offset', () => {
  const pages = [
    { height: 1000, contentHeight: 1000 },
    { height: 1200, contentHeight: 2400 },
  ];
  assert.deepEqual(resolveStructuralPageForPageIndex(0, pages), { sourcePageIndex: 0, overflowPageOffset: 0 });
  assert.deepEqual(resolveStructuralPageForPageIndex(1, pages), { sourcePageIndex: 1, overflowPageOffset: 0 });
  assert.deepEqual(resolveStructuralPageForPageIndex(2, pages), { sourcePageIndex: 1, overflowPageOffset: 1 });
});

test('maps PDF pages beyond the measured structural content to the last page overflow', () => {
  const pages = [{ height: 1000, contentHeight: 1000 }];
  assert.deepEqual(resolveStructuralPageForPageIndex(3, pages), { sourcePageIndex: 0, overflowPageOffset: 3 });
});

test('offers earlier-section overflow candidates when structural pagination undercounts a PDF page', () => {
  const pages = [
    { height: 1000, contentHeight: 1000 },
    { height: 1000, contentHeight: 1000 },
  ];
  assert.deepEqual(resolveStructuralPageCandidatesForPageIndex(1, pages), [
    { sourcePageIndex: 1, overflowPageOffset: 0 },
    { sourcePageIndex: 0, overflowPageOffset: 1 },
  ]);
  assert.deepEqual(resolveStructuralPageCandidatesForPageIndex(3, pages), [
    { sourcePageIndex: 1, overflowPageOffset: 2 },
    { sourcePageIndex: 0, overflowPageOffset: 3 },
  ]);
});

test('returns no structural-page candidates when there is no measured structure', () => {
  assert.deepEqual(resolveStructuralPageCandidatesForPageIndex(2, []), []);
});

test('handles missing page data without inventing a structural page', () => {
  assert.equal(resolveStructuralPageForPageIndex(2, []), null);
  assert.equal(pageCountForStructuralSection({ height: 0, contentHeight: 1200 }), 1);
});

import test from 'node:test';
import assert from 'node:assert/strict';
import { resolveDocxConversionEngine, resolvePresentationPdfEngine } from '../src/office-engines.js';

test('prefers LibreOffice for DOC and ODT conversion, then falls back to Word', () => {
  assert.equal(resolveDocxConversionEngine({ libreOffice: true, word: true }), 'libreoffice');
  assert.equal(resolveDocxConversionEngine({ libreOffice: true, word: false }), 'libreoffice');
  assert.equal(resolveDocxConversionEngine({ libreOffice: false, word: true }), 'word');
  assert.equal(resolveDocxConversionEngine({ libreOffice: false, word: false }), null);
});

test('uses PowerPoint for presentation PDFs only when Word is selected and LibreOffice is absent', () => {
  assert.equal(resolvePresentationPdfEngine({ libreOffice: true, wordSelected: true, powerPoint: true }), 'libreoffice');
  assert.equal(resolvePresentationPdfEngine({ libreOffice: false, wordSelected: true, powerPoint: true }), 'powerpoint');
  assert.equal(resolvePresentationPdfEngine({ libreOffice: false, wordSelected: true, powerPoint: false }), null);
  assert.equal(resolvePresentationPdfEngine({ libreOffice: false, wordSelected: false, powerPoint: true }), null);
});

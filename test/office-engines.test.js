import test from 'node:test';
import assert from 'node:assert/strict';
import {
  isOfficeEngineAvailable,
  normalizePdfEngine,
  resolveDocxConversionEngine,
  resolvePdfConversionEngine,
  resolvePresentationPdfEngine,
} from '../src/office-engines.js';

test('normalizes only explicit engine choices and rejects missing or unknown values', () => {
  assert.equal(normalizePdfEngine('libreoffice'), 'libreoffice');
  assert.equal(normalizePdfEngine('office'), 'office');
  assert.equal(normalizePdfEngine('word'), 'office');
  assert.equal(normalizePdfEngine(), null);
  assert.equal(normalizePdfEngine(null), null);
  assert.equal(normalizePdfEngine(''), null);
  assert.equal(normalizePdfEngine('unknown'), null);
});

test('DOC and ODT to DOCX conversion uses only the explicitly selected engine', () => {
  assert.equal(resolveDocxConversionEngine({ engine: 'libreoffice', libreOffice: true, word: true }), 'libreoffice');
  assert.equal(resolveDocxConversionEngine({ engine: 'libreoffice', libreOffice: false, word: true }), null);
  assert.equal(resolveDocxConversionEngine({ engine: 'office', libreOffice: true, word: true }), 'word');
  assert.equal(resolveDocxConversionEngine({ engine: 'word', libreOffice: true, word: true }), 'word');
  assert.equal(resolveDocxConversionEngine({ engine: 'office', libreOffice: true, word: false }), null);
  assert.equal(resolveDocxConversionEngine({ engine: 'unknown', libreOffice: true, word: true }), null);
  assert.equal(resolveDocxConversionEngine({ libreOffice: true, word: true }), null);
});

test('presentation PDF conversion uses only the selected suite and its matching component', () => {
  assert.equal(resolvePresentationPdfEngine({ engine: 'libreoffice', libreOffice: true, powerPoint: true }), 'libreoffice');
  assert.equal(resolvePresentationPdfEngine({ engine: 'libreoffice', libreOffice: false, powerPoint: true }), null);
  assert.equal(resolvePresentationPdfEngine({ engine: 'office', libreOffice: true, powerPoint: true }), 'powerpoint');
  assert.equal(resolvePresentationPdfEngine({ engine: 'office', libreOffice: true, powerPoint: false }), null);
  assert.equal(resolvePresentationPdfEngine({ libreOffice: true, powerPoint: true }), null);
});

test('PDF routing never crosses the selected engine boundary or chooses a default', () => {
  for (const extension of ['docx', 'odt']) {
    assert.equal(resolvePdfConversionEngine({ engine: 'libreoffice', extension, libreOffice: true, word: true }), 'libreoffice');
    assert.equal(resolvePdfConversionEngine({ engine: 'office', extension, libreOffice: true, word: true }), 'word');
    assert.equal(resolvePdfConversionEngine({ engine: 'office', extension, libreOffice: true, word: false }), null);
  }
  for (const extension of ['ppt', 'pptx', 'odp']) {
    assert.equal(resolvePdfConversionEngine({ engine: 'libreoffice', extension, libreOffice: true, powerPoint: true }), 'libreoffice');
    assert.equal(resolvePdfConversionEngine({ engine: 'office', extension, libreOffice: true, powerPoint: true }), 'powerpoint');
    assert.equal(resolvePdfConversionEngine({ engine: 'office', extension, libreOffice: true, powerPoint: false }), null);
  }
  assert.equal(resolvePdfConversionEngine({ engine: 'office', extension: 'doc', libreOffice: true, word: true }), null);
  assert.equal(resolvePdfConversionEngine({ engine: 'unknown', extension: 'docx', libreOffice: true, word: true }), null);
  assert.equal(resolvePdfConversionEngine({ extension: 'docx', libreOffice: true, word: true }), null);
});

test('Office mode is available when any selected-suite component is installed', () => {
  assert.equal(isOfficeEngineAvailable({ libreOffice: true, word: false, powerPoint: false }, 'libreoffice'), true);
  assert.equal(isOfficeEngineAvailable({ libreOffice: true, word: false, powerPoint: true }, 'office'), true);
  assert.equal(isOfficeEngineAvailable({ libreOffice: false, word: false, powerPoint: false }, 'office'), false);
  assert.equal(isOfficeEngineAvailable({ libreOffice: true, word: true, powerPoint: true }), false);
});

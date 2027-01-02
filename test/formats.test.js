import test from 'node:test';
import assert from 'node:assert/strict';
import {
  LIBREOFFICE_PDF_EXTENSIONS,
  PRESENTATION_EXTENSIONS,
  SUPPORTED_DOCUMENT_EXTENSIONS,
  WORD_DOCUMENT_EXTENSIONS,
  WORD_DOCX_CONVERSION_EXTENSIONS,
} from '../src/formats.js';

test('recognizes OpenDocument text and presentation files alongside Office formats', () => {
  assert.ok(SUPPORTED_DOCUMENT_EXTENSIONS.includes('odt'));
  assert.ok(SUPPORTED_DOCUMENT_EXTENSIONS.includes('odp'));
  assert.ok(!SUPPORTED_DOCUMENT_EXTENSIONS.includes('obp'));
  assert.ok(WORD_DOCUMENT_EXTENSIONS.includes('odt'));
  assert.ok(PRESENTATION_EXTENSIONS.includes('odp'));
});

test('routes ODT through DOCX conversion and makes OpenDocument formats available to LibreOffice PDF export', () => {
  assert.ok(WORD_DOCX_CONVERSION_EXTENSIONS.includes('odt'));
  assert.ok(!WORD_DOCX_CONVERSION_EXTENSIONS.includes('docx'));
  assert.ok(LIBREOFFICE_PDF_EXTENSIONS.includes('odt'));
  assert.ok(LIBREOFFICE_PDF_EXTENSIONS.includes('odp'));
});

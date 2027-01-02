import test from 'node:test';
import assert from 'node:assert/strict';
import {
  getPdfPreviewUnavailableReason,
  getWordConversionUnavailableReason,
  previewEngineLabel,
} from '../src/preview-engine.js';

test('labels the explicitly selected conversion engine for the preview toolbar', () => {
  assert.equal(previewEngineLabel('libreoffice'), 'LibreOffice');
  assert.equal(previewEngineLabel('word'), 'Microsoft Office');
  assert.equal(previewEngineLabel(null), 'движок не выбран');
});

test('allows legacy DOC/ODT conversion only through the selected available engine', () => {
  assert.equal(getWordConversionUnavailableReason({ local: true, apiAvailable: true, engine: 'libreoffice', engineAvailable: true }), '');
  assert.equal(getWordConversionUnavailableReason({ local: true, apiAvailable: true, engine: 'word', engineAvailable: true }), '');
});

test('does not switch to the other engine when the selected DOC/ODT converter is unavailable', () => {
  assert.equal(
    getWordConversionUnavailableReason({ local: true, apiAvailable: true, engine: 'libreoffice', engineAvailable: false }),
    'Выбранный движок «LibreOffice» недоступен для преобразования DOC/ODT в DOCX.',
  );
  assert.equal(
    getWordConversionUnavailableReason({ local: true, apiAvailable: true, engine: 'word', engineAvailable: false }),
    'Выбранный движок «Microsoft Office» недоступен для преобразования DOC/ODT в DOCX.',
  );
});

test('requires a local app, an explicit engine, and the conversion service for DOC/ODT', () => {
  assert.match(
    getWordConversionUnavailableReason({ local: true, apiAvailable: true, engine: null, engineAvailable: false }),
    /выберите LibreOffice или Microsoft Office/,
  );
  assert.match(
    getWordConversionUnavailableReason({ local: false, apiAvailable: true, engine: 'word', engineAvailable: true }),
    /только при локальном запуске приложения/,
  );
  assert.match(
    getWordConversionUnavailableReason({ local: true, apiAvailable: false, engine: 'word', engineAvailable: true }),
    /локальной службе преобразования/,
  );
});

test('explains when an engine-based PDF preview cannot be used', () => {
  assert.equal(
    getPdfPreviewUnavailableReason({ local: true, apiAvailable: true, engine: 'libreoffice', engineAvailable: true }),
    '',
  );
  assert.match(
    getPdfPreviewUnavailableReason({ local: false, apiAvailable: true, engine: 'word', engineAvailable: true }),
    /только при локальном запуске приложения/,
  );
  assert.match(
    getPdfPreviewUnavailableReason({ local: true, apiAvailable: true, engine: null, engineAvailable: false }),
    /выберите LibreOffice или Microsoft Office/,
  );
  assert.match(
    getPdfPreviewUnavailableReason({ local: true, apiAvailable: false, engine: 'word', engineAvailable: true }),
    /локальной службе PDF-конвертации/,
  );
  assert.equal(
    getPdfPreviewUnavailableReason({ local: true, apiAvailable: true, engine: 'libreoffice', engineAvailable: false }),
    'Выбранный движок «LibreOffice» недоступен для PDF-предпросмотра.',
  );
});

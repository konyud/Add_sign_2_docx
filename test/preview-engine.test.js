import test from 'node:test';
import assert from 'node:assert/strict';
import { getPreviewUnavailableReason, previewEngineLabel } from '../src/preview-engine.js';

test('allows the preview only through the selected available engine', () => {
  assert.equal(getPreviewUnavailableReason({ local: true, apiAvailable: true, engine: 'libreoffice', engineAvailable: true }), '');
  assert.equal(getPreviewUnavailableReason({ local: true, apiAvailable: true, engine: 'word', engineAvailable: true }), '');
  assert.equal(previewEngineLabel('libreoffice'), 'LibreOffice');
  assert.equal(previewEngineLabel('word'), 'Microsoft Office');
});

test('does not switch to the other engine when the selected engine is unavailable', () => {
  assert.equal(
    getPreviewUnavailableReason({ local: true, apiAvailable: true, engine: 'libreoffice', engineAvailable: false, wordAvailable: true }),
    'Выбранный движок «LibreOffice» недоступен для предпросмотра.',
  );
  assert.equal(
    getPreviewUnavailableReason({ local: true, apiAvailable: true, engine: 'word', engineAvailable: false, libreOfficeAvailable: true }),
    'Выбранный движок «Microsoft Office» недоступен для предпросмотра.',
  );
});

test('requires an explicit engine, a local app origin, and the local conversion service', () => {
  assert.match(
    getPreviewUnavailableReason({ local: true, apiAvailable: true, engine: null, engineAvailable: false }),
    /выберите LibreOffice или Microsoft Office/,
  );
  assert.match(
    getPreviewUnavailableReason({ local: false, apiAvailable: true, engine: 'word', engineAvailable: true }),
    /локальном запуске приложения/,
  );
  assert.match(
    getPreviewUnavailableReason({ local: true, apiAvailable: false, engine: 'word', engineAvailable: true }),
    /локальной службе приложения/,
  );
});

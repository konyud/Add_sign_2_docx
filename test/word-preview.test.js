import test from 'node:test';
import assert from 'node:assert/strict';
import { getWordPreviewUnavailableReason, WORD_PREVIEW_ENGINE } from '../src/word-preview.js';

test('uses Microsoft Word as the only preview engine', () => {
  assert.equal(WORD_PREVIEW_ENGINE, 'word');
  assert.equal(getWordPreviewUnavailableReason({ local: true, apiAvailable: true, wordAvailable: true }), '');
});

test('does not substitute LibreOffice when Microsoft Word is unavailable', () => {
  assert.equal(
    getWordPreviewUnavailableReason({ local: true, apiAvailable: true, wordAvailable: false, libreOfficeAvailable: true }),
    'Для предпросмотра требуется установленный Microsoft Word.',
  );
});

test('requires the local application service for the Word preview', () => {
  assert.match(
    getWordPreviewUnavailableReason({ local: false, apiAvailable: true, wordAvailable: true }),
    /локальном запуске приложения/,
  );
  assert.match(
    getWordPreviewUnavailableReason({ local: true, apiAvailable: false, wordAvailable: true }),
    /локальной службе приложения/,
  );
});

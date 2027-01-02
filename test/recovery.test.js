import test from 'node:test';
import assert from 'node:assert/strict';
import { collectFailedSourceFiles } from '../src/recovery.js';

function wordRow(overrides = {}) {
  return {
    insertionResult: 'Вставлено',
    docxCopyResult: 'Сохранена',
    pdfResult: 'Не запрашивался',
    ...overrides,
  };
}

test('collects Word sources with failed insertion, DOCX saving, or requested PDF output', () => {
  const insertionFailed = { name: 'broken.docx' };
  const pdfFailed = { name: 'pdf-failed.docx' };
  const docxSaveFailed = { name: 'save-failed.docx' };
  const success = { name: 'success.docx' };
  const rows = new Map([
    [insertionFailed, wordRow({ insertionResult: 'Ошибка', pdfResult: 'Не выполнялась' })],
    [pdfFailed, wordRow({ pdfResult: 'Ошибка: движок недоступен' })],
    [docxSaveFailed, wordRow({ docxCopyResult: 'Ошибка сохранения', pdfResult: 'Создан' })],
    [success, wordRow({ pdfResult: 'Создан' })],
  ]);

  assert.deepEqual(
    collectFailedSourceFiles([insertionFailed, pdfFailed, docxSaveFailed, success], [], rows, { wordPdfRequested: true }),
    [insertionFailed, pdfFailed, docxSaveFailed],
  );
});

test('does not treat skipped image placement as a failure in PDF-only conversion', () => {
  const pdfSuccess = { name: 'pdf-success.docx' };
  const pdfFailure = { name: 'pdf-failure.docx' };
  const unselectedWord = { name: 'unselected.docx' };
  const rows = new Map([
    [pdfSuccess, wordRow({ insertionResult: '—', docxCopyResult: '—', pdfResult: 'Создан' })],
    [pdfFailure, wordRow({ insertionResult: '—', docxCopyResult: '—', pdfResult: 'Ошибка: движок недоступен' })],
    [unselectedWord, wordRow({ insertionResult: '—', docxCopyResult: '—', pdfResult: 'Не запрашивался' })],
  ]);

  assert.deepEqual(
    collectFailedSourceFiles([pdfSuccess, pdfFailure], [], rows, {
      wordPdfRequested: true,
      insertionRequired: false,
    }),
    [pdfFailure],
  );
  assert.deepEqual(collectFailedSourceFiles([], [], rows, { insertionRequired: false }), []);
});

test('does not mark an unrequested fallback PDF as a failure, but includes a failed requested fallback', () => {
  const fallbackSucceeded = { name: 'fallback-ok.docx' };
  const fallbackFailed = { name: 'fallback-failed.docx' };
  const rows = new Map([
    [fallbackSucceeded, wordRow({ insertionResult: 'Вставлено с резервом', pdfResult: 'Создан' })],
    [fallbackFailed, wordRow({ insertionResult: 'Вставлено с резервом', pdfResult: 'Ошибка: экспорт не выполнен' })],
  ]);

  assert.deepEqual(
    collectFailedSourceFiles([fallbackSucceeded, fallbackFailed], [], rows, { fallbackPdfRequested: true }),
    [fallbackFailed],
  );
  assert.deepEqual(collectFailedSourceFiles([fallbackFailed], [], rows), []);
});

test('includes only presentations whose requested PDF was not created', () => {
  const failed = { name: 'failed.odp' };
  const success = { name: 'success.pptx' };
  const notRequested = { name: 'not-requested.pptx' };
  const rows = new Map([
    [failed, { pdfResult: 'Ошибка: LibreOffice не создал PDF' }],
    [success, { pdfResult: 'Создан' }],
    [notRequested, { pdfResult: 'Не запрашивался' }],
  ]);

  assert.deepEqual(
    collectFailedSourceFiles([], [failed, success, notRequested], rows, { presentationPdfRequested: true }),
    [failed, notRequested],
  );
  assert.deepEqual(collectFailedSourceFiles([], [failed], rows), []);
});

test('includes stopped or unprocessed source files when their journal rows are not successful', () => {
  const stoppedWord = { name: 'stopped.docx' };
  const untouchedWord = { name: 'untouched.odt' };
  const stoppedPresentation = { name: 'stopped.pptx' };
  const rows = new Map([
    [stoppedWord, wordRow({ insertionResult: 'Не выполнена (остановлено)', pdfResult: 'Не выполнена (остановлено)' })],
    [untouchedWord, wordRow({ insertionResult: 'Не обработан' })],
    [stoppedPresentation, { pdfResult: 'Не выполнена (остановлено)' }],
  ]);

  assert.deepEqual(
    collectFailedSourceFiles([stoppedWord, untouchedWord], [stoppedPresentation], rows, {
      wordPdfRequested: true,
      presentationPdfRequested: true,
    }),
    [stoppedWord, untouchedWord, stoppedPresentation],
  );
  assert.deepEqual(collectFailedSourceFiles([untouchedWord], [], new Map()), [untouchedWord]);
});

test('adds each source at most once when more than one output step fails', () => {
  const failed = { name: 'failed.odt' };
  const rows = new Map([[failed, wordRow({ insertionResult: 'Ошибка', pdfResult: 'Ошибка: не экспортирован' })]]);

  assert.deepEqual(
    collectFailedSourceFiles([failed], [failed], rows, { wordPdfRequested: true, presentationPdfRequested: true }),
    [failed],
  );
});

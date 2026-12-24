import test from 'node:test';
import assert from 'node:assert/strict';
import { buildProcessingLogCsv } from '../src/log.js';

test('creates an Excel-friendly semicolon CSV with a header and escaped fields', () => {
  const csv = buildProcessingLogCsv([{
    sourcePath: 'Папка/файл; с подписью.docx',
    insertionResult: 'Вставлено',
    docxCopyResult: 'Не сохранялась',
    pdfResult: 'Создан',
    placementMode: 'Резерв: координаты страницы',
    docxOutputPath: '',
    pdfOutputPath: 'Папка/файл.pdf',
    notes: 'Ячейка "1" не найдена\nвставка по координатам',
  }]);

  assert.ok(csv.startsWith('\uFEFF"Исходный файл";'));
  assert.ok(csv.includes('"Папка/файл; с подписью.docx"'));
  assert.ok(csv.includes('"Ячейка ""1"" не найдена\nвставка по координатам"'));
  assert.ok(csv.endsWith('\r\n'));
});

test('neutralizes spreadsheet formula prefixes in log data', () => {
  const csv = buildProcessingLogCsv([{ sourcePath: '=1+1' }]);
  assert.ok(csv.includes('"\'=1+1"'));
});

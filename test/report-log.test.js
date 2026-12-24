import test from 'node:test';
import assert from 'node:assert/strict';
import { buildRunLogCsv, RESCUED, runLogFileName } from '../src/report-log.js';

function decode(bytes) {
  // ignoreBOM сохраняет BOM в строке, чтобы можно было проверить его наличие.
  return new TextDecoder('utf-8', { ignoreBOM: true }).decode(bytes);
}

test('names the run log file with a Windows-friendly timestamp', () => {
  const name = runLogFileName(new Date(2026, 11, 23, 14, 30, 5));
  assert.equal(name, 'Лог обработки 2026-12-23 14-30-05.csv');
  assert.ok(!name.includes(':'));
});

test('renders the table log as UTF-8 BOM CSV with header, rows and summary', () => {
  const bytes = buildRunLogCsv([
    { file: 'Договоры/Акт.docx', insertion: 'по ячейке', docx: 'создан', pdf: 'создан', note: '' },
    { file: 'Договоры/Акт 2.docx', insertion: 'по позиции страницы (ячейка не найдена)', docx: 'не сохранялся (только PDF)', pdf: 'создан', note: 'Ячейка не найдена' },
    { file: 'Слайды/Вводный.pptx', insertion: '—', docx: '—', pdf: 'создан', note: '' },
  ]);
  const text = decode(bytes);
  assert.ok(text.startsWith('\uFEFF'), 'CSV должен начинаться с BOM для Excel');
  const lines = text.slice(1).split('\r\n').filter(Boolean);
  assert.equal(lines[0], '№;Исходный файл;Вставка изображений;Копия Word;PDF;Примечание');
  assert.equal(lines[1], '1;Договоры/Акт.docx;по ячейке;создан;создан;');
  assert.equal(lines[2], '2;Договоры/Акт 2.docx;по позиции страницы (ячейка не найдена);не сохранялся (только PDF);создан;Ячейка не найдена');
  assert.equal(lines[3], '3;Слайды/Вводный.pptx;—;—;создан;');
  const summary = lines[4];
  assert.ok(summary.includes('ИТОГО'), 'в конце должна быть сводка');
  assert.ok(summary.includes('файлов 3'));
  assert.ok(summary.includes('вставка в ячейку 1'));
  assert.ok(summary.includes('вставка при отсутствии ячейки 1'));
  assert.ok(summary.includes('копий Word 1'));
  assert.ok(summary.includes('PDF создано 3'));
  assert.ok(summary.includes('ошибок 0'));
});

test('escapes semicolons, quotes and line breaks and counts failures', () => {
  const bytes = buildRunLogCsv([
    { file: 'Отчёт "Итоги"; версия 2.docx', insertion: 'ошибка: сбой вставки', docx: 'не создан', pdf: '—', note: 'строка 1\nстрока 2' },
  ]);
  const text = decode(bytes).slice(1);
  const lines = text.split('\r\n').filter(Boolean);
  assert.equal(lines.length, 3);
  assert.ok(lines[1].includes('"Отчёт ""Итоги""; версия 2.docx"'));
  assert.ok(lines[1].includes('"строка 1\nстрока 2"'));
  assert.ok(lines[2].includes('ошибок 1'));
});

test('marks a user-stopped run in the summary', () => {
  const text = decode(buildRunLogCsv([{ file: 'a.docx', insertion: 'по странице', docx: 'создан', pdf: 'остановлено пользователем', note: '' }], { stopped: true })).slice(1);
  assert.ok(text.includes('обработка остановлена пользователем'));
});

test('counts files that were downloaded as a ZIP instead of being written to the folder', () => {
  const text = new TextDecoder().decode(buildRunLogCsv([
    { file: 'а.docx', insertion: 'по ячейке', docx: 'не сохранялся (только PDF)', pdf: RESCUED, note: 'причина' },
    { file: 'б.docx', insertion: 'по ячейке', docx: 'не сохранялся (только PDF)', pdf: 'создан', note: '' },
  ]));
  assert.match(text, /PDF создано 1 · не записано в папку, скачано в ZIP 1 · ошибок 0/);
});

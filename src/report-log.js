const CSV_COLUMNS = ['№', 'Исходный файл', 'Вставка изображений', 'Копия Word', 'PDF', 'Примечание'];

function csvCell(value) {
  const text = String(value ?? '');
  if (/[";\r\n]/.test(text)) return `"${text.replace(/"/g, '""')}"`;
  return text;
}

function pad(number) {
  return String(number).padStart(2, '0');
}

/** Отметка в логе: файл готов, но браузер не смог записать его в папку, поэтому он скачан архивом. */
export const RESCUED = 'в отдельном ZIP «Не записано в папку»';

/** Метка времени для имён файлов: «2026-12-23 14-30-05» (без двоеточий — дружелюбно к Windows). */
export function runStamp(date = new Date()) {
  const stamp = [
    date.getFullYear(),
    pad(date.getMonth() + 1),
    pad(date.getDate()),
  ].join('-');
  const time = [pad(date.getHours()), pad(date.getMinutes()), pad(date.getSeconds())].join('-');
  return `${stamp} ${time}`;
}

/** Имя файла лога: «Лог обработки 2026-12-23 14-30-05.csv». */
export function runLogFileName(date = new Date()) {
  return `Лог обработки ${runStamp(date)}.csv`;
}

function summarizeRows(rows) {
  const byInsertion = (label) => rows.filter((row) => row.insertion === label).length;
  const rescued = rows.filter((row) => row.docx === RESCUED).length + rows.filter((row) => row.pdf === RESCUED).length;
  const parts = [
    `ИТОГО: обработано файлов ${rows.length}`,
    `вставка в ячейку ${byInsertion('по ячейке')}`,
    `вставка по странице ${byInsertion('по странице')}`,
    `вставка при отсутствии ячейки ${byInsertion('по позиции страницы (ячейка не найдена)')}`,
    `копий Word ${rows.filter((row) => row.docx === 'создан').length}`,
    `PDF создано ${rows.filter((row) => row.pdf === 'создан').length}`,
    ...(rescued ? [`не записано в папку, скачано в ZIP ${rescued}`] : []),
    `ошибок ${rows.filter((row) => row.insertion.startsWith('ошибка') || row.docx.startsWith('ошибка') || row.pdf.startsWith('ошибка')).length}`,
  ];
  return parts.join(' · ');
}

/**
 * Табличный лог пакетной обработки: CSV с разделителем «;» и BOM UTF-8,
 * открывается двойным щелчком в Excel как таблица.
 * rows: [{ file, insertion, docx, pdf, note }]
 */
export function buildRunLogCsv(rows, meta = {}) {
  const lines = [CSV_COLUMNS.map(csvCell).join(';')];
  rows.forEach((row, index) => {
    lines.push([index + 1, row.file, row.insertion, row.docx, row.pdf, row.note ?? ''].map(csvCell).join(';'));
  });
  const summary = summarizeRows(rows) + (meta.stopped ? ' · обработка остановлена пользователем' : '');
  lines.push(['', summary, '', '', '', ''].map(csvCell).join(';'));
  const text = `\uFEFF${lines.join('\r\n')}\r\n`;
  return new TextEncoder().encode(text);
}

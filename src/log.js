const LOG_COLUMNS = [
  ['sourcePath', 'Исходный файл'],
  ['insertionResult', 'Вставка изображений'],
  ['docxCopyResult', 'Копия Word'],
  ['pdfResult', 'PDF-конвертация'],
  ['placementMode', 'Способ размещения'],
  ['docxOutputPath', 'Файл DOCX'],
  ['pdfOutputPath', 'Файл PDF'],
  ['notes', 'Комментарий'],
];

function csvCell(value) {
  const text = String(value ?? '');
  const safeText = /^[=+\-@]/.test(text.trimStart()) ? `'${text}` : text;
  return `"${safeText.replace(/"/g, '""')}"`;
}

/** Excel-friendly UTF-8 CSV using a semicolon delimiter for Russian locale defaults. */
export function buildProcessingLogCsv(rows) {
  const header = LOG_COLUMNS.map(([, title]) => csvCell(title)).join(';');
  const records = rows.map((row) => LOG_COLUMNS.map(([key]) => csvCell(row[key])).join(';'));
  return `\uFEFF${[header, ...records].join('\r\n')}\r\n`;
}

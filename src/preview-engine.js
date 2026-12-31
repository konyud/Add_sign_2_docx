const ENGINE_LABELS = Object.freeze({
  libreoffice: 'LibreOffice',
  word: 'Microsoft Office',
});

export function getWordConversionUnavailableReason({ local, apiAvailable, engine, engineAvailable }) {
  if (!local) return 'DOC и ODT можно преобразовать в DOCX только при локальном запуске приложения.';
  if (!engine || !Object.hasOwn(ENGINE_LABELS, engine)) {
    return 'Для DOC/ODT → DOCX выберите LibreOffice или Microsoft Office в разделе «Результат».';
  }
  if (!apiAvailable) return 'Не удалось подключиться к локальной службе преобразования. Перезапустите приложение и повторите проверку.';
  if (!engineAvailable) return `Выбранный движок «${ENGINE_LABELS[engine]}» недоступен для преобразования DOC/ODT в DOCX.`;
  return '';
}

export function getPdfPreviewUnavailableReason({ local, apiAvailable, engine, engineAvailable }) {
  if (!local) return 'PDF-предпросмотр через выбранный Word или LibreOffice доступен только при локальном запуске приложения.';
  if (!engine || !Object.hasOwn(ENGINE_LABELS, engine)) {
    return 'Для PDF-предпросмотра выберите LibreOffice или Microsoft Office в разделе «Результат».';
  }
  if (!apiAvailable) return 'Не удалось подключиться к локальной службе PDF-конвертации. Перезапустите приложение и повторите проверку.';
  if (!engineAvailable) return `Выбранный движок «${ENGINE_LABELS[engine]}» недоступен для PDF-предпросмотра.`;
  return '';
}

export function previewEngineLabel(engine) {
  return ENGINE_LABELS[engine] || 'движок не выбран';
}

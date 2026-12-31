const ENGINE_LABELS = Object.freeze({
  libreoffice: 'LibreOffice',
  word: 'Microsoft Office',
});

export function getPreviewUnavailableReason({ local, apiAvailable, engine, engineAvailable }) {
  if (!local) return 'Предпросмотр доступен только при локальном запуске приложения.';
  if (!engine || !Object.hasOwn(ENGINE_LABELS, engine)) {
    return 'Для предпросмотра выберите LibreOffice или Microsoft Office в разделе «Результат».';
  }
  if (!apiAvailable) return 'Не удалось подключиться к локальной службе приложения. Перезапустите приложение и повторите проверку.';
  if (!engineAvailable) return `Выбранный движок «${ENGINE_LABELS[engine]}» недоступен для предпросмотра.`;
  return '';
}

export function previewEngineLabel(engine) {
  return ENGINE_LABELS[engine] || 'движок не выбран';
}

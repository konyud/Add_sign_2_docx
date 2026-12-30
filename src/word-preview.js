export const WORD_PREVIEW_ENGINE = 'word';

export function getWordPreviewUnavailableReason({ local, apiAvailable, wordAvailable }) {
  if (!local) return 'Предпросмотр Microsoft Word доступен только при локальном запуске приложения.';
  if (!apiAvailable) return 'Не удалось подключиться к локальной службе приложения. Перезапустите приложение и повторите проверку.';
  if (!wordAvailable) return 'Для предпросмотра требуется установленный Microsoft Word.';
  return '';
}

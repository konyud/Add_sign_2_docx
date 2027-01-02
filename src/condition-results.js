export function summarizeConditionalFallback({ selections = [], placements = [], assets = [] } = {}) {
  const fallbackSelections = selections.filter((selection) => selection.usedFallback);
  if (!fallbackSelections.length) return null;

  const unmatchedSelections = fallbackSelections.filter((selection) => !selection.issue);
  const issueSelections = fallbackSelections.filter((selection) => selection.issue);
  const messages = [];
  if (unmatchedSelections.length) {
    messages.push('В доступной ячейке ФИО не нашлось совпадающего правила; применён файл по умолчанию. Возможна проблема с выбранной таблицей или ячейкой ФИО.');
  }
  if (issueSelections.length) {
    messages.push('Не удалось прочитать выбранную ячейку ФИО; применён файл по умолчанию. Проверьте, совпадает ли структура таблиц.');
  }

  const defaultFiles = fallbackSelections.map((selection) => {
    const placementIndex = placements.findIndex((placement) => placement.id === selection.placement?.id);
    const position = placementIndex >= 0 ? `позиция ${placementIndex + 1}` : 'позиция';
    const asset = assets.find((item) => item.id === selection.assetId);
    return `${position}: «${asset?.name || 'файл по умолчанию'}»`;
  });
  const issueDetails = issueSelections.map((selection) => {
    const placementIndex = placements.findIndex((placement) => placement.id === selection.placement?.id);
    const position = placementIndex >= 0 ? `позиция ${placementIndex + 1}` : 'позиция';
    return `${position}: ${selection.issue}`;
  });

  return {
    message: messages.join(' '),
    note: [
      messages.join(' '),
      `Файлы по умолчанию: ${defaultFiles.join('; ')}.`,
      issueDetails.length ? `Проблемы чтения ячейки: ${issueDetails.join('; ')}.` : '',
    ].filter(Boolean).join(' '),
  };
}

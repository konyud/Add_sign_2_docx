const SUCCESSFUL_INSERTION_RESULTS = new Set(['Вставлено', 'Вставлено с резервом']);

export function collectFailedSourceFiles(
  wordFiles,
  presentationFiles,
  logRowByFile,
  {
    wordPdfRequested = false,
    fallbackPdfRequested = false,
    presentationPdfRequested = false,
    insertionRequired = true,
  } = {},
) {
  const failedFiles = [];
  const seen = new Set();
  const add = (file) => {
    if (!seen.has(file)) {
      seen.add(file);
      failedFiles.push(file);
    }
  };

  for (const file of wordFiles) {
    const row = logRowByFile.get(file);
    const insertionFailed = insertionRequired && !SUCCESSFUL_INSERTION_RESULTS.has(row?.insertionResult);
    const wordCopyFailed = row?.docxCopyResult === 'Ошибка сохранения';
    const pdfWasRequested = wordPdfRequested
      || (fallbackPdfRequested && row?.insertionResult === 'Вставлено с резервом');
    const pdfFailed = pdfWasRequested && row?.pdfResult !== 'Создан';
    if (insertionFailed || wordCopyFailed || pdfFailed) add(file);
  }

  if (presentationPdfRequested) {
    for (const file of presentationFiles) {
      if (logRowByFile.get(file)?.pdfResult !== 'Создан') add(file);
    }
  }

  return failedFiles;
}

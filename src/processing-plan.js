export function buildProcessingPlan({
  wordFiles = [],
  powerPointFiles = [],
  hasPlacements = false,
  hasValidPlacement = false,
  keepDocxCopy = false,
  wordPdfSelected = false,
  wordPdfAvailable = false,
  powerPointPdfSelected = false,
  powerPointPdfAvailable = false,
} = {}) {
  const canConvertWordToPdf = Boolean(wordFiles.length && wordPdfSelected && wordPdfAvailable);
  const canConvertPowerPointToPdf = Boolean(powerPointFiles.length
    && powerPointPdfSelected && powerPointPdfAvailable);
  const conversionOnly = !hasPlacements;

  if (conversionOnly) {
    const selectedWordFiles = canConvertWordToPdf ? [...wordFiles] : [];
    const selectedPowerPointFiles = canConvertPowerPointToPdf ? [...powerPointFiles] : [];
    const taskCount = selectedWordFiles.length + selectedPowerPointFiles.length;
    return {
      mode: 'pdf-only',
      conversionOnly: true,
      wordFilesToProcess: selectedWordFiles,
      powerPointFilesToProcess: selectedPowerPointFiles,
      doWordPdf: selectedWordFiles.length > 0,
      doPowerPointPdf: selectedPowerPointFiles.length > 0,
      keepDocxCopy: false,
      taskCount,
      canProcess: taskCount > 0,
    };
  }

  const selectedPowerPointFiles = canConvertPowerPointToPdf ? [...powerPointFiles] : [];
  const doWordPdf = Boolean(canConvertWordToPdf);
  const taskCount = wordFiles.length + selectedPowerPointFiles.length;
  const canProcess = wordFiles.length
    ? Boolean(hasValidPlacement && (keepDocxCopy || doWordPdf))
    : selectedPowerPointFiles.length > 0;

  return {
    mode: 'signature',
    conversionOnly: false,
    wordFilesToProcess: [...wordFiles],
    powerPointFilesToProcess: selectedPowerPointFiles,
    doWordPdf,
    doPowerPointPdf: selectedPowerPointFiles.length > 0,
    keepDocxCopy: Boolean(keepDocxCopy),
    taskCount,
    canProcess,
  };
}

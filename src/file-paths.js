export function wordDocxOutputPath(relativePath) {
  return String(relativePath).replace(/\.(?:doc|odt)$/i, '.docx');
}

export function siblingPdfOutputPath(relativePath) {
  return String(relativePath).replace(/\.(?:docx?|odt|odp|pptx?)$/i, '.pdf');
}

export function presentationPdfOutputPath(relativePath) {
  const pdfPath = siblingPdfOutputPath(relativePath);
  const slash = pdfPath.lastIndexOf('/');
  const directory = slash >= 0 ? pdfPath.slice(0, slash + 1) : '';
  const filename = slash >= 0 ? pdfPath.slice(slash + 1) : pdfPath;
  const stem = filename.replace(/\.pdf$/i, '').replace(/\s+\((?:PowerPoint|Impress)(?:\s+\d+)?\)$/i, '');
  return `${directory}${stem} (PowerPoint).pdf`;
}

export function powerPointPdfOutputPath(relativePath) {
  return presentationPdfOutputPath(relativePath);
}

export function reservePresentationPdfOutputPath(requestedPath, isTaken) {
  const slash = requestedPath.lastIndexOf('/');
  const directory = slash >= 0 ? requestedPath.slice(0, slash + 1) : '';
  const filename = slash >= 0 ? requestedPath.slice(slash + 1) : requestedPath;
  const rawStem = filename.replace(/\.pdf$/i, '');
  const existingLabel = rawStem.match(/\s+\((?:PowerPoint|Impress)(?:\s+(\d+))?\)$/i);
  const stem = existingLabel ? rawStem.slice(0, existingLabel.index) : rawStem;
  const existingIndex = Number(existingLabel?.[1] || 1);
  const makeCandidate = (index) => `${directory}${stem} (PowerPoint${index > 1 ? ` ${index}` : ''}).pdf`;
  let index = existingIndex;
  let candidate = makeCandidate(index);
  while (isTaken(candidate)) {
    index = Math.max(2, index + 1);
    candidate = makeCandidate(index);
  }
  return candidate;
}

export function reservePowerPointPdfOutputPath(requestedPath, isTaken) {
  return reservePresentationPdfOutputPath(requestedPath, isTaken);
}

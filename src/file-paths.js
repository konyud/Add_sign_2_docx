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
  const stem = filename.replace(/\.pdf$/i, '');
  const extension = String(relativePath).split('.').pop()?.toLowerCase();
  const label = extension === 'odp' ? 'Impress' : 'PowerPoint';
  const labeledStem = new RegExp(`\\s+\\(${label}\\)$`, 'i').test(stem) ? stem : `${stem} (${label})`;
  return `${directory}${labeledStem}.pdf`;
}

export function powerPointPdfOutputPath(relativePath) {
  return presentationPdfOutputPath(relativePath);
}

export function reservePresentationPdfOutputPath(requestedPath, isTaken) {
  if (!isTaken(requestedPath)) return requestedPath;
  const slash = requestedPath.lastIndexOf('/');
  const directory = slash >= 0 ? requestedPath.slice(0, slash + 1) : '';
  const filename = slash >= 0 ? requestedPath.slice(slash + 1) : requestedPath;
  const label = filename.match(/\s+\((PowerPoint|Impress)\)\.pdf$/i)?.[1] || 'PowerPoint';
  const stem = filename.replace(/\.pdf$/i, '').replace(/\s+\((?:PowerPoint|Impress)\)$/i, '');
  let index = 2;
  let candidate = `${directory}${stem} (${label} ${index}).pdf`;
  while (isTaken(candidate)) {
    index += 1;
    candidate = `${directory}${stem} (${label} ${index}).pdf`;
  }
  return candidate;
}

export function reservePowerPointPdfOutputPath(requestedPath, isTaken) {
  return reservePresentationPdfOutputPath(requestedPath, isTaken);
}

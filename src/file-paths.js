export function wordDocxOutputPath(relativePath) {
  return String(relativePath).replace(/\.doc$/i, '.docx');
}

export function siblingPdfOutputPath(relativePath) {
  return String(relativePath).replace(/\.(?:docx?|pptx?)$/i, '.pdf');
}

export function powerPointPdfOutputPath(relativePath) {
  const pdfPath = siblingPdfOutputPath(relativePath);
  const slash = pdfPath.lastIndexOf('/');
  const directory = slash >= 0 ? pdfPath.slice(0, slash + 1) : '';
  const filename = slash >= 0 ? pdfPath.slice(slash + 1) : pdfPath;
  const stem = filename.replace(/\.pdf$/i, '');
  const labeledStem = /\s+\(PowerPoint\)$/i.test(stem) ? stem : `${stem} (PowerPoint)`;
  return `${directory}${labeledStem}.pdf`;
}

export function reservePowerPointPdfOutputPath(requestedPath, isTaken) {
  if (!isTaken(requestedPath)) return requestedPath;
  const slash = requestedPath.lastIndexOf('/');
  const directory = slash >= 0 ? requestedPath.slice(0, slash + 1) : '';
  const filename = slash >= 0 ? requestedPath.slice(slash + 1) : requestedPath;
  const stem = filename.replace(/\.pdf$/i, '').replace(/\s+\(PowerPoint\)$/i, '');
  let index = 2;
  let candidate = `${directory}${stem} (PowerPoint ${index}).pdf`;
  while (isTaken(candidate)) {
    index += 1;
    candidate = `${directory}${stem} (PowerPoint ${index}).pdf`;
  }
  return candidate;
}

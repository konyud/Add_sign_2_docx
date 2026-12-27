export function resolveDocxConversionEngine({ libreOffice = false, word = false } = {}) {
  if (libreOffice) return 'libreoffice';
  if (word) return 'word';
  return null;
}

export function resolvePresentationPdfEngine({ libreOffice = false, wordSelected = false, powerPoint = false } = {}) {
  if (libreOffice) return 'libreoffice';
  if (wordSelected && powerPoint) return 'powerpoint';
  return null;
}

const PDF_DOCUMENT_EXTENSIONS = new Set(['docx', 'odt']);
const PRESENTATION_EXTENSIONS = new Set(['odp', 'ppt', 'pptx']);
const LIBREOFFICE_PDF_EXTENSIONS = new Set([...PDF_DOCUMENT_EXTENSIONS, ...PRESENTATION_EXTENSIONS]);

export function normalizePdfEngine(engine) {
  if (engine === 'libreoffice') return 'libreoffice';
  if (engine === 'office' || engine === 'word') return 'office';
  return null;
}

export function resolveDocxConversionEngine({ engine, libreOffice = false, word = false } = {}) {
  const selectedEngine = normalizePdfEngine(engine);
  if (selectedEngine === 'libreoffice') return libreOffice ? 'libreoffice' : null;
  if (selectedEngine === 'office') return word ? 'word' : null;
  return null;
}

export function resolvePresentationPdfEngine({ engine, libreOffice = false, powerPoint = false } = {}) {
  const selectedEngine = normalizePdfEngine(engine);
  if (selectedEngine === 'libreoffice') return libreOffice ? 'libreoffice' : null;
  if (selectedEngine === 'office') return powerPoint ? 'powerpoint' : null;
  return null;
}

export function resolvePdfConversionEngine({
  engine,
  extension,
  libreOffice = false,
  word = false,
  powerPoint = false,
} = {}) {
  const selectedEngine = normalizePdfEngine(engine);
  const normalizedExtension = String(extension || '').replace(/^\./, '').toLowerCase();
  if (selectedEngine === 'libreoffice') {
    return libreOffice && LIBREOFFICE_PDF_EXTENSIONS.has(normalizedExtension) ? 'libreoffice' : null;
  }
  if (selectedEngine !== 'office') return null;
  if (PDF_DOCUMENT_EXTENSIONS.has(normalizedExtension)) return word ? 'word' : null;
  if (PRESENTATION_EXTENSIONS.has(normalizedExtension)) return powerPoint ? 'powerpoint' : null;
  return null;
}

export function isOfficeEngineAvailable({ libreOffice = false, word = false, powerPoint = false } = {}, engine) {
  const selectedEngine = normalizePdfEngine(engine);
  if (selectedEngine === 'libreoffice') return Boolean(libreOffice);
  if (selectedEngine === 'office') return Boolean(word || powerPoint);
  return false;
}

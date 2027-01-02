import JSZip from 'jszip';

const WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const WORD_MIME_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
export const CELL_GUIDE_COLOR_LEVELS = 20;
export const CELL_GUIDE_COLOR_BASE = 32;
export const CELL_GUIDE_COLOR_STEP = 11;
export const CELL_GUIDE_COLOR_TOLERANCE = 4;
export const CELL_GUIDE_MAX_CELLS = CELL_GUIDE_COLOR_LEVELS ** 3;
const CELLS_AFTER_SHADING = new Set([
  'noWrap', 'tcMar', 'textDirection', 'tcFitText', 'vAlign', 'hideMark',
  'headers', 'cellIns', 'cellDel', 'cellMerge', 'tcPrChange',
]);

export function cellGuideColor(ordinal) {
  if (!Number.isSafeInteger(ordinal) || ordinal < 0 || ordinal >= CELL_GUIDE_MAX_CELLS) {
    throw new RangeError('В документе слишком много ячеек для карты границ из PDF.');
  }
  return {
    red: CELL_GUIDE_COLOR_BASE + (ordinal % CELL_GUIDE_COLOR_LEVELS) * CELL_GUIDE_COLOR_STEP,
    green: CELL_GUIDE_COLOR_BASE + (Math.floor(ordinal / CELL_GUIDE_COLOR_LEVELS) % CELL_GUIDE_COLOR_LEVELS) * CELL_GUIDE_COLOR_STEP,
    blue: CELL_GUIDE_COLOR_BASE + (Math.floor(ordinal / (CELL_GUIDE_COLOR_LEVELS ** 2)) % CELL_GUIDE_COLOR_LEVELS) * CELL_GUIDE_COLOR_STEP,
  };
}

export function cellGuideOrdinalFromRgb(red, green, blue) {
  if (!Number.isFinite(red) || !Number.isFinite(green) || !Number.isFinite(blue)) return null;
  const redLevel = Math.round((red - CELL_GUIDE_COLOR_BASE) / CELL_GUIDE_COLOR_STEP);
  const greenLevel = Math.round((green - CELL_GUIDE_COLOR_BASE) / CELL_GUIDE_COLOR_STEP);
  const blueLevel = Math.round((blue - CELL_GUIDE_COLOR_BASE) / CELL_GUIDE_COLOR_STEP);
  if (redLevel < 0 || redLevel >= CELL_GUIDE_COLOR_LEVELS
    || greenLevel < 0 || greenLevel >= CELL_GUIDE_COLOR_LEVELS
    || blueLevel < 0 || blueLevel >= CELL_GUIDE_COLOR_LEVELS
    || Math.abs(red - CELL_GUIDE_COLOR_BASE - redLevel * CELL_GUIDE_COLOR_STEP) > CELL_GUIDE_COLOR_TOLERANCE
    || Math.abs(green - CELL_GUIDE_COLOR_BASE - greenLevel * CELL_GUIDE_COLOR_STEP) > CELL_GUIDE_COLOR_TOLERANCE
    || Math.abs(blue - CELL_GUIDE_COLOR_BASE - blueLevel * CELL_GUIDE_COLOR_STEP) > CELL_GUIDE_COLOR_TOLERANCE) return null;
  return redLevel + greenLevel * CELL_GUIDE_COLOR_LEVELS + blueLevel * (CELL_GUIDE_COLOR_LEVELS ** 2);
}

function descendantsOutsideNestedTables(root, localName, wordNs = WORD_NS) {
  const result = [];
  const walk = (node) => {
    for (const child of Array.from(node?.childNodes || [])) {
      if (child.nodeType !== 1) continue;
      if (child.namespaceURI === wordNs && child.localName === 'tbl') continue;
      if (child.namespaceURI === wordNs && child.localName === localName) {
        result.push(child);
        continue;
      }
      walk(child);
    }
  };
  walk(root);
  return result;
}

function directChildren(node, namespace, localName) {
  return Array.from(node?.childNodes || []).filter((child) => (
    child.nodeType === 1 && child.namespaceURI === namespace
      && (localName == null || child.localName === localName)
  ));
}

function wordChild(node, localName, wordNs = WORD_NS) {
  return directChildren(node, wordNs, localName)[0] || null;
}

function insertShadingInSchemaOrder(properties, shading, wordNs = WORD_NS) {
  const next = directChildren(properties, wordNs)
    .find((child) => CELLS_AFTER_SHADING.has(child.localName));
  if (next) properties.insertBefore(shading, next);
  else properties.appendChild(shading);
}

function setWordAttribute(element, wordNs, localName, value) {
  element.setAttributeNS(wordNs, `w:${localName}`, String(value));
}

function applyCellColor(xml, cell, color, wordNs = WORD_NS) {
  let properties = wordChild(cell, 'tcPr', wordNs);
  if (!properties) {
    properties = xml.createElementNS(wordNs, 'w:tcPr');
    const firstElement = directChildren(cell, wordNs)[0];
    if (firstElement) cell.insertBefore(properties, firstElement);
    else cell.appendChild(properties);
  }
  let shading = wordChild(properties, 'shd', wordNs);
  if (!shading) {
    shading = xml.createElementNS(wordNs, 'w:shd');
    insertShadingInSchemaOrder(properties, shading, wordNs);
  }
  for (const attribute of Array.from(shading.attributes || [])) {
    if (attribute.localName.startsWith('theme')) shading.removeAttributeNode(attribute);
  }
  setWordAttribute(shading, wordNs, 'val', 'clear');
  setWordAttribute(shading, wordNs, 'color', 'auto');
  setWordAttribute(shading, wordNs, 'fill', [color.red, color.green, color.blue]
    .map((value) => value.toString(16).padStart(2, '0')).join('').toUpperCase());
}

/**
 * Make an in-memory DOCX copy whose table cells have distinct fills. Word lays out
 * the copy normally; a PDF.js raster pass can then recover exact per-cell rectangles.
 */
export async function createCellGuideDocx(input, {
  DOMParserClass = globalThis.DOMParser,
  XMLSerializerClass = globalThis.XMLSerializer,
} = {}) {
  if (typeof DOMParserClass !== 'function' || typeof XMLSerializerClass !== 'function') {
    throw new Error('XML-парсер недоступен для подготовки карты ячеек.');
  }
  const zip = await JSZip.loadAsync(input);
  const entry = zip.file('word/document.xml');
  if (!entry) throw new Error('В DOCX не найден word/document.xml.');
  const xmlText = await entry.async('string');
  const xml = new DOMParserClass().parseFromString(xmlText, 'application/xml');
  if (xml.getElementsByTagName('parsererror').length) {
    throw new Error('Не удалось прочитать структуру DOCX для карты ячеек.');
  }
  const wordNs = xml.documentElement.lookupNamespaceURI('w') || WORD_NS;
  const body = xml.getElementsByTagNameNS(wordNs, 'body')[0];
  if (!body) throw new Error('В DOCX не найден основной текст документа.');

  const tableNodes = Array.from(body.getElementsByTagNameNS(wordNs, 'tbl'));
  const tables = [];
  const cells = [];
  let ordinal = 0;
  for (let tableIndex = 0; tableIndex < tableNodes.length; tableIndex += 1) {
    const rows = descendantsOutsideNestedTables(tableNodes[tableIndex], 'tr', wordNs);
    const cellCounts = [];
    for (let rowIndex = 0; rowIndex < rows.length; rowIndex += 1) {
      const rowCells = descendantsOutsideNestedTables(rows[rowIndex], 'tc', wordNs);
      cellCounts.push(rowCells.length);
      for (let cellIndex = 0; cellIndex < rowCells.length; cellIndex += 1) {
        const color = cellGuideColor(ordinal);
        applyCellColor(xml, rowCells[cellIndex], color, wordNs);
        cells.push({ tableIndex, rowIndex, cellIndex, ordinal, ...color });
        ordinal += 1;
      }
    }
    tables.push({ tableIndex, rowCount: rows.length, cellCounts });
  }
  if (cells.length === 0) throw new Error('В DOCX не найдено ячеек таблицы.');

  zip.file('word/document.xml', new XMLSerializerClass().serializeToString(xml));
  const bytes = await zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 3 },
  });
  return {
    bytes,
    mimeType: WORD_MIME_TYPE,
    manifest: { tableCount: tables.length, tables, cells },
  };
}

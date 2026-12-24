import JSZip from 'jszip';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC_NS = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const EMU_PER_TWIP = 635;
const DEFAULT_PAGE = { width: 11906, height: 16838 };

function parseXml(source, label) {
  const xml = new DOMParser().parseFromString(source, 'application/xml');
  const error = xml.getElementsByTagName('parsererror')[0];
  if (error) throw new Error(`Не удалось прочитать XML ${label}: ${error.textContent || 'ошибка формата'}`);
  return xml;
}

function elementChildren(node) {
  return Array.from(node?.childNodes || []).filter((child) => child.nodeType === 1);
}

function directChild(parent, namespace, localName) {
  if (!parent) return null;
  for (const child of elementChildren(parent)) {
    if (child.localName === localName && (!namespace || child.namespaceURI === namespace)) return child;
  }
  return null;
}

function paragraphElements(root, namespace) {
  const found = [];
  const walk = (node) => {
    for (const child of elementChildren(node)) {
      if (child !== root && child.namespaceURI === namespace && child.localName === 'p') continue;
      found.push(child);
      walk(child);
    }
  };
  walk(root);
  return found;
}

function isOn(value) {
  return value == null || !['0', 'false', 'off', 'none'].includes(String(value).toLowerCase());
}

function pageSizeFromSection(section, wordNs) {
  const pgSz = directChild(section, wordNs, 'pgSz');
  if (!pgSz) return { ...DEFAULT_PAGE };
  const width = Number(pgSz.getAttributeNS(wordNs, 'w') || pgSz.getAttribute('w:w') || pgSz.getAttribute('w'));
  const height = Number(pgSz.getAttributeNS(wordNs, 'h') || pgSz.getAttribute('w:h') || pgSz.getAttribute('h'));
  return {
    width: Number.isFinite(width) && width > 0 ? width : DEFAULT_PAGE.width,
    height: Number.isFinite(height) && height > 0 ? height : DEFAULT_PAGE.height,
  };
}

function sectionPageBreak(section, wordNs) {
  if (!section) return false;
  const type = directChild(section, wordNs, 'type');
  const value = type?.getAttributeNS(wordNs, 'val') || type?.getAttribute('w:val') || type?.getAttribute('val') || 'nextPage';
  return value !== 'continuous' && value !== 'nextColumn';
}

function hasPageBreakBefore(paragraph, wordNs) {
  const pPr = directChild(paragraph, wordNs, 'pPr');
  const flag = directChild(pPr, wordNs, 'pageBreakBefore');
  return flag ? isOn(flag.getAttributeNS(wordNs, 'val') ?? flag.getAttribute('w:val') ?? flag.getAttribute('val')) : false;
}

function paragraphBreakCount(paragraph, wordNs) {
  const elements = paragraphElements(paragraph, wordNs);
  const manual = elements.filter((node) => {
    if (node.namespaceURI !== wordNs || node.localName !== 'br') return false;
    const type = node.getAttributeNS(wordNs, 'type') || node.getAttribute('w:type') || node.getAttribute('type');
    return type === 'page';
  }).length;
  const rendered = elements.filter((node) => node.namespaceURI === wordNs && node.localName === 'lastRenderedPageBreak').length;
  // Word may preserve a rendered break beside an explicit break; count one representation only.
  return manual || rendered;
}

function paragraphHasContentAfterBreak(paragraph, wordNs) {
  const elements = paragraphElements(paragraph, wordNs);
  const markers = elements.filter((node) => {
    if (node.namespaceURI !== wordNs) return false;
    if (node.localName === 'lastRenderedPageBreak') return true;
    if (node.localName !== 'br') return false;
    const type = node.getAttributeNS(wordNs, 'type') || node.getAttribute('w:type') || node.getAttribute('type');
    return type === 'page';
  });
  const lastMarker = markers.at(-1);
  if (!lastMarker) return false;
  const markerIndex = elements.indexOf(lastMarker);
  return elements.slice(markerIndex + 1).some((node) => (
    node.namespaceURI === wordNs && node.localName === 't' && (node.textContent || '').trim()
  ));
}

function getSectionForParagraphs(paragraphs, body, wordNs) {
  const bodySectPr = directChild(body, wordNs, 'sectPr');
  const sectionPerParagraph = new Array(paragraphs.length);
  let start = 0;
  let lastSection = null;

  for (let index = 0; index < paragraphs.length; index += 1) {
    const pPr = directChild(paragraphs[index], wordNs, 'pPr');
    const section = directChild(pPr, wordNs, 'sectPr');
    if (!section) continue;
    lastSection = section;
    for (let current = start; current <= index; current += 1) sectionPerParagraph[current] = section;
    start = index + 1;
  }

  const finalSection = bodySectPr || lastSection;
  for (let index = start; index < paragraphs.length; index += 1) sectionPerParagraph[index] = finalSection;
  for (let index = 0; index < sectionPerParagraph.length; index += 1) {
    if (!sectionPerParagraph[index]) sectionPerParagraph[index] = finalSection;
  }
  return sectionPerParagraph;
}

function addPage(pages, pageIndex) {
  while (pages.length <= pageIndex) {
    pages.push({ index: pages.length, paragraphs: [], continuationFrom: null, size: null });
  }
  return pages[pageIndex];
}

function wordAttribute(element, wordNs, name) {
  return element?.getAttributeNS(wordNs, name) ?? element?.getAttribute(`w:${name}`) ?? element?.getAttribute(name);
}

function tableDescendants(root, wordNs, localName, skipNestedTables = true) {
  const result = [];
  const walk = (node) => {
    for (const child of elementChildren(node)) {
      if (child.namespaceURI === wordNs && child.localName === 'tbl' && skipNestedTables) continue;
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

function tableStructures(body, wordNs) {
  return Array.from(body.getElementsByTagNameNS(wordNs, 'tbl')).map((tableNode, tableIndex) => ({
    tableIndex,
    node: tableNode,
    rows: tableDescendants(tableNode, wordNs, 'tr')
      .map((rowNode, rowIndex) => {
        const rowProperties = tableDescendants(rowNode, wordNs, 'trPr')[0] || directChild(rowNode, wordNs, 'trPr');
        const gridBefore = Number(wordAttribute(directChild(rowProperties, wordNs, 'gridBefore'), wordNs, 'val') || 0);
        const gridAfter = Number(wordAttribute(directChild(rowProperties, wordNs, 'gridAfter'), wordNs, 'val') || 0);
        return {
          rowIndex,
          node: rowNode,
          gridBefore: Number.isFinite(gridBefore) ? gridBefore : 0,
          gridAfter: Number.isFinite(gridAfter) ? gridAfter : 0,
          cells: tableDescendants(rowNode, wordNs, 'tc'),
        };
      }),
  }));
}

/**
 * Build a best-effort map between Word's stored page-break markers and paragraphs.
 * The map intentionally does not invent auto-pagination: DOCX normally stores lastRenderedPageBreak
 * markers, but documents without them cannot safely target an arbitrary later page.
 */
export function analyzeWordXml(documentXml) {
  const root = documentXml.documentElement;
  const wordNs = root.lookupNamespaceURI('w') || W_NS;
  const body = documentXml.getElementsByTagNameNS(wordNs, 'body')[0];
  if (!body) throw new Error('В DOCX не найден основной текст документа.');

  const paragraphs = Array.from(body.getElementsByTagNameNS(wordNs, 'p'));
  const tables = tableStructures(body, wordNs);
  const sectionPerParagraph = getSectionForParagraphs(paragraphs, body, wordNs);
  const pages = [];
  let pageIndex = 0;
  let pageHasParagraph = false;
  addPage(pages, pageIndex);

  for (let index = 0; index < paragraphs.length; index += 1) {
    const paragraph = paragraphs[index];
    if (hasPageBreakBefore(paragraph, wordNs) && pageHasParagraph) {
      pageIndex += 1;
      pageHasParagraph = false;
    }

    const page = addPage(pages, pageIndex);
    page.paragraphs.push({ node: paragraph, index });
    pageHasParagraph = true;
    if (!page.size) page.size = pageSizeFromSection(sectionPerParagraph[index], wordNs);

    const breaks = paragraphBreakCount(paragraph, wordNs);
    const section = directChild(directChild(paragraph, wordNs, 'pPr'), wordNs, 'sectPr');
    const nextSectionSize = index < paragraphs.length - 1
      ? pageSizeFromSection(sectionPerParagraph[index + 1], wordNs)
      : null;
    const currentSectionSize = pageSizeFromSection(sectionPerParagraph[index], wordNs);
    const sectionPageSizeChanged = Boolean(nextSectionSize && (
      currentSectionSize.width !== nextSectionSize.width || currentSectionSize.height !== nextSectionSize.height
    ));
    const sectionStartsNewPage = sectionPageBreak(section, wordNs) || sectionPageSizeChanged;
    const hasFollowingParagraph = index < paragraphs.length - 1;
    const hasContinuation = breaks > 0 && paragraphHasContentAfterBreak(paragraph, wordNs);

    if (breaks > 0 && (hasFollowingParagraph || hasContinuation)) {
      pageIndex += breaks;
      const nextPage = addPage(pages, pageIndex);
      nextPage.continuationFrom = hasContinuation ? paragraph : null;
      nextPage.size = pageSizeFromSection(sectionPerParagraph[index], wordNs);
      pageHasParagraph = hasContinuation;
    } else if (sectionStartsNewPage && hasFollowingParagraph) {
      pageIndex += 1;
      addPage(pages, pageIndex);
      pageHasParagraph = false;
    }
  }

  const usablePages = pages.filter((page) => page.paragraphs.length > 0 || page.continuationFrom);
  if (usablePages.length === 0) {
    usablePages.push({ index: 0, paragraphs: [], continuationFrom: null, size: DEFAULT_PAGE });
  }
  usablePages.forEach((page, index) => {
    page.index = index;
    if (!page.size) {
      const nearest = page.paragraphs[0]?.index ?? paragraphs.findIndex((p) => p === page.continuationFrom);
      page.size = nearest >= 0 ? pageSizeFromSection(sectionPerParagraph[nearest], wordNs) : { ...DEFAULT_PAGE };
    }
  });

  return { wordNs, body, paragraphs, tables, sectionPerParagraph, pages: usablePages, pageCount: usablePages.length };
}

function createElement(xml, namespace, prefix, localName) {
  return xml.createElementNS(namespace, `${prefix}:${localName}`);
}

function append(parent, child) {
  parent.appendChild(child);
  return child;
}

function createAnchorRun(xml, { relationshipId, placement, asset, pageSize, drawingId, imageWidth, cellAnchor = null }) {
  const wordNs = xml.documentElement.lookupNamespaceURI('w') || W_NS;
  const run = createElement(xml, wordNs, 'w', 'r');
  const drawing = append(run, createElement(xml, wordNs, 'w', 'drawing'));
  const anchor = append(drawing, createElement(xml, WP_NS, 'wp', 'anchor'));
  anchor.setAttribute('distT', '0');
  anchor.setAttribute('distB', '0');
  anchor.setAttribute('distL', '0');
  anchor.setAttribute('distR', '0');
  anchor.setAttribute('simplePos', '0');
  anchor.setAttribute('relativeHeight', String(251658240 + drawingId));
  anchor.setAttribute('behindDoc', '0');
  anchor.setAttribute('locked', '0');
  // Anchoring the run in the selected cell and using paragraph-relative Y lets it follow table reflow.
  anchor.setAttribute('layoutInCell', cellAnchor ? '1' : '0');
  anchor.setAttribute('allowOverlap', '1');

  const pageWidthEmu = pageSize.width * EMU_PER_TWIP;
  const pageHeightEmu = pageSize.height * EMU_PER_TWIP;
  const cellOffset = (value) => Number.isFinite(Number(value)) ? Math.round(Number(value)) : 0;
  const x = cellAnchor ? cellOffset(cellAnchor.offsetXEmu) : Math.max(0, Math.round(placement.x * pageWidthEmu));
  const y = cellAnchor ? cellOffset(cellAnchor.offsetYEmu) : Math.max(0, Math.round(placement.y * pageHeightEmu));
  const width = Math.max(1, Math.round(imageWidth ?? placement.width * pageWidthEmu));
  const height = Math.max(1, Math.round(width / asset.aspectRatio));

  const simplePos = append(anchor, createElement(xml, WP_NS, 'wp', 'simplePos'));
  simplePos.setAttribute('x', '0');
  simplePos.setAttribute('y', '0');

  const posH = append(anchor, createElement(xml, WP_NS, 'wp', 'positionH'));
  posH.setAttribute('relativeFrom', cellAnchor ? 'character' : 'page');
  append(posH, createElement(xml, WP_NS, 'wp', 'posOffset')).textContent = String(x);
  const posV = append(anchor, createElement(xml, WP_NS, 'wp', 'positionV'));
  posV.setAttribute('relativeFrom', cellAnchor ? 'paragraph' : 'page');
  append(posV, createElement(xml, WP_NS, 'wp', 'posOffset')).textContent = String(y);

  const extent = append(anchor, createElement(xml, WP_NS, 'wp', 'extent'));
  extent.setAttribute('cx', String(width));
  extent.setAttribute('cy', String(height));
  const effectExtent = append(anchor, createElement(xml, WP_NS, 'wp', 'effectExtent'));
  effectExtent.setAttribute('l', '0');
  effectExtent.setAttribute('t', '0');
  effectExtent.setAttribute('r', '0');
  effectExtent.setAttribute('b', '0');
  append(anchor, createElement(xml, WP_NS, 'wp', 'wrapNone'));

  const docPr = append(anchor, createElement(xml, WP_NS, 'wp', 'docPr'));
  docPr.setAttribute('id', String(drawingId));
  docPr.setAttribute('name', `Подпись ${drawingId}`);
  docPr.setAttribute('descr', asset.name || 'Подпись или печать');

  const frameLocks = append(anchor, createElement(xml, WP_NS, 'wp', 'cNvGraphicFramePr'));
  const lock = append(frameLocks, createElement(xml, A_NS, 'a', 'graphicFrameLocks'));
  lock.setAttribute('noChangeAspect', '1');

  const graphic = append(anchor, createElement(xml, A_NS, 'a', 'graphic'));
  const graphicData = append(graphic, createElement(xml, A_NS, 'a', 'graphicData'));
  graphicData.setAttribute('uri', PIC_NS);
  const picture = append(graphicData, createElement(xml, PIC_NS, 'pic', 'pic'));

  const nonVisual = append(picture, createElement(xml, PIC_NS, 'pic', 'nvPicPr'));
  const pictureProperties = append(nonVisual, createElement(xml, PIC_NS, 'pic', 'cNvPr'));
  pictureProperties.setAttribute('id', String(drawingId));
  pictureProperties.setAttribute('name', asset.name || `signature-${drawingId}`);
  const pictureLocks = append(nonVisual, createElement(xml, PIC_NS, 'pic', 'cNvPicPr'));
  const pictureLock = append(pictureLocks, createElement(xml, A_NS, 'a', 'picLocks'));
  pictureLock.setAttribute('noChangeAspect', '1');
  pictureLock.setAttribute('noChangeArrowheads', '1');

  const blipFill = append(picture, createElement(xml, PIC_NS, 'pic', 'blipFill'));
  const blip = append(blipFill, createElement(xml, A_NS, 'a', 'blip'));
  blip.setAttributeNS(R_NS, 'r:embed', relationshipId);
  const stretch = append(blipFill, createElement(xml, A_NS, 'a', 'stretch'));
  append(stretch, createElement(xml, A_NS, 'a', 'fillRect'));

  const shapeProperties = append(picture, createElement(xml, PIC_NS, 'pic', 'spPr'));
  const transform = append(shapeProperties, createElement(xml, A_NS, 'a', 'xfrm'));
  const offset = append(transform, createElement(xml, A_NS, 'a', 'off'));
  offset.setAttribute('x', '0');
  offset.setAttribute('y', '0');
  const pictureExtent = append(transform, createElement(xml, A_NS, 'a', 'ext'));
  pictureExtent.setAttribute('cx', String(width));
  pictureExtent.setAttribute('cy', String(height));
  const geometry = append(shapeProperties, createElement(xml, A_NS, 'a', 'prstGeom'));
  geometry.setAttribute('prst', 'rect');
  append(geometry, createElement(xml, A_NS, 'a', 'avLst'));

  return run;
}

function createRelationshipsDocument() {
  const xml = document.implementation.createDocument(RELS_NS, 'Relationships', null);
  return xml;
}

function relationshipNextId(root) {
  const ids = Array.from(root.getElementsByTagNameNS(RELS_NS, 'Relationship')).map((item) => item.getAttribute('Id'));
  let index = 1;
  while (ids.includes(`rId${index}`)) index += 1;
  return `rId${index}`;
}

function ensureContentType(contentTypesXml, extension, contentType) {
  const root = contentTypesXml.documentElement;
  const exists = Array.from(root.getElementsByTagNameNS(CT_NS, 'Default'))
    .some((node) => node.getAttribute('Extension')?.toLowerCase() === extension.toLowerCase());
  if (exists) return;
  const element = contentTypesXml.createElementNS(root.namespaceURI || CT_NS, 'Default');
  element.setAttribute('Extension', extension);
  element.setAttribute('ContentType', contentType);
  const firstOverride = elementChildren(root).find((node) => node.localName === 'Override');
  root.insertBefore(element, firstOverride || null);
}

function nextMediaName(zip, extension, startIndex) {
  let index = startIndex;
  let name = `word/media/signflow-image-${index}.${extension}`;
  while (zip.file(name)) {
    index += 1;
    name = `word/media/signflow-image-${index}.${extension}`;
  }
  return { name, nextIndex: index + 1 };
}

function addParagraphAfter(xml, paragraph, body, wordNs) {
  const newParagraph = xml.createElementNS(wordNs, 'w:p');
  const parent = paragraph?.parentNode || body;
  if (paragraph?.parentNode) {
    const next = paragraph.nextSibling;
    parent.insertBefore(newParagraph, next);
  } else {
    const bodySectPr = directChild(body, wordNs, 'sectPr');
    parent.insertBefore(newParagraph, bodySectPr || null);
  }
  return newParagraph;
}

/** Самая внешняя таблица, внутри которой лежит абзац, либо null. */
function outermostTable(paragraph, body, wordNs) {
  let table = null;
  for (let node = paragraph.parentNode; node && node !== body; node = node.parentNode) {
    if (node.namespaceURI === wordNs && node.localName === 'tbl') table = node;
  }
  return table;
}

function isInsideTextBox(paragraph, body, wordNs) {
  for (let node = paragraph.parentNode; node && node !== body; node = node.parentNode) {
    if (node.namespaceURI === wordNs && node.localName === 'txbxContent') return true;
  }
  return false;
}

/** Пустой абзац высотой 1 пт: держит якорь перед таблицей, практически не сдвигая вёрстку. */
function createAnchorParagraph(xml, wordNs) {
  const paragraph = xml.createElementNS(wordNs, 'w:p');
  const properties = append(paragraph, xml.createElementNS(wordNs, 'w:pPr'));
  const spacing = append(properties, xml.createElementNS(wordNs, 'w:spacing'));
  for (const [name, value] of [['before', '0'], ['after', '0'], ['line', '20'], ['lineRule', 'exact']]) {
    spacing.setAttributeNS(wordNs, `w:${name}`, value);
  }
  const runProperties = append(properties, xml.createElementNS(wordNs, 'w:rPr'));
  append(runProperties, xml.createElementNS(wordNs, 'w:sz')).setAttributeNS(wordNs, 'w:val', '2');
  return paragraph;
}

/**
 * Абзац страницы, к которому можно привязать изображение координатами листа.
 * Якорь внутри таблицы не годится: в режиме совместимости 15 (Word 2013+) layoutInCell="0"
 * игнорируется, и «координаты страницы» отсчитываются от ячейки — подпись уезжает.
 */
function pageAnchorParagraph(xml, page, body, wordNs) {
  const first = page.paragraphs[0]?.node || null;
  if (!first) return null;
  const table = outermostTable(first, body, wordNs);
  if (!table && !isInsideTextBox(first, body, wordNs)) return first;

  if (page.index === 0 && table) {
    // Документ начинается с таблицы: абзац перед ней гарантированно на первой странице,
    // а абзац после неё в файле без сохранённой разбивки мог бы оказаться уже на другой.
    const anchor = createAnchorParagraph(xml, wordNs);
    table.parentNode.insertBefore(anchor, table);
    page.paragraphs.unshift({ node: anchor, index: -1 });
    return anchor;
  }
  const outside = page.paragraphs.find(({ node }) => (
    !outermostTable(node, body, wordNs) && !isInsideTextBox(node, body, wordNs)
  ));
  return outside?.node || first;
}

function getDrawingId(xml) {
  const existing = Array.from(xml.getElementsByTagNameNS(WP_NS, 'docPr'))
    .map((node) => Number(node.getAttribute('id')))
    .filter((id) => Number.isFinite(id));
  return Math.max(0, ...existing) + 1;
}

function getAssetContentType(extension) {
  return extension === 'png' ? 'image/png' : 'image/jpeg';
}

/** Код ошибки «выбранная ячейка не найдена в обрабатываемом файле» — стабильный машиночитаемый маркер. */
export const CELL_NOT_FOUND = 'CELL_NOT_FOUND';

export function isCellNotFoundError(error) {
  return error?.code === CELL_NOT_FOUND;
}

function resolveCellAnchor(tables, cellAnchor) {
  const { tableIndex, rowIndex, cellIndex } = cellAnchor || {};
  const table = Number.isInteger(tableIndex) ? tables[tableIndex] : null;
  const row = table && Number.isInteger(rowIndex) ? table.rows[rowIndex] : null;
  const cell = row && Number.isInteger(cellIndex) ? row.cells[cellIndex] : null;
  if (!cell) {
    const location = [
      Number.isInteger(tableIndex) ? `таблица ${tableIndex + 1}` : 'таблица',
      Number.isInteger(rowIndex) ? `строка ${rowIndex + 1}` : '',
      Number.isInteger(cellIndex) ? `ячейка ${cellIndex + 1}` : '',
    ].filter(Boolean).join(', ');
    throw Object.assign(
      new Error(`В документе не найдена ${location}. Проверьте, что в файлах одинаковая структура таблиц.`),
      { code: CELL_NOT_FOUND },
    );
  }
  return { table, row, cell };
}

function firstParagraphInCell(xml, cell, wordNs) {
  const paragraphs = Array.from(cell.getElementsByTagNameNS(wordNs, 'p'));
  const existing = paragraphs.find((paragraph) => {
    let parent = paragraph.parentNode;
    while (parent && parent !== cell && !(parent.namespaceURI === wordNs && parent.localName === 'tc')) parent = parent.parentNode;
    return parent === cell;
  });
  if (existing) return existing;
  const paragraph = xml.createElementNS(wordNs, 'w:p');
  const firstElement = elementChildren(cell)[0];
  cell.insertBefore(paragraph, firstElement || null);
  return paragraph;
}

function insertAnchorAtParagraphStart(paragraph, run, wordNs) {
  const pPr = directChild(paragraph, wordNs, 'pPr');
  const firstContent = elementChildren(paragraph).find((child) => child !== pPr);
  paragraph.insertBefore(run, firstContent || null);
}

/** Insert floating images using either page-relative or selected-table-cell anchors.
 * options.cellAnchorFallback === 'page' allows the caller to keep processing a document
 * when the selected table cell is missing: the image is then placed page-relative and
 * a { type: 'cell-fallback', ... } event is appended to options.events (when provided). */
export async function addImagesToDocx(input, placements, assetList, options = {}) {
  const zip = await JSZip.loadAsync(input);
  const documentEntry = zip.file('word/document.xml');
  if (!documentEntry) throw new Error('В файле отсутствует word/document.xml — это не поддерживаемый DOCX.');
  const xml = parseXml(await documentEntry.async('string'), 'word/document.xml');
  const analysis = analyzeWordXml(xml);
  const wordNs = analysis.wordNs;
  const body = analysis.body;
  const contentTypesEntry = zip.file('[Content_Types].xml');
  if (!contentTypesEntry) throw new Error('В DOCX отсутствует список типов содержимого.');
  const contentTypesXml = parseXml(await contentTypesEntry.async('string'), '[Content_Types].xml');

  const relationshipPath = 'word/_rels/document.xml.rels';
  const relationshipEntry = zip.file(relationshipPath);
  const relationshipsXml = relationshipEntry
    ? parseXml(await relationshipEntry.async('string'), 'word/_rels/document.xml.rels')
    : createRelationshipsDocument();
  const relationshipsRoot = relationshipsXml.documentElement;
  const serializer = new XMLSerializer();
  const assetById = new Map(assetList.map((asset) => [asset.id, asset]));
  const assetRelationships = new Map();
  let mediaSequence = 1;
  let drawingId = getDrawingId(xml);

  const ensureAsset = async (asset) => {
    if (assetRelationships.has(asset.id)) return assetRelationships.get(asset.id);
    const extension = asset.extension === 'png' ? 'png' : 'jpg';
    const media = nextMediaName(zip, extension, mediaSequence);
    mediaSequence = media.nextIndex;
    const relationshipId = relationshipNextId(relationshipsRoot);
    const relation = relationshipsXml.createElementNS(relationshipsRoot.namespaceURI || RELS_NS, 'Relationship');
    relation.setAttribute('Id', relationshipId);
    relation.setAttribute('Type', `${R_NS}/image`);
    relation.setAttribute('Target', `media/${media.name.split('/').pop()}`);
    relationshipsRoot.appendChild(relation);

    const bytes = asset.bytes || await asset.file.arrayBuffer();
    zip.file(media.name, bytes);
    ensureContentType(contentTypesXml, extension, getAssetContentType(extension));
    assetRelationships.set(asset.id, relationshipId);
    return relationshipId;
  };

  const normalizedPlacements = placements.map((placement) => ({ ...placement }));
  for (const placement of normalizedPlacements) {
    const asset = assetById.get(placement.assetId);
    if (!asset) throw new Error(`Не найдено изображение «${placement.assetName || placement.assetId}».`);

    let targetPage = null;
    let anchorParagraph = null;
    let cellAnchor = placement.cellAnchor ? { ...placement.cellAnchor } : null;
    if (cellAnchor) {
      try {
        const { cell } = resolveCellAnchor(analysis.tables, cellAnchor);
        anchorParagraph = firstParagraphInCell(xml, cell, wordNs);
      } catch (error) {
        if (options.cellAnchorFallback !== 'page') throw error;
        const fallbackPageNumber = Number.isInteger(placement.pageIndex) ? placement.pageIndex + 1 : 1;
        if (Array.isArray(options.events)) {
          options.events.push({
            type: 'cell-fallback',
            tableIndex: cellAnchor.tableIndex,
            rowIndex: cellAnchor.rowIndex,
            cellIndex: cellAnchor.cellIndex,
            pageIndex: placement.pageIndex,
            message: `${error.message} Изображение вставлено по расположению на странице ${fallbackPageNumber}.`,
          });
        }
        cellAnchor = null;
      }
    }
    if (!cellAnchor) {
      if (!Number.isInteger(placement.pageIndex) || placement.pageIndex < 0 || placement.pageIndex >= analysis.pages.length) {
        throw new Error(`В документе нет сохранённой разметки страницы ${placement.pageIndex + 1}. Положение не применено, чтобы не поставить изображение не на ту страницу.`);
      }
      targetPage = analysis.pages[placement.pageIndex];
      anchorParagraph = pageAnchorParagraph(xml, targetPage, body, wordNs);
      if (!anchorParagraph && targetPage.continuationFrom) {
        anchorParagraph = addParagraphAfter(xml, targetPage.continuationFrom, body, wordNs);
      }
      if (!anchorParagraph) {
        const previousPage = analysis.pages[placement.pageIndex - 1];
        const previousParagraph = previousPage?.paragraphs.at(-1)?.node || previousPage?.continuationFrom || null;
        anchorParagraph = previousParagraph
          ? addParagraphAfter(xml, previousParagraph, body, wordNs)
          : addParagraphAfter(xml, null, body, wordNs);
      }
    }

    const relationshipId = await ensureAsset(asset);
    const cellParagraphIndex = cellAnchor ? analysis.paragraphs.indexOf(anchorParagraph) : -1;
    const cellSection = cellParagraphIndex >= 0 ? analysis.sectionPerParagraph[cellParagraphIndex] : null;
    const pageSize = cellAnchor
      ? pageSizeFromSection(cellSection, wordNs)
      : targetPage.size || DEFAULT_PAGE;
    const pageWidthEmu = pageSize.width * EMU_PER_TWIP;
    if (cellAnchor) {
      const samplePageWidth = Number(cellAnchor.samplePageSize?.width) || pageSize.width;
      const samplePageHeight = Number(cellAnchor.samplePageSize?.height) || pageSize.height;
      const samplePageWidthEmu = samplePageWidth * EMU_PER_TWIP;
      const samplePageHeightEmu = samplePageHeight * EMU_PER_TWIP;
      if (Number.isFinite(Number(cellAnchor.paragraphLeftX))) {
        cellAnchor.offsetXEmu = Math.round((placement.x - Number(cellAnchor.paragraphLeftX)) * samplePageWidthEmu);
      }
      if (Number.isFinite(Number(cellAnchor.paragraphTopY))) {
        cellAnchor.offsetYEmu = Math.round((placement.y - Number(cellAnchor.paragraphTopY)) * samplePageHeightEmu);
      }
    }
    const imageWidth = Math.max(1, Math.round(Math.min(0.98, Math.max(0.02, placement.width)) * pageWidthEmu));
    const run = createAnchorRun(xml, {
      relationshipId,
      placement: {
        x: Math.min(0.98, Math.max(0, placement.x)),
        y: Math.min(0.98, Math.max(0, placement.y)),
        width: placement.width,
      },
      asset,
      pageSize,
      drawingId,
      imageWidth,
      cellAnchor,
    });
    if (cellAnchor) insertAnchorAtParagraphStart(anchorParagraph, run, wordNs);
    else anchorParagraph.appendChild(run);
    drawingId += 1;
  }

  zip.file('word/document.xml', serializer.serializeToString(xml));
  zip.file(relationshipPath, serializer.serializeToString(relationshipsXml));
  zip.file('[Content_Types].xml', serializer.serializeToString(contentTypesXml));
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 5 } });
}

export function getSupportedImageExtension(file) {
  const extension = file.name.split('.').pop()?.toLowerCase();
  if (extension === 'png' || file.type === 'image/png') return 'png';
  if (['jpg', 'jpeg'].includes(extension) || file.type === 'image/jpeg') return 'jpg';
  return null;
}

export function summarizeWordDocument(documentXmlText) {
  const xml = parseXml(documentXmlText, 'word/document.xml');
  const analysis = analyzeWordXml(xml);
  return { pageCount: analysis.pageCount, pages: analysis.pages.map((page) => ({ paragraphCount: page.paragraphs.length, size: page.size })) };
}

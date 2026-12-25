import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import {
  addImagesToDocx,
  analyzeWordXml,
  getTableCellText,
  matchesFioCondition,
  pageCoordinateFallbackPlacements,
} from '../src/docx.js';

globalThis.DOMParser = DOMParser;
globalThis.XMLSerializer = XMLSerializer;

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>
  <w:p><w:r><w:t>Первая страница</w:t></w:r></w:p>
  <w:p><w:r><w:br w:type="page"/></w:r></w:p>
  <w:p><w:r><w:t>Вторая страница</w:t></w:r></w:p>
  <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
</w:body></w:document>`;

const tableDocumentXml = `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>
  <w:p><w:r><w:t>Текст перед таблицей</w:t></w:r></w:p>
  <w:tbl><w:tblPr><w:tblBorders><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/><w:insideH w:val="nil"/><w:insideV w:val="nil"/></w:tblBorders></w:tblPr>
    <w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>
    <w:tr><w:tc><w:p><w:r><w:t>Ячейка 1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Ячейка 2</w:t></w:r></w:p></w:tc></w:tr>
    <w:tr><w:tc><w:p><w:r><w:t>Ячейка 3</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Ячейка 4</w:t></w:r></w:p></w:tc></w:tr>
  </w:tbl>
  <w:p><w:r><w:t>Текст после таблицы</w:t></w:r></w:p>
  <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
</w:body></w:document>`;

function namedTableDocumentXml(name) {
  return `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>
    <w:p><w:r><w:t>Проверка условной вставки</w:t></w:r></w:p>
    <w:tbl><w:tr><w:tc><w:p><w:r><w:t>${name}</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
    <w:p><w:r><w:t>Текст после таблицы</w:t></w:r></w:p>
    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
  </w:body></w:document>`;
}

async function makeInputDocx(xml = documentXml) {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`);
  zip.file('word/document.xml', xml);
  zip.file('word/_rels/document.xml.rels', `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="${RELS_NS}"><Relationship Id="rId1" Type="${R_NS}/styles" Target="styles.xml"/></Relationships>`);
  zip.file('word/styles.xml', `<?xml version="1.0" encoding="UTF-8"?><w:styles xmlns:w="${W_NS}"/>`);
  return zip.generateAsync({ type: 'uint8array' });
}

function imageAsset() {
  // A minimal 1 × 1 PNG; the OOXML editor treats it as opaque binary data.
  const png = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/p9sAAAAASUVORK5CYII=', 'base64');
  return {
    id: 'asset-1',
    name: 'Подпись.png',
    extension: 'png',
    aspectRatio: 2,
    bytes: new Uint8Array(png),
    file: { arrayBuffer: async () => png.buffer.slice(png.byteOffset, png.byteOffset + png.byteLength) },
  };
}

function imageAssetWithId(id, name) {
  return { ...imageAsset(), id, name };
}

test('reads a FIO cell and matches surnames across initials, order, spacing, and case', () => {
  const xml = new DOMParser().parseFromString(
    `<w:document xmlns:w="${W_NS}"><w:body><w:tbl><w:tr><w:tc><w:p><w:r><w:t>И.</w:t><w:tab/><w:t>И. Иванов</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>`,
    'application/xml',
  );
  const cell = xml.getElementsByTagNameNS(W_NS, 'tc')[0];
  assert.equal(getTableCellText(cell), 'И. И. Иванов');
  const paragraphsXml = new DOMParser().parseFromString(
    `<w:tc xmlns:w="${W_NS}"><w:p><w:r><w:t>Иванов</w:t></w:r></w:p><w:p><w:r><w:t>И.И.</w:t></w:r></w:p></w:tc>`,
    'application/xml',
  );
  const paragraphCellText = getTableCellText(paragraphsXml.documentElement);
  assert.equal(paragraphCellText, 'Иванов И.И.');
  assert.equal(matchesFioCondition(paragraphCellText, 'Иванов'), true);
  for (const value of ['И.И. Иванов', 'И. И. Иванов', 'Иванов И.И.', 'и.и. иванов']) {
    assert.equal(matchesFioCondition(value, 'Иванов'), true, value);
  }
  assert.equal(matchesFioCondition('Иванов И.И.', 'И. И. Иванов'), true);
  assert.equal(matchesFioCondition('Петров И.И.', 'Иванов'), false);
  assert.equal(matchesFioCondition('И.И. Иванов', ''), false);
});

test('inserts each matching conditional placement at its own position and keeps unconditional ones', async () => {
  const assets = [
    imageAssetWithId('always', 'Всегда.png'),
    imageAssetWithId('ivanov', 'Иванов.png'),
    imageAssetWithId('initials', 'Инициалы.png'),
    imageAssetWithId('petrov', 'Петров.png'),
  ];
  const placements = [
    { id: 'always-placement', assetId: 'always', pageIndex: 0, x: 0.12, y: 0.2, width: 0.1 },
    { id: 'ivanov-placement', assetId: 'ivanov', pageIndex: 0, x: 0.34, y: 0.4, width: 0.12, condition: { matchText: 'Иванов' } },
    { id: 'initials-placement', assetId: 'initials', pageIndex: 0, x: 0.66, y: 0.7, width: 0.14, condition: { matchText: 'И. И. Иванов' } },
    { id: 'petrov-placement', assetId: 'petrov', pageIndex: 0, x: 0.84, y: 0.8, width: 0.16, condition: { matchText: 'Петров' } },
  ];
  let result;
  const output = await addImagesToDocx(
    await makeInputDocx(namedTableDocumentXml('Иванов И.И.')),
    placements,
    assets,
    {
      conditionCellAnchor: { tableIndex: 0, rowIndex: 0, cellIndex: 0 },
      onConditionResult: (value) => { result = value; },
    },
  );
  const zip = await JSZip.loadAsync(output);
  const xmlText = await zip.file('word/document.xml').async('string');
  const xml = new DOMParser().parseFromString(xmlText, 'application/xml');
  const anchors = Array.from(xml.getElementsByTagNameNS(WP_NS, 'anchor'));
  assert.equal(anchors.length, 3, 'unconditional placement and both matching rules should be inserted');
  const horizontalPositions = anchors.map((anchor) => anchor.getElementsByTagNameNS(WP_NS, 'positionH')[0]
    .getElementsByTagNameNS(WP_NS, 'posOffset')[0].textContent);
  assert.equal(new Set(horizontalPositions).size, 3, 'placements preserve their independent horizontal positions');
  assert.deepEqual(result.matchedPlacements.map((placement) => placement.id), ['ivanov-placement', 'initials-placement']);
  assert.deepEqual(result.skippedPlacements.map((placement) => placement.id), ['petrov-placement']);
  assert.equal(result.issue, '');
  const mediaFiles = Object.keys(zip.files).filter((name) => name.startsWith('word/media/') && !zip.files[name].dir);
  assert.equal(mediaFiles.length, 3, 'the nonmatching asset should not be embedded');
});

test('keeps unconditional images and reports when a document lacks the selected FIO cell', async () => {
  let result;
  const output = await addImagesToDocx(
    await makeInputDocx(namedTableDocumentXml('Иванов И.И.')),
    [
      { id: 'always-placement', assetId: 'always', pageIndex: 0, x: 0.1, y: 0.2, width: 0.1 },
      { id: 'conditional-placement', assetId: 'conditional', pageIndex: 0, x: 0.4, y: 0.5, width: 0.1, condition: { matchText: 'Иванов' } },
    ],
    [imageAssetWithId('always', 'Всегда.png'), imageAssetWithId('conditional', 'Иванов.png')],
    {
      conditionCellAnchor: { tableIndex: 2, rowIndex: 0, cellIndex: 0 },
      onConditionResult: (value) => { result = value; },
    },
  );
  const zip = await JSZip.loadAsync(output);
  const xml = new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'), 'application/xml');
  assert.equal(xml.getElementsByTagNameNS(WP_NS, 'anchor').length, 1);
  assert.equal(result.matchedPlacements.length, 0);
  assert.equal(result.skippedPlacements.length, 1);
  assert.match(result.issue, /таблица 3/);
});

test('chooses conditional images per document from the selected cell while preserving always-on placements', async () => {
  const assets = [
    imageAssetWithId('always', 'Всегда.png'),
    imageAssetWithId('ivanov', 'Иванов.png'),
    imageAssetWithId('petrov', 'Петров.png'),
  ];
  const placements = [
    { id: 'always-placement', assetId: 'always', pageIndex: 0, x: 0.1, y: 0.2, width: 0.1 },
    { id: 'ivanov-placement', assetId: 'ivanov', pageIndex: 0, x: 0.3, y: 0.4, width: 0.1, condition: { matchText: 'Иванов' } },
    { id: 'petrov-placement', assetId: 'petrov', pageIndex: 0, x: 0.6, y: 0.7, width: 0.1, condition: { matchText: 'Петров' } },
  ];
  const selectedCell = { tableIndex: 0, rowIndex: 0, cellIndex: 0 };
  for (const [fio, expectedConditionalAsset] of [
    ['И. И. Иванов', 'ivanov'],
    ['Петров И.И.', 'petrov'],
  ]) {
    let conditionResult;
    const output = await addImagesToDocx(
      await makeInputDocx(namedTableDocumentXml(fio)),
      placements,
      assets,
      {
        conditionCellAnchor: selectedCell,
        onConditionResult: (value) => { conditionResult = value; },
      },
    );
    const zip = await JSZip.loadAsync(output);
    const xml = new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'), 'application/xml');
    assert.equal(xml.getElementsByTagNameNS(WP_NS, 'anchor').length, 2);
    assert.equal(Object.keys(zip.files).filter((name) => name.startsWith('word/media/') && !zip.files[name].dir).length, 2);
    assert.deepEqual(conditionResult.matchedPlacements.map((placement) => placement.assetId), [expectedConditionalAsset]);
    assert.equal(conditionResult.skippedPlacements.length, 1);
  }
});

test('analyzes explicit page breaks and page size', async () => {
  const xml = new DOMParser().parseFromString(documentXml, 'application/xml');
  const analysis = analyzeWordXml(xml);
  assert.equal(analysis.pageCount, 2);
  assert.equal(analysis.pages[0].paragraphs.length, 2);
  assert.equal(analysis.pages[1].paragraphs.length, 1);
  assert.equal(analysis.pages[1].size.width, 12240);
  assert.equal(analysis.pages[1].size.height, 15840);
});

test('maps a break inside a paragraph to the continuation page', () => {
  const continuationXml = `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body><w:p><w:r><w:t>До разрыва</w:t><w:br w:type="page"/><w:t>После разрыва</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`;
  const analysis = analyzeWordXml(new DOMParser().parseFromString(continuationXml, 'application/xml'));
  assert.equal(analysis.pageCount, 2);
  assert.equal(analysis.pages[1].paragraphs.length, 0);
  assert.equal(analysis.pages[1].continuationFrom, analysis.paragraphs[0]);
});

test('adds a floating page-relative image and the package relationships', async () => {
  const source = await makeInputDocx();
  const asset = imageAsset();
  const output = await addImagesToDocx(source, [{
    id: 'placement-1',
    assetId: asset.id,
    pageIndex: 1,
    x: 0.7,
    y: 0.8,
    width: 0.2,
  }], [asset]);

  const zip = await JSZip.loadAsync(output);
  const xmlText = await zip.file('word/document.xml').async('string');
  const xml = new DOMParser().parseFromString(xmlText, 'application/xml');
  const anchors = xml.getElementsByTagNameNS(WP_NS, 'anchor');
  assert.equal(anchors.length, 1);
  const anchor = anchors[0];
  assert.equal(anchor.getAttribute('layoutInCell'), '0');
  assert.equal(anchor.getElementsByTagNameNS(WP_NS, 'positionH')[0].getAttribute('relativeFrom'), 'page');
  assert.equal(anchor.getElementsByTagNameNS(WP_NS, 'positionV')[0].getAttribute('relativeFrom'), 'page');
  assert.equal(anchor.getElementsByTagNameNS(WP_NS, 'positionH')[0].getElementsByTagNameNS(WP_NS, 'posOffset')[0].textContent, String(Math.round(0.7 * 12240 * 635)));
  assert.equal(anchor.getElementsByTagNameNS(A_NS, 'blip')[0].getAttributeNS(R_NS, 'embed'), 'rId2');

  const relationships = new DOMParser().parseFromString(await zip.file('word/_rels/document.xml.rels').async('string'), 'application/xml');
  const imageRelations = Array.from(relationships.getElementsByTagNameNS(RELS_NS, 'Relationship')).filter((relation) => relation.getAttribute('Type') === `${R_NS}/image`);
  assert.equal(imageRelations.length, 1);
  assert.equal(imageRelations[0].getAttribute('Target'), 'media/signflow-image-1.png');
  assert.ok(zip.file('word/media/signflow-image-1.png'));

  const contentTypes = new DOMParser().parseFromString(await zip.file('[Content_Types].xml').async('string'), 'application/xml');
  const pngDefault = Array.from(contentTypes.getElementsByTagNameNS(CT_NS, 'Default')).find((node) => node.getAttribute('Extension') === 'png');
  assert.equal(pngDefault?.getAttribute('ContentType'), 'image/png');
});

test('anchors an image inside the selected table cell and uses paragraph-relative vertical offsets', async () => {
  const source = await makeInputDocx(tableDocumentXml);
  const analysis = analyzeWordXml(new DOMParser().parseFromString(tableDocumentXml, 'application/xml'));
  assert.equal(analysis.tables.length, 1);
  assert.equal(analysis.tables[0].rows.length, 2);
  assert.equal(analysis.tables[0].rows[1].cells.length, 2);

  const asset = imageAsset();
  const output = await addImagesToDocx(source, [{
    id: 'cell-placement',
    assetId: asset.id,
    pageIndex: 99,
    x: 0.5,
    y: 0.5,
    width: 0.16,
    cellAnchor: {
      tableIndex: 0,
      rowIndex: 1,
      cellIndex: 0,
      offsetXEmu: -12700,
      offsetYEmu: 25400,
      paragraphLeftX: 0.4,
      paragraphTopY: 0.3,
      samplePageSize: { width: 12240, height: 15840 },
    },
  }], [asset]);
  const zip = await JSZip.loadAsync(output);
  const xml = new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'), 'application/xml');
  const cells = Array.from(xml.getElementsByTagNameNS(W_NS, 'tc'));
  assert.equal(cells.length, 4);
  assert.equal(cells[0].getElementsByTagNameNS(WP_NS, 'anchor').length, 0);
  assert.equal(cells[2].getElementsByTagNameNS(WP_NS, 'anchor').length, 1);
  const anchor = cells[2].getElementsByTagNameNS(WP_NS, 'anchor')[0];
  assert.equal(anchor.getAttribute('layoutInCell'), '1');
  assert.equal(anchor.getElementsByTagNameNS(WP_NS, 'positionH')[0].getAttribute('relativeFrom'), 'character');
  assert.equal(anchor.getElementsByTagNameNS(WP_NS, 'positionV')[0].getAttribute('relativeFrom'), 'paragraph');
  assert.equal(anchor.getElementsByTagNameNS(WP_NS, 'positionH')[0].getElementsByTagNameNS(WP_NS, 'posOffset')[0].textContent, '777240');
  assert.equal(anchor.getElementsByTagNameNS(WP_NS, 'positionV')[0].getElementsByTagNameNS(WP_NS, 'posOffset')[0].textContent, '2011680');
});

test('reports a clear error when a target table cell is missing', async () => {
  const asset = imageAsset();
  await assert.rejects(addImagesToDocx(await makeInputDocx(tableDocumentXml), [{
    id: 'missing-cell', assetId: asset.id, pageIndex: 0, x: 0, y: 0, width: 0.2,
    cellAnchor: { tableIndex: 3, rowIndex: 8, cellIndex: 2, offsetXEmu: 0, offsetYEmu: 0 },
  }], [asset]), (error) => (
    error.code === 'DOCX_CELL_NOT_FOUND' && /не найдена таблица 4, строка 9, ячейка 3/i.test(error.message)
  ));
});

test('uses page coordinates when a caller retries a missing cell placement without its cell anchor', async () => {
  const source = await makeInputDocx(documentXml);
  const asset = imageAsset();
  const placement = {
    id: 'cell-fallback', assetId: asset.id, pageIndex: 0, x: 0.31, y: 0.42, width: 0.18,
    cellAnchor: { tableIndex: 0, rowIndex: 0, cellIndex: 0, offsetXEmu: 0, offsetYEmu: 0 },
  };
  await assert.rejects(addImagesToDocx(source, [placement], [asset]), (error) => error.code === 'DOCX_CELL_NOT_FOUND');

  const [pagePlacement] = pageCoordinateFallbackPlacements([placement]);
  assert.equal('cellAnchor' in pagePlacement, false);
  assert.deepEqual(placement.cellAnchor, {
    tableIndex: 0, rowIndex: 0, cellIndex: 0, offsetXEmu: 0, offsetYEmu: 0,
  });
  const output = await addImagesToDocx(source, [pagePlacement], [asset]);
  const zip = await JSZip.loadAsync(output);
  const xml = new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'), 'application/xml');
  const anchor = xml.getElementsByTagNameNS(WP_NS, 'anchor')[0];
  assert.equal(anchor.getAttribute('layoutInCell'), '0');
  assert.equal(anchor.getElementsByTagNameNS(WP_NS, 'positionH')[0].getAttribute('relativeFrom'), 'page');
  assert.equal(anchor.getElementsByTagNameNS(WP_NS, 'positionH')[0].getElementsByTagNameNS(WP_NS, 'posOffset')[0].textContent, String(Math.round(0.31 * 12240 * 635)));
});

test('inserts a page-relative anchor on a new paragraph after an in-paragraph page break', async () => {
  const continuationXml = `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body><w:p><w:r><w:t>До разрыва</w:t><w:br w:type="page"/><w:t>После разрыва</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`;
  const output = await addImagesToDocx(await makeInputDocx(continuationXml), [{
    id: 'placement-after-break', assetId: 'asset-1', pageIndex: 1, x: 0.2, y: 0.3, width: 0.2,
  }], [imageAsset()]);
  const zip = await JSZip.loadAsync(output);
  const xml = new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'), 'application/xml');
  const paragraphs = xml.getElementsByTagNameNS(W_NS, 'p');
  assert.equal(paragraphs.length, 2);
  assert.equal(paragraphs[0].getElementsByTagNameNS(WP_NS, 'anchor').length, 0);
  assert.equal(paragraphs[1].getElementsByTagNameNS(WP_NS, 'anchor').length, 1);
});

test('refuses to guess a page when the document has no matching stored page break', async () => {
  const source = await makeInputDocx();
  const asset = imageAsset();
  await assert.rejects(
    addImagesToDocx(source, [{ id: 'placement-2', assetId: asset.id, pageIndex: 3, x: 0.2, y: 0.2, width: 0.2 }], [asset]),
    /нет сохранённой разметки страницы 4/i,
  );
});

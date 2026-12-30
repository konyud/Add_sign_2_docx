import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import {
  addImagesToDocx,
  analyzeWordXml,
  getFioValueKey,
  getRightCellConditionAnchor,
  getTableCellText,
  getTableCellTextFromDocx,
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

function namedRowsDocumentXml(firstName, secondName, explicitName = '') {
  return `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>
    <w:p><w:r><w:t>Проверка источников фамилии по отдельным позициям</w:t></w:r></w:p>
    <w:tbl>
      <w:tr><w:tc><w:p><w:r><w:t>Позиция A</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>${firstName}</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>${explicitName}</w:t></w:r></w:p></w:tc></w:tr>
      <w:tr><w:tc><w:p><w:r><w:t>Позиция B</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>${secondName}</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t></w:t></w:r></w:p></w:tc></w:tr>
    </w:tbl>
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
  const asset = imageAsset();
  const bytes = new Uint8Array(Buffer.concat([Buffer.from(asset.bytes), Buffer.from(`asset-id:${id}`)]));
  return { ...asset, id, name, bytes };
}

async function embeddedAssetIds(zip) {
  const mediaFiles = Object.keys(zip.files).filter((name) => name.startsWith('word/media/') && !zip.files[name].dir);
  const ids = [];
  for (const name of mediaFiles) {
    const content = Buffer.from(await zip.file(name).async('uint8array')).toString('latin1');
    const marker = content.match(/asset-id:([\w-]+)/);
    if (marker) ids.push(marker[1]);
  }
  return ids.sort();
}

test('keeps fixed table layout metadata for accurate PDF cell overlays', () => {
  const xml = new DOMParser().parseFromString(
    `<w:document xmlns:w="${W_NS}"><w:body>
      <w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>
      <w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>
      <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
    </w:body></w:document>`,
    'application/xml',
  );
  const analysis = analyzeWordXml(xml);
  assert.deepEqual(analysis.tables.map((table) => table.layout), ['fixed', 'auto']);
});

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

test('matches harvested cell values exactly while normalizing punctuation, order, and case', () => {
  assert.equal(getFioValueKey('И. И. Иванов'), getFioValueKey('иванов и.и.'));
  assert.equal(getFioValueKey('Ёлкин Е.Е.'), getFioValueKey('елкин е е'));
  assert.notEqual(getFioValueKey('Иванов И.И.'), getFioValueKey('Иванов И.А.'));
  assert.equal(matchesFioCondition('Иванов И.И.', 'Иванов', { exact: true }), false);
  assert.equal(matchesFioCondition('Иванов И.И.', 'И. И. Иванов', { exact: true }), true);
  assert.equal(matchesFioCondition('Иванов Иван Иванович', 'Иванов Иван', { exact: true }), false);
});

test('reads the selected table cell from each DOCX using its table, row, and cell index', async () => {
  const bytes = await makeInputDocx(namedRowsDocumentXml('Соколов С.С.', 'Иванов И.И.'));
  assert.equal(await getTableCellTextFromDocx(bytes, { tableIndex: 0, rowIndex: 1, cellIndex: 1 }), 'Иванов И.И.');
  await assert.rejects(
    getTableCellTextFromDocx(bytes, { tableIndex: 0, rowIndex: 99, cellIndex: 1 }),
    /В документе не найдена таблица 1, строка 100, ячейка 2/,
  );
});

test('prioritizes exact harvested values before broader surname rules', async () => {
  const assets = [
    imageAssetWithId('exact-initials', 'Иванов И.И..png'),
    imageAssetWithId('surname', 'Подпись Иванова.png'),
    imageAssetWithId('fallback', 'Запасная.png'),
  ];
  const placement = {
    id: 'exact-value-placement',
    assetId: 'fallback',
    mode: 'condition',
    pageIndex: 0,
    x: 0.4,
    y: 0.5,
    width: 0.1,
    conditionCellAnchor: { tableIndex: 0, rowIndex: 0, cellIndex: 0 },
    condition: { rules: [
      { matchText: 'Иванов И.И.', assetId: 'exact-initials', exactMatch: true },
      { matchText: 'Иванов', assetId: 'surname' },
    ] },
  };
  for (const [value, expected] of [
    ['И. И. Иванов', ['exact-initials']],
    ['Иванов Иван Иванович', ['surname']],
    ['Петров П.П.', ['fallback']],
  ]) {
    const output = await addImagesToDocx(
      await makeInputDocx(namedTableDocumentXml(value)),
      [placement],
      assets,
    );
    assert.deepEqual(await embeddedAssetIds(await JSZip.loadAsync(output)), expected, value);
  }
});

test('uses an assigned collected image when the same surname has different initials or an expanded name', async () => {
  const assets = [
    imageAssetWithId('fallback', 'По умолчанию.png'),
    imageAssetWithId('nosik', 'Носик.png'),
    imageAssetWithId('ivanov', 'Иванов.png'),
  ];
  const conditionCellAnchor = { tableIndex: 0, rowIndex: 0, cellIndex: 0 };
  const collectedRules = [];
  for (const [harvestedName, assetId] of [['А.М. Носик', 'nosik'], ['И.И. Иванов', 'ivanov']]) {
    const source = await makeInputDocx(namedTableDocumentXml(harvestedName));
    collectedRules.push({
      matchText: await getTableCellTextFromDocx(source, conditionCellAnchor),
      assetId,
      exactMatch: true,
    });
  }
  const placement = {
    id: 'collected-exact-values',
    assetId: 'fallback',
    mode: 'condition',
    pageIndex: 0,
    x: 0.4,
    y: 0.5,
    width: 0.1,
    conditionCellAnchor,
    condition: { rules: collectedRules },
  };

  for (const [value, expectedAssetId, expectedMatchType] of [
    ['А. М. Носик', 'nosik', 'exact'],
    ['Носик Александр Михайлович', 'nosik', 'surname'],
    ['Иванов И.А.', 'ivanov', 'surname'],
    ['Сидоров С.С.', 'fallback', ''],
  ]) {
    let result;
    const output = await addImagesToDocx(
      await makeInputDocx(namedTableDocumentXml(value)),
      [placement],
      assets,
      { onConditionResult: (conditionResult) => { result = conditionResult; } },
    );
    assert.deepEqual(await embeddedAssetIds(await JSZip.loadAsync(output)), [expectedAssetId], value);
    assert.equal(result.selections[0].assetId, expectedAssetId, value);
    assert.equal(result.selections[0].usedFallback, expectedAssetId === 'fallback', value);
    assert.equal(result.selections[0].matchType, expectedMatchType, value);
  }
});

test('does not guess between collected values with the same surname assigned to different images', async () => {
  const assets = [
    imageAssetWithId('fallback', 'По умолчанию.png'),
    imageAssetWithId('ivanov-initials-i', 'Иванов И.И..png'),
    imageAssetWithId('ivanov-initials-p', 'Иванов П.П..png'),
  ];
  const placement = {
    id: 'ambiguous-collected-surname',
    assetId: 'fallback',
    mode: 'condition',
    pageIndex: 0,
    x: 0.4,
    y: 0.5,
    width: 0.1,
    conditionCellAnchor: { tableIndex: 0, rowIndex: 0, cellIndex: 0 },
    condition: { rules: [
      { matchText: 'Иванов И.И.', assetId: 'ivanov-initials-i', exactMatch: true },
      { matchText: 'Иванов П.П.', assetId: 'ivanov-initials-p', exactMatch: true },
    ] },
  };
  let result;
  const output = await addImagesToDocx(
    await makeInputDocx(namedTableDocumentXml('Иванов Иван Иванович')),
    [placement],
    assets,
    { onConditionResult: (conditionResult) => { result = conditionResult; } },
  );
  assert.deepEqual(await embeddedAssetIds(await JSZip.loadAsync(output)), ['fallback']);
  assert.equal(result.selections[0].usedFallback, true);
  assert.equal(result.selections[0].matchType, '');
});

test('uses per-file conditional placement adjustments in the generated DOCX', async () => {
  const assets = [
    imageAssetWithId('fallback', 'Запасная.png'),
    imageAssetWithId('ivanov', 'Иванов.png'),
  ];
  const placement = {
    id: 'conditional-asset-geometry',
    assetId: 'fallback',
    mode: 'condition',
    pageIndex: 0,
    x: 0.3,
    y: 0.4,
    width: 0.1,
    cellAnchor: {
      tableIndex: 0,
      rowIndex: 0,
      cellIndex: 0,
      paragraphLeftX: 0.1,
      paragraphTopY: 0.2,
      samplePageSize: { width: 1000, height: 2000 },
    },
    conditionCellAnchor: { tableIndex: 0, rowIndex: 0, cellIndex: 0 },
    condition: {
      rules: [{ matchText: 'Иванов', assetId: 'ivanov' }],
      assetAdjustments: { ivanov: { x: 0.45, y: 0.55, width: 0.18 } },
    },
  };
  const output = await addImagesToDocx(
    await makeInputDocx(namedTableDocumentXml('Иванов')),
    [placement],
    assets,
  );
  const zip = await JSZip.loadAsync(output);
  const xml = new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'), 'application/xml');
  const anchor = xml.getElementsByTagNameNS(WP_NS, 'anchor')[0];
  const horizontal = anchor.getElementsByTagNameNS(WP_NS, 'positionH')[0];
  const vertical = anchor.getElementsByTagNameNS(WP_NS, 'positionV')[0];
  const extent = anchor.getElementsByTagNameNS(WP_NS, 'extent')[0];
  assert.equal(horizontal.getElementsByTagNameNS(WP_NS, 'posOffset')[0].textContent, String(Math.round((0.45 - 0.1) * 1000 * 635)));
  assert.equal(vertical.getElementsByTagNameNS(WP_NS, 'posOffset')[0].textContent, String(Math.round((0.55 - 0.2) * 2000 * 635)));
  assert.equal(extent.getAttribute('cx'), String(Math.round(0.18 * 12240 * 635)));
  assert.deepEqual(await embeddedAssetIds(zip), ['ivanov']);
});

test('selects one surname-matched file per independent position and preserves its coordinates', async () => {
  const assets = [
    imageAssetWithId('always', 'Всегда.png'),
    imageAssetWithId('ivanov', 'Иванов.png'),
    imageAssetWithId('initials', 'Инициалы.png'),
    imageAssetWithId('petrov', 'Петров.png'),
    imageAssetWithId('fallback-a', 'Запасное A.png'),
    imageAssetWithId('fallback-b', 'Запасное B.png'),
  ];
  const placements = [
    { id: 'always-placement', assetId: 'always', mode: 'always', pageIndex: 0, x: 0.12, y: 0.2, width: 0.1 },
    {
      id: 'position-a', assetId: 'fallback-a', mode: 'condition', pageIndex: 0, x: 0.34, y: 0.4, width: 0.12,
      condition: { rules: [{ matchText: 'Иванов', assetId: 'ivanov' }, { matchText: 'Петров', assetId: 'petrov' }] },
    },
    {
      id: 'position-b', assetId: 'fallback-b', mode: 'condition', pageIndex: 0, x: 0.66, y: 0.7, width: 0.14,
      condition: { rules: [{ matchText: 'И. И. Иванов', assetId: 'initials' }, { matchText: 'Петров', assetId: 'petrov' }] },
    },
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
  const xml = new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'), 'application/xml');
  const anchors = Array.from(xml.getElementsByTagNameNS(WP_NS, 'anchor'));
  assert.equal(anchors.length, 3, 'one always-on image and one chosen image for each conditional position');
  const horizontalPositions = anchors.map((anchor) => anchor.getElementsByTagNameNS(WP_NS, 'positionH')[0]
    .getElementsByTagNameNS(WP_NS, 'posOffset')[0].textContent);
  assert.equal(new Set(horizontalPositions).size, 3, 'the two conditional positions remain independent');
  assert.deepEqual(result.selections.map((selection) => selection.assetId), ['ivanov', 'initials']);
  assert.deepEqual(result.selections.map((selection) => selection.usedFallback), [false, false]);
  assert.equal(result.issue, '');
  assert.deepEqual(await embeddedAssetIds(zip), ['always', 'initials', 'ivanov']);
});

test('uses the cell to the right by default and honors a different source cell per position', async () => {
  const templateXml = new DOMParser().parseFromString(
    namedRowsDocumentXml('И. И. Иванов', 'Сидоров С.С.', 'Петров П.П.'),
    'application/xml',
  );
  const templateAnalysis = analyzeWordXml(templateXml);
  const positionATarget = { tableIndex: 0, rowIndex: 0, cellIndex: 0 };
  const positionBTarget = { tableIndex: 0, rowIndex: 1, cellIndex: 0 };
  const defaultSource = getRightCellConditionAnchor(positionATarget, templateAnalysis.tables, W_NS);
  const explicitSource = {
    tableIndex: 0,
    rowIndex: 0,
    cellIndex: 2,
    source: 'explicit',
    sampleText: getTableCellText(templateAnalysis.tables[0].rows[0].cells[2], W_NS),
  };
  assert.deepEqual(defaultSource, {
    tableIndex: 0,
    rowIndex: 0,
    cellIndex: 1,
    source: 'right',
    sampleText: 'И. И. Иванов',
  });
  assert.equal(getRightCellConditionAnchor({ tableIndex: 0, rowIndex: 0, cellIndex: 2 }, templateAnalysis.tables, W_NS), null);

  const assets = [
    imageAssetWithId('always', 'Всегда.png'),
    imageAssetWithId('ivanov', 'Иванов.png'),
    imageAssetWithId('petrov', 'Петров.png'),
    imageAssetWithId('fallback-a', 'Запасное A.png'),
    imageAssetWithId('fallback-b', 'Запасное B.png'),
  ];
  const placements = [
    { id: 'always-placement', assetId: 'always', mode: 'always', pageIndex: 0, x: 0.1, y: 0.1, width: 0.1 },
    {
      id: 'position-a', assetId: 'fallback-a', mode: 'condition', pageIndex: 0, x: 0.3, y: 0.4, width: 0.1,
      cellAnchor: { ...positionATarget },
      conditionCellAnchor: defaultSource,
      condition: { rules: [{ matchText: 'Иванов', assetId: 'ivanov' }] },
    },
    {
      id: 'position-b', assetId: 'fallback-b', mode: 'condition', pageIndex: 0, x: 0.7, y: 0.6, width: 0.1,
      cellAnchor: { ...positionBTarget },
      conditionCellAnchor: explicitSource,
      condition: { rules: [{ matchText: 'Петров', assetId: 'petrov' }] },
    },
  ];
  let result;
  const output = await addImagesToDocx(
    await makeInputDocx(namedRowsDocumentXml('И. И. Иванов', 'Сидоров С.С.', 'Петров П.П.')),
    placements,
    assets,
    { onConditionResult: (value) => { result = value; } },
  );
  const zip = await JSZip.loadAsync(output);
  const xml = new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'), 'application/xml');
  assert.equal(xml.getElementsByTagNameNS(WP_NS, 'anchor').length, 3);
  assert.deepEqual(result.selections.map((selection) => selection.assetId), ['ivanov', 'petrov']);
  assert.deepEqual(result.issues, []);
  assert.deepEqual(await embeddedAssetIds(zip), ['always', 'ivanov', 'petrov']);
});

test('keeps a position unconditional even if it retains unused FIO rules', async () => {
  const assets = [imageAssetWithId('always', 'Всегда.png'), imageAssetWithId('mapped', 'По правилу.png')];
  const output = await addImagesToDocx(
    await makeInputDocx(namedTableDocumentXml('Иванов И.И.')),
    [{
      id: 'always-placement', assetId: 'always', mode: 'always', pageIndex: 0, x: 0.2, y: 0.3, width: 0.1,
      condition: { rules: [{ matchText: 'Иванов', assetId: 'mapped' }] },
    }],
    assets,
  );
  const zip = await JSZip.loadAsync(output);
  const xml = new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'), 'application/xml');
  assert.equal(xml.getElementsByTagNameNS(WP_NS, 'anchor').length, 1);
  assert.deepEqual(await embeddedAssetIds(zip), ['always']);
});

test('uses the designated fallback file when no surname rule matches', async () => {
  let result;
  const assets = [
    imageAssetWithId('always', 'Всегда.png'),
    imageAssetWithId('ivanov', 'Иванов.png'),
    imageAssetWithId('petrov', 'Петров.png'),
    imageAssetWithId('fallback', 'По умолчанию.png'),
  ];
  const output = await addImagesToDocx(
    await makeInputDocx(namedTableDocumentXml('Сидоров С.С.')),
    [
      { id: 'always-placement', assetId: 'always', mode: 'always', pageIndex: 0, x: 0.1, y: 0.2, width: 0.1 },
      {
        id: 'conditional-position', assetId: 'fallback', mode: 'condition', pageIndex: 0, x: 0.5, y: 0.6, width: 0.14,
        condition: { rules: [{ matchText: 'Иванов', assetId: 'ivanov' }, { matchText: 'Петров', assetId: 'petrov' }] },
      },
    ],
    assets,
    {
      conditionCellAnchor: { tableIndex: 0, rowIndex: 0, cellIndex: 0 },
      onConditionResult: (value) => { result = value; },
    },
  );
  const zip = await JSZip.loadAsync(output);
  const xml = new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'), 'application/xml');
  assert.equal(xml.getElementsByTagNameNS(WP_NS, 'anchor').length, 2);
  assert.deepEqual(result.selections.map((selection) => selection.assetId), ['fallback']);
  assert.deepEqual(result.selections.map((selection) => selection.usedFallback), [true]);
  assert.deepEqual(await embeddedAssetIds(zip), ['always', 'fallback']);
});

test('uses fallback images and reports when a document lacks the selected FIO cell', async () => {
  let result;
  const output = await addImagesToDocx(
    await makeInputDocx(namedTableDocumentXml('Иванов И.И.')),
    [
      { id: 'always-placement', assetId: 'always', mode: 'always', pageIndex: 0, x: 0.1, y: 0.2, width: 0.1 },
      {
        id: 'conditional-position', assetId: 'fallback', mode: 'condition', pageIndex: 0, x: 0.4, y: 0.5, width: 0.1,
        condition: { rules: [{ matchText: 'Иванов', assetId: 'ivanov' }] },
      },
    ],
    [imageAssetWithId('always', 'Всегда.png'), imageAssetWithId('ivanov', 'Иванов.png'), imageAssetWithId('fallback', 'По умолчанию.png')],
    {
      conditionCellAnchor: { tableIndex: 2, rowIndex: 0, cellIndex: 0 },
      onConditionResult: (value) => { result = value; },
    },
  );
  const zip = await JSZip.loadAsync(output);
  const xml = new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'), 'application/xml');
  assert.equal(xml.getElementsByTagNameNS(WP_NS, 'anchor').length, 2);
  assert.equal(result.selections[0].assetId, 'fallback');
  assert.equal(result.selections[0].usedFallback, true);
  assert.equal(result.issues.length, 1);
  assert.equal(result.issues[0].placement.id, 'conditional-position');
  assert.match(result.issues[0].issue, /таблица 3/);
  assert.deepEqual(await embeddedAssetIds(zip), ['always', 'fallback']);
  assert.match(result.issue, /таблица 3/);
});

test('chooses a mapped file separately for each document and falls back for unmatched names', async () => {
  const assets = [
    imageAssetWithId('always', 'Всегда.png'),
    imageAssetWithId('ivanov', 'Иванов.png'),
    imageAssetWithId('petrov', 'Петров.png'),
    imageAssetWithId('fallback', 'По умолчанию.png'),
  ];
  const placements = [
    { id: 'always-placement', assetId: 'always', mode: 'always', pageIndex: 0, x: 0.1, y: 0.2, width: 0.1 },
    {
      id: 'conditional-position', assetId: 'fallback', mode: 'condition', pageIndex: 0, x: 0.6, y: 0.7, width: 0.1,
      condition: { rules: [{ matchText: 'Иванов', assetId: 'ivanov' }, { matchText: 'Петров', assetId: 'petrov' }] },
    },
  ];
  const selectedCell = { tableIndex: 0, rowIndex: 0, cellIndex: 0 };
  for (const [fio, expectedAsset, usedFallback] of [
    ['И. И. Иванов', 'ivanov', false],
    ['Петров И.И.', 'petrov', false],
    ['Сидоров С.С.', 'fallback', true],
  ]) {
    let result;
    const output = await addImagesToDocx(
      await makeInputDocx(namedTableDocumentXml(fio)),
      placements,
      assets,
      {
        conditionCellAnchor: selectedCell,
        onConditionResult: (value) => { result = value; },
      },
    );
    const zip = await JSZip.loadAsync(output);
    const xml = new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'), 'application/xml');
    assert.equal(xml.getElementsByTagNameNS(WP_NS, 'anchor').length, 2);
    assert.equal(result.selections[0].assetId, expectedAsset);
    assert.equal(result.selections[0].usedFallback, usedFallback);
    assert.deepEqual(await embeddedAssetIds(zip), ['always', expectedAsset].sort());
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

test('keeps a page-coordinate image fixed to page dimensions when the source paragraph has Word tab stops', async () => {
  const tabbedDocumentXml = `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>
    <w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="3600"/></w:tabs></w:pPr><w:r><w:t>Текст до табуляции</w:t><w:tab/><w:t>Подпись</w:t></w:r></w:p>
    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
  </w:body></w:document>`;
  const source = await makeInputDocx(tabbedDocumentXml);
  const asset = imageAsset();
  const output = await addImagesToDocx(source, [{
    id: 'tabbed-page-placement',
    assetId: asset.id,
    pageIndex: 0,
    x: 0.31,
    y: 0.42,
    width: 0.2,
  }], [asset]);
  const zip = await JSZip.loadAsync(output);
  const xml = new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'), 'application/xml');
  const anchor = xml.getElementsByTagNameNS(WP_NS, 'anchor')[0];
  const horizontalOffset = anchor.getElementsByTagNameNS(WP_NS, 'positionH')[0]
    .getElementsByTagNameNS(WP_NS, 'posOffset')[0].textContent;
  const verticalOffset = anchor.getElementsByTagNameNS(WP_NS, 'positionV')[0]
    .getElementsByTagNameNS(WP_NS, 'posOffset')[0].textContent;

  assert.equal(anchor.getElementsByTagNameNS(WP_NS, 'positionH')[0].getAttribute('relativeFrom'), 'page');
  assert.equal(anchor.getElementsByTagNameNS(WP_NS, 'positionV')[0].getAttribute('relativeFrom'), 'page');
  assert.equal(horizontalOffset, String(Math.round(0.31 * 12240 * 635)));
  assert.equal(verticalOffset, String(Math.round(0.42 * 15840 * 635)));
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
  assert.deepEqual(await zip.file('word/media/signflow-image-1.png').async('uint8array'), asset.bytes);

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

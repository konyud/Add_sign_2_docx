import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { addImagesToDocx, analyzeWordXml, CELL_NOT_FOUND, isCellNotFoundError } from '../src/docx.js';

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
  }], [asset]), /не найдена таблица 4, строка 9, ячейка 3/i);
});

test('marks the missing-cell error with a machine-readable code', async () => {
  const asset = imageAsset();
  const insertion = addImagesToDocx(await makeInputDocx(tableDocumentXml), [{
    id: 'missing-cell', assetId: asset.id, pageIndex: 0, x: 0, y: 0, width: 0.2,
    cellAnchor: { tableIndex: 3, rowIndex: 8, cellIndex: 2, offsetXEmu: 0, offsetYEmu: 0 },
  }], [asset]);
  await assert.rejects(insertion, (error) => {
    assert.equal(error.code, CELL_NOT_FOUND);
    assert.equal(isCellNotFoundError(error), true);
    assert.equal(isCellNotFoundError(new Error('другая ошибка')), false);
    return true;
  });
});

test('falls back to page-relative placement when the cell is missing and the option is enabled', async () => {
  const asset = imageAsset();
  const events = [];
  const output = await addImagesToDocx(await makeInputDocx(tableDocumentXml), [{
    id: 'missing-cell', assetId: asset.id, pageIndex: 0, x: 0.6, y: 0.7, width: 0.2,
    cellAnchor: { tableIndex: 3, rowIndex: 8, cellIndex: 2, offsetXEmu: 0, offsetYEmu: 0 },
  }], [asset], { cellAnchorFallback: 'page', events });

  assert.equal(events.length, 1);
  assert.equal(events[0].type, 'cell-fallback');
  assert.equal(events[0].tableIndex, 3);
  assert.ok(events[0].message.includes('не найдена'));
  assert.ok(events[0].message.includes('странице 1'));

  const zip = await JSZip.loadAsync(output);
  const xml = new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'), 'application/xml');
  const anchors = xml.getElementsByTagNameNS(WP_NS, 'anchor');
  assert.equal(anchors.length, 1);
  const anchor = anchors[0];
  assert.equal(anchor.getAttribute('layoutInCell'), '0');
  assert.equal(anchor.getElementsByTagNameNS(WP_NS, 'positionH')[0].getAttribute('relativeFrom'), 'page');
  assert.equal(anchor.getElementsByTagNameNS(WP_NS, 'positionV')[0].getAttribute('relativeFrom'), 'page');
  const cells = Array.from(xml.getElementsByTagNameNS(W_NS, 'tc'));
  for (const cell of cells) {
    assert.equal(cell.getElementsByTagNameNS(WP_NS, 'anchor').length, 0, 'fallback-изображение не должно попадать в ячейки таблицы');
  }
});

test('keeps cell anchoring for found cells even when the page fallback option is enabled', async () => {
  const asset = imageAsset();
  const events = [];
  const output = await addImagesToDocx(await makeInputDocx(tableDocumentXml), [{
    id: 'cell-placement', assetId: asset.id, pageIndex: 0, x: 0.5, y: 0.5, width: 0.16,
    cellAnchor: { tableIndex: 0, rowIndex: 0, cellIndex: 1, offsetXEmu: 0, offsetYEmu: 0 },
  }], [asset], { cellAnchorFallback: 'page', events });
  assert.equal(events.length, 0);
  const zip = await JSZip.loadAsync(output);
  const xml = new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'), 'application/xml');
  const cells = Array.from(xml.getElementsByTagNameNS(W_NS, 'tc'));
  assert.equal(cells[1].getElementsByTagNameNS(WP_NS, 'anchor').length, 1);
  const anchor = cells[1].getElementsByTagNameNS(WP_NS, 'anchor')[0];
  assert.equal(anchor.getAttribute('layoutInCell'), '1');
});

test('still refuses the fallback when the sample page has no stored page break', async () => {
  const asset = imageAsset();
  const events = [];
  await assert.rejects(addImagesToDocx(await makeInputDocx(tableDocumentXml), [{
    id: 'missing-cell-far-page', assetId: asset.id, pageIndex: 5, x: 0.6, y: 0.7, width: 0.2,
    cellAnchor: { tableIndex: 3, rowIndex: 8, cellIndex: 2, offsetXEmu: 0, offsetYEmu: 0 },
  }], [asset], { cellAnchorFallback: 'page', events }), /нет сохранённой разметки страницы 6/i);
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

async function documentXmlOf(output) {
  const zip = await JSZip.loadAsync(output);
  return new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'), 'application/xml');
}

function anchorHosts(xml) {
  return Array.from(xml.getElementsByTagNameNS(WP_NS, 'anchor')).map((anchor) => {
    let paragraph = null;
    let insideTable = false;
    for (let node = anchor.parentNode; node; node = node.parentNode) {
      if (!paragraph && node.localName === 'p') paragraph = node;
      if (node.localName === 'tbl') insideTable = true;
    }
    return { anchor, paragraph, insideTable };
  });
}

const headerTableXml = `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>
  <w:tbl><w:tr><w:tc><w:p><w:r><w:t>Шапка организации</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
  <w:p><w:r><w:t>Текст после шапки</w:t></w:r></w:p>
  <w:p><w:r><w:br w:type="page"/></w:r></w:p>
  <w:tbl><w:tr><w:tc><w:p><w:r><w:t>Таблица второй страницы</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
  <w:p><w:r><w:t>Текст второй страницы</w:t></w:r></w:p>
  <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
</w:body></w:document>`;

test('keeps a page-relative image out of a table that starts the document', async () => {
  const asset = imageAsset();
  const place = (id, x) => ({ id, assetId: asset.id, pageIndex: 0, x, y: 0.7, width: 0.2 });
  const xml = await documentXmlOf(await addImagesToDocx(await makeInputDocx(headerTableXml), [place('a', 0.1), place('b', 0.6)], [asset]));

  const hosts = anchorHosts(xml);
  assert.equal(hosts.length, 2);
  assert.ok(hosts.every((host) => !host.insideTable), 'Word 2013+ отсчитал бы координаты листа от ячейки');
  assert.equal(hosts[0].paragraph, hosts[1].paragraph, 'для всех изображений страницы хватает одного служебного абзаца');
  const spacing = hosts[0].paragraph.getElementsByTagNameNS(W_NS, 'spacing')[0];
  assert.equal(spacing.getAttributeNS(W_NS, 'line'), '20');
  assert.equal(spacing.getAttributeNS(W_NS, 'lineRule'), 'exact');

  const body = xml.getElementsByTagNameNS(W_NS, 'body')[0];
  const blocks = Array.from(body.childNodes).filter((node) => node.nodeType === 1);
  assert.equal(blocks[0], hosts[0].paragraph);
  assert.equal(blocks[1].localName, 'tbl');
});

test('anchors to the text outside the table when a later page starts with a table', async () => {
  const asset = imageAsset();
  const xml = await documentXmlOf(await addImagesToDocx(await makeInputDocx(headerTableXml), [{
    id: 'second-page', assetId: asset.id, pageIndex: 1, x: 0.5, y: 0.7, width: 0.2,
  }], [asset]));

  const [host] = anchorHosts(xml);
  assert.equal(host.insideTable, false);
  assert.match(host.paragraph.textContent, /Текст второй страницы/);
});

test('page fallback stays out of the tables of a differently structured document', async () => {
  const asset = imageAsset();
  const events = [];
  const xml = await documentXmlOf(await addImagesToDocx(await makeInputDocx(headerTableXml), [{
    id: 'missing-cell', assetId: asset.id, pageIndex: 0, x: 0.6, y: 0.7, width: 0.2,
    cellAnchor: { tableIndex: 0, rowIndex: 4, cellIndex: 1, offsetXEmu: 0, offsetYEmu: 0 },
  }], [asset], { cellAnchorFallback: 'page', events }));

  assert.equal(events.length, 1);
  assert.equal(anchorHosts(xml)[0].insideTable, false);
});

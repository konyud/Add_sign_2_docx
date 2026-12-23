import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { addImagesToDocx, analyzeWordXml } from '../src/docx.js';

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

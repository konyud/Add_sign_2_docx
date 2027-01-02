import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { analyzeWordXml } from '../src/docx.js';
import {
  cellGuideColor,
  cellGuideOrdinalFromRgb,
  createCellGuideDocx,
  CELL_GUIDE_MAX_CELLS,
} from '../src/docx-cell-guide.js';
import { buildPdfCellGuideLines, extractPdfCellGuideRectangles, pdfCellGuideRasterScale } from '../src/pdf-cell-guide.js';

globalThis.DOMParser = DOMParser;
globalThis.XMLSerializer = XMLSerializer;

const WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const TYPES_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';

function sourceXml() {
  return `<w:document xmlns:w="${WORD_NS}"><w:body>
    <w:tbl>
      <w:tr>
        <w:tc><w:tcPr><w:tcW w:w="4200" w:type="dxa"/><w:shd w:val="clear" w:fill="FFFFFF" w:themeFill="background1"/><w:vAlign w:val="center"/></w:tcPr>
          <w:p><w:r><w:t>Outer one</w:t></w:r></w:p>
          <w:tbl><w:tr><w:tc><w:p><w:r><w:t>Nested</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
        </w:tc>
        <w:tc><w:p><w:r><w:t>Outer two</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr><w:tc><w:p><w:r><w:t>Outer three</w:t></w:r></w:p></w:tc></w:tr>
    </w:tbl>
    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
  </w:body></w:document>`;
}

async function makeDocx(xmlText) {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', `<Types xmlns="${TYPES_NS}"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`);
  zip.file('word/document.xml', xmlText);
  return zip.generateAsync({ type: 'uint8array' });
}

test('cell-guide palette uniquely encodes every supported ordinal and rejects nearby colors', () => {
  const seen = new Set();
  for (let ordinal = 0; ordinal < CELL_GUIDE_MAX_CELLS; ordinal += 1) {
    const color = cellGuideColor(ordinal);
    const key = `${color.red},${color.green},${color.blue}`;
    assert.equal(seen.has(key), false);
    seen.add(key);
    assert.equal(cellGuideOrdinalFromRgb(color.red, color.green, color.blue), ordinal);
  }
  const sample = cellGuideColor(2027);
  assert.equal(cellGuideOrdinalFromRgb(sample.red + 3, sample.green - 2, sample.blue + 4), 2027);
  assert.equal(cellGuideOrdinalFromRgb(255, 255, 255), null);
  assert.throws(() => cellGuideColor(CELL_GUIDE_MAX_CELLS), RangeError);
});

test('creates an isolated DOCX guide and preserves table, row, and cell indices including nested tables', async () => {
  const xmlText = sourceXml();
  const source = await makeDocx(xmlText);
  const guide = await createCellGuideDocx(source, { DOMParserClass: DOMParser, XMLSerializerClass: XMLSerializer });
  const sourceZip = await JSZip.loadAsync(source);
  const guideZip = await JSZip.loadAsync(guide.bytes);
  const sourceDocumentXml = await sourceZip.file('word/document.xml').async('string');
  const guideDocumentXml = await guideZip.file('word/document.xml').async('string');
  const sourceAnalysis = analyzeWordXml(new DOMParser().parseFromString(xmlText, 'application/xml'));
  const guideAnalysis = analyzeWordXml(new DOMParser().parseFromString(guideDocumentXml, 'application/xml'));

  assert.equal(sourceDocumentXml, xmlText);
  assert.notEqual(guideDocumentXml, sourceDocumentXml);
  assert.equal(guide.mimeType, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
  assert.deepEqual(guide.manifest.tables.map((table) => table.cellCounts), [[2, 1], [1]]);
  assert.deepEqual(guide.manifest.tables.map((table) => table.cellCounts), sourceAnalysis.tables.map((table) => table.rows.map((row) => row.cells.length)));
  assert.deepEqual(guide.manifest.tables.map((table) => table.cellCounts), guideAnalysis.tables.map((table) => table.rows.map((row) => row.cells.length)));
  assert.deepEqual(guide.manifest.cells.map(({ tableIndex, rowIndex, cellIndex }) => [tableIndex, rowIndex, cellIndex]), [
    [0, 0, 0], [0, 0, 1], [0, 1, 0], [1, 0, 0],
  ]);

  const coloredCells = guideAnalysis.tables.flatMap((table) => table.rows.flatMap((row) => row.cells));
  assert.equal(coloredCells.length, guide.manifest.cells.length);
  for (const cell of guide.manifest.cells) {
    const xmlCell = guideAnalysis.tables[cell.tableIndex].rows[cell.rowIndex].cells[cell.cellIndex];
    const shading = xmlCell.getElementsByTagNameNS(WORD_NS, 'shd')[0];
    assert.ok(shading);
    assert.equal(shading.getAttributeNS(WORD_NS, 'fill'), [cell.red, cell.green, cell.blue]
      .map((value) => value.toString(16).padStart(2, '0')).join('').toUpperCase());
  }
  const firstShading = guideAnalysis.tables[0].rows[0].cells[0]
    .getElementsByTagNameNS(WORD_NS, 'shd')[0];
  assert.equal(firstShading.hasAttributeNS(WORD_NS, 'themeFill'), false);
});

test('extracts normalized exact-color rectangles from a PDF raster and ignores unrelated pixels', () => {
  const width = 16;
  const height = 12;
  const data = new Uint8ClampedArray(width * height * 4);
  for (let offset = 0; offset < data.length; offset += 4) {
    data[offset] = 255;
    data[offset + 1] = 255;
    data[offset + 2] = 255;
    data[offset + 3] = 255;
  }
  const cells = [
    { tableIndex: 0, rowIndex: 0, cellIndex: 0, ordinal: 0 },
    { tableIndex: 2, rowIndex: 3, cellIndex: 1, ordinal: 1 },
  ];
  const paint = (ordinal, left, top, right, bottom, antialias = false) => {
    const color = cellGuideColor(ordinal);
    for (let y = top; y < bottom; y += 1) {
      for (let x = left; x < right; x += 1) {
        const offset = (y * width + x) * 4;
        data[offset] = color.red + (antialias ? 2 : 0);
        data[offset + 1] = color.green - (antialias ? 3 : 0);
        data[offset + 2] = color.blue + (antialias ? 4 : 0);
        data[offset + 3] = 255;
      }
    }
  };
  paint(0, 2, 3, 7, 9, true);
  paint(0, 12, 8, 15, 11);
  paint(1, 9, 1, 14, 6);
  const rectangles = extractPdfCellGuideRectangles({ width, height, data }, cells);

  assert.deepEqual(rectangles.map(({ tableIndex, rowIndex, cellIndex }) => [tableIndex, rowIndex, cellIndex]), [
    [0, 0, 0], [2, 3, 1],
  ]);
  assert.deepEqual(rectangles[0], {
    tableIndex: 0,
    rowIndex: 0,
    cellIndex: 0,
    ordinal: 0,
    left: 2 / width,
    top: 3 / height,
    width: 5 / width,
    height: 6 / height,
    pixelCount: 30,
  });
  assert.deepEqual(rectangles[1], {
    tableIndex: 2,
    rowIndex: 3,
    cellIndex: 1,
    ordinal: 1,
    left: 9 / width,
    top: 1 / height,
    width: 5 / width,
    height: 5 / height,
    pixelCount: 25,
  });
});

test('coalesces near-coincident shared cell edges into one dotted line', () => {
  const rectangles = [
    { left: 0.1, top: 0.1, width: 0.3, height: 0.4 },
    { left: 0.404, top: 0.1, width: 0.2, height: 0.4 },
  ];
  const lines = buildPdfCellGuideLines(rectangles, {
    rasterWidth: 1_000,
    rasterHeight: 1_000,
    tolerancePixels: 6,
  });
  const sharedVertical = lines.filter((line) => line.orientation === 'vertical'
    && line.coordinate > 0.399 && line.coordinate < 0.405);
  const topBorder = lines.filter((line) => line.orientation === 'horizontal'
    && Math.abs(line.coordinate - 0.1) < 0.0001);
  const bottomBorder = lines.filter((line) => line.orientation === 'horizontal'
    && Math.abs(line.coordinate - 0.5) < 0.0001);

  assert.equal(sharedVertical.length, 1);
  assert.ok(Math.abs(sharedVertical[0].coordinate - 0.402) < 1e-9);
  assert.deepEqual({ start: sharedVertical[0].start, end: sharedVertical[0].end }, { start: 0.1, end: 0.5 });
  assert.equal(topBorder.length, 1);
  assert.equal(bottomBorder.length, 1);
  assert.ok(topBorder[0].end > 0.6);
  assert.ok(bottomBorder[0].end > 0.6);
  assert.deepEqual(rectangles, [
    { left: 0.1, top: 0.1, width: 0.3, height: 0.4 },
    { left: 0.404, top: 0.1, width: 0.2, height: 0.4 },
  ]);
});

test('caps the PDF guide raster scale to the configured per-page pixel budget', () => {
  assert.equal(pdfCellGuideRasterScale(600, 800), 3);
  const scale = pdfCellGuideRasterScale(2400, 3200);
  assert.ok(scale < 1);
  assert.ok(scale > 0);
  assert.throws(() => pdfCellGuideRasterScale(0, 800), RangeError);
});

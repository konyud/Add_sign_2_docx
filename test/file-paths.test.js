import test from 'node:test';
import assert from 'node:assert/strict';
import {
  powerPointPdfOutputPath,
  presentationPdfOutputPath,
  reservePowerPointPdfOutputPath,
  reservePresentationPdfOutputPath,
  siblingPdfOutputPath,
  wordDocxOutputPath,
} from '../src/file-paths.js';

test('converts legacy DOC output names to DOCX without changing nested folders', () => {
  assert.equal(wordDocxOutputPath('04/04-02/Brief.DOC'), '04/04-02/Brief.docx');
  assert.equal(wordDocxOutputPath('04/04-02/LibreOffice.ODT'), '04/04-02/LibreOffice.docx');
  assert.equal(wordDocxOutputPath('04/04-02/Brief.docx'), '04/04-02/Brief.docx');
});

test('creates a sibling PDF path for legacy and modern Office document extensions', () => {
  assert.equal(siblingPdfOutputPath('04/Brief.DOC'), '04/Brief.pdf');
  assert.equal(siblingPdfOutputPath('04/Brief.docx'), '04/Brief.pdf');
  assert.equal(siblingPdfOutputPath('04/Writer.ODT'), '04/Writer.pdf');
  assert.equal(siblingPdfOutputPath('04/Presentation.ODP'), '04/Presentation.pdf');
  assert.equal(siblingPdfOutputPath('04/Brief.PPT'), '04/Brief.pdf');
  assert.equal(siblingPdfOutputPath('04/Brief.pptx'), '04/Brief.pdf');
});

test('always labels PowerPoint PDF output, whether or not its stem matches Word', () => {
  assert.equal(powerPointPdfOutputPath('04/Brief.pptx'), '04/Brief (PowerPoint).pdf');
  assert.equal(powerPointPdfOutputPath('04/Supplement.PPT'), '04/Supplement (PowerPoint).pdf');
  assert.equal(powerPointPdfOutputPath('04/Brief (PowerPoint).PPTX'), '04/Brief (PowerPoint).pdf');
});

test('labels every presentation PDF PowerPoint, including ODP files', () => {
  assert.equal(presentationPdfOutputPath('04/LibreOffice.odp'), '04/LibreOffice (PowerPoint).pdf');
  assert.equal(presentationPdfOutputPath('04/LibreOffice (Impress).odp'), '04/LibreOffice (PowerPoint).pdf');
  assert.equal(presentationPdfOutputPath('04/LibreOffice (PowerPoint 2).odp'), '04/LibreOffice (PowerPoint).pdf');
  assert.equal(powerPointPdfOutputPath('04/LibreOffice.odp'), '04/LibreOffice (PowerPoint).pdf');
});

test('numbers duplicate PowerPoint PDFs without repeating the type label', () => {
  const existing = new Set([
    '04/Brief (PowerPoint).pdf',
    '04/Brief (PowerPoint 2).pdf',
  ]);
  const next = reservePowerPointPdfOutputPath('04/Brief (PowerPoint).pdf', (candidate) => existing.has(candidate));
  assert.equal(next, '04/Brief (PowerPoint 3).pdf');

  const existingPowerPoint = new Set(['04/Brief (PowerPoint).pdf']);
  const nextFromOldLabel = reservePresentationPdfOutputPath(
    '04/Brief (Impress).pdf',
    (candidate) => existingPowerPoint.has(candidate),
  );
  assert.equal(nextFromOldLabel, '04/Brief (PowerPoint 2).pdf');
});

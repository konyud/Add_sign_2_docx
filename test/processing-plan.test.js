import test from 'node:test';
import assert from 'node:assert/strict';
import { buildProcessingPlan } from '../src/processing-plan.js';

const wordFiles = [{ name: 'document.docx' }, { name: 'legacy.doc' }];
const powerPointFiles = [{ name: 'slides.pptx' }];

const availablePdfOptions = {
  wordPdfSelected: true,
  wordPdfAvailable: true,
  powerPointPdfSelected: true,
  powerPointPdfAvailable: true,
};

test('offers PDF-only conversion for selected documents and presentations without placements', () => {
  const plan = buildProcessingPlan({
    wordFiles,
    powerPointFiles,
    keepDocxCopy: true,
    ...availablePdfOptions,
  });

  assert.equal(plan.mode, 'pdf-only');
  assert.equal(plan.canProcess, true);
  assert.equal(plan.keepDocxCopy, false);
  assert.equal(plan.taskCount, 3);
  assert.deepEqual(plan.wordFilesToProcess, wordFiles);
  assert.deepEqual(plan.powerPointFilesToProcess, powerPointFiles);
});

test('converts only the selected PDF formats in PDF-only mode', () => {
  const plan = buildProcessingPlan({
    wordFiles,
    powerPointFiles,
    wordPdfSelected: false,
    wordPdfAvailable: true,
    powerPointPdfSelected: true,
    powerPointPdfAvailable: true,
  });

  assert.equal(plan.canProcess, true);
  assert.equal(plan.doWordPdf, false);
  assert.equal(plan.doPowerPointPdf, true);
  assert.deepEqual(plan.wordFilesToProcess, []);
  assert.deepEqual(plan.powerPointFilesToProcess, powerPointFiles);
  assert.equal(plan.taskCount, 1);
});

test('does not offer a PDF-only run when no selected conversion is available', () => {
  const plan = buildProcessingPlan({
    wordFiles,
    powerPointFiles,
    wordPdfSelected: true,
    wordPdfAvailable: false,
    powerPointPdfSelected: false,
    powerPointPdfAvailable: true,
  });

  assert.equal(plan.mode, 'pdf-only');
  assert.equal(plan.canProcess, false);
  assert.equal(plan.taskCount, 0);
});

test('keeps image placement requirements when placements exist', () => {
  const plan = buildProcessingPlan({
    wordFiles,
    powerPointFiles,
    hasPlacements: true,
    hasValidPlacement: false,
    keepDocxCopy: true,
    ...availablePdfOptions,
  });

  assert.equal(plan.mode, 'signature');
  assert.equal(plan.conversionOnly, false);
  assert.equal(plan.canProcess, false);
  assert.equal(plan.keepDocxCopy, true);
  assert.deepEqual(plan.wordFilesToProcess, wordFiles);
});

test('retains normal document and presentation processing when a valid placement exists', () => {
  const plan = buildProcessingPlan({
    wordFiles,
    powerPointFiles,
    hasPlacements: true,
    hasValidPlacement: true,
    keepDocxCopy: true,
    ...availablePdfOptions,
  });

  assert.equal(plan.canProcess, true);
  assert.equal(plan.taskCount, 3);
  assert.equal(plan.keepDocxCopy, true);
  assert.equal(plan.doWordPdf, true);
  assert.equal(plan.doPowerPointPdf, true);
});

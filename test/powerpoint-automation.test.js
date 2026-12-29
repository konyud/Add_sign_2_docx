import test from 'node:test';
import assert from 'node:assert/strict';
import { powerPointPdfBatchScript } from '../vite.config.js';

test('PowerPoint PDF automation does not hide the application window', () => {
  assert.doesNotMatch(powerPointPdfBatchScript, /\$powerPoint\s*\.\s*Visible\s*=/i);
  assert.match(powerPointPdfBatchScript, /Presentations\.Open\(\$inputFile\.FullName,\s*-1,\s*0,\s*0\)/);
});

test('exports PowerPoint PDFs through SaveAs PDF and validates the result', () => {
  assert.match(powerPointPdfBatchScript, /\$presentation\.SaveAs\(\$outputPath,\s*\[int\]32\)/);
  assert.match(powerPointPdfBatchScript, /Test-ValidPowerPointPdf/);
  assert.match(powerPointPdfBatchScript, /-eq '%PDF-'/);
  assert.doesNotMatch(powerPointPdfBatchScript, /ExportAsFixedFormat\(\$outputPath,\s*2\)/);
});

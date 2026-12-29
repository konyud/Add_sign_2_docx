import test from 'node:test';
import assert from 'node:assert/strict';
import { powerPointPdfBatchScript } from '../vite.config.js';

test('PowerPoint PDF automation does not hide the application window and uses a valid alert level', () => {
  assert.doesNotMatch(powerPointPdfBatchScript, /\$powerPoint\s*\.\s*Visible\s*=/i);
  assert.match(powerPointPdfBatchScript, /Presentations\.Open\(\$inputFile\.FullName,\s*-1,\s*0,\s*0\)/);
  assert.match(powerPointPdfBatchScript, /PpAlertLevel: 1 = ppAlertsNone/i);
  assert.match(powerPointPdfBatchScript, /\$powerPoint\.DisplayAlerts\s*=\s*1\b/i);
  assert.doesNotMatch(powerPointPdfBatchScript, /\$powerPoint\.DisplayAlerts\s*=\s*0\b/i);
});

test('exports PowerPoint PDFs through SaveAs PDF and validates the result', () => {
  assert.match(powerPointPdfBatchScript, /\$presentation\.SaveAs\(\$outputPath,\s*\[int\]32\)/);
  assert.match(powerPointPdfBatchScript, /Test-ValidPowerPointPdf/);
  assert.match(powerPointPdfBatchScript, /-eq '%PDF-'/);
  assert.doesNotMatch(powerPointPdfBatchScript, /ExportAsFixedFormat\(\$outputPath,\s*2\)/);
});

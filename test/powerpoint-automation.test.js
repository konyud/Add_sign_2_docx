import test from 'node:test';
import assert from 'node:assert/strict';
import { powerPointPdfBatchScript } from '../vite.config.js';

test('PowerPoint PDF automation does not hide the application window', () => {
  assert.doesNotMatch(powerPointPdfBatchScript, /\$powerPoint\s*\.\s*Visible\s*=/i);
  assert.match(powerPointPdfBatchScript, /Presentations\.Open\(\$inputFile\.FullName,\s*-1,\s*0,\s*0\)/);
});

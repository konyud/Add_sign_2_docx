import test from 'node:test';
import assert from 'node:assert/strict';
import { shouldLogOfficeDiagnostics } from '../vite.config.js';

test('server Office diagnostics are quiet by default and opt in explicitly', () => {
  assert.equal(shouldLogOfficeDiagnostics({}), false);
  assert.equal(shouldLogOfficeDiagnostics({ DOCX_SIGN_OFFICE_DIAGNOSTICS: '0' }), false);
  assert.equal(shouldLogOfficeDiagnostics({ DOCX_SIGN_OFFICE_DIAGNOSTICS: '1' }), true);
});

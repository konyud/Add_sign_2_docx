import test from 'node:test';
import assert from 'node:assert/strict';
import {
  buildWindowsOfficeExecutableCandidates,
  parseWindowsOfficeExecutablePath,
} from '../src/office-discovery.js';

test('parses quoted and unquoted Office COM server commands without arguments', () => {
  assert.equal(
    parseWindowsOfficeExecutablePath('"C:\\Program Files\\Microsoft Office\\root\\Office16\\POWERPNT.EXE" /Automation'),
    'C:\\Program Files\\Microsoft Office\\root\\Office16\\POWERPNT.EXE',
  );
  assert.equal(
    parseWindowsOfficeExecutablePath('C:\\Program Files\\Microsoft Office\\root\\Office16\\WINWORD.EXE /Automation'),
    'C:\\Program Files\\Microsoft Office\\root\\Office16\\WINWORD.EXE',
  );
  assert.equal(parseWindowsOfficeExecutablePath('not-an-office-command'), null);
});

test('finds Click-to-Run Office paths in either Program Files view', () => {
  const candidates = buildWindowsOfficeExecutableCandidates({
    executableName: 'POWERPNT.EXE',
    environment: {
      ProgramFiles: 'C:\\Program Files',
      'ProgramFiles(x86)': 'C:\\Program Files (x86)',
    },
  });
  assert.ok(candidates.includes('C:\\Program Files\\Microsoft Office\\root\\Office16\\POWERPNT.EXE'));
  assert.ok(candidates.includes('C:\\Program Files (x86)\\Microsoft Office\\root\\Office16\\POWERPNT.EXE'));
});

test('combines registry, COM, PATH, and explicit candidates while expanding registry variables', () => {
  const candidates = buildWindowsOfficeExecutableCandidates({
    executableName: 'POWERPNT.EXE',
    explicitPaths: ['D:\\Apps\\PowerPoint'],
    registryPaths: ['%ProgramFiles%\\Microsoft Office\\root\\Office16\\POWERPNT.EXE'],
    comServerPaths: ['"E:\\Office Suite\\Office16\\POWERPNT.EXE" /Automation'],
    pathPaths: ['F:\\Office16\\POWERPNT.EXE'],
    environment: { ProgramFiles: 'C:\\Program Files' },
  });
  assert.ok(candidates.includes('D:\\Apps\\PowerPoint\\POWERPNT.EXE'));
  assert.ok(candidates.includes('C:\\Program Files\\Microsoft Office\\root\\Office16\\POWERPNT.EXE'));
  assert.ok(candidates.includes('E:\\Office Suite\\Office16\\POWERPNT.EXE'));
  assert.ok(candidates.includes('F:\\Office16\\POWERPNT.EXE'));
});

test('deduplicates discovered Office executable locations', () => {
  const candidates = buildWindowsOfficeExecutableCandidates({
    executableName: 'WINWORD.EXE',
    registryPaths: ['C:\\Office\\WINWORD.EXE'],
    pathPaths: ['C:\\Office\\WINWORD.EXE'],
    environment: {},
  });
  assert.deepEqual(candidates, ['C:\\Office\\WINWORD.EXE']);
});

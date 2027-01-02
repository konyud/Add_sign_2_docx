import path from 'node:path';

const OFFICE_VERSIONS = ['Office16', 'Office15', 'Office14', 'Office12', 'Office11'];

function environmentValue(environment, name) {
  const target = name.toLowerCase();
  const entry = Object.entries(environment || {}).find(([key]) => key.toLowerCase() === target);
  return entry?.[1];
}

function expandEnvironmentVariables(value, environment) {
  return value.replace(/%([^%]+)%/g, (match, name) => {
    const replacement = environmentValue(environment, name);
    return replacement == null ? match : String(replacement);
  });
}

export function parseWindowsOfficeExecutablePath(value) {
  if (typeof value !== 'string' || !value.trim()) return null;
  const text = value.trim();
  const quoted = text.match(/^\s*"([^"]+?\.exe)"(?=\s|$)/i);
  if (quoted?.[1]) return quoted[1].trim();
  const unquoted = text.match(/^\s*(.+?\.exe)(?=\s|$)/i);
  return unquoted?.[1]?.trim() || null;
}

export function buildWindowsOfficeExecutableCandidates({
  executableName,
  explicitPaths = [],
  registryPaths = [],
  comServerPaths = [],
  pathPaths = [],
  environment = process.env,
} = {}) {
  if (!executableName) return [];
  const executable = path.win32.basename(executableName);
  const roots = [
    environmentValue(environment, 'ProgramW6432'),
    environmentValue(environment, 'ProgramFiles'),
    environmentValue(environment, 'ProgramFiles(x86)'),
  ].filter(Boolean);
  const candidates = [
    ...explicitPaths,
    ...registryPaths,
    ...comServerPaths,
    ...pathPaths,
  ];

  for (const root of roots) {
    for (const version of OFFICE_VERSIONS) {
      candidates.push(
        path.win32.join(root, 'Microsoft Office', 'root', version, executable),
        path.win32.join(root, 'Microsoft Office', version, executable),
      );
    }
  }

  const unique = new Set();
  for (const candidate of candidates) {
    if (typeof candidate !== 'string' || !candidate.trim()) continue;
    const rawValue = candidate.trim();
    const parsedPath = parseWindowsOfficeExecutablePath(rawValue) || rawValue.replace(/^['"]|['"]$/g, '');
    const expandedPath = expandEnvironmentVariables(parsedPath, environment).trim();
    const fullPath = path.win32.extname(expandedPath).toLowerCase() === '.exe'
      ? expandedPath
      : path.win32.join(expandedPath, executable);
    unique.add(path.win32.normalize(fullPath));
  }
  return [...unique];
}

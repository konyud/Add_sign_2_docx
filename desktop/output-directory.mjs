import { lstat, mkdir, realpath, readFile, stat, writeFile } from 'node:fs/promises';
import path from 'node:path';

export async function createOutputDirectoryRecord(directoryPath) {
  const root = await realpath(directoryPath);
  const rootStat = await stat(root);
  if (!rootStat.isDirectory()) throw new Error('Выбранный путь не является папкой.');
  return { root, reservedPaths: new Set() };
}

export function normalizeRelativeOutputPath(relativePath) {
  const normalized = String(relativePath || '').replace(/\\/g, '/');
  const parts = normalized.split('/');
  if (!normalized || normalized.length > 4096 || normalized.startsWith('/')
    || /^[a-z]:/i.test(normalized)
    || parts.some((part) => !part || part === '.' || part === '..' || part.includes(':')
      || /[\u0000-\u001f<>"|?*]/.test(part) || /[. ]$/.test(part))) {
    throw new Error('Путь результата должен быть безопасным относительным путём.');
  }
  return parts.join('/');
}

function resolveInsideRoot(root, relativePath) {
  const normalized = normalizeRelativeOutputPath(relativePath);
  const absolutePath = path.resolve(root, ...normalized.split('/'));
  const relative = path.relative(root, absolutePath);
  if (!relative || relative === '..' || relative.startsWith(`..${path.sep}`) || path.isAbsolute(relative)) {
    throw new Error('Путь результата выходит за пределы выбранной папки.');
  }
  return { normalized, absolutePath };
}

function assertInsideRoot(root, candidate) {
  const relative = path.relative(root, candidate);
  if (relative === '..' || relative.startsWith(`..${path.sep}`) || path.isAbsolute(relative)) {
    throw new Error('Путь результата выходит за пределы выбранной папки.');
  }
}

async function realpathOfNearestExistingParent(root, parentPath) {
  let current = parentPath;
  while (true) {
    try {
      const resolved = await realpath(current);
      assertInsideRoot(root, resolved);
      return resolved;
    } catch (error) {
      if (error.code !== 'ENOENT') throw error;
      const parent = path.dirname(current);
      if (parent === current) throw error;
      current = parent;
    }
  }
}

async function existingOutputPath(directory, relativePath) {
  const { absolutePath } = resolveInsideRoot(directory.root, relativePath);
  await realpathOfNearestExistingParent(directory.root, path.dirname(absolutePath));
  try {
    await lstat(absolutePath);
    return true;
  } catch (error) {
    if (error.code === 'ENOENT') return false;
    throw error;
  }
}

function escapeRegExp(value) {
  return String(value).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function nextLabeledPath(requestedPath, label, index) {
  const slash = requestedPath.lastIndexOf('/');
  const directory = slash >= 0 ? requestedPath.slice(0, slash + 1) : '';
  const filename = slash >= 0 ? requestedPath.slice(slash + 1) : requestedPath;
  const dot = filename.lastIndexOf('.');
  const base = dot > 0 ? filename.slice(0, dot) : filename;
  const extension = dot > 0 ? filename.slice(dot) : '';
  const labelSuffix = new RegExp(`\\s+\\(${escapeRegExp(label)}(?:\\s+(\\d+))?\\)$`, 'i');
  const existingLabel = base.match(labelSuffix);
  const cleanBase = existingLabel ? base.slice(0, existingLabel.index) : base;
  const firstIndex = existingLabel ? Number(existingLabel[1] || 1) + index : index;
  const suffix = firstIndex === 1 ? label : `${label} ${firstIndex}`;
  return `${directory}${cleanBase} (${suffix})${extension}`;
}

export async function reserveOutputPath(directory, requestedPath, label = 'копия') {
  const requested = normalizeRelativeOutputPath(requestedPath);
  const keyOf = (value) => normalizeRelativeOutputPath(value).toLocaleLowerCase('en-US');
  const available = async (candidate) => !directory.reservedPaths.has(keyOf(candidate))
    && !await existingOutputPath(directory, candidate);

  let candidate = requested;
  let index = 1;
  while (!await available(candidate)) {
    candidate = nextLabeledPath(requested, label, index);
    index += 1;
  }
  directory.reservedPaths.add(keyOf(candidate));
  return candidate;
}

async function resolveSafeOutputPath(directory, relativePath, { createParent = false } = {}) {
  const { absolutePath } = resolveInsideRoot(directory.root, relativePath);
  const parentPath = path.dirname(absolutePath);
  await realpathOfNearestExistingParent(directory.root, parentPath);
  if (createParent) {
    await mkdir(parentPath, { recursive: true });
  }
  const realParent = await realpath(parentPath);
  assertInsideRoot(directory.root, realParent);
  const safePath = path.join(realParent, path.basename(absolutePath));
  assertInsideRoot(directory.root, safePath);
  try {
    const entry = await lstat(safePath);
    if (entry.isSymbolicLink()) throw new Error('Символическая ссылка вместо файла результата не поддерживается.');
  } catch (error) {
    if (error.code !== 'ENOENT') throw error;
  }
  return safePath;
}

export async function writeOutputFile(directory, relativePath, bytes) {
  const safePath = await resolveSafeOutputPath(directory, relativePath, { createParent: true });
  await writeFile(safePath, Buffer.from(bytes));
}

export async function readOutputFile(directory, relativePath) {
  const safePath = await resolveSafeOutputPath(directory, relativePath);
  return new Uint8Array(await readFile(safePath));
}

function uniqueNamedPath(requestedPath, label, isTaken) {
  if (!isTaken(requestedPath)) return requestedPath;
  const slash = requestedPath.lastIndexOf('/');
  const directory = slash >= 0 ? requestedPath.slice(0, slash + 1) : '';
  const filename = slash >= 0 ? requestedPath.slice(slash + 1) : requestedPath;
  const dot = filename.lastIndexOf('.');
  const base = dot > 0 ? filename.slice(0, dot) : filename;
  const extension = dot > 0 ? filename.slice(dot) : '';
  let index = 1;
  let candidate = `${directory}${base} (${label})${extension}`;
  while (isTaken(candidate)) {
    index += 1;
    candidate = `${directory}${base} (${label} ${index})${extension}`;
  }
  return candidate;
}

export function reserveUniqueFilePath(paths, requestedPath, label = 'копия') {
  const key = (path) => path.toLowerCase();
  const candidate = uniqueNamedPath(requestedPath, label, (path) => paths.has(key(path)));
  paths.add(key(candidate));
  return candidate;
}

function splitSafeOutputPath(relativeName) {
  const normalizedPath = String(relativeName || '').replace(/\\/g, '/');
  if (normalizedPath.startsWith('/') || /^[a-z]:/i.test(normalizedPath)) {
    throw new Error('Путь результата должен быть относительным.');
  }
  const parts = normalizedPath.split('/').filter(Boolean);
  if (parts.length === 0 || parts.some((part) => part === '.' || part === '..')) {
    throw new Error('Некорректный относительный путь результата.');
  }
  return parts;
}

async function outputFileExists(rootHandle, parts) {
  let directory = rootHandle;
  for (const part of parts.slice(0, -1)) {
    try {
      directory = await directory.getDirectoryHandle(part);
    } catch (error) {
      if (error.name === 'NotFoundError') return false;
      if (error.name === 'TypeMismatchError') {
        throw new Error(`Невозможно сохранить результат: на месте папки «${part}» уже находится файл.`);
      }
      throw error;
    }
  }
  try {
    await directory.getFileHandle(parts.at(-1));
    return true;
  } catch (error) {
    if (error.name === 'NotFoundError') return false;
    if (error.name === 'TypeMismatchError') return true;
    throw error;
  }
}

export async function reserveUniqueFilePathInDirectory(rootHandle, paths, requestedPath, label = 'копия') {
  const requestedParts = splitSafeOutputPath(requestedPath);
  const normalizedPath = requestedParts.join('/');
  const key = (path) => path.toLowerCase();
  const available = async (candidate) => {
    const candidateParts = splitSafeOutputPath(candidate);
    return !paths.has(key(candidate)) && !await outputFileExists(rootHandle, candidateParts);
  };
  if (await available(normalizedPath)) {
    paths.add(key(normalizedPath));
    return normalizedPath;
  }

  const lastSlash = normalizedPath.lastIndexOf('/');
  const directory = lastSlash >= 0 ? normalizedPath.slice(0, lastSlash + 1) : '';
  const filename = lastSlash >= 0 ? normalizedPath.slice(lastSlash + 1) : normalizedPath;
  const dot = filename.lastIndexOf('.');
  const base = dot > 0 ? filename.slice(0, dot) : filename;
  const extension = dot > 0 ? filename.slice(dot) : '';
  for (let index = 1; ; index += 1) {
    const suffix = index === 1 ? label : `${label} ${index}`;
    const candidate = `${directory}${base} (${suffix})${extension}`;
    if (await available(candidate)) {
      paths.add(key(candidate));
      return candidate;
    }
  }
}

export async function writeFileToDirectory(rootHandle, relativeName, bytes) {
  const parts = splitSafeOutputPath(relativeName);
  let directory = rootHandle;
  for (const part of parts.slice(0, -1)) {
    directory = await directory.getDirectoryHandle(part, { create: true });
  }
  const fileHandle = await directory.getFileHandle(parts.at(-1), { create: true });
  const writable = await fileHandle.createWritable();
  try {
    await writable.write(bytes);
    await writable.close();
  } catch (error) {
    if (typeof writable.abort === 'function') await writable.abort().catch(() => {});
    throw error;
  }
}

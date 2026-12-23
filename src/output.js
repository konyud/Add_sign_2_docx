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

export function siblingOutputFolderName(rootName) {
  const cleaned = String(rootName || 'Выбранная папка')
    .replace(/[<>:"/\\|?*\u0000-\u001f]/g, '_')
    .replace(/[ .]+$/g, '')
    .slice(0, 180);
  return `${cleaned || 'Выбранная папка'}_доб`;
}

export function reserveUniqueFilePath(paths, requestedPath, label = 'копия') {
  const key = (path) => path.toLowerCase();
  const candidate = uniqueNamedPath(requestedPath, label, (path) => paths.has(key(path)));
  paths.add(key(candidate));
  return candidate;
}

export async function writeFileToDirectory(rootHandle, relativeName, bytes) {
  const normalizedPath = relativeName.replace(/\\/g, '/');
  if (normalizedPath.startsWith('/') || /^[a-z]:/i.test(normalizedPath)) {
    throw new Error('Путь результата должен быть относительным.');
  }
  const parts = normalizedPath.split('/').filter(Boolean);
  if (parts.length === 0 || parts.some((part) => part === '.' || part === '..')) {
    throw new Error('Некорректный относительный путь результата.');
  }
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

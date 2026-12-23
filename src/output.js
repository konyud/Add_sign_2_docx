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

const TRANSIENT_SAVE_ERROR_NAMES = new Set([
  'InvalidStateError',
  'NotFoundError',
  'NoModificationAllowedError',
  'NotAllowedError',
]);
const STATE_CHANGED_MARKER = 'state cached in an interface object';

function errorMessage(error) {
  return String(error?.message || error?.name || error || '');
}

/**
 * Ошибки записи, которые стоит повторить с новыми хэндлами: файл на диске менялся
 * между чтением его состояния и записью (обычно вмешиваются облачная синхронизация
 * вроде OneDrive, антивирус или резервное копирование).
 */
export function isTransientSaveError(error) {
  if (!error) return false;
  if (TRANSIENT_SAVE_ERROR_NAMES.has(error.name)) return true;
  const message = errorMessage(error);
  return message.includes(STATE_CHANGED_MARKER) || /state had changed since it was read from disk/i.test(message);
}

/** Человекопонятное пояснение к сбою записи в папку. */
export function describeSaveError(error) {
  const message = errorMessage(error) || 'неизвестная ошибка записи';
  if (isTransientSaveError(error)) {
    return `${message} — файл на диске менялся во время записи: обычно это делает облачная синхронизация (OneDrive и т. п.), антивирус или резервное копирование. Повторите обработку или выберите папку результата вне синхронизируемых папок.`;
  }
  return message;
}

const wait = (ms) => new Promise((resolve) => { setTimeout(resolve, ms); });

/**
 * Убирает пустой файл-заглушку, оставшийся после неудачной записи.
 * Безопасно: непустой файл не трогаем (неудачная запись не заменяет прежнее содержимое).
 */
async function removeEmptyFile(directoryHandle, name) {
  try {
    const handle = await directoryHandle.getFileHandle(name);
    const file = await handle.getFile();
    if (!file || file.size === 0) await directoryHandle.removeEntry(name);
  } catch {
    // Очистка необязательна: её сбой не должен прерывать обработку.
  }
}

export async function writeFileToDirectory(rootHandle, relativeName, bytes, { attempts = 3, retryDelayMs = 250 } = {}) {
  const normalizedPath = relativeName.replace(/\\/g, '/');
  if (normalizedPath.startsWith('/') || /^[a-z]:/i.test(normalizedPath)) {
    throw new Error('Путь результата должен быть относительным.');
  }
  const parts = normalizedPath.split('/').filter(Boolean);
  if (parts.length === 0 || parts.some((part) => part === '.' || part === '..')) {
    throw new Error('Некорректный относительный путь результата.');
  }
  const expectedSize = Number(bytes?.byteLength ?? bytes?.size ?? 0);
  let lastError = null;
  for (let attempt = 1; attempt <= attempts; attempt += 1) {
    // На каждой попытке заново получаем хэндлы: свежий хэндл перечитывает состояние файла
    // с диска. Это обход InvalidStateError («state cached in an interface object…»),
    // когда файл между операциями меняет синхронизация или антивирус.
    let directory = null;
    let writable = null;
    const fileName = parts.at(-1);
    try {
      let current = rootHandle;
      for (const part of parts.slice(0, -1)) {
        current = await current.getDirectoryHandle(part, { create: true });
      }
      directory = current;
      const fileHandle = await directory.getFileHandle(fileName, { create: true });
      writable = await fileHandle.createWritable();
      await writable.write(bytes);
      await writable.close();
      writable = null;
      const written = await fileHandle.getFile().catch(() => null);
      if (expectedSize > 0 && (!written || written.size !== expectedSize)) {
        throw Object.assign(
          new Error('Файл записан не полностью: размер на диске не совпадает с ожидаемым.'),
          { name: 'InvalidStateError' },
        );
      }
      return;
    } catch (error) {
      lastError = error;
      if (writable && typeof writable.abort === 'function') await writable.abort().catch(() => {});
      if (directory) await removeEmptyFile(directory, fileName);
      if (attempt < attempts && isTransientSaveError(error)) {
        await wait(retryDelayMs * attempt);
        continue;
      }
      throw new Error(describeSaveError(error));
    }
  }
  throw new Error(describeSaveError(lastError));
}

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

/** Шаги записи файла: попадают в сообщение, чтобы по нему было видно, где именно отказал браузер. */
export const SAVE_STAGE = {
  folder: 'открытие папки',
  create: 'создание файла',
  swap: 'создание временного файла',
  write: 'запись данных',
  close: 'завершение записи',
  verify: 'проверка размера',
};

function errorMessage(error) {
  return String(error?.message || error?.name || error || '');
}

/**
 * Сбои, после которых запись стоит повторить с новыми хэндлами.
 *
 * Chromium пишет данные во временный файл «имя.crswap» рядом с целевым и при close()
 * переименовывает его. Код ошибки Windows при неудачном переименовании теряется, и любой
 * отказ приходит как InvalidStateError с текстом «state cached in an interface object…».
 * Текст обманчив: он не означает, что файл изменился, — обычно файл просто занят.
 */
export function isTransientSaveError(error) {
  if (!error) return false;
  if (TRANSIENT_SAVE_ERROR_NAMES.has(error.name)) return true;
  const message = errorMessage(error);
  return message.includes(STATE_CHANGED_MARKER) || /state had changed since it was read from disk/i.test(message);
}

const BUSY_FILE_HINT = 'Скорее всего, только что созданный файл занят: его проверяет антивирус, синхронизирует облако (OneDrive, Яндекс Диск) или держит открытым другая программа. Выберите для результата папку на локальном диске вне синхронизации.';
const UNREACHABLE_PATH_HINT = 'Скорее всего, слишком длинный путь (в Windows — примерно до 250 символов вместе с именем файла) или папка недоступна. Выберите папку с коротким путём, например C:\\Результат.';
const LATE_STAGES = new Set([SAVE_STAGE.write, SAVE_STAGE.close, SAVE_STAGE.verify]);

/** Человекопонятное пояснение к сбою записи в папку; stage — шаг (SAVE_STAGE), на котором он произошёл. */
export function describeSaveError(error, stage = SAVE_STAGE.close) {
  if (!isTransientSaveError(error)) return errorMessage(error) || 'неизвестная ошибка записи';
  const name = error.name && error.name !== 'Error' ? error.name : 'InvalidStateError';
  const details = `${name}, шаг «${stage}»`;
  if (name === 'NotAllowedError') return `Браузер не получил разрешения на запись в папку (${details}).`;
  // Длинный путь Windows отвергает ещё при создании файлов; на последних шагах мешает только занятый файл.
  const busy = LATE_STAGES.has(stage) || name === 'NoModificationAllowedError';
  return `Браузер не смог записать файл в папку (${details}). ${busy ? BUSY_FILE_HINT : UNREACHABLE_PATH_HINT}`;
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

export async function writeFileToDirectory(rootHandle, relativeName, bytes, { attempts = 4, retryDelayMs = 300 } = {}) {
  const normalizedPath = relativeName.replace(/\\/g, '/');
  if (normalizedPath.startsWith('/') || /^[a-z]:/i.test(normalizedPath)) {
    throw new Error('Путь результата должен быть относительным.');
  }
  const parts = normalizedPath.split('/').filter(Boolean);
  if (parts.length === 0 || parts.some((part) => part === '.' || part === '..')) {
    throw new Error('Некорректный относительный путь результата.');
  }
  const expectedSize = Number(bytes?.byteLength ?? bytes?.size ?? 0);
  const fileName = parts.at(-1);
  for (let attempt = 1; ; attempt += 1) {
    // На каждой попытке заново получаем хэндлы: свежий хэндл перечитывает состояние с диска.
    let directory = null;
    let writable = null;
    let stage = SAVE_STAGE.folder;
    try {
      let current = rootHandle;
      for (const part of parts.slice(0, -1)) {
        current = await current.getDirectoryHandle(part, { create: true });
      }
      directory = current;
      stage = SAVE_STAGE.create;
      const fileHandle = await directory.getFileHandle(fileName, { create: true });
      stage = SAVE_STAGE.swap;
      writable = await fileHandle.createWritable();
      stage = SAVE_STAGE.write;
      await writable.write(bytes);
      stage = SAVE_STAGE.close;
      await writable.close();
      writable = null;
      stage = SAVE_STAGE.verify;
      const written = await fileHandle.getFile().catch(() => null);
      if (expectedSize > 0 && (!written || written.size !== expectedSize)) {
        throw new Error('Файл записан не полностью: размер на диске не совпадает с ожидаемым.');
      }
      return;
    } catch (error) {
      if (writable && typeof writable.abort === 'function') await writable.abort().catch(() => {});
      const retryable = stage === SAVE_STAGE.verify || isTransientSaveError(error);
      if (attempt < attempts && retryable) {
        // Пауза растёт (0,3 → 0,9 → 2,7 с), чтобы антивирус или синхронизация успели отпустить файл.
        await wait(retryDelayMs * 3 ** (attempt - 1));
        continue;
      }
      if (directory) await removeEmptyFile(directory, fileName);
      throw new Error(describeSaveError(error, stage));
    }
  }
}

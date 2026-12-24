import JSZip from 'jszip';
import { generateArchive } from './archive.js';

export const MAX_RESCUE_PART_BYTES = 200 * 1024 * 1024;

/**
 * Копит готовые файлы, которые браузер не смог записать в папку, и отдаёт их ZIP-архивом,
 * чтобы результат обработки не терялся. Крупный набор делится на части, чтобы не держать
 * всё в памяти. onArchive(blob, filename) вызывается для каждой готовой части.
 */
export function createRescueArchive({ name, onArchive, maxBytes = MAX_RESCUE_PART_BYTES }) {
  const files = new Map();
  let pendingBytes = 0;
  let count = 0;
  let parts = 0;

  const flush = async (isLast) => {
    if (!files.size) return;
    const zip = new JSZip();
    for (const [path, bytes] of files) zip.file(path, bytes);
    const blob = await generateArchive(zip);
    onArchive(blob, isLast && parts === 0 ? `${name}.zip` : `${name} (часть ${parts + 1}).zip`);
    parts += 1;
    files.clear();
    pendingBytes = 0;
  };

  return {
    name,
    get count() { return count; },
    get parts() { return parts; },
    /** Сколько файлов ещё не отдано архивом. */
    get pending() { return files.size; },
    async add(path, bytes) {
      files.set(path, bytes);
      count += 1;
      pendingBytes += Number(bytes?.byteLength ?? 0);
      // Если часть не собралась, файлы остаются в очереди: finish() повторит попытку и сообщит об ошибке.
      if (pendingBytes >= maxBytes) await flush(false).catch(() => {});
    },
    /** Ещё раз предлагает сохранить неотданные файлы; save(path, bytes) возвращает true при успехе. */
    async retry(save) {
      for (const [path, bytes] of [...files]) {
        if (!(await save(path, bytes))) continue;
        files.delete(path);
        count -= 1;
        pendingBytes -= Number(bytes?.byteLength ?? 0);
      }
    },
    finish: () => flush(true),
  };
}

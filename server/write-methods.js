import { copyFile, mkdtemp, open, rm, writeFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';

const CHUNK_ATTEMPTS = 3;
const CHUNK_RETRY_MS = 200;

const wait = (ms) => new Promise((resolve) => { setTimeout(resolve, ms); });

/**
 * Пишет файл небольшими порциями. Сбойную порцию повторяет с того же места, а не с начала файла:
 * на неустойчивом диске большой файл иначе не записался бы никогда.
 */
export async function writeInChunks(target, bytes, chunkSize, { openFile = open, retryMs = CHUNK_RETRY_MS } = {}) {
  const file = await openFile(target, 'w');
  try {
    let offset = 0;
    let failures = 0;
    while (offset < bytes.length) {
      try {
        const { bytesWritten } = await file.write(bytes, offset, Math.min(chunkSize, bytes.length - offset), offset);
        if (!bytesWritten) throw Object.assign(new Error('Диск не принял данные.'), { code: 'EIO', syscall: 'write' });
        offset += bytesWritten;
        failures = 0;
      } catch (error) {
        failures += 1;
        if (failures >= CHUNK_ATTEMPTS) throw error;
        await wait(retryMs);
      }
    }
  } finally {
    await file.close();
  }
}

/** Кладёт байты во временный файл на этом компьютере на время работы use(path). */
export async function withLocalCopy(bytes, use) {
  const directory = await mkdtemp(path.join(os.tmpdir(), 'docx-sign-copy-'));
  try {
    const local = path.join(directory, 'file.tmp');
    await writeFile(local, bytes);
    return await use(local);
  } finally {
    await rm(directory, { recursive: true, force: true }).catch(() => {});
  }
}

/**
 * Способы записи по порядку. Node.js пишет порциями по 512 КБ — часть сетевых дисков и драйверов
 * их не принимает, хотя мелкие порции или системное копирование (как в Проводнике) проходят.
 */
export const WRITE_METHODS = [
  (target, bytes) => writeFile(target, bytes),
  (target, bytes) => writeInChunks(target, bytes, 64 * 1024),
  (target, bytes) => withLocalCopy(bytes, (local) => copyFile(local, target)),
  (target, bytes) => writeInChunks(target, bytes, 4 * 1024),
];

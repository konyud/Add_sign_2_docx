import { mkdtemp, readdir, readFile, rm, stat, writeFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { isCompletePdf } from '../src/pdf-batch.js';

export const CONVERTIBLE = new Set(['.docx', '.pptx', '.ppt']);
const MINUTE = 60_000;

const DAY = 24 * 60 * MINUTE;

/**
 * Удаляет временные папки приложения старше суток. Они остаются, если компьютер выключили или
 * зависший конвертер не отпустил файлы, и на больших пакетах занимают гигабайты системного диска.
 */
export async function removeStaleTemp(directory = os.tmpdir(), now = Date.now()) {
  const names = (await readdir(directory).catch(() => [])).filter((name) => /^docx-sign-(pdf|copy)-/.test(name));
  await Promise.all(names.map(async (name) => {
    const target = path.join(directory, name);
    const info = await stat(target).catch(() => null);
    if (info?.isDirectory() && now - info.mtimeMs > DAY) await rm(target, { recursive: true, force: true }).catch(() => {});
  }));
}

/** Сколько ждать один файл: презентации с картинками преобразуются дольше документов Word. */
export function conversionLimitMs(extension, bytes) {
  const base = extension === '.docx' ? 3 * MINUTE : 6 * MINUTE;
  return Math.min(20 * MINUTE, base + Math.ceil(bytes / (1024 * 1024)) * 5000);
}

/**
 * Преобразует файлы [{ id, extension, buffer }] выбранным конвертером и возвращает [{ id, pdf, error }].
 *
 * engine.run(files, { directory, signal }) обрабатывает файлы по порядку в одном запуске программы и
 * возвращает { failed: Map(id → текст), error }. Если программа зависла (error.code === 'TIMEOUT'),
 * ошибку получает только тот файл, на котором она встала, а следующие запускаются заново.
 */
export async function convertToPdfs(inputs, engine, { signal } = {}) {
  if (!inputs.length) return [];
  const directory = await mkdtemp(path.join(os.tmpdir(), 'docx-sign-pdf-'));
  try {
    const files = [];
    for (const { id, extension, buffer } of inputs) {
      if (!CONVERTIBLE.has(extension) || !/^\d{4}$/.test(id)) throw new Error('Поддерживаются только DOCX, PPTX и PPT.');
      const file = {
        id, extension, limitMs: conversionLimitMs(extension, buffer.length),
        input: path.join(directory, `${id}${extension}`), output: path.join(directory, `${id}.pdf`),
      };
      await writeFile(file.input, buffer);
      files.push(file);
    }

    const pdfs = new Map();
    const errors = new Map();
    const queue = [files];
    while (queue.length) {
      const group = queue.shift();
      const { failed = new Map(), error = null } = await engine.run(group, { directory, signal });
      if (signal?.aborted) throw error ?? signal.reason;
      const missing = [];
      for (const file of group) {
        const pdf = await readFile(file.output).catch(() => null);
        if (isCompletePdf(pdf)) pdfs.set(file.id, pdf);
        else if (failed.has(file.id)) errors.set(file.id, failed.get(file.id));
        else {
          // Недописанный PDF мешал бы следующему запуску и отсчёту времени.
          await rm(file.output, { force: true }).catch(() => {});
          missing.push(file);
        }
      }
      if (!missing.length) continue;
      if (error?.code === 'TIMEOUT') {
        const [stuck, ...rest] = missing;
        errors.set(stuck.id, `${engine.name} не закончил этот файл за ${Math.round(stuck.limitMs / MINUTE)} мин. Попробуйте другой конвертер в разделе «Результат» или проверьте, открывается ли файл.`);
        if (rest.length) queue.push(rest);
      } else if (group.length === 1) {
        errors.set(missing[0].id, error?.message || `${engine.name} не создал PDF. Проверьте, что документ не повреждён и не защищён паролем.`);
      } else {
        // Сбойный файл мог остановить всю программу: остальные пробуем по одному.
        queue.push(...missing.map((file) => [file]));
      }
    }
    return files.map(({ id }) => ({ id, pdf: pdfs.get(id) ?? null, error: pdfs.has(id) ? null : errors.get(id) }));
  } finally {
    await rm(directory, { recursive: true, force: true, maxRetries: 5, retryDelay: 300 }).catch(() => {});
  }
}

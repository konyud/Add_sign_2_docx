import { createHash, randomBytes, randomUUID } from 'node:crypto';
import { mkdir, readdir, readFile, rm, stat } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { siblingOutputFolderName } from '../src/output.js';
import { findUnreadableOutside } from './outside-read.js';
import { explainUnknownError } from './windows-error.js';
import { verifyWritten, WRITE_METHODS } from './write-methods.js';

const MAX_FILE_BYTES = 500 * 1024 * 1024;
const MAX_OPEN_FOLDERS = 20;
const ALLOWED_EXTENSIONS = new Set(['.docx', '.pdf', '.csv']);
// ENOENT здесь тоже временный: папки создаются перед записью, значит, пропал сам диск или сетевая папка.
const RETRYABLE_CODES = new Set([
  'EBUSY', 'EPERM', 'EACCES', 'EIO', 'UNKNOWN', 'ENOENT', 'EDAMAGED',
  'ECONNRESET', 'ECONNABORTED', 'ENOTCONN', 'ENETUNREACH', 'EHOSTUNREACH', 'ETIMEDOUT',
]);
const FOLDER_WAIT_MS = 30_000;
const FOLDER_POLL_MS = 1000;
const LOOPBACK_ADDRESSES = new Set(['127.0.0.1', '::1', '::ffff:127.0.0.1']);

const wait = (ms) => new Promise((resolve) => { setTimeout(resolve, ms); });
const badRequest = (message, statusCode = 400) => Object.assign(new Error(message), { statusCode });

/** Пояснение к отказу файловой системы; код ошибки сохраняем — по нему видна настоящая причина. */
export function describeDiskError(error) {
  if (error?.code === 'EDAMAGED') {
    return `Диск принял файл без ошибки, но сохранил его повреждённым. ${error.details} Проверьте диск или выберите папку на другом диске.`;
  }
  const code = error?.code || 'без кода';
  const reason = {
    EACCES: 'Нет прав на запись в папку, либо её защищает антивирус или политика безопасности.',
    EPERM: 'Нет прав на запись в папку, либо её защищает антивирус или политика безопасности.',
    EBUSY: 'Файл занят другой программой: антивирусом, облачной синхронизацией или просмотрщиком.',
    ENOENT: 'Windows не нашла путь к папке.',
    ENAMETOOLONG: 'Слишком длинный путь или имя файла.',
    ENOSPC: 'На диске закончилось место.',
    EDQUOT: 'Исчерпана квота на диске.',
    EROFS: 'Диск доступен только для чтения.',
    UNKNOWN: 'Windows отказала в записи по причине, для которой у приложения нет названия.',
  }[code] || 'Диск или сетевая папка вернули ошибку.';
  const step = { mkdir: 'создание папки', open: 'создание файла', write: 'запись данных', close: 'завершение записи', copyfile: 'копирование файла', fsync: 'сохранение на диск', read: 'чтение для сверки' }[error?.syscall];
  return `Не удалось записать файл на диск (код ${code}${step ? `, шаг «${step}»` : ''}). ${reason}`;
}

/** «Копировать как путь» в Проводнике добавляет кавычки — убираем их и пробелы по краям. */
export function cleanFolderPath(raw) {
  return String(raw ?? '').trim().replace(/^["'«]+|["'»]+$/g, '').trim();
}

async function isDirectory(target) {
  try {
    return (await stat(target)).isDirectory();
  } catch {
    return false;
  }
}

const DRIVE_CHECK_TIMEOUT_MS = 1500;

const DRIVES_CACHE_MS = 60_000;
let drivesCache = { expires: 0, drives: null };

/** Диски Windows. Отключённый сетевой диск отвечает десятки секунд: ждём недолго и опрашиваем редко. */
function listDrives() {
  if (process.platform !== 'win32') return ['/'];
  if (Date.now() > drivesCache.expires) drivesCache = { expires: Date.now() + DRIVES_CACHE_MS, drives: findDrives() };
  return drivesCache.drives;
}

async function findDrives() {
  const letters = [...'ABCDEFGHIJKLMNOPQRSTUVWXYZ'].map((letter) => `${letter}:\\`);
  const present = await Promise.all(letters.map((drive) => Promise.race([
    isDirectory(drive),
    wait(DRIVE_CHECK_TIMEOUT_MS).then(() => false),
  ])));
  return letters.filter((_, index) => present[index]);
}

/** Вложенные папки для окна выбора. Без пути открывается домашняя папка пользователя. */
export async function listFolders(rawPath) {
  const cleaned = cleanFolderPath(rawPath) || os.homedir();
  if (!path.isAbsolute(cleaned)) throw badRequest('Укажите полный путь к папке, например D:\\Проекты\\Документы.');
  const current = path.resolve(cleaned);
  let entries;
  try {
    entries = await readdir(current, { withFileTypes: true });
  } catch (error) {
    if (['ENOENT', 'ENOTDIR'].includes(error.code)) throw badRequest(`Папка не найдена: ${current}.`);
    throw badRequest(`Не удалось открыть папку ${current} (код ${error.code || 'без кода'}).`, 422);
  }
  const visible = entries.filter((entry) => !/^[.$]/.test(entry.name) && entry.name !== 'System Volume Information');
  const folders = (await Promise.all(visible.map(async (entry) => {
    const isFolder = entry.isDirectory() || (entry.isSymbolicLink() && await isDirectory(path.join(current, entry.name)));
    return isFolder ? { name: entry.name, path: path.join(current, entry.name) } : null;
  }))).filter(Boolean).sort((a, b) => a.name.localeCompare(b.name, 'ru', { numeric: true }));
  const parent = path.dirname(current);
  return { path: current, name: path.basename(current), parent: parent === current ? null : parent, folders, drives: await listDrives() };
}

/**
 * Создаёт новую папку «имя_доб» в указанной папке. Если указали саму исходную папку,
 * результат ложится рядом с ней, а не внутрь.
 */
export async function createOutputFolder(rawPath, sourceName) {
  const cleaned = cleanFolderPath(rawPath);
  if (!cleaned || !path.isAbsolute(cleaned)) {
    throw badRequest('Укажите полный путь к папке, например D:\\Проекты\\Документы.');
  }
  let parent = path.resolve(cleaned);
  if (!(await isDirectory(parent))) {
    throw badRequest(`Папка не найдена: ${parent}. Скопируйте путь из адресной строки Проводника.`);
  }
  const isSourceItself = sourceName && path.basename(parent).toLowerCase() === String(sourceName).toLowerCase()
    && !(await isDirectory(path.join(parent, String(sourceName))));
  if (isSourceItself) parent = path.dirname(parent);

  const baseName = siblingOutputFolderName(sourceName);
  for (let index = 1; index <= 1000; index += 1) {
    const name = index === 1 ? baseName : `${baseName} (${index})`;
    const folder = path.join(parent, name);
    try {
      await mkdir(folder);
      return { name, folder };
    } catch (error) {
      if (error.code !== 'EEXIST') throw badRequest(describeDiskError(error), 422);
    }
  }
  throw badRequest(`В папке уже слишком много результатов «${baseName}».`);
}

/** Относительный путь результата → путь внутри папки. Выход за её пределы невозможен. */
export function resolveOutputPath(folder, relativePath) {
  const parts = String(relativePath ?? '').split(/[\\/]/);
  const unsafe = parts.some((part) => !part || part === '.' || part === '..' || /[<>:"|?*\u0000-\u001f]/.test(part));
  if (unsafe) throw badRequest('Некорректный относительный путь результата.');
  if (!ALLOWED_EXTENSIONS.has(path.extname(parts.at(-1)).toLowerCase())) {
    throw badRequest('Можно сохранять только DOCX, PDF и CSV.');
  }
  return path.join(folder, ...parts);
}

/** Ждёт, пока снова откроется пропавшая папка: сетевой диск или флешка могли отключиться ненадолго. */
async function waitForFolder(folder, waitMs, pollMs) {
  const deadline = Date.now() + waitMs;
  while (!(await isDirectory(folder))) {
    if (Date.now() >= deadline) return false;
    await wait(pollMs);
  }
  return true;
}

/** Если папка результата недоступна целиком, называет, что именно пропало. Иначе — ''. */
export async function describeMissingFolder(folder) {
  if (await isDirectory(folder)) return '';
  const root = path.parse(folder).root;
  if (!(await isDirectory(root))) {
    return `Диск или сетевая папка «${root}» перестали отвечать. Проверьте подключение или выберите папку на диске этого компьютера.`;
  }
  let available = path.dirname(folder);
  while (available !== root && !(await isDirectory(available))) available = path.dirname(available);
  return `Папка результата «${folder}» пропала во время работы; сейчас доступна только «${available}». Возможно, её переместила другая программа или отключилось облачное хранилище.`;
}

/**
 * Пишет файл, на каждой попытке пробуя следующий способ. Сработавший способ запоминается в memory:
 * следующие файлы этой папки начинают с него и не тратят время на заведомый отказ.
 */
export async function writeOutputFile(folder, relativePath, bytes, {
  attempts = 4, retryDelayMs = 300, folderWaitMs = FOLDER_WAIT_MS, folderPollMs = FOLDER_POLL_MS,
  methods = WRITE_METHODS, verify = verifyWritten, memory = { method: 0 }, explain = explainUnknownError,
} = {}) {
  const target = resolveOutputPath(folder, relativePath);
  const firstMethod = memory.method;
  for (let attempt = 1; ; attempt += 1) {
    const method = (firstMethod + attempt - 1) % methods.length;
    try {
      await mkdir(path.dirname(target), { recursive: true });
      await methods[method](target, bytes);
      await verify(target, bytes);
      memory.method = method;
      return target;
    } catch (error) {
      if (attempt < attempts && RETRYABLE_CODES.has(error.code)) {
        await wait(retryDelayMs * 3 ** (attempt - 1));
        // Саму папку результата mkdir создаст заново, а вот её родитель должен быть на месте.
        if (await waitForFolder(path.dirname(folder), folderWaitMs, folderPollMs)) continue;
      }
      const written = ['write', 'copyfile'].includes(error.syscall) ? await stat(target).catch(() => null) : null;
      const progress = written ? `Записалось ${Math.floor(written.size / 1024)} из ${Math.ceil(bytes.length / 1024)} КБ.` : '';
      await rm(target, { force: true }).catch(() => {});
      const details = await describeMissingFolder(folder)
        || await explain(error, error.syscall === 'mkdir' ? path.dirname(target) : target, bytes);
      throw badRequest([describeDiskError(error), progress, details].filter(Boolean).join(' '), 422);
    }
  }
}

const fingerprint = (bytes) => createHash('sha256').update(bytes).digest('hex');

const PROBE_FOLDER = 'проверка записи';
// Размер как у обычного PDF: крошечный файл принимают и диски, которые отказывают настоящим документам.
const PROBE_BYTES = 2 * 1024 * 1024;

/**
 * Пробная запись PDF во вложенную папку до начала обработки: если диск её не принимает, это
 * выясняется сразу, а не после конвертации всего пакета. Файл должна прочитать и другая программа.
 * При отказе созданная папка удаляется.
 */
export async function checkOutputFolder(folder, { findUnreadable = findUnreadableOutside, ...options } = {}) {
  try {
    const bytes = Buffer.concat([Buffer.from('%PDF-1.4\n'), randomBytes(PROBE_BYTES)]);
    const target = await writeOutputFile(folder, `${PROBE_FOLDER}/проверка.pdf`, bytes, options);
    const problem = (await findUnreadable([{ target, hash: fingerprint(bytes) }]))?.get(target);
    if (problem) throw badRequest(`Файлы из этой папки не откроются. Пробный файл записан, но ${problem}. Папка: ${folder}.`, 422);
  } catch (error) {
    await rm(folder, { recursive: true, force: true }).catch(() => {});
    throw error;
  }
  await rm(path.join(folder, PROBE_FOLDER), { recursive: true, force: true, maxRetries: 3 }).catch(() => {});
}

/**
 * Перечитывает записанные файлы сначала сама, затем отдельной программой Windows.
 * Возвращает проблемные; outside — удалась ли проверка другой программой.
 */
export async function findChangedFiles(folder, fingerprints, { findUnreadable = findUnreadableOutside } = {}) {
  const changed = [];
  const intact = [];
  for (const [relativePath, expected] of fingerprints) {
    try {
      const target = resolveOutputPath(folder, relativePath);
      if (fingerprint(await readFile(target)) === expected) intact.push({ path: relativePath, target, hash: expected });
      else changed.push({ path: relativePath, reason: 'содержимое изменилось после записи' });
    } catch (error) {
      changed.push({ path: relativePath, reason: `не читается (код ${error.code || 'без кода'})` });
    }
  }
  const problems = intact.length ? await findUnreadable(intact) : null;
  for (const { path: relativePath, target } of intact) {
    if (problems?.has(target)) changed.push({ path: relativePath, reason: problems.get(target) });
  }
  return { checked: fingerprints.size, changed, outside: Boolean(problems) };
}

/** Причину выясняет отдельный процесс: для одной папки и одного кода достаточно спросить один раз. */
function explainOnce() {
  const answers = new Map();
  return (error, target, bytes) => {
    if (!answers.has(error?.code)) answers.set(error?.code, explainUnknownError(error, target, bytes));
    return answers.get(error?.code);
  };
}

/**
 * Запись на диск разрешена только странице самого приложения, открытой на этом же компьютере.
 * Без проверки любой сайт, открытый в браузере, мог бы обратиться к локальному серверу.
 */
export function isTrustedLocalRequest(request) {
  if (!LOOPBACK_ADDRESSES.has(request.socket?.remoteAddress)) return false;
  const { host, origin } = request.headers;
  if (!host || !origin) return false;
  try {
    const page = new URL(origin);
    const hostname = page.hostname.replace(/^\[|\]$/g, '');
    const local = ['localhost', '127.0.0.1', '::1'].includes(hostname) || hostname.endsWith('.localhost');
    return local && page.host === host;
  } catch {
    return false;
  }
}

async function readJson(request) {
  const body = await readBody(request, 64 * 1024);
  try {
    return JSON.parse(body.toString('utf8'));
  } catch {
    throw badRequest('Некорректный запрос.');
  }
}

async function readBody(request, maxBytes) {
  const chunks = [];
  let size = 0;
  for await (const chunk of request) {
    size += chunk.length;
    if (size > maxBytes) throw badRequest('Файл слишком большой для записи.', 413);
    chunks.push(chunk);
  }
  return Buffer.concat(chunks);
}

function sendJson(response, status, body) {
  response.writeHead(status, { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store' });
  response.end(JSON.stringify(body));
}

/** API записи результатов. Возвращает true, если запрос обработан. */
export function createOutputFolderApi() {
  const folders = new Map();
  return async function handleOutputFolder(request, response, url) {
    if (!url.pathname.startsWith('/api/output/')) return false;
    try {
      if (request.method !== 'POST') throw badRequest('Метод API не найден.', 404);
      if (!isTrustedLocalRequest(request)) throw badRequest('Запись на диск доступна только при работе на этом же компьютере.', 403);

      if (url.pathname === '/api/output/browse') {
        sendJson(response, 200, await listFolders((await readJson(request))?.path));
        return true;
      }

      if (url.pathname === '/api/output/open') {
        const input = await readJson(request);
        const { name, folder } = await createOutputFolder(input?.parent, input?.source);
        const options = { explain: explainOnce(), memory: { method: 0 } };
        await checkOutputFolder(folder, options);
        const token = randomUUID();
        folders.set(token, { folder, options, fingerprints: new Map() });
        if (folders.size > MAX_OPEN_FOLDERS) folders.delete(folders.keys().next().value);
        sendJson(response, 200, { token, name, folder });
        return true;
      }

      if (['/api/output/file', '/api/output/verify'].includes(url.pathname)) {
        const output = folders.get(request.headers['x-output-token']);
        if (!output) throw badRequest('Приложение было перезапущено — начните обработку заново.', 410);
        if (url.pathname === '/api/output/verify') {
          sendJson(response, 200, await findChangedFiles(output.folder, output.fingerprints));
          return true;
        }
        const bytes = await readBody(request, MAX_FILE_BYTES);
        const attempts = url.searchParams.get('attempts') === '1' ? 1 : 4;
        const relativePath = url.searchParams.get('path');
        await writeOutputFile(output.folder, relativePath, bytes, { ...output.options, attempts });
        output.fingerprints.set(relativePath, fingerprint(bytes));
        sendJson(response, 200, { ok: true });
        return true;
      }
      throw badRequest('Метод API не найден.', 404);
    } catch (error) {
      if (!response.destroyed) sendJson(response, error.statusCode || 500, { error: error.message || 'Не удалось записать файл.' });
      return true;
    }
  };
}

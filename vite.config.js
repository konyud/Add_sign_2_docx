import { spawn } from 'node:child_process';
import JSZip from 'jszip';
import { mkdir, mkdtemp, readFile, rm, stat, writeFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { LIBREOFFICE_PDF_EXTENSIONS, PRESENTATION_EXTENSIONS, WORD_DOCX_CONVERSION_EXTENSIONS } from './src/formats.js';
import {
  MAX_PDF_BATCH_FILES,
  OFFICE_CONVERSION_TIMEOUT_MS,
  OFFICE_SINGLE_FILE_RETRY_TIMEOUT_MS,
} from './src/pdf-batch.js';
import { defineConfig } from 'vite';

const isWindows = process.platform === 'win32';
const unpackedResourceRoot = process.env.DOCX_SIGN_UNPACKED_ROOT;
const unblockOfficeFilesScriptPath = unpackedResourceRoot
  ? path.join(unpackedResourceRoot, 'Check-UnblockOfficeFiles.ps1')
  : fileURLToPath(new URL('./Check-UnblockOfficeFiles.ps1', import.meta.url));
const unblockOfficeExtensions = new Set(['.doc', '.docx', '.odt', '.ppt', '.pptx', '.odp']);
const libreOfficeCandidates = [
  process.env.LIBREOFFICE_PATH,
  process.env.SOFFICE_PATH,
  ...(isWindows
    ? [
        'soffice.com',
        'soffice.exe',
        'soffice',
        path.join(process.env.ProgramFiles || 'C:\\Program Files', 'LibreOffice', 'program', 'soffice.com'),
        path.join(process.env.ProgramFiles || 'C:\\Program Files', 'LibreOffice', 'program', 'soffice.exe'),
        path.join(process.env['ProgramFiles(x86)'] || 'C:\\Program Files (x86)', 'LibreOffice', 'program', 'soffice.com'),
        path.join(process.env['ProgramFiles(x86)'] || 'C:\\Program Files (x86)', 'LibreOffice', 'program', 'soffice.exe'),
        process.env.LOCALAPPDATA && path.join(process.env.LOCALAPPDATA, 'Programs', 'LibreOffice', 'program', 'soffice.com'),
        process.env.LOCALAPPDATA && path.join(process.env.LOCALAPPDATA, 'Programs', 'LibreOffice', 'program', 'soffice.exe'),
      ]
    : ['libreoffice', 'soffice']),
].filter(Boolean).map((candidate) => String(candidate).trim().replace(/^['"]|['"]$/g, ''));

const wordPdfBatchScript = String.raw`param([string]$InputDirectory, [string]$OutputDirectory)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$OutputEncoding = [Console]::OutputEncoding
$word = $null
$results = @{}
try {
  $word = New-Object -ComObject Word.Application
  $word.Visible = $false
  $word.DisplayAlerts = 0
  try { $word.AutomationSecurity = 3 } catch {}
  $documents = Get-ChildItem -LiteralPath $InputDirectory -Filter '*.docx' -File | Sort-Object Name
  foreach ($inputFile in $documents) {
    $document = $null
    $outputPath = Join-Path $OutputDirectory ($inputFile.BaseName + '.pdf')
    try {
      $document = $word.Documents.Open($inputFile.FullName, $false, $true, $false)
      [void]$document.ExportAsFixedFormat($outputPath, 17)
      if (Test-Path -LiteralPath $outputPath) {
        $results[$inputFile.BaseName] = @{ ok = $true }
      } else {
        throw 'Microsoft Word did not create a PDF file.'
      }
    } catch {
      $results[$inputFile.BaseName] = @{ ok = $false; error = [string]$_.Exception.Message }
    } finally {
      if ($null -ne $document) {
        try { [void]$document.Close(0) } catch {}
        try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($document) } catch {}
      }
    }
  }
} catch {
  [Console]::Error.WriteLine([string]$_.Exception.Message)
  exit 1
} finally {
  if ($null -ne $word) {
    try { [void]$word.Quit(0) } catch {}
    try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($word) } catch {}
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
  }
}
Write-Output (ConvertTo-Json -InputObject @{ files = $results } -Compress -Depth 5)
`;

function formatTimeoutDuration(timeoutMs) {
  const totalSeconds = Math.max(1, Math.ceil(timeoutMs / 1000));
  if (totalSeconds >= 60) return `${Math.ceil(totalSeconds / 60)} мин.`;
  return `${totalSeconds} сек.`;
}

function runProcess(command, args, timeoutMs = 10000, { signal } = {}) {
  return new Promise((resolve, reject) => {
    const child = spawn(command, args, { windowsHide: true, stdio: ['ignore', 'pipe', 'pipe'] });
    let settled = false;
    let stdout = '';
    let stderr = '';
    let terminationError = null;
    const finish = (error, result) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      signal?.removeEventListener('abort', onAbort);
      if (error) reject(error);
      else resolve(result);
    };
    const killChild = () => {
      try {
        child.kill('SIGKILL');
      } catch {
        // It may have already exited.
      }
    };
    const onAbort = () => {
      if (settled || terminationError) return;
      terminationError = signal?.reason instanceof Error
        ? signal.reason
        : Object.assign(new Error('Операция отменена.'), { name: 'AbortError' });
      killChild();
    };
    const timer = setTimeout(() => {
      if (settled || terminationError) return;
      terminationError = new Error(`Превышено время ожидания приложения Office (${formatTimeoutDuration(timeoutMs)}).`);
      killChild();
    }, timeoutMs);
    child.stdout.on('data', (chunk) => { stdout += chunk.toString(); });
    child.stderr.on('data', (chunk) => { stderr += chunk.toString(); });
    child.on('error', (error) => finish(error));
    child.on('close', (code) => {
      if (terminationError) {
        finish(terminationError);
      } else if (code === 0) {
        finish(null, { stdout, stderr });
      } else {
        finish(new Error((stderr || stdout || `Код завершения ${code}`).trim().slice(-1200)));
      }
    });
    if (signal?.aborted) onAbort();
    else signal?.addEventListener('abort', onAbort, { once: true });
  });
}

async function windowsRegistryCandidates() {
  if (!isWindows) return [];
  const registryKeys = [
    'HKLM\\SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths\\soffice.exe',
    'HKLM\\SOFTWARE\\WOW6432Node\\Microsoft\\Windows\\CurrentVersion\\App Paths\\soffice.exe',
    'HKCU\\SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths\\soffice.exe',
  ];
  const candidates = [];
  for (const key of registryKeys) {
    try {
      const { stdout } = await runProcess('reg.exe', ['query', key, '/ve'], 3000);
      const match = stdout.match(/REG_SZ\s+([^\r\n]+)/i);
      if (match?.[1]) candidates.push(match[1].trim().replace(/^['"]|['"]$/g, ''));
    } catch {
      // The key may not exist or may not be readable; try the remaining locations.
    }
  }
  return candidates;
}

let officeDetection;
async function findLibreOffice(refresh = false) {
  if (refresh || !officeDetection) {
    officeDetection = (async () => {
      const candidates = [...libreOfficeCandidates, ...(await windowsRegistryCandidates())];
      for (const candidate of [...new Set(candidates)]) {
        if (isWindows && path.isAbsolute(candidate)) {
          try {
            if ((await stat(candidate)).isFile()) return { available: true, executable: candidate };
          } catch {
            // Continue with PATH and registry candidates if this location is absent.
          }
        }
        try {
          await runProcess(candidate, ['--headless', '--version'], 15000);
          return { available: true, executable: candidate };
        } catch {
          // Try the next common executable name or path.
        }
      }
      return { available: false, executable: null };
    })();
  }
  const detection = officeDetection;
  const result = await detection;
  if (!result.available && officeDetection === detection) officeDetection = null;
  return result;
}

let wordDetection;
async function findMicrosoftWord(refresh = false) {
  if (!isWindows) return { available: false };
  if (refresh || !wordDetection) {
    wordDetection = (async () => {
      const script = "$ErrorActionPreference='Stop'; $word=$null; try { $word=New-Object -ComObject Word.Application; $word.Visible=$false; $word.DisplayAlerts=0; Write-Output 'WORD_AVAILABLE' } catch { [Console]::Error.WriteLine([string]$_.Exception.Message); exit 1 } finally { if($null -ne $word) { try { [void]$word.Quit(0) } catch {}; try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($word) } catch {} } }";
      try {
        const { stdout } = await runProcess('powershell.exe', [
          '-NoLogo', '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-Command', script,
        ], 30000);
        return { available: stdout.includes('WORD_AVAILABLE') };
      } catch {
        return { available: false };
      }
    })();
  }
  const detection = wordDetection;
  const result = await detection;
  if (!result.available && wordDetection === detection) wordDetection = null;
  return result;
}

function sendJson(response, status, body) {
  response.writeHead(status, {
    'content-type': 'application/json; charset=utf-8',
    'cache-control': 'no-store',
    'access-control-allow-origin': '*',
  });
  response.end(JSON.stringify(body));
}

async function readRequestBody(request, maxBytes = 150 * 1024 * 1024) {
  const chunks = [];
  let size = 0;
  for await (const chunk of request) {
    size += chunk.length;
    if (size > maxBytes) {
      const limitMb = Math.floor(maxBytes / 1024 / 1024);
      throw Object.assign(new Error(`Переданные данные превышают лимит ${limitMb} МБ.`), { statusCode: 413 });
    }
    chunks.push(chunk);
  }
  return Buffer.concat(chunks);
}

function cleanFilename(rawName) {
  const normalized = String(rawName || 'document.docx').replace(/\\/g, '/');
  const base = path.basename(normalized).replace(/[\u0000-\u001f]/g, '').trim();
  if (!base || base === '.' || base === '..') return 'document.docx';
  return base;
}

export function isSameOriginLocalRequest(request) {
  const origin = request.headers.origin;
  const host = request.headers.host;
  if (!origin || !host) return false;
  try {
    const parsed = new URL(origin);
    const hostname = parsed.hostname.toLowerCase().replace(/^\[|\]$/g, '');
    const isLoopback = ['localhost', '127.0.0.1', '::1'].includes(hostname) || hostname.endsWith('.localhost');
    return isLoopback && parsed.host.toLowerCase() === host.toLowerCase();
  } catch {
    return false;
  }
}

export function normalizeOfficeFileManifest(payload) {
  const rootName = typeof payload?.rootName === 'string' ? payload.rootName.trim() : '';
  if (!rootName || rootName.length > 255 || /[\\/:\u0000-\u001f]/.test(rootName) || rootName === '.' || rootName === '..') {
    throw new Error('Не удалось безопасно определить выбранную папку. Выберите её заново.');
  }
  if (!Array.isArray(payload?.files) || payload.files.length < 1 || payload.files.length > 20000) {
    throw new Error('Список файлов пуст или слишком велик для проверки.');
  }

  const seen = new Set();
  const files = [];
  for (const entry of payload.files) {
    const rawPath = typeof entry?.path === 'string' ? entry.path : '';
    const relativePath = rawPath.replace(/\\/g, '/');
    const parts = relativePath.split('/');
    if (!relativePath || relativePath.length > 4096 || relativePath.startsWith('/')
      || /^[a-z]:/i.test(relativePath)
      || parts.some((part) => !part || part === '.' || part === '..' || part.includes(':') || /[\u0000-\u001f]/.test(part))) {
      throw new Error('Список содержит некорректный путь к файлу.');
    }
    const extension = path.posix.extname(relativePath).toLowerCase();
    if (!unblockOfficeExtensions.has(extension)) throw new Error('Список содержит неподдерживаемый тип файла.');
    const size = Number(entry.size);
    const lastModified = Number(entry.lastModified);
    if (!Number.isSafeInteger(size) || size < 0) throw new Error('Список содержит некорректный размер файла.');
    if (!Number.isSafeInteger(lastModified) || lastModified < 0) throw new Error('Список содержит некорректную дату изменения файла.');
    const key = relativePath.toLocaleLowerCase('en-US');
    if (seen.has(key)) continue;
    seen.add(key);
    files.push({ path: relativePath, size, lastModified });
  }
  if (!files.length) throw new Error('Нет поддерживаемых файлов для проверки.');
  return { rootName, files };
}

async function convertBufferToDocx(buffer, filename, executable, { signal } = {}) {
  const filenameExtension = path.extname(filename);
  const extension = filenameExtension.toLowerCase();
  const sourceFormat = extension.slice(1).toUpperCase();
  if (!WORD_DOCX_CONVERSION_EXTENSIONS.includes(extension.slice(1))) {
    throw new Error('Для преобразования в DOCX поддерживаются форматы DOC и ODT.');
  }
  const directory = await mkdtemp(path.join(os.tmpdir(), 'docx-sign-word-source-'));
  const profileDir = path.join(directory, 'lo-profile');
  const inputPath = path.join(directory, filename);
  const outputBaseName = path.basename(filename).slice(0, -filenameExtension.length);
  const outputPath = path.join(directory, `${outputBaseName}.docx`);
  try {
    await writeFile(inputPath, buffer);
    const profileUrl = pathToFileURL(profileDir).href;
    await runProcess(executable, [
      '--headless',
      '--nologo',
      '--nodefault',
      '--nolockcheck',
      `-env:UserInstallation=${profileUrl}`,
      '--convert-to',
      'docx',
      '--outdir',
      directory,
      inputPath,
    ], OFFICE_CONVERSION_TIMEOUT_MS, { signal });
    const docx = await readFile(outputPath).catch(() => null);
    if (!docx || docx.length < 100) {
      throw new Error(`LibreOffice не создал DOCX из ${sourceFormat}. Проверьте, что файл не повреждён и не защищён паролем.`);
    }
    const packageZip = await JSZip.loadAsync(docx);
    if (!packageZip.file('word/document.xml')) {
      throw new Error('Преобразованный файл не содержит документа Word (word/document.xml).');
    }
    return docx;
  } finally {
    await rm(directory, { recursive: true, force: true }).catch(() => {});
  }
}

async function convertBufferToPdf(
  buffer,
  filename,
  executable,
  { signal, timeoutMs = OFFICE_CONVERSION_TIMEOUT_MS } = {},
) {
  const filenameExtension = path.extname(filename);
  const extension = filenameExtension.toLowerCase();
  if (!LIBREOFFICE_PDF_EXTENSIONS.includes(extension.slice(1))) {
    throw new Error('Поддерживаются только DOCX, ODT, ODP, PPTX и PPT.');
  }
  const directory = await mkdtemp(path.join(os.tmpdir(), 'docx-sign-export-'));
  const profileDir = path.join(directory, 'lo-profile');
  const inputPath = path.join(directory, filename);
  const outputBaseName = path.basename(filename).slice(0, -filenameExtension.length);
  const outputPath = path.join(directory, `${outputBaseName}.pdf`);
  try {
    await writeFile(inputPath, buffer);
    const profileUrl = pathToFileURL(profileDir).href;
    await runProcess(executable, [
      '--headless',
      '--nologo',
      '--nodefault',
      '--nolockcheck',
      `-env:UserInstallation=${profileUrl}`,
      '--convert-to',
      'pdf',
      '--outdir',
      directory,
      inputPath,
    ], timeoutMs, { signal });
    const pdf = await readFile(outputPath).catch(() => null);
    if (!pdf || pdf.length < 100) throw new Error('LibreOffice не создал PDF. Проверьте, что документ не повреждён и не защищён паролем.');
    return pdf;
  } finally {
    await rm(directory, { recursive: true, force: true }).catch(() => {});
  }
}

async function convertBufferToWordPdf(buffer, filename, { signal } = {}) {
  if (path.extname(filename).toLowerCase() !== '.docx') {
    throw new Error('Microsoft Word можно выбрать для PDF документов DOCX; ODT и презентации обрабатываются через LibreOffice.');
  }
  const [result] = await convertBatchBuffersToWordPdfs([
    { id: '0000', filename: '0000.docx', buffer },
  ], { signal });
  if (!result?.pdf) throw new Error(result?.error || 'Microsoft Word не создал PDF.');
  return result.pdf;
}

async function convertBatchBuffersToWordPdfs(inputs, { signal } = {}) {
  if (!inputs.length) return [];
  const directory = await mkdtemp(path.join(os.tmpdir(), 'docx-sign-word-pdf-'));
  const inputDirectory = path.join(directory, 'input');
  const outputDirectory = path.join(directory, 'output');
  const scriptPath = path.join(directory, 'convert-word-pdf.ps1');
  try {
    await Promise.all([mkdir(inputDirectory), mkdir(outputDirectory)]);
    for (const input of inputs) {
      if (path.extname(input.filename).toLowerCase() !== '.docx' || !/^\d{4}$/.test(input.id)) {
        throw new Error('Microsoft Word принимает только DOCX с корректным идентификатором пакета.');
      }
      await writeFile(path.join(inputDirectory, `${input.id}.docx`), input.buffer);
    }
    await writeFile(scriptPath, wordPdfBatchScript, 'utf8');
    const { stdout } = await runProcess('powershell.exe', [
      '-NoLogo', '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', scriptPath,
      '-InputDirectory', inputDirectory, '-OutputDirectory', outputDirectory,
    ], OFFICE_CONVERSION_TIMEOUT_MS, { signal });
    let manifest;
    try {
      manifest = JSON.parse(stdout.trim());
    } catch {
      throw new Error('Microsoft Word не вернул отчёт о создании PDF.');
    }
    const results = [];
    for (const input of inputs) {
      const record = manifest.files?.[input.id];
      const outputPath = path.join(outputDirectory, `${input.id}.pdf`);
      const pdf = record?.ok ? await readFile(outputPath).catch(() => null) : null;
      results.push(pdf && pdf.length >= 100
        ? { id: input.id, pdf, error: null }
        : { id: input.id, pdf: null, error: record?.error || 'Microsoft Word не создал PDF. Проверьте документ и установку Office.' });
    }
    return results;
  } finally {
    await rm(directory, { recursive: true, force: true }).catch(() => {});
  }
}

async function convertBatchBuffersToPdfsWithEngine(inputs, { engine, libreOffice }, { signal } = {}) {
  if (engine !== 'word') return convertBatchBuffersToPdfs(inputs, libreOffice.executable, { signal });
  const wordInputs = inputs.filter((input) => path.extname(input.filename).toLowerCase() === '.docx');
  const libreOfficeInputs = inputs.filter((input) => path.extname(input.filename).toLowerCase() !== '.docx');
  const resultsById = new Map();
  for (const result of await convertBatchBuffersToWordPdfs(wordInputs, { signal })) {
    resultsById.set(result.id, result);
  }
  if (libreOfficeInputs.length) {
    if (libreOffice.available) {
      for (const result of await convertBatchBuffersToPdfs(libreOfficeInputs, libreOffice.executable, { signal })) {
        resultsById.set(result.id, result);
      }
    } else {
      for (const input of libreOfficeInputs) {
        const extension = path.extname(input.filename).toLowerCase().slice(1);
        const isPresentation = PRESENTATION_EXTENSIONS.includes(extension);
        resultsById.set(input.id, {
          id: input.id,
          pdf: null,
          error: isPresentation
            ? 'Для PDF PowerPoint/Impress нужен LibreOffice; Microsoft Word используется только для документов Word.'
            : 'Для PDF ODT нужен LibreOffice; Microsoft Word обрабатывает DOCX.',
        });
      }
    }
  }
  return inputs.map((input) => resultsById.get(input.id) || {
    id: input.id,
    pdf: null,
    error: 'Для этого типа файла выбранный PDF-движок не поддерживается.',
  });
}

async function convertBatchBuffersToPdfs(inputs, executable, { signal } = {}) {
  if (!inputs.length) return [];
  const directory = await mkdtemp(path.join(os.tmpdir(), 'docx-sign-pdf-batch-'));
  const profileDir = path.join(directory, 'lo-profile');
  try {
    const staged = [];
    for (const input of inputs) {
      const extension = path.extname(input.filename).toLowerCase();
      if (!LIBREOFFICE_PDF_EXTENSIONS.includes(extension.slice(1)) || !/^\d{4}$/.test(input.id)) {
        throw new Error('Некорректный файл в PDF-пакете.');
      }
      const inputPath = path.join(directory, `${input.id}${extension}`);
      const outputPath = path.join(directory, `${input.id}.pdf`);
      await writeFile(inputPath, input.buffer);
      staged.push({ ...input, inputPath, outputPath });
    }

    const profileUrl = pathToFileURL(profileDir).href;
    const args = [
      '--headless',
      '--nologo',
      '--nodefault',
      '--nolockcheck',
      `-env:UserInstallation=${profileUrl}`,
      '--convert-to',
      'pdf',
      '--outdir',
      directory,
      ...staged.map((input) => input.inputPath),
    ];
    let conversionError = null;
    try {
      await runProcess(executable, args, OFFICE_CONVERSION_TIMEOUT_MS, { signal });
    } catch (error) {
      if (signal?.aborted) throw error;
      conversionError = error;
    }

    const retryTimeoutMs = /превышено время ожидания/i.test(conversionError?.message || '')
      ? OFFICE_SINGLE_FILE_RETRY_TIMEOUT_MS
      : OFFICE_CONVERSION_TIMEOUT_MS;
    const results = [];
    for (const input of staged) {
      let pdf = await readFile(input.outputPath).catch(() => null);
      let error = conversionError;
      if ((!pdf || pdf.length < 100) && !signal?.aborted) {
        try {
          pdf = await convertBufferToPdf(input.buffer, input.filename, executable, { signal, timeoutMs: retryTimeoutMs });
          error = null;
        } catch (retryError) {
          if (signal?.aborted) throw retryError;
          error = retryError;
        }
      }
      if (pdf && pdf.length >= 100) {
        results.push({ id: input.id, pdf, error: null });
      } else {
        results.push({
          id: input.id,
          pdf: null,
          error: error?.message || 'LibreOffice не создал PDF. Проверьте, что документ не повреждён и не защищён паролем.',
        });
      }
    }
    return results;
  } finally {
    await rm(directory, { recursive: true, force: true }).catch(() => {});
  }
}

export function localOfficeApi() {
  const handle = async (request, response, next) => {
    let url;
    try {
      url = new URL(request.url, 'http://localhost');
    } catch {
      next();
      return;
    }

    if (url.pathname === '/api/capabilities' && request.method === 'GET') {
      const refresh = url.searchParams.get('refresh') === '1';
      const [office, word] = await Promise.all([findLibreOffice(refresh), findMicrosoftWord(refresh)]);
      sendJson(response, 200, {
        pdfExport: office.available,
        docxConversion: office.available,
        pdfEngines: { libreoffice: office.available, word: word.available },
        markOfWebUnblock: isWindows,
        engine: office.available ? 'LibreOffice' : word.available ? 'Microsoft Word' : null,
        hint: office.available
          ? null
          : word.available
            ? 'LibreOffice не найден: Microsoft Word доступен для PDF документов, но DOC/ODT требуют конвертации, а PowerPoint/Impress PDF требуют LibreOffice.'
            : 'Microsoft Word и LibreOffice не найдены на компьютере, где запущено приложение. Установите один из них и нажмите «Проверить снова».',
      });
      return;
    }

    if (url.pathname === '/api/unblock-office-files' && request.method === 'POST') {
      if (!isWindows) {
        sendJson(response, 501, { error: 'Проверка отметки Zone.Identifier доступна только в локальном приложении для Windows.' });
        return;
      }
      if (!isSameOriginLocalRequest(request)) {
        sendJson(response, 403, { error: 'Запрос проверки должен прийти из локального приложения.' });
        return;
      }

      let body;
      let manifest;
      try {
        body = await readRequestBody(request, 8 * 1024 * 1024);
        manifest = normalizeOfficeFileManifest(JSON.parse(body.toString('utf8')));
      } catch (error) {
        if (response.destroyed) return;
        sendJson(response, error.statusCode || 400, { error: error.message || 'Некорректный список файлов.' });
        return;
      }

      let directory;
      try {
        directory = await mkdtemp(path.join(os.tmpdir(), 'docx-sign-unblock-'));
        const manifestPath = path.join(directory, 'selected-files.json');
        await writeFile(manifestPath, JSON.stringify(manifest), 'utf8');
        const { stdout } = await runProcess('powershell.exe', [
          '-NoLogo', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA', '-File',
          unblockOfficeFilesScriptPath, '-ManifestPath', manifestPath,
        ], 5 * 60 * 1000);
        if (response.destroyed) return;
        let result;
        try {
          result = JSON.parse(stdout.trim());
        } catch {
          throw new Error('Локальная проверка не вернула корректный результат.');
        }
        sendJson(response, 200, result);
      } catch (error) {
        if (!response.destroyed) sendJson(response, 500, { error: error.message || 'Не удалось запустить локальную проверку файлов.' });
      } finally {
        if (directory) await rm(directory, { recursive: true, force: true }).catch(() => {});
      }
      return;
    }

    if (url.pathname === '/api/convert-to-docx' && request.method === 'POST') {
      const office = await findLibreOffice();
      if (response.destroyed) return;
      if (!office.available) {
        sendJson(response, 503, { error: 'Для преобразования DOC и ODT в DOCX нужен LibreOffice. Установите его и запустите приложение локально.' });
        return;
      }
      const controller = new AbortController();
      const abortIfDisconnected = () => {
        if (!response.writableEnded && !controller.signal.aborted) {
          controller.abort(Object.assign(new Error('Клиент остановил обработку.'), { name: 'AbortError' }));
        }
      };
      response.on('close', abortIfDisconnected);
      request.on('aborted', abortIfDisconnected);
      let body;
      try {
        body = await readRequestBody(request);
      } catch (error) {
        if (response.destroyed) return;
        sendJson(response, 413, { error: error.message });
        return;
      }
      if (body.length === 0) {
        sendJson(response, 400, { error: 'Получен пустой файл DOC/ODT.' });
        return;
      }
      const filename = cleanFilename(url.searchParams.get('filename') || 'document.doc');
      try {
        const docx = await convertBufferToDocx(body, filename, office.executable, { signal: controller.signal });
        if (controller.signal.aborted || response.destroyed) return;
        response.writeHead(200, {
          'content-type': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
          'content-length': docx.length,
          'cache-control': 'no-store',
          'x-conversion-engine': 'LibreOffice',
          'access-control-allow-origin': '*',
        });
        response.end(docx);
      } catch (error) {
        if (controller.signal.aborted || response.destroyed) return;
        sendJson(response, 422, { error: error.message || 'Не удалось преобразовать DOC в DOCX.' });
      }
      return;
    }

    if (url.pathname === '/api/convert-to-pdf-batch' && request.method === 'POST') {
      const engine = url.searchParams.get('engine') === 'word' ? 'word' : 'libreoffice';
      let office = null;
      if (engine === 'libreoffice') {
        office = await findLibreOffice();
        if (response.destroyed) return;
        if (!office.available) {
          sendJson(response, 503, { error: 'LibreOffice не найден. Установите его на компьютер, где запущено приложение.' });
          return;
        }
      } else {
        const word = await findMicrosoftWord();
        if (response.destroyed) return;
        if (!word.available) {
          sendJson(response, 503, { error: 'Microsoft Word не найден. Установите его на компьютере, где запущено приложение.' });
          return;
        }
      }
      const controller = new AbortController();
      const abortIfDisconnected = () => {
        if (!response.writableEnded && !controller.signal.aborted) {
          controller.abort(Object.assign(new Error('Клиент остановил обработку.'), { name: 'AbortError' }));
        }
      };
      response.on('close', abortIfDisconnected);
      request.on('aborted', abortIfDisconnected);

      let body;
      try {
        body = await readRequestBody(request);
      } catch (error) {
        if (response.destroyed) return;
        sendJson(response, 413, { error: error.message });
        return;
      }
      if (body.length === 0) {
        sendJson(response, 400, { error: 'Получен пустой PDF-пакет.' });
        return;
      }

      try {
        const inputZip = await JSZip.loadAsync(body);
        const entries = Object.values(inputZip.files).filter((entry) => !entry.dir);
        if (entries.length < 1 || entries.length > MAX_PDF_BATCH_FILES) {
          throw Object.assign(new Error(`В одном PDF-пакете должно быть от 1 до ${MAX_PDF_BATCH_FILES} документов.`), { statusCode: 400 });
        }
        const parsedEntries = entries.map((entry) => {
          const match = entry.name.match(/^(\d{4})\.(docx|odt|odp|pptx|ppt)$/i);
          if (!match) throw Object.assign(new Error('Пакет содержит недопустимое имя файла.'), { statusCode: 400 });
          const size = entry._data?.uncompressedSize;
          if (!Number.isFinite(size) || size < 0) {
            throw Object.assign(new Error('Не удалось проверить размер файла в PDF-пакете.'), { statusCode: 400 });
          }
          return { entry, id: match[1], extension: match[2].toLowerCase(), size };
        });
        if (new Set(parsedEntries.map((entry) => entry.id)).size !== parsedEntries.length) {
          throw Object.assign(new Error('PDF-пакет содержит повторяющиеся идентификаторы.'), { statusCode: 400 });
        }
        const declaredSize = parsedEntries.reduce((total, entry) => total + entry.size, 0);
        if (declaredSize > 150 * 1024 * 1024) {
          throw Object.assign(new Error('Общий размер документов в PDF-пакете превышает 150 МБ.'), { statusCode: 413 });
        }

        const inputs = [];
        let extractedSize = 0;
        for (const { entry, id, extension } of parsedEntries) {
          const buffer = await entry.async('nodebuffer');
          extractedSize += buffer.length;
          if (extractedSize > 150 * 1024 * 1024) {
            throw Object.assign(new Error('Общий размер документов в PDF-пакете превышает 150 МБ.'), { statusCode: 413 });
          }
          inputs.push({ id, filename: `${id}.${extension}`, buffer });
        }

        if (engine === 'word' && inputs.some((input) => {
          const extension = path.extname(input.filename).toLowerCase().slice(1);
          return extension !== 'docx';
        })) {
          office = await findLibreOffice();
        }
        const converted = await convertBatchBuffersToPdfsWithEngine(
          inputs,
          { engine, libreOffice: office || { available: false, executable: null } },
          { signal: controller.signal },
        );
        if (controller.signal.aborted || response.destroyed) return;
        const outputZip = new JSZip();
        const manifest = { files: {} };
        for (const result of converted) {
          if (result.pdf) {
            outputZip.file(`${result.id}.pdf`, result.pdf, { binary: true, compression: 'STORE' });
            manifest.files[result.id] = { ok: true };
          } else {
            manifest.files[result.id] = { ok: false, error: result.error };
          }
        }
        outputZip.file('manifest.json', JSON.stringify(manifest));
        const output = await outputZip.generateAsync({ type: 'nodebuffer', compression: 'STORE' });
        if (controller.signal.aborted || response.destroyed) return;
        response.writeHead(200, {
          'content-type': 'application/zip',
          'content-length': output.length,
          'cache-control': 'no-store',
          'x-conversion-engine': engine === 'word' ? 'Microsoft Word; LibreOffice for ODT and presentations' : 'LibreOffice',
          'access-control-allow-origin': '*',
        });
        response.end(output);
      } catch (error) {
        if (controller.signal.aborted || response.destroyed) return;
        sendJson(response, error.statusCode || 422, { error: error.message || 'Не удалось создать PDF-пакет.' });
      }
      return;
    }

    if (url.pathname === '/api/convert-to-pdf' && request.method === 'POST') {
      const engine = url.searchParams.get('engine') === 'word' ? 'word' : 'libreoffice';
      let office = null;
      if (engine === 'word') {
        const word = await findMicrosoftWord();
        if (response.destroyed) return;
        if (!word.available) {
          sendJson(response, 503, { error: 'Microsoft Word не найден. Установите его на компьютере, где запущено приложение.' });
          return;
        }
      } else {
        office = await findLibreOffice();
        if (response.destroyed) return;
        if (!office.available) {
          sendJson(response, 503, { error: 'LibreOffice не найден. Установите его на компьютер, где запущено приложение.' });
          return;
        }
      }
      const controller = new AbortController();
      const abortIfDisconnected = () => {
        if (!response.writableEnded && !controller.signal.aborted) {
          controller.abort(Object.assign(new Error('Клиент остановил обработку.'), { name: 'AbortError' }));
        }
      };
      response.on('close', abortIfDisconnected);
      request.on('aborted', abortIfDisconnected);
      let body;
      try {
        body = await readRequestBody(request);
      } catch (error) {
        if (response.destroyed) return;
        sendJson(response, 413, { error: error.message });
        return;
      }
      if (body.length === 0) {
        sendJson(response, 400, { error: 'Получен пустой файл.' });
        return;
      }
      const filename = cleanFilename(url.searchParams.get('filename'));
      try {
        const pdf = engine === 'word'
          ? await convertBufferToWordPdf(body, filename, { signal: controller.signal })
          : await convertBufferToPdf(body, filename, office.executable, { signal: controller.signal });
        if (controller.signal.aborted || response.destroyed) return;
        response.writeHead(200, {
          'content-type': 'application/pdf',
          'content-length': pdf.length,
          'cache-control': 'no-store',
          'x-conversion-engine': engine === 'word' ? 'Microsoft Word' : 'LibreOffice',
          'access-control-allow-origin': '*',
        });
        response.end(pdf);
      } catch (error) {
        if (controller.signal.aborted || response.destroyed) return;
        sendJson(response, 422, { error: error.message || 'Не удалось создать PDF.' });
      }
      return;
    }

    if (url.pathname.startsWith('/api/')) {
      sendJson(response, 404, { error: 'Метод API не найден.' });
      return;
    }
    next();
  };

  return {
    name: 'local-libreoffice-pdf-api',
    configureServer(server) {
      server.middlewares.use((request, response, next) => { void handle(request, response, next); });
    },
    configurePreviewServer(server) {
      server.middlewares.use((request, response, next) => { void handle(request, response, next); });
    },
  };
}

export default defineConfig({
  plugins: [localOfficeApi()],
  server: {
    host: '0.0.0.0',
    allowedHosts: true,
  },
  preview: {
    host: '0.0.0.0',
    allowedHosts: true,
  },
  build: {
    target: 'es2022',
    sourcemap: false,
    rollupOptions: {
      output: {
        manualChunks: {
          pdfjs: ['pdfjs-dist'],
          docxPreview: ['docx-preview'],
        },
      },
    },
  },
});

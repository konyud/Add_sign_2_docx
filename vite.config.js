import { spawn } from 'node:child_process';
import JSZip from 'jszip';
import { mkdtemp, readFile, rm, stat, writeFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import { MAX_PDF_BATCH_FILES } from './src/pdf-batch.js';
import { defineConfig } from 'vite';

const isWindows = process.platform === 'win32';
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
      terminationError = new Error('Превышено время ожидания LibreOffice.');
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
    if (size > maxBytes) throw new Error('Файл слишком большой для преобразования (лимит 150 МБ).');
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

async function convertBufferToDocx(buffer, filename, executable, { signal } = {}) {
  const filenameExtension = path.extname(filename);
  const extension = filenameExtension.toLowerCase();
  if (extension !== '.doc') {
    throw new Error('Для преобразования в DOCX поддерживается только старый формат DOC.');
  }
  const directory = await mkdtemp(path.join(os.tmpdir(), 'docx-sign-legacy-doc-'));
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
    ], 120000, { signal });
    const docx = await readFile(outputPath).catch(() => null);
    if (!docx || docx.length < 100) {
      throw new Error('LibreOffice не создал DOCX. Проверьте, что файл DOC не повреждён и не защищён паролем.');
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

async function convertBufferToPdf(buffer, filename, executable, { signal } = {}) {
  const filenameExtension = path.extname(filename);
  const extension = filenameExtension.toLowerCase();
  if (!['.docx', '.pptx', '.ppt'].includes(extension)) {
    throw new Error('Поддерживаются только DOCX, PPTX и PPT.');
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
    ], 120000, { signal });
    const pdf = await readFile(outputPath).catch(() => null);
    if (!pdf || pdf.length < 100) throw new Error('LibreOffice не создал PDF. Проверьте, что документ не повреждён и не защищён паролем.');
    return pdf;
  } finally {
    await rm(directory, { recursive: true, force: true }).catch(() => {});
  }
}

async function convertBatchBuffersToPdfs(inputs, executable, { signal } = {}) {
  if (!inputs.length) return [];
  const directory = await mkdtemp(path.join(os.tmpdir(), 'docx-sign-pdf-batch-'));
  const profileDir = path.join(directory, 'lo-profile');
  try {
    const staged = [];
    for (const input of inputs) {
      const extension = path.extname(input.filename).toLowerCase();
      if (!['.docx', '.pptx', '.ppt'].includes(extension) || !/^\d{4}$/.test(input.id)) {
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
      await runProcess(executable, args, 120000, { signal });
    } catch (error) {
      if (signal?.aborted) throw error;
      conversionError = error;
    }

    const results = [];
    for (const input of staged) {
      let pdf = await readFile(input.outputPath).catch(() => null);
      let error = conversionError;
      if ((!pdf || pdf.length < 100) && !signal?.aborted && !/превышено время ожидания/i.test(conversionError?.message || '')) {
        try {
          pdf = await convertBufferToPdf(input.buffer, input.filename, executable, { signal });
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

function localOfficeApi() {
  const handle = async (request, response, next) => {
    let url;
    try {
      url = new URL(request.url, 'http://localhost');
    } catch {
      next();
      return;
    }

    if (url.pathname === '/api/capabilities' && request.method === 'GET') {
      const office = await findLibreOffice(url.searchParams.get('refresh') === '1');
      sendJson(response, 200, {
        pdfExport: office.available,
        docxConversion: office.available,
        engine: office.available ? 'LibreOffice' : null,
        hint: office.available ? null : 'LibreOffice не найден на компьютере, где запущено приложение. Проверьте стандартный путь установки, затем нажмите «Проверить снова».',
      });
      return;
    }

    if (url.pathname === '/api/convert-to-docx' && request.method === 'POST') {
      const office = await findLibreOffice();
      if (response.destroyed) return;
      if (!office.available) {
        sendJson(response, 503, { error: 'Для преобразования DOC нужен LibreOffice. Установите его и запустите приложение локально.' });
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
        sendJson(response, 400, { error: 'Получен пустой DOC-файл.' });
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
      const office = await findLibreOffice();
      if (response.destroyed) return;
      if (!office.available) {
        sendJson(response, 503, { error: 'LibreOffice не найден. Установите его на компьютер, где запущено приложение.' });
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
          const match = entry.name.match(/^(\d{4})\.(docx|pptx|ppt)$/i);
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

        const converted = await convertBatchBuffersToPdfs(inputs, office.executable, { signal: controller.signal });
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
          'x-conversion-engine': 'LibreOffice',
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
      const office = await findLibreOffice();
      if (response.destroyed) return;
      if (!office.available) {
        sendJson(response, 503, { error: 'LibreOffice не найден. Установите его на компьютер, где запущено приложение.' });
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
        sendJson(response, 400, { error: 'Получен пустой файл.' });
        return;
      }
      const filename = cleanFilename(url.searchParams.get('filename'));
      try {
        const pdf = await convertBufferToPdf(body, filename, office.executable, { signal: controller.signal });
        if (controller.signal.aborted || response.destroyed) return;
        response.writeHead(200, {
          'content-type': 'application/pdf',
          'content-length': pdf.length,
          'cache-control': 'no-store',
          'x-conversion-engine': 'LibreOffice',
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

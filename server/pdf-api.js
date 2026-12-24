import path from 'node:path';
import JSZip from 'jszip';
import { MAX_PDF_BATCH_FILES } from '../src/pdf-batch.js';
import { createLibreOfficeEngine } from './libreoffice.js';
import { createMsOfficeEngine } from './msoffice.js';
import { createOutputFolderApi, isTrustedLocalRequest } from './output-folder.js';
import { convertToPdfs, removeStaleTemp } from './pdf-convert.js';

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

/** Плагин Vite: локальный API конвертации в PDF и записи результатов. */
export function localOfficeApi({ engines = { libreoffice: createLibreOfficeEngine(), msoffice: createMsOfficeEngine() } } = {}) {
  const handleOutputFolder = createOutputFolderApi();

  /** Конвертер из запроса. Microsoft Office запускаем только для страницы самого приложения. */
  const pickEngine = async (request, response, url) => {
    const id = url.searchParams.get('engine') || 'libreoffice';
    const engine = Object.hasOwn(engines, id) ? engines[id] : null;
    if (!engine || (id === 'msoffice' && !isTrustedLocalRequest(request))) {
      sendJson(response, 400, { error: 'Этот конвертер доступен только при работе на этом же компьютере.' });
      return null;
    }
    const { word, powerPoint, hint } = await engine.detect();
    if (word || powerPoint) return engine;
    sendJson(response, 503, { error: hint || `${engine.name} не найден.` });
    return null;
  };

  const handle = async (request, response, next) => {
    let url;
    try {
      url = new URL(request.url, 'http://localhost');
    } catch {
      next();
      return;
    }

    if (await handleOutputFolder(request, response, url)) return;

    if (url.pathname === '/api/capabilities' && request.method === 'GET') {
      const refresh = url.searchParams.get('refresh') === '1';
      const found = await Promise.all(Object.entries(engines).map(async ([id, engine]) => [id, { name: engine.name, ...(await engine.detect(refresh)) }]));
      sendJson(response, 200, { engines: Object.fromEntries(found) });
      return;
    }

    if (url.pathname === '/api/convert-to-pdf-batch' && request.method === 'POST') {
      const engine = await pickEngine(request, response, url);
      if (!engine || response.destroyed) return;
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
          inputs.push({ id, extension: `.${extension}`, buffer });
        }

        const converted = await convertToPdfs(inputs, engine, { signal: controller.signal });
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
          'x-conversion-engine': engine.name,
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
      const engine = await pickEngine(request, response, url);
      if (!engine || response.destroyed) return;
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
        const [{ pdf, error }] = await convertToPdfs([{ id: '0000', extension: path.extname(filename).toLowerCase(), buffer: body }], engine, { signal: controller.signal });
        if (!pdf) throw new Error(error);
        if (controller.signal.aborted || response.destroyed) return;
        response.writeHead(200, {
          'content-type': 'application/pdf',
          'content-length': pdf.length,
          'cache-control': 'no-store',
          'x-conversion-engine': engine.name,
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
    name: 'local-office-pdf-api',
    configureServer(server) {
      void removeStaleTemp();
      server.middlewares.use((request, response, next) => { void handle(request, response, next); });
    },
    configurePreviewServer(server) {
      void removeStaleTemp();
      server.middlewares.use((request, response, next) => { void handle(request, response, next); });
    },
  };
}


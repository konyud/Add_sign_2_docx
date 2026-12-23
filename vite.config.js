import { spawn } from 'node:child_process';
import { mkdtemp, readFile, rm, stat, writeFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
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

function runProcess(command, args, timeoutMs = 10000) {
  return new Promise((resolve, reject) => {
    let settled = false;
    const child = spawn(command, args, { windowsHide: true, stdio: ['ignore', 'pipe', 'pipe'] });
    let stdout = '';
    let stderr = '';
    const timer = setTimeout(() => {
      if (settled) return;
      settled = true;
      child.kill('SIGKILL');
      reject(new Error('Превышено время ожидания LibreOffice.'));
    }, timeoutMs);
    child.stdout.on('data', (chunk) => { stdout += chunk.toString(); });
    child.stderr.on('data', (chunk) => { stderr += chunk.toString(); });
    child.on('error', (error) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      reject(error);
    });
    child.on('close', (code) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      if (code === 0) resolve({ stdout, stderr });
      else reject(new Error((stderr || stdout || `Код завершения ${code}`).trim().slice(-1200)));
    });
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

async function convertBufferToPdf(buffer, filename, executable) {
  const extension = path.extname(filename).toLowerCase();
  if (!['.docx', '.pptx', '.ppt'].includes(extension)) {
    throw new Error('Поддерживаются только DOCX, PPTX и PPT.');
  }
  const directory = await mkdtemp(path.join(os.tmpdir(), 'docx-sign-export-'));
  const profileDir = path.join(directory, 'lo-profile');
  const inputPath = path.join(directory, filename);
  const outputPath = path.join(directory, `${path.basename(filename, extension)}.pdf`);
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
    ], 120000);
    const pdf = await readFile(outputPath).catch(() => null);
    if (!pdf || pdf.length < 100) throw new Error('LibreOffice не создал PDF. Проверьте, что документ не повреждён и не защищён паролем.');
    return pdf;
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
        engine: office.available ? 'LibreOffice' : null,
        hint: office.available ? null : 'LibreOffice не найден на компьютере, где запущено приложение. Проверьте стандартный путь установки, затем нажмите «Проверить снова».',
      });
      return;
    }

    if (url.pathname === '/api/convert-to-pdf' && request.method === 'POST') {
      const office = await findLibreOffice();
      if (!office.available) {
        sendJson(response, 503, { error: 'LibreOffice не найден. Установите его на компьютер, где запущено приложение.' });
        return;
      }
      let body;
      try {
        body = await readRequestBody(request);
      } catch (error) {
        sendJson(response, 413, { error: error.message });
        return;
      }
      if (body.length === 0) {
        sendJson(response, 400, { error: 'Получен пустой файл.' });
        return;
      }
      const filename = cleanFilename(url.searchParams.get('filename'));
      try {
        const pdf = await convertBufferToPdf(body, filename, office.executable);
        response.writeHead(200, {
          'content-type': 'application/pdf',
          'content-length': pdf.length,
          'cache-control': 'no-store',
          'x-conversion-engine': 'LibreOffice',
          'access-control-allow-origin': '*',
        });
        response.end(pdf);
      } catch (error) {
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

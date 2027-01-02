import { app, BrowserWindow, dialog, ipcMain, session, shell } from 'electron';
import { randomUUID } from 'node:crypto';
import { existsSync, mkdirSync } from 'node:fs';
import { appendFile, mkdir, readFile, unlink } from 'node:fs/promises';
import path from 'node:path';
import {
  createOutputDirectoryRecord,
  readOutputFile,
  reserveOutputPath,
  writeOutputFile,
} from './output-directory.mjs';

const applicationId = 'com.konyud.addsign2docx';
let localServer = null;
let mainWindow = null;
let applicationUrl = '';
let closingServer = false;
let startupLogPath = '';
const smokeTest = process.env.DOCX_SIGN_SMOKE_TEST === '1';
const smokeLogPath = process.env.DOCX_SIGN_SMOKE_LOG || '';
const reservedDownloadPaths = new Set();
const outputDirectories = new Map();
let smokeDownloadExpectation = null;

function reserveDownloadPath(filename) {
  const rawName = path.basename(String(filename || 'Результат.zip'));
  const safeName = Array.from(rawName, (character) => {
    const codePoint = character.codePointAt(0);
    return codePoint < 32 || codePoint === 92 || '<>:"/|?*'.includes(character) ? '_' : character;
  }).join('').replace(/[. ]+$/g, '') || 'Результат.zip';
  const extension = path.extname(safeName);
  const baseName = extension ? safeName.slice(0, -extension.length) : safeName;
  const downloadDirectory = app.getPath('downloads');
  mkdirSync(downloadDirectory, { recursive: true });

  for (let index = 0; ; index += 1) {
    const candidateName = index === 0 ? safeName : `${baseName} (${index})${extension}`;
    const candidate = path.join(downloadDirectory, candidateName);
    const reservationKey = candidate.toLowerCase();
    if (!existsSync(candidate) && !reservedDownloadPaths.has(reservationKey)) {
      reservedDownloadPaths.add(reservationKey);
      return { path: candidate, reservationKey };
    }
  }
}

function configureElectronDownloads() {
  session.defaultSession.on('will-download', (_event, item, webContents) => {
    if (webContents !== mainWindow?.webContents) return;

    let reservation;
    try {
      reservation = reserveDownloadPath(item.getFilename());
      item.setSavePath(reservation.path);
      void writeStartupLog(`Application download saved to ${reservation.path}.`);
    } catch (error) {
      const expectedDownload = smokeDownloadExpectation;
      if (expectedDownload?.filename === item.getFilename()) {
        smokeDownloadExpectation = null;
        expectedDownload.fail(error);
      }
      void writeStartupLog(`Could not set the application download path: ${error?.stack || error?.message || String(error)}`);
      return;
    }
    item.once('done', (_event, state) => {
      reservedDownloadPaths.delete(reservation.reservationKey);
      const expectedDownload = smokeDownloadExpectation;
      if (expectedDownload?.filename !== item.getFilename()) return;
      smokeDownloadExpectation = null;
      if (state === 'completed') expectedDownload.complete(reservation.path);
      else expectedDownload.fail(new Error(`Smoke download finished with state: ${state}.`));
    });
  });
}

async function verifySmokeDownload(webContents) {
  const filename = `docx-sign-smoke-${process.pid}.txt`;
  const expectedContents = 'Electron download path smoke test';
  const expectedPath = path.join(app.getPath('downloads'), filename);
  let timeout;
  let observer;
  const downloadCompleted = new Promise((resolve, reject) => {
    observer = {
      filename,
      complete: (savedPath) => {
        clearTimeout(timeout);
        resolve(savedPath);
      },
      fail: (error) => {
        clearTimeout(timeout);
        reject(error);
      },
    };
    smokeDownloadExpectation = observer;
    timeout = setTimeout(() => {
      if (smokeDownloadExpectation === observer) smokeDownloadExpectation = null;
      reject(new Error('Electron did not finish the smoke download within 15 seconds.'));
    }, 15_000);
  });

  try {
    await webContents.executeJavaScript(`(() => {
      const blob = new Blob([${JSON.stringify(expectedContents)}], { type: 'text/plain' });
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = ${JSON.stringify(filename)};
      link.click();
      setTimeout(() => URL.revokeObjectURL(url), 1000);
      return true;
    })()`, true);
    const savedPath = await downloadCompleted;
    if (path.resolve(savedPath) !== path.resolve(expectedPath)) {
      throw new Error(`Electron saved the smoke download to an unexpected path: ${savedPath}`);
    }
    const savedContents = await readFile(savedPath, 'utf8');
    if (savedContents !== expectedContents) throw new Error('Electron smoke download contents did not match.');
    await unlink(savedPath);
    await writeStartupLog(`Smoke download was saved to and verified in the system Downloads folder: ${savedPath}.`);
  } finally {
    clearTimeout(timeout);
    if (smokeDownloadExpectation === observer) smokeDownloadExpectation = null;
    if (existsSync(expectedPath)) await unlink(expectedPath).catch(() => {});
  }
}

function getStartupLogDirectory() {
  if (smokeLogPath) return path.dirname(smokeLogPath);
  if (app.isReady()) return path.join(app.getPath('userData'), 'logs');
  if (process.env.APPDATA) return path.join(process.env.APPDATA, app.getName(), 'logs');
  return '';
}

async function writeStartupLog(message) {
  try {
    const logDirectory = getStartupLogDirectory();
    if (!logDirectory) return '';
    await mkdir(logDirectory, { recursive: true });
    startupLogPath = smokeLogPath || path.join(logDirectory, 'startup.log');
    const formattedMessage = String(message).replace(/\r?\n/g, '\n  ');
    await appendFile(startupLogPath, `${new Date().toISOString()} ${formattedMessage}\r\n`, 'utf8');
    return startupLogPath;
  } catch {
    return '';
  }
}

function getStartupLogPath() {
  if (startupLogPath) return startupLogPath;
  try {
    return path.join(app.getPath('userData'), 'logs', 'startup.log');
  } catch {
    return 'не удалось определить путь к журналу';
  }
}

function requireTrustedRenderer(event) {
  if (!mainWindow || mainWindow.isDestroyed() || event.sender !== mainWindow.webContents) {
    throw new Error('Запрос получен не из окна приложения.');
  }
}

function requireOutputDirectory(event, directoryId) {
  requireTrustedRenderer(event);
  const directory = outputDirectories.get(String(directoryId || ''));
  if (!directory) throw new Error('Папка сохранения больше не доступна. Выберите её снова.');
  return directory;
}

function asOutputBytes(bytes) {
  if (bytes instanceof ArrayBuffer) return new Uint8Array(bytes);
  if (ArrayBuffer.isView(bytes)) return new Uint8Array(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  throw new TypeError('Не получены данные файла для сохранения.');
}

ipcMain.handle('docx-sign:select-output-directory', async (event) => {
  requireTrustedRenderer(event);
  const options = {
    title: 'Выберите папку для сохранения результатов',
    properties: ['openDirectory', 'createDirectory'],
  };
  const selection = mainWindow
    ? await dialog.showOpenDialog(mainWindow, options)
    : await dialog.showOpenDialog(options);
  if (selection.canceled || !selection.filePaths?.[0]) return null;
  const directory = await createOutputDirectoryRecord(selection.filePaths[0]);
  const directoryId = randomUUID();
  outputDirectories.set(directoryId, directory);
  return {
    directoryId,
    path: directory.root,
    name: path.basename(directory.root) || directory.root,
  };
});

ipcMain.handle('docx-sign:reserve-output-path', async (event, directoryId, requestedPath, label) => {
  const directory = requireOutputDirectory(event, directoryId);
  return reserveOutputPath(directory, requestedPath, label || 'копия');
});

ipcMain.handle('docx-sign:write-output-file', async (event, directoryId, relativePath, bytes) => {
  const directory = requireOutputDirectory(event, directoryId);
  await writeOutputFile(directory, relativePath, asOutputBytes(bytes));
  return true;
});

ipcMain.handle('docx-sign:read-output-file', async (event, directoryId, relativePath) => {
  const directory = requireOutputDirectory(event, directoryId);
  return readOutputFile(directory, relativePath);
});

function withTimeout(promise, timeoutMs, message) {
  let timer;
  return Promise.race([
    promise,
    new Promise((_, reject) => {
      timer = setTimeout(() => reject(new Error(message)), timeoutMs);
    }),
  ]).finally(() => clearTimeout(timer));
}

app.setAppUserModelId(applicationId);
app.setName('Подпись — пакетная обработка документов');
const hasSingleInstanceLock = app.requestSingleInstanceLock();
if (!hasSingleInstanceLock) {
  if (smokeTest) app.exit(2);
  else app.quit();
} else {
  app.on('second-instance', () => {
    if (!mainWindow) return;
    if (mainWindow.isMinimized()) mainWindow.restore();
    if (!mainWindow.isVisible()) mainWindow.show();
    mainWindow.focus();
  });

  app.on('window-all-closed', () => app.quit());
  app.on('activate', () => {
    if (mainWindow && !mainWindow.isDestroyed()) mainWindow.show();
  });
  app.on('before-quit', (event) => {
    if (!localServer || closingServer) return;
    event.preventDefault();
    closingServer = true;
    void closeLocalServer().finally(() => app.quit());
  });

  void startApplication();
}

async function startApplication() {
  try {
    if (smokeTest || process.platform === 'win32') {
      await writeStartupLog(`Main process entry loaded. Smoke test mode: ${smokeTest}.`);
    }
    await writeStartupLog(`Single-instance lock acquired: ${hasSingleInstanceLock}.`);
    await writeStartupLog('Waiting for Electron to become ready.');
    await app.whenReady();
    await writeStartupLog('Electron is ready.');
    configureElectronDownloads();
    await writeStartupLog('Configured application downloads to the system Downloads folder.');
    await writeStartupLog('Starting the local application server.');
    applicationUrl = await withTimeout(
      startLocalServer(),
      30_000,
      'Локальный сервер приложения не запустился за 30 секунд.',
    );
    await writeStartupLog(`Local application server is listening at ${applicationUrl}.`);
    await createMainWindow();
    await writeStartupLog('Main window loaded.');

    if (smokeTest) {
      const uiState = await mainWindow.webContents.executeJavaScript(`({
        ready: window.__DOCX_SIGN_UI_READY__ === true,
        secureContext: window.isSecureContext,
        hasDirectoryPicker: typeof window.showDirectoryPicker === 'function',
        hasDesktopStorageApi: typeof window.docxSignDesktop?.selectOutputDirectory === 'function'
          && typeof window.docxSignDesktop?.writeOutputFile === 'function'
          && typeof window.docxSignDesktop?.getSelectedSourceFolderPath === 'function',
        isElectron: navigator.userAgent.includes('Electron/'),
        documentTitle: document.title,
        privacyMessage: document.getElementById('privacyMessage')?.textContent || '',
        outputDirectoryName: document.getElementById('outputDirectoryName')?.textContent || '',
        outputNote: document.getElementById('outputNote')?.textContent || '',
        downloadAgainLabel: document.getElementById('downloadAgainButton')?.textContent || '',
        helpNote: document.getElementById('helpDialogNote')?.textContent || '',
      })`);
      uiState.windowTitle = mainWindow.getTitle();
      await writeStartupLog(`Renderer startup checks: ${JSON.stringify(uiState)}.`);
      if (!uiState.ready) throw new Error('Интерфейс приложения не завершил инициализацию.');
      if (!uiState.secureContext || !uiState.hasDirectoryPicker || !uiState.hasDesktopStorageApi) {
        throw new Error('В окне Electron недоступен системный выбор и прямое сохранение в папку.');
      }
      if (!uiState.isElectron || !uiState.documentTitle.includes('© К.И. Юдин') || !uiState.windowTitle.includes('© К.И. Юдин')) {
        throw new Error('В заголовке окна Electron отсутствует авторская надпись.');
      }
      const browserOnlyCopyShown = uiState.outputDirectoryName.includes('загрузок браузера')
        || uiState.outputNote.includes('скачан браузером')
        || uiState.helpNote.includes('В браузере ZIP скачивается');
      if (browserOnlyCopyShown || !uiState.outputDirectoryName.includes('системная папка «Загрузки»')
        || !uiState.outputNote.includes('сохранён в системную папку «Загрузки»')
        || !uiState.downloadAgainLabel.includes('Сохранить')) {
        throw new Error('В настольном интерфейсе показан неверный способ сохранения ZIP.');
      }
      if (uiState.privacyMessage !== 'Локальная обработка') {
        throw new Error('В настольном интерфейсе показан неверный статус обработки.');
      }
      await verifySmokeDownload(mainWindow.webContents);
      await writeStartupLog('Packaged app smoke test passed.');
      app.exit(0);
    }
  } catch (error) {
    await writeStartupLog(`Startup failed: ${error?.stack || error?.message || String(error)}`);
    if (smokeTest) {
      console.error(error);
      app.exit(1);
    } else {
      await closeLocalServer();
      dialog.showErrorBox(
        'Не удалось запустить приложение',
        `${error?.message || 'Локальный сервер приложения не запустился. Перезапустите программу.'}\n\nЖурнал запуска: ${getStartupLogPath()}`,
      );
      app.exit(1);
    }
  }
}

async function startLocalServer() {
  const { preview } = await import('vite');
  const appRoot = app.getAppPath();
  if (app.isPackaged) {
    process.env.DOCX_SIGN_UNPACKED_ROOT = path.join(process.resourcesPath, 'app.asar.unpacked');
  }
  const { localOfficeApi } = await import('../vite.config.js');

  localServer = await preview({
    root: appRoot,
    configFile: false,
    plugins: [localOfficeApi()],
    logLevel: 'silent',
    preview: {
      host: '127.0.0.1',
      port: 0,
      strictPort: true,
      allowedHosts: ['127.0.0.1', 'localhost'],
      open: false,
    },
  });

  const address = localServer.httpServer.address();
  if (!address || typeof address === 'string') {
    throw new Error('Не удалось получить локальный адрес сервера.');
  }
  return `http://127.0.0.1:${address.port}`;
}

async function createMainWindow() {
  const appOrigin = new URL(applicationUrl).origin;
  mainWindow = new BrowserWindow({
    title: 'Подпись — пакетная обработка документов © К.И. Юдин',
    width: 1440,
    height: 940,
    minWidth: 960,
    minHeight: 640,
    show: false,
    autoHideMenuBar: true,
    backgroundColor: '#f4f7f7',
    webPreferences: {
      preload: path.join(app.getAppPath(), 'desktop', 'preload.cjs'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
      devTools: !app.isPackaged,
    },
  });

  mainWindow.webContents.setWindowOpenHandler(({ url }) => {
    void openExternalUrl(url);
    return { action: 'deny' };
  });
  mainWindow.webContents.on('will-navigate', (event, url) => {
    let target;
    try {
      target = new URL(url);
    } catch {
      event.preventDefault();
      return;
    }
    if (target.origin === appOrigin) return;
    event.preventDefault();
    void openExternalUrl(url);
  });
  mainWindow.on('ready-to-show', () => mainWindow?.show());
  mainWindow.on('closed', () => {
    mainWindow = null;
    outputDirectories.clear();
  });
  mainWindow.webContents.on('did-fail-load', (_event, errorCode, errorDescription, validatedURL, isMainFrame) => {
    if (isMainFrame && errorCode !== -3) {
      void writeStartupLog(`Main window failed to load (${errorCode}): ${errorDescription}; ${validatedURL}`);
    }
  });
  mainWindow.webContents.on('render-process-gone', (_event, details) => {
    void writeStartupLog(`Renderer process exited: ${JSON.stringify(details)}`);
  });
  mainWindow.show();
  await withTimeout(
    mainWindow.loadURL(applicationUrl),
    30_000,
    'Окно приложения не загрузилось за 30 секунд.',
  );
  if (mainWindow && !mainWindow.isDestroyed()) mainWindow.show();
}

async function openExternalUrl(url) {
  try {
    const parsed = new URL(url);
    if (['https:', 'http:'].includes(parsed.protocol)) await shell.openExternal(parsed.href);
  } catch {
    // Ignore unsupported or malformed external links.
  }
}

async function closeLocalServer() {
  const server = localServer;
  localServer = null;
  if (!server?.httpServer?.listening) return;
  await new Promise((resolve) => {
    server.httpServer.close(() => resolve());
    server.httpServer.closeAllConnections?.();
  });
}

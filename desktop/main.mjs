import { app, BrowserWindow, dialog, shell } from 'electron';
import { appendFile, mkdir } from 'node:fs/promises';
import path from 'node:path';

const applicationId = 'com.konyud.addsign2docx';
let localServer = null;
let mainWindow = null;
let applicationUrl = '';
let closingServer = false;
let startupLogPath = '';
const smokeTest = process.env.DOCX_SIGN_SMOKE_TEST === '1';
const smokeLogPath = process.env.DOCX_SIGN_SMOKE_LOG || '';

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

function withTimeout(promise, timeoutMs, message) {
  let timer;
  return Promise.race([
    promise,
    new Promise((_, reject) => {
      timer = setTimeout(() => reject(new Error(message)), timeoutMs);
    }),
  ]).finally(() => clearTimeout(timer));
}

if (smokeTest) {
  app.disableHardwareAcceleration();
  app.commandLine.appendSwitch('disable-gpu');
  app.commandLine.appendSwitch('no-sandbox');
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
      const uiReady = await mainWindow.webContents.executeJavaScript('window.__DOCX_SIGN_UI_READY__ === true');
      if (!uiReady) throw new Error('Интерфейс приложения не завершил инициализацию.');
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
    width: 1440,
    height: 940,
    minWidth: 960,
    minHeight: 640,
    show: false,
    autoHideMenuBar: true,
    backgroundColor: '#f4f7f7',
    webPreferences: {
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
  mainWindow.on('closed', () => { mainWindow = null; });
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

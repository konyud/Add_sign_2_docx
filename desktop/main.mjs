import { app, BrowserWindow, dialog, shell } from 'electron';
import path from 'node:path';
import { preview } from 'vite';

const applicationId = 'com.konyud.addsign2docx';
let localServer = null;
let mainWindow = null;
let applicationUrl = '';
let closingServer = false;

app.setAppUserModelId(applicationId);
app.setName('Подпись — пакетная обработка документов');

if (!app.requestSingleInstanceLock()) {
  app.quit();
} else {
  app.on('second-instance', () => {
    if (!mainWindow) return;
    if (mainWindow.isMinimized()) mainWindow.restore();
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

  await app.whenReady();
  try {
    applicationUrl = await startLocalServer();
    await createMainWindow();
  } catch (error) {
    await closeLocalServer();
    dialog.showErrorBox(
      'Не удалось запустить приложение',
      error?.message || 'Локальный сервер приложения не запустился. Перезапустите программу.',
    );
    app.exit(1);
  }
}

async function startLocalServer() {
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
  await mainWindow.loadURL(applicationUrl);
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

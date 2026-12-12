import path from 'node:path';
import { app, BrowserWindow } from 'electron';
import { IPC_CHANNELS } from '../shared/ipcChannels';
import { ConverterService } from './converterService';
import { registerIpcHandlers } from './ipcHandlers';
import { resolveIconPath } from './paths';
import { SettingsStore } from './settingsStore';

let mainWindow: BrowserWindow | null = null;
let converterService: ConverterService | null = null;

const gotLock = app.requestSingleInstanceLock();
if (!gotLock) {
  app.quit();
} else {
  app.on('second-instance', () => {
    if (mainWindow) {
      if (mainWindow.isMinimized()) mainWindow.restore();
      mainWindow.show();
      mainWindow.focus();
    }
  });
}

function createWindow(): BrowserWindow {
  const win = new BrowserWindow({
    width: 1120,
    height: 760,
    minWidth: 920,
    minHeight: 620,
    backgroundColor: '#FAF9F6',
    frame: false,
    title: 'PDF转Word工具',
    icon: resolveIconPath(process.platform === 'win32' ? 'icon.ico' : 'icon.png'),
    show: false,
    webPreferences: {
      preload: path.join(__dirname, '../preload/index.js'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  });

  win.webContents.on('preload-error', (_event, preloadPath, error) => {
    console.error('[pdf2word] preload-error:', preloadPath, error?.message || String(error));
  });

  win.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
  win.webContents.on('will-navigate', (event, url) => {
    const currentUrl = win.webContents.getURL();
    if (currentUrl && url !== currentUrl) {
      event.preventDefault();
    }
  });

  win.on('maximize', () => {
    if (!win.isDestroyed()) {
      win.webContents.send(IPC_CHANNELS.WINDOW_MAXIMIZED_CHANGED, true);
    }
  });

  win.on('unmaximize', () => {
    if (!win.isDestroyed()) {
      win.webContents.send(IPC_CHANNELS.WINDOW_MAXIMIZED_CHANGED, false);
    }
  });

  win.once('ready-to-show', () => {
    win.show();
  });

  const devUrl = process.env.VITE_DEV_SERVER_URL;
  if (devUrl) {
    void win.loadURL(devUrl);
  } else {
    void win.loadFile(path.join(__dirname, '../../dist/index.html'));
  }

  return win;
}

if (gotLock) {
  app.whenReady().then(() => {
    if (process.platform === 'win32') {
      app.setAppUserModelId('com.pdf2word.studio');
    }

    const settingsStore = new SettingsStore();
    converterService = new ConverterService((event) => {
      if (mainWindow && !mainWindow.isDestroyed()) {
        mainWindow.webContents.send(IPC_CHANNELS.CONVERT_EVENT, event);
      }
    });

    registerIpcHandlers({
      getMainWindow: () => mainWindow,
      settingsStore,
      converterService,
    });

    mainWindow = createWindow();
  });
}

app.on('before-quit', () => {
  converterService?.dispose();
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') {
    app.quit();
  }
});

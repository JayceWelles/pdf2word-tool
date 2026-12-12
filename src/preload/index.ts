import { contextBridge, ipcRenderer, webUtils } from 'electron';
import type { IPC_CHANNELS as SharedIpcChannels } from '../shared/ipcChannels';
import type {
  AppSettings,
  ConversionProgressEvent,
  ConversionStartRequest,
} from '../shared/types';
import type { Pdf2WordAPI } from '../shared/windowApi';

// 沙箱化 Preload（sandbox: true）仅允许 require('electron') 等内置模块，不可相对路径跨文件 require。
// 此处内联所有 IPC 通道常量，并通过 import type 在编译期强制与 shared/ipcChannels.ts 保持 100% 一致。
const IPC_CHANNELS: typeof SharedIpcChannels = {
  WINDOW_MINIMIZE: 'window:minimize',
  WINDOW_MAXIMIZE: 'window:maximize',
  WINDOW_CLOSE: 'window:close',
  WINDOW_IS_MAXIMIZED: 'window:is-maximized',
  WINDOW_MAXIMIZED_CHANGED: 'window:maximized-changed',

  DIALOG_SELECT_PDFS: 'dialog:select-pdfs',
  DIALOG_SELECT_OUTPUT_DIR: 'dialog:select-output-dir',
  FILES_INSPECT: 'files:inspect',

  ENGINE_GET_DIAGNOSTICS: 'engine:get-diagnostics',

  CONVERT_START: 'convert:start',
  CONVERT_CANCEL: 'convert:cancel',
  CONVERT_EVENT: 'convert:event',

  SHELL_OPEN_FILE: 'shell:open-file',
  SHELL_SHOW_IN_FOLDER: 'shell:show-in-folder',
  SHELL_OPEN_FOLDER: 'shell:open-folder',

  SETTINGS_GET: 'settings:get',
  SETTINGS_UPDATE: 'settings:update',
};

const api: Pdf2WordAPI = {
  minimizeWindow: () => ipcRenderer.invoke(IPC_CHANNELS.WINDOW_MINIMIZE),
  maximizeWindow: () => ipcRenderer.invoke(IPC_CHANNELS.WINDOW_MAXIMIZE),
  closeWindow: () => ipcRenderer.invoke(IPC_CHANNELS.WINDOW_CLOSE),
  isWindowMaximized: () => ipcRenderer.invoke(IPC_CHANNELS.WINDOW_IS_MAXIMIZED),
  onWindowMaximizedChanged: (cb: (maximized: boolean) => void) => {
    const listener = (_event: Electron.IpcRendererEvent, maximized: boolean) => cb(maximized);
    ipcRenderer.on(IPC_CHANNELS.WINDOW_MAXIMIZED_CHANGED, listener);
    return () => ipcRenderer.removeListener(IPC_CHANNELS.WINDOW_MAXIMIZED_CHANGED, listener);
  },

  getPathForFile: (file: File) => {
    try {
      return webUtils.getPathForFile(file);
    } catch {
      return '';
    }
  },
  selectPdfFiles: () => ipcRenderer.invoke(IPC_CHANNELS.DIALOG_SELECT_PDFS),
  selectOutputDir: (currentDir?: string) =>
    ipcRenderer.invoke(IPC_CHANNELS.DIALOG_SELECT_OUTPUT_DIR, currentDir),
  inspectFiles: (paths: string[]) => ipcRenderer.invoke(IPC_CHANNELS.FILES_INSPECT, paths),

  getEngineDiagnostics: () => ipcRenderer.invoke(IPC_CHANNELS.ENGINE_GET_DIAGNOSTICS),

  startConversion: (req: ConversionStartRequest) =>
    ipcRenderer.invoke(IPC_CHANNELS.CONVERT_START, req),
  cancelConversion: () => ipcRenderer.invoke(IPC_CHANNELS.CONVERT_CANCEL),
  onConversionEvent: (cb: (event: ConversionProgressEvent) => void) => {
    const listener = (_event: Electron.IpcRendererEvent, data: ConversionProgressEvent) => cb(data);
    ipcRenderer.on(IPC_CHANNELS.CONVERT_EVENT, listener);
    return () => ipcRenderer.removeListener(IPC_CHANNELS.CONVERT_EVENT, listener);
  },

  openOutputFile: (filePath: string) => ipcRenderer.invoke(IPC_CHANNELS.SHELL_OPEN_FILE, filePath),
  showInFolder: (filePath: string) => ipcRenderer.invoke(IPC_CHANNELS.SHELL_SHOW_IN_FOLDER, filePath),
  openFolder: (dirPath: string) => ipcRenderer.invoke(IPC_CHANNELS.SHELL_OPEN_FOLDER, dirPath),

  getSettings: () => ipcRenderer.invoke(IPC_CHANNELS.SETTINGS_GET),
  updateSettings: (patch: Partial<AppSettings>) =>
    ipcRenderer.invoke(IPC_CHANNELS.SETTINGS_UPDATE, patch),
};

contextBridge.exposeInMainWorld('pdf2wordAPI', api);

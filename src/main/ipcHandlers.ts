import fs from 'node:fs';
import path from 'node:path';
import { BrowserWindow, dialog, ipcMain, shell } from 'electron';
import { IPC_CHANNELS } from '../shared/ipcChannels';
import {
  AppSettings,
  ConversionStartRequest,
  InspectFilesResult,
  PdfFileInfo,
  SimpleResult,
} from '../shared/types';
import { ConverterService } from './converterService';
import { SettingsStore } from './settingsStore';

interface IpcDependencies {
  getMainWindow: () => BrowserWindow | null;
  settingsStore: SettingsStore;
  converterService: ConverterService;
}

function inspectPdfPaths(rawPaths: string[]): InspectFilesResult {
  const valid: PdfFileInfo[] = [];
  const rejected: Array<{ path: string; reason: string }> = [];
  const seen = new Set<string>();

  for (const raw of rawPaths) {
    if (typeof raw !== 'string' || !raw.trim()) continue;
    const resolved = path.resolve(raw.trim());
    const key = process.platform === 'win32' ? resolved.toLowerCase() : resolved;
    if (seen.has(key)) continue;
    seen.add(key);

    try {
      const stat = fs.statSync(resolved);
      if (!stat.isFile()) {
        rejected.push({ path: resolved, reason: '暂不支持直接拖入文件夹，请选择 PDF 文件' });
        continue;
      }
      if (path.extname(resolved).toLowerCase() !== '.pdf') {
        rejected.push({ path: resolved, reason: '仅支持 .pdf 格式文件' });
        continue;
      }
      if (stat.size === 0) {
        rejected.push({ path: resolved, reason: 'PDF 文件为空（0 字节）' });
        continue;
      }

      // Quick magic header check (%PDF-)
      const fd = fs.openSync(resolved, 'r');
      const header = Buffer.alloc(16);
      try {
        const bytesRead = fs.readSync(fd, header, 0, 16, 0);
        const headerStr = header.subarray(0, bytesRead).toString('latin1');
        if (!headerStr.includes('%PDF-')) {
          rejected.push({ path: resolved, reason: '文件头不符合 PDF 规范，可能已损坏或扩展名有误' });
          continue;
        }
      } finally {
        fs.closeSync(fd);
      }

      const name = path.basename(resolved);
      const stem = path.basename(resolved, path.extname(resolved));
      const parentDir = path.dirname(resolved);
      valid.push({
        path: resolved,
        name,
        stem,
        sizeBytes: stat.size,
        parentDir,
        defaultOutputDir: path.join(parentDir, 'PDF转Word输出'),
      });
    } catch (err) {
      rejected.push({
        path: resolved,
        reason: `无法读取文件：${(err as Error).message}`,
      });
    }
  }

  return { valid, rejected };
}

export function registerIpcHandlers(deps: IpcDependencies): void {
  const { getMainWindow, settingsStore, converterService } = deps;

  ipcMain.handle(IPC_CHANNELS.WINDOW_MINIMIZE, () => {
    getMainWindow()?.minimize();
  });

  ipcMain.handle(IPC_CHANNELS.WINDOW_MAXIMIZE, () => {
    const win = getMainWindow();
    if (!win) return;
    if (win.isMaximized()) {
      win.unmaximize();
    } else {
      win.maximize();
    }
  });

  ipcMain.handle(IPC_CHANNELS.WINDOW_CLOSE, () => {
    getMainWindow()?.close();
  });

  ipcMain.handle(IPC_CHANNELS.WINDOW_IS_MAXIMIZED, () => {
    return getMainWindow()?.isMaximized() ?? false;
  });

  ipcMain.handle(IPC_CHANNELS.DIALOG_SELECT_PDFS, async (): Promise<InspectFilesResult> => {
    const win = getMainWindow();
    const dialogOptions: Electron.OpenDialogOptions = {
      title: '选择要转换的 PDF 文件',
      properties: ['openFile', 'multiSelections'],
      filters: [{ name: 'PDF 文档', extensions: ['pdf'] }],
    };
    const result = win
      ? await dialog.showOpenDialog(win, dialogOptions)
      : await dialog.showOpenDialog(dialogOptions);
    if (result.canceled || result.filePaths.length === 0) {
      return { valid: [], rejected: [] };
    }
    return inspectPdfPaths(result.filePaths);
  });

  ipcMain.handle(
    IPC_CHANNELS.DIALOG_SELECT_OUTPUT_DIR,
    async (_event, currentDir?: string): Promise<string | null> => {
      const win = getMainWindow();
      const defaultPath =
        typeof currentDir === 'string' && currentDir.trim() && fs.existsSync(currentDir)
          ? currentDir
          : undefined;
      const dialogOptions: Electron.OpenDialogOptions = {
        title: '选择 Word 文档输出文件夹',
        defaultPath,
        properties: ['openDirectory', 'createDirectory'],
      };
      const result = win
        ? await dialog.showOpenDialog(win, dialogOptions)
        : await dialog.showOpenDialog(dialogOptions);
      if (result.canceled || result.filePaths.length === 0) {
        return null;
      }
      const chosen = path.resolve(result.filePaths[0]);
      settingsStore.update({ outputDir: chosen });
      return chosen;
    }
  );

  ipcMain.handle(IPC_CHANNELS.FILES_INSPECT, (_event, rawPaths: unknown): InspectFilesResult => {
    if (!Array.isArray(rawPaths)) {
      return { valid: [], rejected: [] };
    }
    const strings = rawPaths.filter((item): item is string => typeof item === 'string');
    return inspectPdfPaths(strings);
  });

  ipcMain.handle(IPC_CHANNELS.ENGINE_GET_DIAGNOSTICS, async () => {
    return converterService.getDiagnostics();
  });

  ipcMain.handle(
    IPC_CHANNELS.CONVERT_START,
    async (_event, req: ConversionStartRequest): Promise<SimpleResult> => {
      if (!req || typeof req !== 'object') {
        return { ok: false, error: '无效的转换请求参数' };
      }
      if (typeof req.outputDir === 'string' && req.outputDir.trim()) {
        settingsStore.update({ outputDir: path.resolve(req.outputDir), options: req.options });
      }
      return converterService.startBatch(req);
    }
  );

  ipcMain.handle(IPC_CHANNELS.CONVERT_CANCEL, async (): Promise<SimpleResult> => {
    return converterService.cancel();
  });

  ipcMain.handle(
    IPC_CHANNELS.SHELL_OPEN_FILE,
    async (_event, filePath: unknown): Promise<SimpleResult> => {
      if (typeof filePath !== 'string' || !filePath.trim()) {
        return { ok: false, error: '文件路径无效' };
      }
      const resolved = path.resolve(filePath);
      if (path.extname(resolved).toLowerCase() !== '.docx') {
        return { ok: false, error: '仅允许打开生成的 .docx Word 文档' };
      }
      if (!fs.existsSync(resolved)) {
        return { ok: false, error: '目标文件不存在或已被移动' };
      }
      const errMsg = await shell.openPath(resolved);
      return errMsg ? { ok: false, error: errMsg } : { ok: true };
    }
  );

  ipcMain.handle(
    IPC_CHANNELS.SHELL_SHOW_IN_FOLDER,
    async (_event, filePath: unknown): Promise<SimpleResult> => {
      if (typeof filePath !== 'string' || !filePath.trim()) {
        return { ok: false, error: '文件路径无效' };
      }
      const resolved = path.resolve(filePath);
      if (!fs.existsSync(resolved)) {
        return { ok: false, error: '目标文件不存在' };
      }
      shell.showItemInFolder(resolved);
      return { ok: true };
    }
  );

  ipcMain.handle(
    IPC_CHANNELS.SHELL_OPEN_FOLDER,
    async (_event, dirPath: unknown): Promise<SimpleResult> => {
      if (typeof dirPath !== 'string' || !dirPath.trim()) {
        return { ok: false, error: '文件夹路径无效' };
      }
      const resolved = path.resolve(dirPath);
      try {
        const stat = fs.statSync(resolved);
        if (!stat.isDirectory()) {
          return { ok: false, error: '目标路径不是文件夹' };
        }
      } catch {
        return { ok: false, error: '输出文件夹不存在' };
      }
      const errMsg = await shell.openPath(resolved);
      return errMsg ? { ok: false, error: errMsg } : { ok: true };
    }
  );

  ipcMain.handle(IPC_CHANNELS.SETTINGS_GET, () => {
    return settingsStore.get();
  });

  ipcMain.handle(IPC_CHANNELS.SETTINGS_UPDATE, (_event, patch: Partial<AppSettings>) => {
    if (!patch || typeof patch !== 'object') {
      return settingsStore.get();
    }
    return settingsStore.update(patch);
  });
}

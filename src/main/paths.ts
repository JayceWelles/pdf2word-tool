import fs from 'node:fs';
import path from 'node:path';
import { app } from 'electron';

export interface ResolvedRuntimePaths {
  engineScript: string;
  pythonExe: string;
  tesseractExe: string | null;
  tessdataDir: string | null;
  isBundledRuntime: boolean;
}

function firstExisting(candidates: string[]): string | null {
  for (const candidate of candidates) {
    if (candidate && fs.existsSync(candidate)) {
      return candidate;
    }
  }
  return null;
}

export function resolveIconPath(fileName: string): string {
  const candidates = app.isPackaged
    ? [
        path.join(process.resourcesPath, 'icons', fileName),
        path.join(process.resourcesPath, fileName),
      ]
    : [
        path.join(app.getAppPath(), 'resources', 'icons', fileName),
        path.join(process.cwd(), 'resources', 'icons', fileName),
      ];
  return firstExisting(candidates) ?? candidates[0];
}

export function resolveRuntimePaths(): ResolvedRuntimePaths {
  const baseResources = app.isPackaged ? process.resourcesPath : app.getAppPath();
  const runtimeRoot = app.isPackaged
    ? path.join(process.resourcesPath, 'runtime')
    : path.join(app.getAppPath(), 'resources', 'runtime');

  const engineCandidates = app.isPackaged
    ? [path.join(process.resourcesPath, 'engine', 'cli.py')]
    : [
        path.join(app.getAppPath(), 'engine', 'cli.py'),
        path.join(process.cwd(), 'engine', 'cli.py'),
      ];
  const engineScript = firstExisting(engineCandidates) ?? engineCandidates[0];

  const isWin = process.platform === 'win32';

  const pythonCandidates = isWin
    ? [
        path.join(runtimeRoot, 'python', 'python.exe'),
        path.join(baseResources, 'runtime', 'python', 'python.exe'),
        'python.exe',
        'python',
      ]
    : [
        path.join(app.getAppPath(), '.venv-dev', 'bin', 'python'),
        path.join(process.cwd(), '.venv-dev', 'bin', 'python'),
        '/usr/bin/python3',
        'python3',
      ];

  const bundledPython = isWin ? path.join(runtimeRoot, 'python', 'python.exe') : '';
  const pythonExe = firstExisting(pythonCandidates) ?? (isWin ? 'python' : 'python3');
  const isBundledRuntime = Boolean(bundledPython && pythonExe === bundledPython);

  const tesseractCandidates = isWin
    ? [
        path.join(runtimeRoot, 'tesseract', 'tesseract.exe'),
        path.join(baseResources, 'runtime', 'tesseract', 'tesseract.exe'),
        'C:\\Program Files\\Tesseract-OCR\\tesseract.exe',
      ]
    : ['/usr/bin/tesseract', '/usr/local/bin/tesseract'];

  const tesseractExe = firstExisting(tesseractCandidates);

  const tessdataCandidates = isWin
    ? [
        path.join(runtimeRoot, 'tessdata'),
        path.join(runtimeRoot, 'tesseract', 'tessdata'),
        'C:\\Program Files\\Tesseract-OCR\\tessdata',
      ]
    : [
        path.join(app.getAppPath(), '.build-cache', 'tessdata_best'),
        path.join(runtimeRoot, 'tessdata'),
        '/usr/share/tesseract-ocr/5/tessdata',
        '/usr/share/tesseract-ocr/4.00/tessdata',
      ];

  const tessdataDir = firstExisting(tessdataCandidates);

  return {
    engineScript,
    pythonExe,
    tesseractExe,
    tessdataDir,
    isBundledRuntime,
  };
}

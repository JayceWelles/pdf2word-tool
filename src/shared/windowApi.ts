import type {
  AppSettings,
  ConversionProgressEvent,
  ConversionStartRequest,
  EngineDiagnostics,
  InspectFilesResult,
  SimpleResult,
} from './types';

export interface Pdf2WordAPI {
  minimizeWindow: () => Promise<void>;
  maximizeWindow: () => Promise<void>;
  closeWindow: () => Promise<void>;
  isWindowMaximized: () => Promise<boolean>;
  onWindowMaximizedChanged: (cb: (maximized: boolean) => void) => () => void;

  getPathForFile: (file: File) => string;
  selectPdfFiles: () => Promise<InspectFilesResult>;
  selectOutputDir: (currentDir?: string) => Promise<string | null>;
  inspectFiles: (paths: string[]) => Promise<InspectFilesResult>;

  getEngineDiagnostics: () => Promise<EngineDiagnostics>;

  startConversion: (req: ConversionStartRequest) => Promise<SimpleResult>;
  cancelConversion: () => Promise<SimpleResult>;
  onConversionEvent: (cb: (event: ConversionProgressEvent) => void) => () => void;

  openOutputFile: (filePath: string) => Promise<SimpleResult>;
  showInFolder: (filePath: string) => Promise<SimpleResult>;
  openFolder: (dirPath: string) => Promise<SimpleResult>;

  getSettings: () => Promise<AppSettings>;
  updateSettings: (patch: Partial<AppSettings>) => Promise<AppSettings>;
}

declare global {
  interface Window {
    pdf2wordAPI?: Pdf2WordAPI;
  }
}

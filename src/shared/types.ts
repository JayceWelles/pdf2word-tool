export type ConversionMode = 'auto' | 'text' | 'ocr';

export type TaskStatus = 'pending' | 'running' | 'success' | 'error' | 'cancelled';

export interface ConversionOptions {
  mode: ConversionMode;
  ocrDpi: number;
  overwriteExisting: boolean;
  preserveImages: boolean;
  cleanCjkSpacing: boolean;
  mergeBrokenParagraphs: boolean;
}

export interface AppSettings {
  outputDir: string;
  options: ConversionOptions;
}

export interface PdfFileInfo {
  path: string;
  name: string;
  stem: string;
  sizeBytes: number;
  parentDir: string;
  defaultOutputDir: string;
}

export interface InspectFilesResult {
  valid: PdfFileInfo[];
  rejected: Array<{ path: string; reason: string }>;
}

export interface TaskStats {
  totalPages: number;
  textPages: number;
  ocrPages: number;
  tableCount: number;
  paragraphCount: number;
  imageCount: number;
  durationMs: number;
  engineSummary: string;
}

export interface ConversionTask {
  id: string;
  inputPath: string;
  fileName: string;
  fileStem: string;
  sizeBytes: number;
  status: TaskStatus;
  progress: number;
  currentPage: number;
  totalPages: number;
  stageText: string;
  outputPath?: string;
  error?: string;
  stats?: TaskStats;
}

export interface ConversionStartRequest {
  tasks: Array<{
    id: string;
    inputPath: string;
  }>;
  outputDir: string;
  options: ConversionOptions;
}

export interface ConversionProgressEvent {
  taskId: string;
  status: TaskStatus;
  progress: number;
  currentPage: number;
  totalPages: number;
  stageText: string;
  outputPath?: string;
  error?: string;
  stats?: TaskStats;
}

export interface EngineDiagnostics {
  ready: boolean;
  platform: string;
  appVersion: string;
  pythonAvailable: boolean;
  pythonVersion: string;
  pymupdfAvailable: boolean;
  pdf2docxAvailable: boolean;
  docxAvailable: boolean;
  opencvAvailable: boolean;
  tesseractAvailable: boolean;
  tesseractVersion: string;
  chineseOcrReady: boolean;
  tessdataDir: string;
  libreOfficeAvailable: boolean;
  offlineMode: boolean;
  errors: string[];
}

export interface SimpleResult {
  ok: boolean;
  error?: string;
}

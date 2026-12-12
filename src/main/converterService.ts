import { ChildProcess, execFile, spawn } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import readline from 'node:readline';
import { app } from 'electron';
import {
  ConversionOptions,
  ConversionProgressEvent,
  ConversionStartRequest,
  EngineDiagnostics,
  SimpleResult,
  TaskStats,
} from '../shared/types';
import { resolveRuntimePaths } from './paths';

interface ActiveJob {
  taskId: string;
  inputPath: string;
  outputPath: string;
}

export class ConverterService {
  private readonly emitEvent: (event: ConversionProgressEvent) => void;
  private running = false;
  private cancelRequested = false;
  private activeChild: ChildProcess | null = null;
  private pendingJobs: ActiveJob[] = [];

  constructor(emitEvent: (event: ConversionProgressEvent) => void) {
    this.emitEvent = emitEvent;
  }

  isRunning(): boolean {
    return this.running;
  }

  async getDiagnostics(): Promise<EngineDiagnostics> {
    const paths = resolveRuntimePaths();
    const base: EngineDiagnostics = {
      ready: false,
      platform: process.platform,
      appVersion: app.getVersion(),
      pythonAvailable: false,
      pythonVersion: '',
      pymupdfAvailable: false,
      pdf2docxAvailable: false,
      docxAvailable: false,
      opencvAvailable: false,
      tesseractAvailable: false,
      tesseractVersion: '',
      chineseOcrReady: false,
      tessdataDir: paths.tessdataDir ?? '',
      libreOfficeAvailable: false,
      offlineMode: true,
      errors: [],
    };

    if (!fs.existsSync(paths.engineScript)) {
      base.errors.push(`未找到转换引擎脚本：${paths.engineScript}`);
      return base;
    }

    const args = [paths.engineScript, 'diagnose'];
    if (paths.tesseractExe) {
      args.push('--tesseract', paths.tesseractExe);
    }
    if (paths.tessdataDir) {
      args.push('--tessdata', paths.tessdataDir);
    }

    const env = this.buildEngineEnv(paths.tesseractExe, paths.tessdataDir);

    return new Promise((resolve) => {
      execFile(
        paths.pythonExe,
        args,
        { env, timeout: 15000, maxBuffer: 4 * 1024 * 1024, windowsHide: true },
        (error, stdout, stderr) => {
          if (error) {
            base.errors.push(
              `Python 引擎自检失败（${paths.pythonExe}）：${error.message}${stderr ? ` | ${stderr.trim()}` : ''}`
            );
            resolve(base);
            return;
          }
          try {
            const parsed = JSON.parse(stdout.trim()) as Partial<EngineDiagnostics>;
            resolve({
              ...base,
              ...parsed,
              platform: process.platform,
              appVersion: app.getVersion(),
              offlineMode: true,
              errors: Array.isArray(parsed.errors) ? parsed.errors : [],
            });
          } catch (parseErr) {
            base.errors.push(`引擎自检返回格式异常：${String(parseErr)}`);
            resolve(base);
          }
        }
      );
    });
  }

  async startBatch(req: ConversionStartRequest): Promise<SimpleResult> {
    if (this.running) {
      return { ok: false, error: '当前已有转换任务正在进行，请等待完成或先取消。' };
    }
    if (!req || !Array.isArray(req.tasks) || req.tasks.length === 0) {
      return { ok: false, error: '转换列表为空，请先拖入或选择 PDF 文件。' };
    }
    if (!req.outputDir || typeof req.outputDir !== 'string') {
      return { ok: false, error: '请先选择有效的输出文件夹。' };
    }

    const resolvedOutputDir = path.resolve(req.outputDir);
    try {
      fs.mkdirSync(resolvedOutputDir, { recursive: true });
      const probeFile = path.join(
        resolvedOutputDir,
        `.pdf2word-write-probe-${process.pid}-${Date.now()}.tmp`
      );
      fs.writeFileSync(probeFile, '');
      fs.unlinkSync(probeFile);
    } catch (err) {
      return {
        ok: false,
        error: `输出文件夹不可写或无法创建：${resolvedOutputDir}（${(err as Error).message}）`,
      };
    }

    const jobs: ActiveJob[] = [];
    const reservedOutputs = new Set<string>();
    for (const item of req.tasks) {
      const inputPath = path.resolve(item.inputPath);
      if (!fs.existsSync(inputPath)) {
        this.emitEvent({
          taskId: item.id,
          status: 'error',
          progress: 0,
          currentPage: 0,
          totalPages: 0,
          stageText: '源文件不存在',
          error: `找不到输入文件：${inputPath}`,
        });
        continue;
      }
      const stem = path.basename(inputPath, path.extname(inputPath));
      const outputPath = this.resolveOutputPath(
        resolvedOutputDir,
        stem,
        Boolean(req.options.overwriteExisting),
        reservedOutputs
      );
      reservedOutputs.add(process.platform === 'win32' ? outputPath.toLowerCase() : outputPath);
      jobs.push({
        taskId: item.id,
        inputPath,
        outputPath,
      });
    }

    if (jobs.length === 0) {
      return { ok: false, error: '没有可转换的有效 PDF 文件。' };
    }

    this.running = true;
    this.cancelRequested = false;
    this.pendingJobs = [...jobs];

    void this.processQueue(req.options);
    return { ok: true };
  }

  cancel(): SimpleResult {
    if (!this.running) {
      return { ok: true };
    }
    this.cancelRequested = true;
    if (this.activeChild && !this.activeChild.killed) {
      this.terminateChild(this.activeChild);
    }
    return { ok: true };
  }

  dispose(): void {
    this.cancel();
  }

  private resolveOutputPath(
    outputDir: string,
    stem: string,
    overwrite: boolean,
    reserved: Set<string>
  ): string {
    const normalizeKey = (p: string) => (process.platform === 'win32' ? p.toLowerCase() : p);
    const baseTarget = path.join(outputDir, `${stem}.docx`);
    const baseTaken = reserved.has(normalizeKey(baseTarget));
    if (!baseTaken && (overwrite || !fs.existsSync(baseTarget))) {
      return baseTarget;
    }
    for (let index = 1; index <= 999; index += 1) {
      const candidate = path.join(outputDir, `${stem} (${index}).docx`);
      const candTaken = reserved.has(normalizeKey(candidate));
      if (!candTaken && (overwrite || !fs.existsSync(candidate))) {
        return candidate;
      }
    }
    return path.join(outputDir, `${stem}-${Date.now()}.docx`);
  }

  private async processQueue(options: ConversionOptions): Promise<void> {
    try {
      while (this.pendingJobs.length > 0) {
        const job = this.pendingJobs.shift()!;
        if (this.cancelRequested) {
          this.emitEvent({
            taskId: job.taskId,
            status: 'cancelled',
            progress: 0,
            currentPage: 0,
            totalPages: 0,
            stageText: '已取消',
          });
          continue;
        }
        await this.runSingleJob(job, options);
      }
    } finally {
      this.running = false;
      this.activeChild = null;
      this.pendingJobs = [];
      this.cancelRequested = false;
    }
  }

  private runSingleJob(job: ActiveJob, options: ConversionOptions): Promise<void> {
    return new Promise((resolve) => {
      const paths = resolveRuntimePaths();
      if (!fs.existsSync(paths.engineScript)) {
        this.emitEvent({
          taskId: job.taskId,
          status: 'error',
          progress: 0,
          currentPage: 0,
          totalPages: 0,
          stageText: '引擎缺失',
          error: `未找到转换引擎脚本：${paths.engineScript}`,
        });
        resolve();
        return;
      }

      const jobWorkDir = fs.mkdtempSync(path.join(os.tmpdir(), 'pdf2word_work_'));
      const cleanupWorkDir = () => {
        try {
          fs.rmSync(jobWorkDir, { recursive: true, force: true });
        } catch {
          // On Windows, child handle teardown after taskkill /F can lag briefly; retry once
          setTimeout(() => {
            try {
              fs.rmSync(jobWorkDir, { recursive: true, force: true });
            } catch {
              // ignore
            }
          }, 400);
        }
      };

      const args = [
        '-u',
        paths.engineScript,
        'convert',
        '--input',
        job.inputPath,
        '--output',
        job.outputPath,
        '--mode',
        options.mode,
        '--ocr-dpi',
        String(options.ocrDpi),
        '--work-dir',
        jobWorkDir,
      ];
      if (!options.preserveImages) {
        args.push('--no-images');
      }
      if (!options.cleanCjkSpacing) {
        args.push('--no-cjk-clean');
      }
      if (!options.mergeBrokenParagraphs) {
        args.push('--no-merge-paragraphs');
      }
      if (paths.tesseractExe) {
        args.push('--tesseract', paths.tesseractExe);
      }
      if (paths.tessdataDir) {
        args.push('--tessdata', paths.tessdataDir);
      }

      this.emitEvent({
        taskId: job.taskId,
        status: 'running',
        progress: 2,
        currentPage: 0,
        totalPages: 0,
        stageText: '正在解析 PDF 文档结构...',
      });

      const env = this.buildEngineEnv(paths.tesseractExe, paths.tessdataDir);
      const child = spawn(paths.pythonExe, args, {
        env,
        stdio: ['ignore', 'pipe', 'pipe'],
        windowsHide: true,
      });
      this.activeChild = child;

      let settled = false;
      let finalEmitted = false;
      const stderrLines: string[] = [];

      const rl = readline.createInterface({ input: child.stdout });
      rl.on('line', (line) => {
        const trimmed = line.trim();
        if (!trimmed) return;
        try {
          const msg = JSON.parse(trimmed) as {
            event?: string;
            percent?: number;
            currentPage?: number;
            totalPages?: number;
            stage?: string;
            outputPath?: string;
            error?: string;
            stats?: TaskStats;
          };
          if (msg.event === 'progress') {
            this.emitEvent({
              taskId: job.taskId,
              status: 'running',
              progress: Math.max(0, Math.min(99, Number(msg.percent ?? 0))),
              currentPage: Number(msg.currentPage ?? 0),
              totalPages: Number(msg.totalPages ?? 0),
              stageText: String(msg.stage ?? '正在转换...'),
            });
          } else if (msg.event === 'done') {
            finalEmitted = true;
            this.emitEvent({
              taskId: job.taskId,
              status: 'success',
              progress: 100,
              currentPage: Number(msg.stats?.totalPages ?? msg.totalPages ?? 0),
              totalPages: Number(msg.stats?.totalPages ?? msg.totalPages ?? 0),
              stageText: '转换完成',
              outputPath: msg.outputPath || job.outputPath,
              stats: msg.stats,
            });
          } else if (msg.event === 'error') {
            finalEmitted = true;
            this.emitEvent({
              taskId: job.taskId,
              status: 'error',
              progress: 0,
              currentPage: 0,
              totalPages: 0,
              stageText: '转换失败',
              error: String(msg.error ?? '未知转换错误'),
            });
          }
        } catch {
          // Ignore non-JSON stdout noise from underlying C libraries
        }
      });

      child.stderr.on('data', (chunk: Buffer) => {
        const text = chunk.toString('utf-8').trim();
        if (text) {
          stderrLines.push(text);
          if (stderrLines.length > 20) stderrLines.shift();
        }
      });

      const finish = (code: number | null, errObj?: Error) => {
        if (settled) return;
        settled = true;
        rl.close();
        if (this.activeChild === child) {
          this.activeChild = null;
        }
        cleanupWorkDir();
        if (!finalEmitted) {
          if (this.cancelRequested) {
            this.emitEvent({
              taskId: job.taskId,
              status: 'cancelled',
              progress: 0,
              currentPage: 0,
              totalPages: 0,
              stageText: '已取消',
            });
          } else if (errObj) {
            this.emitEvent({
              taskId: job.taskId,
              status: 'error',
              progress: 0,
              currentPage: 0,
              totalPages: 0,
              stageText: '引擎启动失败',
              error: errObj.message,
            });
          } else if (code !== 0) {
            const detail = stderrLines.join(' | ').slice(0, 600);
            this.emitEvent({
              taskId: job.taskId,
              status: 'error',
              progress: 0,
              currentPage: 0,
              totalPages: 0,
              stageText: '转换异常退出',
              error: detail || `转换进程异常退出（退出码 ${code ?? 'unknown'}）`,
            });
          } else if (fs.existsSync(job.outputPath)) {
            this.emitEvent({
              taskId: job.taskId,
              status: 'success',
              progress: 100,
              currentPage: 0,
              totalPages: 0,
              stageText: '转换完成',
              outputPath: job.outputPath,
            });
          } else {
            this.emitEvent({
              taskId: job.taskId,
              status: 'error',
              progress: 0,
              currentPage: 0,
              totalPages: 0,
              stageText: '未生成输出文件',
              error: '转换进程结束但未检测到输出 .docx 文件。',
            });
          }
        }
        resolve();
      };

      child.on('error', (err) => finish(null, err));
      child.on('close', (code) => finish(code));
    });
  }

  private terminateChild(child: ChildProcess): void {
    if (process.platform === 'win32' && child.pid) {
      try {
        execFile('taskkill', ['/PID', String(child.pid), '/T', '/F'], { windowsHide: true }, () => {});
        return;
      } catch {
        // fallback below
      }
    }
    try {
      child.kill('SIGTERM');
    } catch {
      // ignore
    }
  }

  private buildEngineEnv(tesseractExe: string | null, tessdataDir: string | null): NodeJS.ProcessEnv {
    const env: NodeJS.ProcessEnv = {
      ...process.env,
      PYTHONIOENCODING: 'utf-8',
      PYTHONUTF8: '1',
      OMP_THREAD_LIMIT: '4',
    };
    if (tessdataDir) {
      env.TESSDATA_PREFIX = tessdataDir;
    }
    if (tesseractExe) {
      const tessDir = path.dirname(tesseractExe);
      const sep = process.platform === 'win32' ? ';' : ':';
      env.PATH = `${tessDir}${sep}${env.PATH ?? ''}`;
    }
    return env;
  }
}

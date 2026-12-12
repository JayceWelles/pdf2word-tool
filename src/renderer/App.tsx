import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  FolderOpen,
  Play,
  Square,
  Trash2,
  AlertCircle,
  CheckCircle2,
  FolderCheck,
  RefreshCw,
} from 'lucide-react';
import type {
  ConversionMode,
  ConversionOptions,
  ConversionTask,
  EngineDiagnostics,
  PdfFileInfo,
} from '../shared/types';
import { TitleBar } from './components/TitleBar';
import { DropZone } from './components/DropZone';
import { TaskList } from './components/TaskList';
import { SettingsDrawer } from './components/SettingsDrawer';

const DEFAULT_OPTIONS: ConversionOptions = {
  mode: 'auto',
  ocrDpi: 300,
  overwriteExisting: false,
  preserveImages: true,
  cleanCjkSpacing: true,
  mergeBrokenParagraphs: true,
};

function makeTaskId(): string {
  return `task-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;
}

export default function App() {
  const api = window.pdf2wordAPI;
  const [tasks, setTasks] = useState<ConversionTask[]>([]);
  const [outputDir, setOutputDir] = useState<string>('');
  const [options, setOptions] = useState<ConversionOptions>(DEFAULT_OPTIONS);
  const [diagnostics, setDiagnostics] = useState<EngineDiagnostics | null>(null);
  const [diagLoading, setDiagLoading] = useState<boolean>(true);
  const [isMaximized, setIsMaximized] = useState<boolean>(false);
  const [isDragging, setIsDragging] = useState<boolean>(false);
  const [settingsOpen, setSettingsOpen] = useState<boolean>(false);
  const [activeBatchIds, setActiveBatchIds] = useState<Set<string>>(() => new Set());
  const dragCounterRef = useRef<number>(0);
  const [notice, setNotice] = useState<{ type: 'error' | 'info' | 'success'; text: string } | null>(
    null
  );

  const isRunning = useMemo(
    () => activeBatchIds.size > 0 || tasks.some((t) => t.status === 'running'),
    [activeBatchIds, tasks]
  );
  const completedCount = useMemo(() => tasks.filter((t) => t.status === 'success').length, [tasks]);
  const pendingOrRetryableCount = useMemo(
    () => tasks.filter((t) => t.status !== 'success' && t.status !== 'running').length,
    [tasks]
  );

  const loadDiagnostics = useCallback(async () => {
    if (!api) return;
    setDiagLoading(true);
    try {
      const diag = await api.getEngineDiagnostics();
      setDiagnostics(diag);
    } finally {
      setDiagLoading(false);
    }
  }, [api]);

  useEffect(() => {
    if (!api) return;
    void api.getSettings().then((saved) => {
      if (saved.outputDir) setOutputDir(saved.outputDir);
      if (saved.options) setOptions(saved.options);
    });
    void api.isWindowMaximized().then(setIsMaximized);
    void loadDiagnostics();

    const unsubMax = api.onWindowMaximizedChanged(setIsMaximized);
    const unsubProgress = api.onConversionEvent((evt) => {
      if (evt.status === 'success' || evt.status === 'error' || evt.status === 'cancelled') {
        setActiveBatchIds((prev) => {
          if (!prev.has(evt.taskId)) return prev;
          const next = new Set(prev);
          next.delete(evt.taskId);
          return next;
        });
      }
      setTasks((prev) =>
        prev.map((task) => {
          if (task.id !== evt.taskId) return task;
          return {
            ...task,
            status: evt.status,
            progress: evt.progress,
            currentPage: evt.currentPage,
            totalPages: evt.totalPages,
            stageText: evt.stageText,
            outputPath: evt.outputPath ?? task.outputPath,
            error: evt.error,
            stats: evt.stats ?? task.stats,
          };
        })
      );
    });

    const resetDrag = () => {
      dragCounterRef.current = 0;
      setIsDragging(false);
    };
    window.addEventListener('dragend', resetDrag);
    window.addEventListener('blur', resetDrag);

    return () => {
      unsubMax();
      unsubProgress();
      window.removeEventListener('dragend', resetDrag);
      window.removeEventListener('blur', resetDrag);
    };
  }, [api, loadDiagnostics]);

  const appendValidFiles = useCallback(
    (valid: PdfFileInfo[], rejected: Array<{ path: string; reason: string }>) => {
      if (rejected.length > 0) {
        const first = rejected[0];
        setNotice({
          type: 'error',
          text:
            rejected.length === 1
              ? `已忽略 1 个文件：${first.reason}`
              : `已忽略 ${rejected.length} 个不支持的文件（如：${first.reason}）`,
        });
      } else if (valid.length > 0) {
        setNotice(null);
      }

      if (valid.length === 0) return;

      setOutputDir((prev) => prev || valid[0].defaultOutputDir);

      setTasks((prev) => {
        const existingPaths = new Set(prev.map((t) => t.inputPath.toLowerCase()));
        const additions: ConversionTask[] = [];
        for (const f of valid) {
          if (existingPaths.has(f.path.toLowerCase())) continue;
          existingPaths.add(f.path.toLowerCase());
          additions.push({
            id: makeTaskId(),
            inputPath: f.path,
            fileName: f.name,
            fileStem: f.stem,
            sizeBytes: f.sizeBytes,
            status: 'pending',
            progress: 0,
            currentPage: 0,
            totalPages: 0,
            stageText: '等待转换',
          });
        }
        return [...prev, ...additions];
      });
    },
    []
  );

  const handleSelectFiles = useCallback(async () => {
    if (!api || isRunning) return;
    const res = await api.selectPdfFiles();
    appendValidFiles(res.valid, res.rejected);
  }, [api, isRunning, appendValidFiles]);

  const handleSelectOutputDir = useCallback(async () => {
    if (!api || isRunning) return;
    const dir = await api.selectOutputDir(outputDir);
    if (dir) {
      setOutputDir(dir);
      setNotice(null);
    }
  }, [api, isRunning, outputDir]);

  const handleDrop = useCallback(
    async (e: React.DragEvent<HTMLDivElement>) => {
      e.preventDefault();
      e.stopPropagation();
      dragCounterRef.current = 0;
      setIsDragging(false);
      if (!api || isRunning) return;

      const files = Array.from(e.dataTransfer.files || []);
      if (files.length === 0) return;
      const paths = files.map((f) => api.getPathForFile(f)).filter(Boolean);
      if (paths.length === 0) {
        setNotice({ type: 'error', text: '无法读取拖入文件路径，请点击“选择本地 PDF 文件”添加。' });
        return;
      }
      const res = await api.inspectFiles(paths);
      appendValidFiles(res.valid, res.rejected);
    },
    [api, isRunning, appendValidFiles]
  );

  const handleUpdateOptions = useCallback(
    (patch: Partial<ConversionOptions>) => {
      setOptions((prev) => {
        const next = { ...prev, ...patch };
        if (api) {
          void api.updateSettings({ options: next });
        }
        return next;
      });
    },
    [api]
  );

  const startTasks = useCallback(
    async (targetTasks: ConversionTask[]) => {
      if (!api || targetTasks.length === 0) return;
      const effectiveOutputDir = outputDir.trim();
      if (!effectiveOutputDir) {
        setNotice({ type: 'error', text: '请先选择输出文件夹，然后再开始转换。' });
        return;
      }

      setNotice(null);
      const targetIds = new Set(targetTasks.map((t) => t.id));
      setActiveBatchIds(new Set(targetIds));
      setTasks((prev) =>
        prev.map((t) =>
          targetIds.has(t.id)
            ? {
                ...t,
                status: 'pending',
                progress: 0,
                currentPage: 0,
                totalPages: 0,
                stageText: '队列等待中...',
                error: undefined,
              }
            : t
        )
      );

      const res = await api.startConversion({
        tasks: targetTasks.map((t) => ({ id: t.id, inputPath: t.inputPath })),
        outputDir: effectiveOutputDir,
        options,
      });

      if (!res.ok) {
        setActiveBatchIds(new Set());
        setNotice({ type: 'error', text: res.error || '无法启动转换任务' });
      }
    },
    [api, outputDir, options]
  );

  const handleStartBatch = useCallback(() => {
    const candidates = tasks.filter((t) => t.status !== 'success');
    const toRun = candidates.length > 0 ? candidates : tasks;
    void startTasks(toRun);
  }, [tasks, startTasks]);

  const handleRetryTask = useCallback(
    (id: string) => {
      const target = tasks.find((t) => t.id === id);
      if (target) {
        void startTasks([target]);
      }
    },
    [tasks, startTasks]
  );

  const handleCancel = useCallback(async () => {
    if (!api) return;
    await api.cancelConversion();
    setNotice({ type: 'info', text: '正在停止当前转换任务...' });
  }, [api]);

  const handleRemoveTask = useCallback((id: string) => {
    setTasks((prev) => prev.filter((t) => t.id !== id));
  }, []);

  const handleClearTasks = useCallback(() => {
    if (isRunning) return;
    setTasks([]);
    setNotice(null);
  }, [isRunning]);

  const handleOpenOutput = useCallback(
    async (filePath: string) => {
      if (!api) return;
      const res = await api.openOutputFile(filePath);
      if (!res.ok && res.error) {
        setNotice({ type: 'error', text: `无法打开文档：${res.error}` });
      }
    },
    [api]
  );

  const handleShowInFolder = useCallback(
    async (filePath: string) => {
      if (!api) return;
      const res = await api.showInFolder(filePath);
      if (!res.ok && res.error) {
        setNotice({ type: 'error', text: `无法定位文件：${res.error}` });
      }
    },
    [api]
  );

  const handleOpenOutputFolder = useCallback(async () => {
    if (!api || !outputDir) return;
    const res = await api.openFolder(outputDir);
    if (!res.ok && res.error) {
      setNotice({ type: 'error', text: `无法打开文件夹：${res.error}` });
    }
  }, [api, outputDir]);

  // 兜底界面：Preload 未注入时给出清晰诊断与重载入口
  if (!api) {
    const electronMatch = navigator.userAgent.match(/Electron\/([\d.]+)/);
    return (
      <div className="h-screen w-screen bg-paper-50 flex flex-col items-center justify-center p-8 text-center">
        <div className="max-w-md w-full bg-white rounded-2xl border border-paper-200 shadow-card p-6 space-y-4">
          <div className="w-12 h-12 rounded-xl bg-amber-50 text-amber-600 flex items-center justify-center mx-auto">
            <AlertCircle className="w-6 h-6" />
          </div>
          <h1 className="text-lg font-semibold text-ink-900">桌面桥接尚未就绪</h1>
          <p className="text-sm text-ink-500">
            {electronMatch
              ? '检测到 Electron 桌面环境，但安全预加载桥接未成功注入。请尝试重新加载窗口。'
              : '请通过已安装的「PDF转Word工具」桌面程序启动本应用，不要在普通浏览器中直接打开。'}
          </p>
          <div className="text-[11px] font-mono text-ink-500 bg-paper-100 rounded-lg px-3 py-2">
            window.pdf2wordAPI: 缺失 | 运行环境: {electronMatch ? `Electron ${electronMatch[1]}` : 'Web Browser'}
          </div>
          <button
            type="button"
            onClick={() => window.location.reload()}
            className="inline-flex items-center gap-2 px-4 py-2 rounded-xl bg-brand-600 hover:bg-brand-700 text-white text-sm font-medium"
          >
            <RefreshCw className="w-4 h-4" />
            重新加载窗口
          </button>
        </div>
      </div>
    );
  }

  return (
    <div
      className="h-screen w-screen flex flex-col bg-paper-50 relative"
      onDragEnter={(e) => {
        e.preventDefault();
        if (isRunning) return;
        dragCounterRef.current += 1;
        setIsDragging(true);
      }}
      onDragOver={(e) => {
        e.preventDefault();
      }}
      onDragLeave={(e) => {
        e.preventDefault();
        dragCounterRef.current = Math.max(0, dragCounterRef.current - 1);
        if (dragCounterRef.current === 0) {
          setIsDragging(false);
        }
      }}
      onDrop={(e) => void handleDrop(e)}
    >
      <TitleBar
        diagnostics={diagnostics}
        diagLoading={diagLoading}
        isMaximized={isMaximized}
        onOpenSettings={() => setSettingsOpen(true)}
        onMinimize={() => void api.minimizeWindow()}
        onMaximize={() => void api.maximizeWindow()}
        onClose={() => void api.closeWindow()}
      />

      <main className="flex-1 min-h-0 flex flex-col p-5 gap-4 max-w-[1160px] w-full mx-auto">
        {/* 输出目录与模式快捷栏 */}
        <section className="rounded-2xl bg-white border border-paper-200 shadow-soft p-3.5 flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2.5 min-w-0 flex-1">
            <span className="text-xs font-semibold text-ink-700 shrink-0">输出文件夹</span>
            <div
              className="flex-1 min-w-[200px] h-9 px-3 rounded-lg bg-paper-50 border border-paper-200 flex items-center text-xs text-ink-800 truncate font-mono"
              title={outputDir || '尚未选择输出文件夹'}
            >
              {outputDir || '请选择转换后 Word (.docx) 的保存位置（默认保存至专用「PDF转Word输出」子目录）'}
            </div>
            <button
              type="button"
              disabled={isRunning}
              onClick={() => void handleSelectOutputDir()}
              className="h-9 px-3.5 rounded-lg border border-paper-300 bg-white hover:bg-paper-50 text-xs font-medium text-ink-800 inline-flex items-center gap-1.5 shrink-0 disabled:opacity-50 transition-colors"
            >
              <FolderOpen className="w-3.5 h-3.5 text-brand-600" />
              选择文件夹
            </button>
            {outputDir && (
              <button
                type="button"
                onClick={() => void handleOpenOutputFolder()}
                className="h-9 px-3 rounded-lg bg-paper-100 hover:bg-paper-200/80 text-xs font-medium text-ink-700 inline-flex items-center gap-1.5 shrink-0 transition-colors"
                title="在资源管理器中打开输出文件夹"
              >
                <FolderCheck className="w-3.5 h-3.5" />
                打开目录
              </button>
            )}
          </div>

          <div className="flex items-center gap-1.5 bg-paper-100 p-1 rounded-xl shrink-0">
            {(
              [
                { id: 'auto', label: '智能识别' },
                { id: 'text', label: '文字高保真' },
                { id: 'ocr', label: '扫描件 OCR' },
              ] as Array<{ id: ConversionMode; label: string }>
            ).map((m) => (
              <button
                key={m.id}
                type="button"
                disabled={isRunning}
                onClick={() => handleUpdateOptions({ mode: m.id })}
                className={`px-3 py-1.5 rounded-lg text-xs font-medium transition-all ${
                  options.mode === m.id
                    ? 'bg-white text-brand-700 shadow-sm'
                    : 'text-ink-600 hover:text-ink-900'
                }`}
              >
                {m.label}
              </button>
            ))}
          </div>
        </section>

        {notice && (
          <div
            className={`rounded-xl px-4 py-2.5 text-xs flex items-center justify-between border ${
              notice.type === 'error'
                ? 'bg-red-50 border-red-200 text-red-700'
                : notice.type === 'success'
                  ? 'bg-emerald-50 border-emerald-200 text-emerald-700'
                  : 'bg-brand-50 border-brand-200 text-brand-700'
            }`}
          >
            <div className="flex items-center gap-2">
              {notice.type === 'error' ? (
                <AlertCircle className="w-4 h-4 shrink-0" />
              ) : (
                <CheckCircle2 className="w-4 h-4 shrink-0" />
              )}
              <span>{notice.text}</span>
            </div>
            <button
              type="button"
              onClick={() => setNotice(null)}
              className="text-current opacity-60 hover:opacity-100 ml-3"
            >
              关闭
            </button>
          </div>
        )}

        {/* 主内容区：拖拽区 + 批量任务列表 */}
        <DropZone
          compact={tasks.length > 0}
          isDragging={isDragging}
          disabled={isRunning}
          onSelectFiles={() => void handleSelectFiles()}
        />

        {tasks.length > 0 && (
          <TaskList
            tasks={tasks}
            isRunning={isRunning}
            onRemoveTask={handleRemoveTask}
            onRetryTask={handleRetryTask}
            onOpenOutput={(p) => void handleOpenOutput(p)}
            onShowInFolder={(p) => void handleShowInFolder(p)}
          />
        )}

        {/* 底部批量操作栏 */}
        <footer className="shrink-0 rounded-2xl bg-white border border-paper-200 shadow-soft px-4 py-3 flex items-center justify-between gap-4">
          <div className="text-xs text-ink-500 flex items-center gap-3">
            <span>
              队列共 <strong className="text-ink-900">{tasks.length}</strong> 个 PDF
            </span>
            {tasks.length > 0 && (
              <>
                <span className="text-paper-300">|</span>
                <span>
                  已完成 <strong className="text-emerald-700">{completedCount}</strong> /{' '}
                  {tasks.length}
                </span>
              </>
            )}
            <span className="hidden sm:inline text-paper-300">|</span>
            <span className="hidden sm:inline text-ink-400">
              {options.overwriteExisting
                ? '同名 .docx 将直接覆盖（可在设置中关闭）'
                : '与原 PDF 同名（.docx），若已存在则自动编号保护原文件'}
            </span>
          </div>

          <div className="flex items-center gap-2.5">
            {tasks.length > 0 && !isRunning && (
              <button
                type="button"
                onClick={handleClearTasks}
                className="h-10 px-3.5 rounded-xl border border-paper-300 bg-white hover:bg-paper-50 text-xs font-medium text-ink-700 inline-flex items-center gap-1.5 transition-colors"
              >
                <Trash2 className="w-3.5 h-3.5" />
                清空列表
              </button>
            )}

            {isRunning ? (
              <button
                type="button"
                onClick={() => void handleCancel()}
                className="h-10 px-5 rounded-xl bg-red-600 hover:bg-red-700 text-white text-sm font-medium inline-flex items-center gap-2 shadow-sm transition-colors"
              >
                <Square className="w-3.5 h-3.5 fill-current" />
                停止转换
              </button>
            ) : (
              <button
                type="button"
                disabled={tasks.length === 0 || !outputDir.trim()}
                onClick={handleStartBatch}
                className="h-10 px-6 rounded-xl bg-brand-600 hover:bg-brand-700 disabled:bg-paper-300 disabled:cursor-not-allowed text-white text-sm font-medium inline-flex items-center gap-2 shadow-sm transition-colors"
              >
                <Play className="w-4 h-4 fill-current" />
                {pendingOrRetryableCount > 0 && completedCount > 0
                  ? `继续转换剩余 ${pendingOrRetryableCount} 个`
                  : completedCount > 0 && completedCount === tasks.length
                    ? '重新全部转换'
                    : '开始批量转换'}
              </button>
            )}
          </div>
        </footer>
      </main>

      {isDragging && (
        <div className="pointer-events-none fixed inset-3 z-40 rounded-2xl border-2 border-dashed border-brand-500 bg-brand-50/75 backdrop-blur-[2px] flex flex-col items-center justify-center">
          <div className="px-6 py-4 rounded-2xl bg-white shadow-xl border border-brand-200 text-center">
            <div className="text-base font-semibold text-brand-700">松开鼠标即可添加 PDF 文件</div>
            <div className="text-xs text-ink-500 mt-1">支持一次拖入多个 PDF 文档进行批量转换</div>
          </div>
        </div>
      )}

      <SettingsDrawer
        open={settingsOpen}
        options={options}
        diagnostics={diagnostics}
        diagLoading={diagLoading}
        onClose={() => setSettingsOpen(false)}
        onChangeOptions={handleUpdateOptions}
        onRefreshDiagnostics={() => void loadDiagnostics()}
      />
    </div>
  );
}

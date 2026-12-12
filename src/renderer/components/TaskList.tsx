import React from 'react';
import {
  FileText,
  CheckCircle2,
  XCircle,
  Loader2,
  Clock,
  Ban,
  FolderOpen,
  ExternalLink,
  Trash2,
  RotateCcw,
} from 'lucide-react';
import type { ConversionTask } from '../../shared/types';

interface TaskListProps {
  tasks: ConversionTask[];
  isRunning: boolean;
  onRemoveTask: (id: string) => void;
  onRetryTask: (id: string) => void;
  onOpenOutput: (filePath: string) => void;
  onShowInFolder: (filePath: string) => void;
}

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function formatDuration(ms: number): string {
  if (ms < 1000) return `${ms} ms`;
  return `${(ms / 1000).toFixed(1)} 秒`;
}

export const TaskList: React.FC<TaskListProps> = ({
  tasks,
  isRunning,
  onRemoveTask,
  onRetryTask,
  onOpenOutput,
  onShowInFolder,
}) => {
  return (
    <div className="flex-1 overflow-y-auto space-y-2.5 pr-1">
      {tasks.map((task) => {
        const isTaskRunning = task.status === 'running';
        const isDone = task.status === 'success';
        const isError = task.status === 'error';
        const isCancelled = task.status === 'cancelled';

        return (
          <div
            key={task.id}
            className={`rounded-xl bg-white border p-3.5 transition-all shadow-sm ${
              isTaskRunning
                ? 'border-brand-500/60 ring-2 ring-brand-100'
                : isError
                  ? 'border-red-200 bg-red-50/20'
                  : isDone
                    ? 'border-emerald-200/90'
                    : 'border-paper-200'
            }`}
          >
            <div className="flex items-start justify-between gap-3">
              <div className="flex items-start gap-3 min-w-0 flex-1">
                <div
                  className={`w-10 h-10 rounded-xl shrink-0 flex items-center justify-center mt-0.5 ${
                    isDone
                      ? 'bg-emerald-50 text-emerald-600'
                      : isError
                        ? 'bg-red-50 text-red-600'
                        : isTaskRunning
                          ? 'bg-brand-50 text-brand-600'
                          : 'bg-paper-100 text-ink-500'
                  }`}
                >
                  {isTaskRunning ? (
                    <Loader2 className="w-5 h-5 animate-spin" />
                  ) : isDone ? (
                    <CheckCircle2 className="w-5 h-5" />
                  ) : isError ? (
                    <XCircle className="w-5 h-5" />
                  ) : isCancelled ? (
                    <Ban className="w-5 h-5" />
                  ) : (
                    <FileText className="w-5 h-5" />
                  )}
                </div>

                <div className="min-w-0 flex-1">
                  <div className="flex items-center gap-2 flex-wrap">
                    <span
                      className="font-medium text-sm text-ink-900 truncate max-w-[380px]"
                      title={task.inputPath}
                    >
                      {task.fileName}
                    </span>
                    <span className="text-[11px] text-ink-400">→</span>
                    <span className="text-xs font-medium text-brand-700 bg-brand-50 px-2 py-0.5 rounded">
                      {task.outputPath
                        ? task.outputPath.split(/[\\/]/).pop() || `${task.fileStem}.docx`
                        : `${task.fileStem}.docx`}
                    </span>
                    <span className="text-[11px] text-ink-400 font-mono">
                      {formatBytes(task.sizeBytes)}
                    </span>
                  </div>

                  <div className="mt-1.5 flex items-center gap-2 text-xs text-ink-500 flex-wrap">
                    {task.status === 'pending' && (
                      <span className="inline-flex items-center gap-1 text-ink-500">
                        <Clock className="w-3.5 h-3.5" />
                        等待转换
                      </span>
                    )}
                    {isTaskRunning && (
                      <span className="text-brand-700 font-medium">
                        {task.totalPages > 0
                          ? `第 ${task.currentPage}/${task.totalPages} 页 · ${task.stageText}`
                          : task.stageText || '正在转换...'}
                      </span>
                    )}
                    {isDone && task.stats && (
                      <span className="text-emerald-700">
                        共 {task.stats.totalPages} 页（文字 {task.stats.textPages} 页 / OCR{' '}
                        {task.stats.ocrPages} 页）· {task.stats.paragraphCount} 段落 ·{' '}
                        {task.stats.tableCount} 表格 · 耗时 {formatDuration(task.stats.durationMs)}
                      </span>
                    )}
                    {isDone && !task.stats && <span className="text-emerald-700">转换完成</span>}
                    {isCancelled && <span className="text-ink-500">已取消转换</span>}
                    {isError && (
                      <span className="text-red-600 break-all">
                        失败：{task.error || '转换过程发生未知错误'}
                      </span>
                    )}
                  </div>

                  {(isTaskRunning || isDone) && (
                    <div className="mt-2.5 flex items-center gap-2.5">
                      <div className="flex-1 h-1.5 bg-paper-100 rounded-full overflow-hidden">
                        <div
                          className={`h-full rounded-full transition-all duration-300 ${
                            isDone ? 'bg-emerald-500' : 'bg-brand-600'
                          }`}
                          style={{ width: `${isDone ? 100 : Math.max(4, task.progress)}%` }}
                        />
                      </div>
                      <span className="text-[11px] font-mono text-ink-500 w-9 text-right">
                        {isDone ? '100%' : `${Math.round(task.progress)}%`}
                      </span>
                    </div>
                  )}
                </div>
              </div>

              <div className="flex items-center gap-1 shrink-0">
                {isDone && task.outputPath && (
                  <>
                    <button
                      type="button"
                      onClick={() => onOpenOutput(task.outputPath!)}
                      className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg text-xs font-medium text-brand-700 bg-brand-50 hover:bg-brand-100 transition-colors"
                      title="直接打开生成的 Word 文档"
                    >
                      <ExternalLink className="w-3.5 h-3.5" />
                      打开
                    </button>
                    <button
                      type="button"
                      onClick={() => onShowInFolder(task.outputPath!)}
                      className="p-1.5 rounded-lg text-ink-500 hover:text-ink-900 hover:bg-paper-100 transition-colors"
                      title="在资源管理器中定位文件"
                    >
                      <FolderOpen className="w-4 h-4" />
                    </button>
                  </>
                )}
                {(isError || isCancelled) && !isRunning && (
                  <button
                    type="button"
                    onClick={() => onRetryTask(task.id)}
                    className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg text-xs font-medium text-amber-700 bg-amber-50 hover:bg-amber-100 transition-colors"
                    title="重新转换此文件"
                  >
                    <RotateCcw className="w-3.5 h-3.5" />
                    重试
                  </button>
                )}
                {!isRunning && (
                  <button
                    type="button"
                    onClick={() => onRemoveTask(task.id)}
                    className="p-1.5 rounded-lg text-ink-400 hover:text-red-600 hover:bg-red-50 transition-colors"
                    title="从列表移除"
                  >
                    <Trash2 className="w-4 h-4" />
                  </button>
                )}
              </div>
            </div>
          </div>
        );
      })}
    </div>
  );
};

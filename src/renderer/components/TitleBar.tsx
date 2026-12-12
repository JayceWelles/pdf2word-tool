import React from 'react';
import {
  CheckCircle2,
  AlertTriangle,
  Loader2,
  Minus,
  Square,
  Copy,
  X,
  SlidersHorizontal,
  FileText,
} from 'lucide-react';
import type { EngineDiagnostics } from '../../shared/types';

interface TitleBarProps {
  diagnostics: EngineDiagnostics | null;
  diagLoading: boolean;
  isMaximized: boolean;
  onOpenSettings: () => void;
  onMinimize: () => void;
  onMaximize: () => void;
  onClose: () => void;
}

export const TitleBar: React.FC<TitleBarProps> = ({
  diagnostics,
  diagLoading,
  isMaximized,
  onOpenSettings,
  onMinimize,
  onMaximize,
  onClose,
}) => {
  const ready = Boolean(diagnostics?.ready);

  return (
    <header className="app-drag-region h-12 shrink-0 bg-white/95 backdrop-blur border-b border-paper-200 px-4 flex items-center justify-between">
      <div className="flex items-center gap-3">
        <div className="w-7 h-7 rounded-lg bg-gradient-to-br from-brand-600 to-brand-700 text-white flex items-center justify-center shadow-sm">
          <FileText className="w-4 h-4" />
        </div>
        <div className="flex items-baseline gap-2">
          <span className="font-semibold text-[15px] tracking-tight text-ink-900">
            PDF转Word工具
          </span>
          <span className="text-[11px] font-medium px-1.5 py-0.5 rounded bg-paper-100 text-ink-500">
            离线高保真版 v{diagnostics?.appVersion || '1.0.0'}
          </span>
        </div>
      </div>

      <div className="app-no-drag flex items-center gap-2">
        <button
          type="button"
          onClick={onOpenSettings}
          title="查看离线引擎状态与转换设置"
          className={`flex items-center gap-1.5 text-xs px-2.5 py-1 rounded-full border transition-colors ${
            diagLoading
              ? 'border-paper-200 bg-paper-50 text-ink-500'
              : ready
                ? 'border-emerald-200 bg-emerald-50 text-emerald-700 hover:bg-emerald-100/80'
                : 'border-amber-200 bg-amber-50 text-amber-700 hover:bg-amber-100/80'
          }`}
        >
          {diagLoading ? (
            <Loader2 className="w-3.5 h-3.5 animate-spin" />
          ) : ready ? (
            <CheckCircle2 className="w-3.5 h-3.5" />
          ) : (
            <AlertTriangle className="w-3.5 h-3.5" />
          )}
          <span>
            {diagLoading
              ? '引擎自检中...'
              : ready
                ? diagnostics?.chineseOcrReady
                  ? '离线引擎就绪 · 中文 OCR 可用'
                  : '文字引擎就绪'
                : '引擎异常，点击排查'}
          </span>
        </button>

        <button
          type="button"
          onClick={onOpenSettings}
          className="flex items-center gap-1.5 text-xs font-medium text-ink-700 hover:text-ink-900 px-2.5 py-1.5 rounded-lg hover:bg-paper-100 transition-colors"
          title="转换参数与引擎诊断"
        >
          <SlidersHorizontal className="w-3.5 h-3.5" />
          <span>高级设置</span>
        </button>

        <div className="h-4 w-px bg-paper-200 mx-1" />

        <button
          type="button"
          onClick={onMinimize}
          aria-label="最小化"
          className="w-8 h-8 rounded-lg flex items-center justify-center text-ink-500 hover:text-ink-900 hover:bg-paper-100 transition-colors"
        >
          <Minus className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={onMaximize}
          aria-label={isMaximized ? '还原窗口' : '最大化窗口'}
          className="w-8 h-8 rounded-lg flex items-center justify-center text-ink-500 hover:text-ink-900 hover:bg-paper-100 transition-colors"
        >
          {isMaximized ? <Copy className="w-3.5 h-3.5" /> : <Square className="w-3.5 h-3.5" />}
        </button>
        <button
          type="button"
          onClick={onClose}
          aria-label="关闭应用"
          className="w-8 h-8 rounded-lg flex items-center justify-center text-ink-500 hover:text-white hover:bg-red-500 transition-colors"
        >
          <X className="w-4 h-4" />
        </button>
      </div>
    </header>
  );
};

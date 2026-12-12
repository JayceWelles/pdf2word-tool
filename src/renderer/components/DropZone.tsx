import React from 'react';
import { FileUp, Plus, Sparkles, Table2, ScanText } from 'lucide-react';

interface DropZoneProps {
  compact: boolean;
  isDragging: boolean;
  disabled: boolean;
  onSelectFiles: () => void;
}

export const DropZone: React.FC<DropZoneProps> = ({
  compact,
  isDragging,
  disabled,
  onSelectFiles,
}) => {
  if (compact) {
    return (
      <button
        type="button"
        disabled={disabled}
        onClick={onSelectFiles}
        className={`w-full rounded-xl border-2 border-dashed px-4 py-3 flex items-center justify-between transition-all ${
          isDragging
            ? 'border-brand-500 bg-brand-50/70'
            : 'border-paper-300 bg-white hover:border-brand-500/60 hover:bg-brand-50/30'
        } ${disabled ? 'opacity-60 cursor-not-allowed' : 'cursor-pointer'}`}
      >
        <div className="flex items-center gap-3">
          <div className="w-8 h-8 rounded-lg bg-brand-50 text-brand-600 flex items-center justify-center">
            <Plus className="w-4 h-4" />
          </div>
          <div className="text-left">
            <div className="text-sm font-medium text-ink-900">
              继续拖入或点击添加更多 PDF 文件
            </div>
            <div className="text-xs text-ink-500">
              支持批量添加 · 自动识别文字版、含表格文档与扫描件
            </div>
          </div>
        </div>
        <span className="text-xs font-medium px-3 py-1.5 rounded-lg bg-paper-100 text-ink-700">
          添加文件
        </span>
      </button>
    );
  }

  return (
    <div
      role="button"
      tabIndex={0}
      onClick={() => !disabled && onSelectFiles()}
      onKeyDown={(e) => {
        if (!disabled && (e.key === 'Enter' || e.key === ' ')) {
          e.preventDefault();
          onSelectFiles();
        }
      }}
      className={`flex-1 min-h-[290px] rounded-2xl border-2 border-dashed flex flex-col items-center justify-center p-8 text-center transition-all ${
        isDragging
          ? 'border-brand-500 bg-brand-50/80 scale-[0.995]'
          : 'border-paper-300 bg-white hover:border-brand-500/70 hover:bg-brand-50/20 shadow-card'
      } ${disabled ? 'opacity-60 cursor-not-allowed' : 'cursor-pointer'}`}
    >
      <div className="w-16 h-16 rounded-2xl bg-brand-50 text-brand-600 flex items-center justify-center mb-4 shadow-sm">
        <FileUp className="w-8 h-8" />
      </div>
      <h2 className="text-lg font-semibold text-ink-900 mb-1.5">
        将 PDF 文件拖拽到此处，或点击选择文件
      </h2>
      <p className="text-sm text-ink-500 max-w-md mb-6">
        支持单个或批量 PDF 离线转换，输出 Word（.docx）与原文件同名，全程本地运行不上传云端
      </p>

      <span className="inline-flex items-center gap-2 px-5 py-2.5 rounded-xl bg-brand-600 hover:bg-brand-700 text-white text-sm font-medium shadow-sm transition-colors">
        <Plus className="w-4 h-4" />
        选择本地 PDF 文件
      </span>

      <div className="grid grid-cols-3 gap-3 mt-8 max-w-xl w-full">
        <div className="rounded-xl bg-paper-50 border border-paper-200 px-3 py-2.5 text-left">
          <div className="flex items-center gap-1.5 text-xs font-semibold text-ink-800 mb-0.5">
            <Sparkles className="w-3.5 h-3.5 text-brand-600" />
            高保真排版还原
          </div>
          <p className="text-[11px] text-ink-500 leading-relaxed">
            精准保留字体、字号、段落缩进与插图位置，清理冗余空格断行
          </p>
        </div>
        <div className="rounded-xl bg-paper-50 border border-paper-200 px-3 py-2.5 text-left">
          <div className="flex items-center gap-1.5 text-xs font-semibold text-ink-800 mb-0.5">
            <Table2 className="w-3.5 h-3.5 text-emerald-600" />
            原生 Word 表格
          </div>
          <p className="text-[11px] text-ink-500 leading-relaxed">
            完整还原行列结构、合并单元格、边框底纹，打开即可编辑
          </p>
        </div>
        <div className="rounded-xl bg-paper-50 border border-paper-200 px-3 py-2.5 text-left">
          <div className="flex items-center gap-1.5 text-xs font-semibold text-ink-800 mb-0.5">
            <ScanText className="w-3.5 h-3.5 text-amber-600" />
            扫描件中文 OCR
          </div>
          <p className="text-[11px] text-ink-500 leading-relaxed">
            内置 Tesseract 5 高精度中文模型，支持纠偏、表格识别与零乱码清洗
          </p>
        </div>
      </div>
    </div>
  );
};

import React from 'react';
import { X, CheckCircle2, XCircle, RefreshCw, ShieldCheck } from 'lucide-react';
import type { ConversionOptions, EngineDiagnostics } from '../../shared/types';

interface SettingsDrawerProps {
  open: boolean;
  options: ConversionOptions;
  diagnostics: EngineDiagnostics | null;
  diagLoading: boolean;
  onClose: () => void;
  onChangeOptions: (patch: Partial<ConversionOptions>) => void;
  onRefreshDiagnostics: () => void;
}

export const SettingsDrawer: React.FC<SettingsDrawerProps> = ({
  open,
  options,
  diagnostics,
  diagLoading,
  onClose,
  onChangeOptions,
  onRefreshDiagnostics,
}) => {
  if (!open) return null;

  const checks: Array<{ label: string; ok: boolean; detail: string }> = diagnostics
    ? [
        {
          label: '离线 Python 引擎',
          ok: diagnostics.pythonAvailable,
          detail: diagnostics.pythonVersion || '未检测到',
        },
        {
          label: 'PyMuPDF 文档解析',
          ok: diagnostics.pymupdfAvailable,
          detail: diagnostics.pymupdfAvailable ? '正常' : '缺失',
        },
        {
          label: '高保真 Word 生成（pdf2docx / python-docx）',
          ok: diagnostics.pdf2docxAvailable && diagnostics.docxAvailable,
          detail:
            diagnostics.pdf2docxAvailable && diagnostics.docxAvailable ? '正常' : '缺失依赖',
        },
        {
          label: 'OpenCV 图像预处理与表格框线检测',
          ok: diagnostics.opencvAvailable,
          detail: diagnostics.opencvAvailable ? '正常' : '缺失',
        },
        {
          label: 'Tesseract OCR 引擎',
          ok: diagnostics.tesseractAvailable,
          detail: diagnostics.tesseractVersion || '未检测到',
        },
        {
          label: '中文 OCR 语言模型（chi_sim + eng）',
          ok: diagnostics.chineseOcrReady,
          detail: diagnostics.chineseOcrReady ? '高精度模型已就绪' : '缺少 chi_sim.traineddata',
        },
      ]
    : [];

  return (
    <div className="fixed inset-0 z-50 flex justify-end bg-ink-900/25 backdrop-blur-[1px]">
      <div className="w-[420px] max-w-full h-full bg-white shadow-2xl border-l border-paper-200 flex flex-col">
        <div className="h-14 px-5 border-b border-paper-200 flex items-center justify-between shrink-0">
          <h3 className="font-semibold text-[15px] text-ink-900">高级转换设置与引擎自检</h3>
          <button
            type="button"
            onClick={onClose}
            className="w-8 h-8 rounded-lg flex items-center justify-center text-ink-500 hover:bg-paper-100 hover:text-ink-900"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="flex-1 overflow-y-auto p-5 space-y-6">
          <section className="space-y-3">
            <h4 className="text-xs font-semibold uppercase tracking-wider text-ink-500">
              转换引擎策略
            </h4>

            <div className="space-y-2">
              {(
                [
                  {
                    value: 'auto',
                    title: '智能识别（推荐）',
                    desc: '逐页判断：文字页走高保真排版还原，扫描页或乱码页自动启用中文 OCR',
                  },
                  {
                    value: 'text',
                    title: '优先文字型高保真模式',
                    desc: '保留原始字体、字号、表格与图片位置，仅对完全无文字页面启用 OCR',
                  },
                  {
                    value: 'ocr',
                    title: '强制全文 OCR 识别模式',
                    desc: '将所有页面高清渲染后使用 Tesseract 5 识别，适合纯扫描件或加密文字层',
                  },
                ] as const
              ).map((item) => (
                <label
                  key={item.value}
                  className={`flex items-start gap-3 p-3 rounded-xl border cursor-pointer transition-colors ${
                    options.mode === item.value
                      ? 'border-brand-500 bg-brand-50/50'
                      : 'border-paper-200 hover:border-paper-300'
                  }`}
                >
                  <input
                    type="radio"
                    name="conversionMode"
                    checked={options.mode === item.value}
                    onChange={() => onChangeOptions({ mode: item.value })}
                    className="mt-1 accent-brand-600"
                  />
                  <div>
                    <div className="text-sm font-medium text-ink-900">{item.title}</div>
                    <div className="text-xs text-ink-500 mt-0.5 leading-relaxed">{item.desc}</div>
                  </div>
                </label>
              ))}
            </div>
          </section>

          <section className="space-y-3">
            <h4 className="text-xs font-semibold uppercase tracking-wider text-ink-500">
              排版与质量控制
            </h4>

            <div className="rounded-xl border border-paper-200 divide-y divide-paper-200">
              <label className="flex items-center justify-between p-3 cursor-pointer">
                <div>
                  <div className="text-sm font-medium text-ink-900">智能清理中文多余空格</div>
                  <div className="text-xs text-ink-500">自动消除汉字间及中文标点旁的异常空格</div>
                </div>
                <input
                  type="checkbox"
                  checked={options.cleanCjkSpacing}
                  onChange={(e) => onChangeOptions({ cleanCjkSpacing: e.target.checked })}
                  className="w-4 h-4 accent-brand-600"
                />
              </label>

              <label className="flex items-center justify-between p-3 cursor-pointer">
                <div>
                  <div className="text-sm font-medium text-ink-900">合并错误断行与多余分段</div>
                  <div className="text-xs text-ink-500">将 PDF 折行导致的断裂段落自然连接</div>
                </div>
                <input
                  type="checkbox"
                  checked={options.mergeBrokenParagraphs}
                  onChange={(e) => onChangeOptions({ mergeBrokenParagraphs: e.target.checked })}
                  className="w-4 h-4 accent-brand-600"
                />
              </label>

              <label className="flex items-center justify-between p-3 cursor-pointer">
                <div>
                  <div className="text-sm font-medium text-ink-900">保留内嵌图片与图表</div>
                  <div className="text-xs text-ink-500">按原分辨率与位置嵌入生成的 Word 文档</div>
                </div>
                <input
                  type="checkbox"
                  checked={options.preserveImages}
                  onChange={(e) => onChangeOptions({ preserveImages: e.target.checked })}
                  className="w-4 h-4 accent-brand-600"
                />
              </label>

              <label className="flex items-center justify-between p-3 cursor-pointer">
                <div>
                  <div className="text-sm font-medium text-ink-900">覆盖同名 Word 文件</div>
                  <div className="text-xs text-ink-500">
                    默认关闭以保护原文档：若存在同名 .docx，将自动编号为 (1)、(2)
                  </div>
                </div>
                <input
                  type="checkbox"
                  checked={options.overwriteExisting}
                  onChange={(e) => onChangeOptions({ overwriteExisting: e.target.checked })}
                  className="w-4 h-4 accent-brand-600"
                />
              </label>

              <div className="p-3 flex items-center justify-between">
                <div>
                  <div className="text-sm font-medium text-ink-900">扫描件 OCR 渲染精度</div>
                  <div className="text-xs text-ink-500">300 DPI 为精度与速度的最佳平衡</div>
                </div>
                <select
                  value={options.ocrDpi}
                  onChange={(e) => onChangeOptions({ ocrDpi: Number(e.target.value) })}
                  className="text-xs font-medium bg-paper-50 border border-paper-300 rounded-lg px-2.5 py-1.5 text-ink-900"
                >
                  <option value={250}>250 DPI（快速）</option>
                  <option value={300}>300 DPI（推荐）</option>
                  <option value={350}>350 DPI（超清小字）</option>
                </select>
              </div>
            </div>
          </section>

          <section className="space-y-3">
            <div className="flex items-center justify-between">
              <h4 className="text-xs font-semibold uppercase tracking-wider text-ink-500">
                本机离线引擎诊断
              </h4>
              <button
                type="button"
                onClick={onRefreshDiagnostics}
                disabled={diagLoading}
                className="inline-flex items-center gap-1 text-xs text-brand-600 hover:text-brand-700 font-medium"
              >
                <RefreshCw className={`w-3.5 h-3.5 ${diagLoading ? 'animate-spin' : ''}`} />
                重新检测
              </button>
            </div>

            <div className="rounded-xl bg-paper-50 border border-paper-200 p-3 space-y-2">
              <div className="flex items-center gap-2 text-xs text-emerald-700 font-medium pb-1.5 border-b border-paper-200">
                <ShieldCheck className="w-4 h-4" />
                100% 本地离线运行，不连接任何外部转换服务器
              </div>
              {checks.map((item) => (
                <div key={item.label} className="flex items-center justify-between gap-2 text-xs">
                  <div className="flex items-center gap-1.5 text-ink-800">
                    {item.ok ? (
                      <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                    ) : (
                      <XCircle className="w-3.5 h-3.5 text-red-500 shrink-0" />
                    )}
                    <span>{item.label}</span>
                  </div>
                  <span className="text-ink-500 font-mono text-[11px] truncate max-w-[150px]">
                    {item.detail}
                  </span>
                </div>
              ))}
              {diagnostics && diagnostics.errors.length > 0 && (
                <div className="mt-2 p-2 rounded-lg bg-red-50 border border-red-200 text-[11px] text-red-700 space-y-1">
                  {diagnostics.errors.map((err, idx) => (
                    <div key={idx}>{err}</div>
                  ))}
                </div>
              )}
            </div>
          </section>
        </div>
      </div>
    </div>
  );
};

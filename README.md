# PDF 转 Word 工具（pdf2word-tool）

离线高保真 PDF 转 Word（.docx）中文桌面工具：Electron + React 前端，Python 转换引擎（`engine/`），文字型 PDF 还原排版与表格，扫描版 PDF 走 Tesseract 中文 OCR，全程离线不上传文件。

## 结构
- `src/`：Electron 主进程、预加载与 React 渲染层
- `engine/`：Python 转换引擎（分类、文本转换、OCR、docx 后处理、流水线 CLI）
- `scripts/`：图标生成、转换验证、Windows 运行时与安装包构建脚本
- `tests/`：探针脚本（测试样本文件未随仓库发布，请自备 PDF 验证）

## 开发
`npm install && npm run dev`；构建：`npm run build`；Windows 打包见 `scripts/build_win_installer.sh` 与 `installer.nsi`。Python 引擎依赖见脚本说明，需本机 Python 与 Tesseract（中文语言包）。

## 许可
MIT，见 LICENSE。

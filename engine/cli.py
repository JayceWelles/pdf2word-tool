"""Command-line entry point for the offline PDF-to-Word engine.

Communicates with the Electron main process via clean UTF-8 JSON lines on stdout.
"""

from __future__ import annotations

import argparse
import errno
import json
import os
import platform
import shutil
import subprocess
import sys

# Ensure sibling modules in engine/ are importable even under Windows embeddable Python (-I / ._pth)
_ENGINE_DIR = os.path.dirname(os.path.abspath(__file__))
if _ENGINE_DIR not in sys.path:
    sys.path.insert(0, _ENGINE_DIR)

# Reconfigure stdio to UTF-8 explicitly on Windows
try:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass


def _emit(payload: dict) -> None:
    sys.stdout.write(json.dumps(payload, ensure_ascii=False) + "\n")
    sys.stdout.flush()


def _format_user_error(exc: Exception) -> str:
    """Convert raw OS / subprocess exceptions into clear, actionable Chinese user messages."""
    if isinstance(exc, subprocess.TimeoutExpired):
        return "OCR 识别超时，请检查该 PDF 页面分辨率是否过大，或在设置中适当降低 OCR DPI 后重试。"
    if isinstance(exc, PermissionError):
        return "文件访问或写入被拒绝（目标 Word 文档可能正在 Word/WPS 中打开，请先关闭后重试）。"
    if isinstance(exc, FileNotFoundError):
        msg = str(exc)
        if any("\u4e00" <= ch <= "\u9fff" for ch in msg):
            return msg
        return f"找不到所需文件或程序：{msg}"
    if isinstance(exc, OSError):
        if exc.errno == errno.ENOSPC:
            return "磁盘空间不足，无法写入转换后的 Word 文档。"
        if exc.errno in (errno.EACCES, errno.EPERM, errno.EBUSY):
            return "文件被占用或无写入权限（请关闭正在打开的目标文档后重试）。"
    msg = str(exc).strip()
    return msg or "转换过程发生未知错误，请检查源文件是否损坏。"


def _detect_tesseract(explicit_exe: str | None) -> tuple[str | None, str]:
    candidates = []
    if explicit_exe:
        candidates.append(explicit_exe)
    found_in_path = shutil.which("tesseract")
    if found_in_path:
        candidates.append(found_in_path)

    for exe in candidates:
        if not exe or not os.path.exists(exe):
            continue
        try:
            creationflags = 0x08000000 if sys.platform == "win32" else 0
            proc = subprocess.run(
                [exe, "--version"],
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=10,
                creationflags=creationflags,
            )
            if proc.returncode == 0:
                first_line = (proc.stdout or proc.stderr).splitlines()[0].strip()
                return exe, first_line
        except Exception:
            continue
    return None, ""


def _check_chinese_tessdata(tesseract_exe: str | None, tessdata_dir: str | None) -> tuple[bool, str]:
    if tessdata_dir and os.path.isdir(tessdata_dir):
        chi = os.path.exists(os.path.join(tessdata_dir, "chi_sim.traineddata"))
        eng = os.path.exists(os.path.join(tessdata_dir, "eng.traineddata"))
        if chi and eng:
            return True, tessdata_dir
    if tesseract_exe:
        try:
            cmd = [tesseract_exe, "--list-langs"]
            env = os.environ.copy()
            run_cwd: str | None = None
            if tessdata_dir:
                abs_td = os.path.abspath(tessdata_dir)
                base_td = os.path.basename(abs_td)
                if base_td and base_td.isascii() and os.path.isdir(abs_td):
                    run_cwd = os.path.dirname(abs_td)
                    cmd.extend(["--tessdata-dir", base_td])
                    env["TESSDATA_PREFIX"] = base_td
                else:
                    cmd.extend(["--tessdata-dir", tessdata_dir])
                    env["TESSDATA_PREFIX"] = tessdata_dir
            creationflags = 0x08000000 if sys.platform == "win32" else 0
            proc = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                env=env,
                cwd=run_cwd,
                timeout=10,
                creationflags=creationflags,
            )
            langs = {ln.strip() for ln in (proc.stdout + "\n" + proc.stderr).splitlines()}
            if "chi_sim" in langs and "eng" in langs:
                return True, tessdata_dir or ""
        except Exception:
            pass
    return False, tessdata_dir or ""


def cmd_diagnose(args: argparse.Namespace) -> int:
    errors: list[str] = []

    pymupdf_ok = False
    try:
        import pymupdf  # noqa: F401
        pymupdf_ok = True
    except Exception as exc:
        errors.append(f"PyMuPDF 导入失败：{exc}")

    pdf2docx_ok = False
    try:
        from pdf2docx import Converter  # noqa: F401
        pdf2docx_ok = True
    except Exception as exc:
        errors.append(f"pdf2docx 导入失败：{exc}")

    docx_ok = False
    try:
        import docx  # noqa: F401
        docx_ok = True
    except Exception as exc:
        errors.append(f"python-docx 导入失败：{exc}")

    opencv_ok = False
    try:
        import cv2  # noqa: F401
        opencv_ok = True
    except Exception as exc:
        errors.append(f"OpenCV 导入失败：{exc}")

    tess_exe, tess_ver = _detect_tesseract(args.tesseract)
    tess_ok = tess_exe is not None
    if not tess_ok:
        errors.append("未找到 Tesseract OCR 可执行程序")

    chi_ok, resolved_tessdata = _check_chinese_tessdata(tess_exe, args.tessdata)
    if tess_ok and not chi_ok:
        errors.append("缺少中文 OCR 模型（chi_sim.traineddata / eng.traineddata）")

    lo_ok = bool(shutil.which("soffice") or shutil.which("libreoffice"))

    ready = pymupdf_ok and docx_ok and pdf2docx_ok and opencv_ok and tess_ok and chi_ok
    result = {
        "ready": ready,
        "pythonAvailable": True,
        "pythonVersion": platform.python_version(),
        "pymupdfAvailable": pymupdf_ok,
        "pdf2docxAvailable": pdf2docx_ok,
        "docxAvailable": docx_ok,
        "opencvAvailable": opencv_ok,
        "tesseractAvailable": tess_ok,
        "tesseractVersion": tess_ver,
        "chineseOcrReady": chi_ok,
        "tessdataDir": resolved_tessdata,
        "libreOfficeAvailable": lo_ok,
        "errors": errors,
    }
    sys.stdout.write(json.dumps(result, ensure_ascii=False) + "\n")
    sys.stdout.flush()
    return 0


def cmd_convert(args: argparse.Namespace) -> int:
    from pipeline import convert_pdf_to_word

    tess_exe, _ = _detect_tesseract(args.tesseract)
    tessdata_dir = args.tessdata if args.tessdata and os.path.isdir(args.tessdata) else None

    def on_progress(percent: int, current_page: int, total_pages: int, stage: str) -> None:
        _emit(
            {
                "event": "progress",
                "percent": percent,
                "currentPage": current_page,
                "totalPages": total_pages,
                "stage": stage,
            }
        )

    try:
        stats = convert_pdf_to_word(
            input_pdf=args.input,
            output_docx=args.output,
            mode=args.mode,
            ocr_dpi=args.ocr_dpi,
            preserve_images=not args.no_images,
            clean_cjk_spacing=not args.no_cjk_clean,
            merge_broken_paragraphs=not args.no_merge_paragraphs,
            tesseract_exe=tess_exe,
            tessdata_dir=tessdata_dir,
            work_dir=args.work_dir,
            emit_progress=on_progress,
        )
        _emit(
            {
                "event": "done",
                "outputPath": os.path.abspath(args.output),
                "stats": stats,
            }
        )
        return 0
    except Exception as exc:
        _emit({"event": "error", "error": _format_user_error(exc)})
        return 1


def main() -> int:
    parser = argparse.ArgumentParser(description="PDF2Word Offline Engine CLI")
    sub = parser.add_subparsers(dest="command", required=True)

    p_diag = sub.add_parser("diagnose")
    p_diag.add_argument("--tesseract", default=None)
    p_diag.add_argument("--tessdata", default=None)

    p_conv = sub.add_parser("convert")
    p_conv.add_argument("--input", required=True)
    p_conv.add_argument("--output", required=True)
    p_conv.add_argument("--mode", choices=["auto", "text", "ocr"], default="auto")
    p_conv.add_argument("--ocr-dpi", type=int, default=300)
    p_conv.add_argument("--no-images", action="store_true")
    p_conv.add_argument("--no-cjk-clean", action="store_true")
    p_conv.add_argument("--no-merge-paragraphs", action="store_true")
    p_conv.add_argument("--tesseract", default=None)
    p_conv.add_argument("--tessdata", default=None)
    p_conv.add_argument("--work-dir", default=None)

    args = parser.parse_args()
    if args.command == "diagnose":
        return cmd_diagnose(args)
    if args.command == "convert":
        return cmd_convert(args)
    return 1


if __name__ == "__main__":
    raise SystemExit(main())

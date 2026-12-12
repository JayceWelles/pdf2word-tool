#!/usr/bin/env bash
set -euo pipefail

ROOT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
CACHE_DIR="${ROOT_DIR}/.build-cache"
RUNTIME_DIR="${ROOT_DIR}/resources/runtime"
WHEELS_DIR="${CACHE_DIR}/win-wheels"

mkdir -p "${CACHE_DIR}" "${WHEELS_DIR}"

echo "[1/5] Checking cached Windows Python 3.12 embeddable, Tesseract 5.5.3, and tessdata_best..."
PY_ZIP="${CACHE_DIR}/python-3.12.8-embed-amd64.zip"
TESS_EXE_INSTALLER="${CACHE_DIR}/tesseract-ocr-w64-setup-5.5.3.20260724.exe"
TESSDATA_SRC="${CACHE_DIR}/tessdata_best"

test -f "${PY_ZIP}" || { echo "Missing ${PY_ZIP}"; exit 1; }
test -f "${TESS_EXE_INSTALLER}" || { echo "Missing ${TESS_EXE_INSTALLER}"; exit 1; }
test -f "${TESSDATA_SRC}/chi_sim.traineddata" || { echo "Missing chi_sim.traineddata"; exit 1; }
test -f "${TESSDATA_SRC}/eng.traineddata" || { echo "Missing eng.traineddata"; exit 1; }
test -f "${TESSDATA_SRC}/osd.traineddata" || { echo "Missing osd.traineddata"; exit 1; }

echo "[2/5] Downloading win_amd64 cp312 Python wheels..."
# Pin PyMuPDF==1.27.2.3 to avoid 2.x transitive onnxruntime/pymupdf4llm bloat (~100MB+)
"${ROOT_DIR}/.venv-dev/bin/python" -m pip --version >/dev/null 2>&1 || \
  uv pip install --python "${ROOT_DIR}/.venv-dev/bin/python" pip

"${ROOT_DIR}/.venv-dev/bin/python" -m pip download \
  --dest "${WHEELS_DIR}" \
  --platform win_amd64 \
  --python-version 312 \
  --implementation cp \
  --abi cp312 \
  --only-binary=:all: \
  "PyMuPDF==1.27.2.3" \
  "python-docx==1.2.0" \
  "lxml>=5.2.0" \
  "Pillow>=10.4.0" \
  "numpy>=2.0.0,<2.3" \
  "opencv-python-headless==4.11.0.86" \
  "fonttools>=4.53.0" \
  "typing-extensions>=4.12.0" \
  "termcolor>=2.4.0" \
  "fire>=0.6.0" \
  "pdf2docx==0.5.13"

echo "[3/5] Assembling portable Windows Python 3.12 runtime..."
rm -rf "${RUNTIME_DIR}"
mkdir -p "${RUNTIME_DIR}/python/Lib/site-packages" "${RUNTIME_DIR}/tesseract" "${RUNTIME_DIR}/tessdata"

7z x -y -o"${RUNTIME_DIR}/python" "${PY_ZIP}" >/dev/null

# Enable Lib/site-packages in python312._pth
cat > "${RUNTIME_DIR}/python/python312._pth" <<'EOF'
python312.zip
.
Lib/site-packages
import site
EOF

# Unpack all downloaded Windows wheels into Lib/site-packages
"${ROOT_DIR}/.venv-dev/bin/python" - "${WHEELS_DIR}" "${RUNTIME_DIR}/python/Lib/site-packages" <<'PYEOF'
import os, sys, zipfile
wheels_dir, target_dir = sys.argv[1], sys.argv[2]
for fn in sorted(os.listdir(wheels_dir)):
    if not fn.endswith(".whl"):
        continue
    whl_path = os.path.join(wheels_dir, fn)
    with zipfile.ZipFile(whl_path, "r") as zf:
        zf.extractall(target_dir)
    print(f"  unpacked {fn}")
PYEOF

# Remove non-essential test/doc/pyc bloat from site-packages while keeping all runtime modules intact
find "${RUNTIME_DIR}/python/Lib/site-packages" -type d \( -name "__pycache__" -o -name "tests" -o -name "test" \) -prune -exec rm -rf {} + 2>/dev/null || true

# Expose msvcp140.dll next to python.exe so PyMuPDF loads cleanly even on bare Win11 without VC++ Redist
MSVCP_SRC="$(find "${RUNTIME_DIR}/python/Lib/site-packages/numpy.libs" -maxdepth 1 -name 'msvcp140-*.dll' | head -n 1 || true)"
if [ -n "${MSVCP_SRC}" ] && [ -f "${MSVCP_SRC}" ]; then
  cp "${MSVCP_SRC}" "${RUNTIME_DIR}/python/msvcp140.dll"
  echo "  bundled msvcp140.dll next to python.exe"
fi

echo "[4/5] Extracting lean Windows x64 Tesseract 5.5.3 runtime..."
TESS_TMP="${CACHE_DIR}/tess-extract-tmp"
rm -rf "${TESS_TMP}"
mkdir -p "${TESS_TMP}"
7z x -y -o"${TESS_TMP}" "${TESS_EXE_INSTALLER}" >/dev/null

cp "${TESS_TMP}/tesseract.exe" "${RUNTIME_DIR}/tesseract/"
cp "${TESS_TMP}"/*.dll "${RUNTIME_DIR}/tesseract/"
if [ -d "${TESS_TMP}/tessdata/configs" ]; then
  mkdir -p "${RUNTIME_DIR}/tessdata/configs"
  cp -r "${TESS_TMP}/tessdata/configs/"* "${RUNTIME_DIR}/tessdata/configs/"
fi
if [ -f "${TESS_TMP}/tessdata/pdf.ttf" ]; then
  cp "${TESS_TMP}/tessdata/pdf.ttf" "${RUNTIME_DIR}/tessdata/"
fi
rm -rf "${TESS_TMP}"

echo "[5/5] Copying high-accuracy tessdata_best models (chi_sim, eng, osd)..."
cp "${TESSDATA_SRC}/chi_sim.traineddata" "${RUNTIME_DIR}/tessdata/"
cp "${TESSDATA_SRC}/eng.traineddata" "${RUNTIME_DIR}/tessdata/"
cp "${TESSDATA_SRC}/osd.traineddata" "${RUNTIME_DIR}/tessdata/"

echo "Runtime assembly complete:"
du -sh "${RUNTIME_DIR}" "${RUNTIME_DIR}/python" "${RUNTIME_DIR}/tesseract" "${RUNTIME_DIR}/tessdata"

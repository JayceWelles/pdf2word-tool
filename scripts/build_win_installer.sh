#!/usr/bin/env bash
set -euo pipefail

ROOT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
cd "${ROOT_DIR}"

echo "=== [1/6] Typecheck & build Renderer + Electron ==="
npm run build

echo "=== [2/6] Verify Windows offline runtime exists ==="
test -f "${ROOT_DIR}/resources/runtime/python/python.exe" || { echo "Missing bundled Python runtime. Run scripts/prepare_win_runtime.sh first."; exit 1; }
test -f "${ROOT_DIR}/resources/runtime/tesseract/tesseract.exe" || { echo "Missing bundled Tesseract runtime."; exit 1; }
test -f "${ROOT_DIR}/resources/runtime/tessdata/chi_sim.traineddata" || { echo "Missing chi_sim.traineddata."; exit 1; }

echo "=== [3/6] Build win-unpacked via electron-builder (no Wine needed) ==="
rm -rf "${ROOT_DIR}/release/win-unpacked" "${ROOT_DIR}/release/win-staged"
npx electron-builder --win dir --x64 -c.win.signAndEditExecutable=false

echo "=== [4/6] Stage payload with ASCII-only filenames (avoids makensis 3.09 CJK segfault) ==="
mkdir -p "${ROOT_DIR}/release/win-staged"
cp -r --preserve=mode,timestamps "${ROOT_DIR}/release/win-unpacked/." "${ROOT_DIR}/release/win-staged/"

# Rename Chinese exe to ASCII staging name
if [ -f "${ROOT_DIR}/release/win-staged/PDF转Word工具.exe" ]; then
  mv "${ROOT_DIR}/release/win-staged/PDF转Word工具.exe" "${ROOT_DIR}/release/win-staged/Pdf2WordStudio.exe"
else
  echo "ERROR: Expected release/win-staged/PDF转Word工具.exe not found!"
  ls -la "${ROOT_DIR}/release/win-staged"
  exit 1
fi

# Verify ZERO non-ASCII filenames exist anywhere under release/win-staged/
NON_ASCII="$(python3 - "${ROOT_DIR}/release/win-staged" <<'PYEOF'
import os, sys
root = sys.argv[1]
bad = []
for dp, dn, fn in os.walk(root):
    for name in dn + fn:
        try:
            name.encode("ascii")
        except UnicodeEncodeError:
            bad.append(os.path.join(dp, name))
print("\n".join(bad))
PYEOF
)"
if [ -n "${NON_ASCII}" ]; then
  echo "ERROR: Non-ASCII filenames found in win-staged (makensis 3.09 would segfault):"
  echo "${NON_ASCII}"
  exit 1
fi
echo "ASCII staging check passed: 0 non-ASCII paths."

echo "=== [5/6] Generate exact non-recursive NSIS uninstall manifest ==="
UNINSTALL_NSH="${ROOT_DIR}/release/uninstall_files.nsh"
python3 - "${ROOT_DIR}/release/win-staged" "${UNINSTALL_NSH}" <<'PYEOF'
import os, sys

staged_root = sys.argv[1]
out_nsh = sys.argv[2]

files = []
dirs = []
for dp, dn, fn in os.walk(staged_root):
    rel_dir = os.path.relpath(dp, staged_root)
    if rel_dir != ".":
        dirs.append(rel_dir.replace("/", "\\"))
    for name in sorted(fn):
        rel = os.path.join(rel_dir, name) if rel_dir != "." else name
        if rel == "Pdf2WordStudio.exe":
            continue
        files.append(rel.replace("/", "\\"))

files.sort()
# Sort directories deepest-first for safe non-recursive bottom-up RMDir
dirs.sort(key=lambda d: (d.count("\\"), d), reverse=True)

lines = [
    "; Auto-generated explicit uninstall manifest (ZERO RMDir /r; safe on non-empty custom install dirs)",
    'Delete "$INSTDIR\\${PRODUCT_EXE}"',
    'Delete "$INSTDIR\\Uninstall.exe"',
]
for f in files:
    lines.append(f'Delete "$INSTDIR\\{f}"')
for d in dirs:
    lines.append(f'RMDir "$INSTDIR\\{d}"')
lines.append('RMDir "$INSTDIR"')

with open(out_nsh, "w", encoding="utf-8", newline="\n") as fh:
    fh.write("\n".join(lines) + "\n")

print(f"Generated {out_nsh}: {len(files) + 2} explicit Delete entries, {len(dirs) + 1} non-recursive RMDir entries.")
PYEOF

# Guard against accidental RMDir /r regression in NSIS scripts
if grep -E '^[[:space:]]*RMDir[[:space:]]+/r' "${ROOT_DIR}/installer.nsi" "${UNINSTALL_NSH}" >/dev/null 2>&1; then
  echo "ERROR: Unsafe RMDir /r detected in NSIS scripts!"
  exit 1
fi
grep -q 'SetShellVarContext all' "${ROOT_DIR}/installer.nsi" || { echo "ERROR: Missing SetShellVarContext all in installer.nsi!"; exit 1; }
grep -q 'explorer.exe' "${ROOT_DIR}/installer.nsi" || { echo "ERROR: Missing non-elevated explorer.exe launch in installer.nsi!"; exit 1; }

echo "=== [6/6] Build NSIS installer with makensis & verify with 7z ==="
rm -f "${ROOT_DIR}/release/Pdf2WordTool-1.0.0-Win11-x64-Setup.exe"
NSIS_TMP="${ROOT_DIR}/.build-cache/nsis-tmp"
mkdir -p "${NSIS_TMP}"
trap 'rm -rf "${NSIS_TMP}"' EXIT
TMPDIR="${NSIS_TMP}" makensis -V3 "${ROOT_DIR}/installer.nsi"

SETUP_EXE="${ROOT_DIR}/release/Pdf2WordTool-1.0.0-Win11-x64-Setup.exe"
test -f "${SETUP_EXE}" || { echo "ERROR: Installer not produced!"; exit 1; }

echo "=== Verifying installer payload via 7z ==="
UNPACK_TEST="${ROOT_DIR}/release/verify-unpack"
rm -rf "${UNPACK_TEST}"
mkdir -p "${UNPACK_TEST}"
7z x -y -o"${UNPACK_TEST}" "${SETUP_EXE}" >/dev/null

test -f "${UNPACK_TEST}/PDF转Word工具.exe" || { echo "ERROR: Missing Chinese PDF转Word工具.exe in unpacked installer!"; exit 1; }
test -f "${UNPACK_TEST}/Uninstall.exe" || { echo "ERROR: Missing Uninstall.exe in unpacked installer!"; exit 1; }
test ! -f "${UNPACK_TEST}/Pdf2WordStudio.exe" || { echo "ERROR: ASCII staging exe Pdf2WordStudio.exe leaked into installer!"; exit 1; }
test -f "${UNPACK_TEST}/resources/app.asar" || { echo "ERROR: Missing resources/app.asar!"; exit 1; }
test -f "${UNPACK_TEST}/resources/engine/cli.py" || { echo "ERROR: Missing resources/engine/cli.py!"; exit 1; }
test -f "${UNPACK_TEST}/resources/runtime/python/python.exe" || { echo "ERROR: Missing bundled python.exe!"; exit 1; }
test -f "${UNPACK_TEST}/resources/runtime/python/msvcp140.dll" || { echo "ERROR: Missing bundled msvcp140.dll for PyMuPDF!"; exit 1; }
test -f "${UNPACK_TEST}/resources/runtime/tesseract/tesseract.exe" || { echo "ERROR: Missing bundled tesseract.exe!"; exit 1; }
test -f "${UNPACK_TEST}/resources/runtime/tessdata/chi_sim.traineddata" || { echo "ERROR: Missing chi_sim.traineddata!"; exit 1; }
test -f "${UNPACK_TEST}/resources/runtime/tessdata/configs/tsv" || { echo "ERROR: Missing extensionless tessdata/configs/tsv (NSIS wildcard bug)!"; exit 1; }
test -d "${UNPACK_TEST}/resources/runtime/python/Lib/site-packages/pymupdf" || { echo "ERROR: Missing bundled pymupdf package!"; exit 1; }

# Verify packaged engine/*.py matches source engine/*.py byte-for-byte
for pyf in "${ROOT_DIR}"/engine/*.py; do
  bn="$(basename "${pyf}")"
  cmp -s "${pyf}" "${UNPACK_TEST}/resources/engine/${bn}" || { echo "ERROR: Packaged engine/${bn} differs from source!"; exit 1; }
done

echo "7z unpack verification PASSED:"
ls -lh "${SETUP_EXE}"
sha256sum "${SETUP_EXE}"
rm -rf "${UNPACK_TEST}"

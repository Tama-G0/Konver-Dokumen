#!/usr/bin/env bash
# Membuat installer Windows offline (DokuKonverter-Setup-x.y.z.exe) dari Linux.
# Kebutuhan: python3 + pip, curl, unzip, mingw-w64, nsis
#   sudo apt-get install -y mingw-w64 nsis unzip curl
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/.." && pwd)"
WORK="${WORK:-$ROOT/build/.work}"
PYVER="3.12.10"
STAGE="$WORK/stage/DokuKonverter"
OUTDIR="$ROOT/dist"
MODEL_URL="https://github.com/danielgatis/rembg/releases/download/v0.0.0/isnet-general-use.onnx"
PIP="${PIP:-python3 -m pip}"

rm -rf "$WORK/stage"; mkdir -p "$WORK" "$STAGE/app/templates" "$STAGE/app/models" "$OUTDIR"

echo "==> Python Windows $PYVER (paket NuGet resmi)"
[ -f "$WORK/python.nupkg" ] || curl -sL -o "$WORK/python.nupkg" "https://api.nuget.org/v3-flatcontainer/python/$PYVER/python.$PYVER.nupkg"
rm -rf "$WORK/py" && mkdir -p "$WORK/py" && unzip -q "$WORK/python.nupkg" -d "$WORK/py"
cp -r "$WORK/py/tools" "$STAGE/python"
SP="$STAGE/python/Lib/site-packages"; mkdir -p "$SP"

echo "==> Paket Python (wheel Windows 64-bit)"
mkdir -p "$WORK/wheels"
$PIP wheel -q --no-deps -w "$WORK/wheels" fire
$PIP install -q --target "$SP" --platform win_amd64 --python-version 3.12 --implementation cp \
    --only-binary=:all: --find-links "$WORK/wheels" -r "$ROOT/build/requirements-windows.txt"

echo "==> Runtime Microsoft Visual C++ (msvcp140 dll.)"
$PIP download -q --no-deps --platform win_amd64 --python-version 3.12 --only-binary=:all: msvc-runtime -d "$WORK/msvc"
rm -rf "$WORK/msvc/x" && mkdir -p "$WORK/msvc/x" && unzip -q -o "$WORK"/msvc/msvc_runtime-*.whl -d "$WORK/msvc/x"
cp "$WORK"/msvc/x/msvc_runtime-*.data/data/Scripts/*.dll "$STAGE/python/"

echo "==> Merampingkan (hapus bagian yang tidak dipakai)"
rm -rf "$SP/pymupdf/layout" "$SP/pymupdf/mupdf-devel" "$SP"/cv2/opencv_videoio_ffmpeg*.dll "$SP/pythonwin" \
       "$SP/PyWin32.chm" "$SP"/pymupdf4llm* "$SP"/pymupdf_layout* "$STAGE/python/include" "$STAGE/python/libs" \
       "$STAGE/python/Lib/ensurepip" "$STAGE/python/Lib/idlelib" "$STAGE/python/Lib/tkinter" \
       "$STAGE/python/Lib/turtledemo" "$STAGE/python/Lib/test"
find "$STAGE" -name "__pycache__" -type d -prune -exec rm -rf {} +

echo "==> Model AI hapus background"
[ -f "$WORK/isnet-general-use.onnx" ] || curl -sL -o "$WORK/isnet-general-use.onnx" "$MODEL_URL"
cp "$WORK/isnet-general-use.onnx" "$STAGE/app/models/"

echo "==> Kode aplikasi"
cp "$ROOT/app.py" "$ROOT/converters.py" "$STAGE/app/"
cp "$ROOT/templates/index.html" "$STAGE/app/templates/"

echo "==> DokuKonverter.exe (peluncur)"
L="$ROOT/build/launcher"
x86_64-w64-mingw32-windres "$L/res.rc" -O coff -o "$WORK/res.o" --include-dir "$L"
x86_64-w64-mingw32-gcc -O2 -s -municode -mwindows -DUNICODE -D_UNICODE "$L/launcher.c" "$WORK/res.o" -lshlwapi -o "$STAGE/DokuKonverter.exe"
cp "$L/icon.ico" "$STAGE/"

echo "==> Installer (NSIS)"
makensis -V2 -DSTAGE="$STAGE" -DOUTDIR="$OUTDIR" "$ROOT/build/installer.nsi"
ls -lh "$OUTDIR"

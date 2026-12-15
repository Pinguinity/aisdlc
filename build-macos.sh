#!/bin/bash
set -euo pipefail

if [[ "$(uname -s)" != Darwin ]]; then
    printf '%s\n' 'Сборку .app нужно запускать на macOS.' >&2
    exit 1
fi

project_dir="$(cd "$(dirname "$0")" && pwd)"
build_dir="$project_dir/.packaging/macos"
app_name="Biathlon Results"
builder_python="${BUILD_PYTHON:-python3}"

cd "$project_dir"
mkdir -p "$build_dir"
"$builder_python" -m venv "$build_dir/venv"
python="$build_dir/venv/bin/python"
"$python" -m pip install -r requirements.txt 'PyInstaller==6.16.0'
target_arch="${MACOS_TARGET_ARCH:-$("$python" -c 'import platform; print(platform.machine())')}"
case "$target_arch" in
    arm64|x86_64|universal2) ;;
    *) printf 'Неподдерживаемая архитектура: %s\n' "$target_arch" >&2; exit 1 ;;
esac

"$python" -c 'import tkinter; print("Tcl", tkinter.Tcl().eval("info patchlevel"))'
"$python" -m PyInstaller \
    --noconfirm --onedir --windowed \
    --target-arch "$target_arch" \
    --name "$app_name" \
    --osx-bundle-identifier 'org.biathlon-results.app' \
    --distpath "$build_dir/dist/$target_arch" \
    --workpath "$build_dir/work/$target_arch" \
    --specpath "$build_dir" \
    export.py

app="$build_dir/dist/$target_arch/$app_name.app"
archive="$build_dir/biathlon-results-macos-$target_arch.zip"
test -f "$app/Contents/Info.plist"
test -x "$app/Contents/MacOS/$app_name"
/usr/bin/lipo -archs "$app/Contents/MacOS/$app_name"
/usr/bin/ditto -c -k --keepParent "$app" "$archive"
/usr/bin/unzip -tq "$archive"
printf 'Архив: %s\n' "$archive"

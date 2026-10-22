#!/usr/bin/env bash
set -euo pipefail

PROJECT_DIR="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
PYINSTALLER="$PROJECT_DIR/.venv/Scripts/pyinstaller.exe"
SOURCE_EXE="$PROJECT_DIR/dist/FEL-SICOFI.exe"
RELEASE_DIR="$PROJECT_DIR/EJECUTABLES/EXE 7.0"
RELEASE_EXE="$RELEASE_DIR/FEL-SICOFI.exe"

if [[ ! -x "$PYINSTALLER" ]]; then
    echo "No se encontró el entorno virtual en .venv." >&2
    echo "Ejecute primero: python -m venv .venv && pip install -r requirements.txt" >&2
    exit 1
fi

cd "$PROJECT_DIR"

echo "Limpiando artefactos temporales de PyInstaller..."
powershell.exe -NoProfile -Command '
    $buildApp = Join-Path (Get-Location) "build\app"
    if (Test-Path -LiteralPath $buildApp) {
        icacls $buildApp /remove Everyone /T /C | Out-Null
        Remove-Item -LiteralPath $buildApp -Recurse -Force
    }
'

echo "Generando FEL-SICOFI.exe..."
"$PYINSTALLER" --clean --noconfirm app.spec

if [[ ! -s "$SOURCE_EXE" ]]; then
    echo "PyInstaller no generó $SOURCE_EXE" >&2
    exit 1
fi

mkdir -p "$RELEASE_DIR"
cp -f "$SOURCE_EXE" "$RELEASE_EXE"

SOURCE_HASH="$(sha256sum "$SOURCE_EXE" | awk '{print $1}')"
RELEASE_HASH="$(sha256sum "$RELEASE_EXE" | awk '{print $1}')"
if [[ "$SOURCE_HASH" != "$RELEASE_HASH" ]]; then
    echo "La copia de distribución no coincide con el compilado." >&2
    exit 1
fi

echo
echo "Compilación completada."
echo "Ejecutable: $RELEASE_EXE"
echo "SHA-256:    $RELEASE_HASH"

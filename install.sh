#!/usr/bin/env bash
set -e

APP_DIR="$HOME/bin"
VENV_DIR="$APP_DIR/pdf-studio-env"
SCRIPT_DEST="$APP_DIR/pdf-studio.py"
ICON_DIR="$HOME/.local/share/icons"
DESKTOP_DIR="$HOME/.local/share/applications"
NEMO_ACTION_DIR="$HOME/.local/share/nemo/actions"

REPO_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"

echo "=== Instalando dependências do sistema (Linux Mint / Ubuntu) ==="
sudo apt update
sudo apt install -y python3-venv python3-pyqt5 python3-opencv ghostscript ocrmypdf tesseract-ocr-por libreoffice-writer libreoffice-calc libreoffice-impress

echo "=== Criando diretórios locais ==="
mkdir -p "$APP_DIR" "$ICON_DIR" "$DESKTOP_DIR" "$NEMO_ACTION_DIR"

echo "=== Configurando ambiente virtual Python (herdado do sistema, sem pacotes AVX2) ==="
python3 -m venv --system-site-packages "$VENV_DIR"
"$VENV_DIR/bin/pip" install --upgrade pip
"$VENV_DIR/bin/pip" install pymupdf python-docx fire termcolor
"$VENV_DIR/bin/pip" install --no-deps pdf2docx

echo "=== Copiando script e ícone ==="
cp "$REPO_DIR/pdf_studio.py" "$SCRIPT_DEST"
chmod +x "$SCRIPT_DEST"
cp "$REPO_DIR/pdf-studio.svg" "$ICON_DIR/pdf-studio.svg"

echo "=== Criando atalho no Menu Iniciar ==="
cat << DESKTOP > "$DESKTOP_DIR/pdf-studio.desktop"
[Desktop Entry]
Name=PDF Studio
Comment=Organizar, girar, converter para Word, OCR, lote e compactar arquivos PDF
Exec=$VENV_DIR/bin/python $SCRIPT_DEST %F
Icon=$ICON_DIR/pdf-studio.svg
Terminal=false
Type=Application
Categories=Office;Utility;
MimeType=application/pdf;
DESKTOP

echo "=== Criando ação de contexto no Nemo ==="
cat << NEMO > "$NEMO_ACTION_DIR/pdf-studio.nemo_action"
[Nemo Action]
Name=Abrir no PDF Studio
Comment=Organizar, unir, converter ou compactar PDF(s) no PDF Studio
Exec=$VENV_DIR/bin/python $SCRIPT_DEST %F
Icon-Name=pdf-studio
Selection=notnone
Extensions=pdf;
Quote=double
NEMO

echo "=== Instalação concluída com sucesso! ==="

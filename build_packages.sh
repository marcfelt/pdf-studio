#!/usr/bin/env bash
set -euo pipefail

APP_NAME="pdf-studio"
VERSION="1.9.0"
ARCH="all"
BASE_DIR="$(cd "$(dirname "$0")" && pwd)"
DIST_DIR="$BASE_DIR/dist"
PKG_DIR="$DIST_DIR/${APP_NAME}_${VERSION}_${ARCH}"

rm -rf "$DIST_DIR"
mkdir -p "$PKG_DIR/DEBIAN"
mkdir -p "$PKG_DIR/usr/bin"
mkdir -p "$PKG_DIR/usr/share/$APP_NAME"
mkdir -p "$PKG_DIR/usr/share/applications"
mkdir -p "$PKG_DIR/usr/share/nemo/actions"

# Copia o script principal
cp "$BASE_DIR/pdf_studio.py" "$PKG_DIR/usr/share/$APP_NAME/pdf-studio.py"
chmod 755 "$PKG_DIR/usr/share/$APP_NAME/pdf-studio.py"

# Cria o lançador em /usr/bin/pdf-studio
# Usa o venv local do usuário se existir; caso contrário, usa o python3 do sistema
cat << 'LAUNCHER' > "$PKG_DIR/usr/bin/pdf-studio"
#!/usr/bin/env bash
if [ -x "$HOME/bin/pdf-studio-env/bin/python" ]; then
    exec "$HOME/bin/pdf-studio-env/bin/python" /usr/share/pdf-studio/pdf-studio.py "$@"
else
    exec python3 /usr/share/pdf-studio/pdf-studio.py "$@"
fi
LAUNCHER
chmod 755 "$PKG_DIR/usr/bin/pdf-studio"

# Atalho no Menu de Aplicativos (.desktop)
cat << 'DESKTOP' > "$PKG_DIR/usr/share/applications/pdf-studio.desktop"
[Desktop Entry]
Name=PDF Studio
Comment=Organizar, girar, dividir, converter em lote, OCR e carimbar PDFs
Exec=/usr/bin/pdf-studio %F
Icon=x-office-document
Terminal=false
Type=Application
Categories=Office;Utility;
MimeType=application/pdf;
DESKTOP

# Ação de contexto no Nemo (.nemo_action)
cat << 'NEMO' > "$PKG_DIR/usr/share/nemo/actions/pdf-studio.nemo_action"
[Nemo Action]
Name=Abrir no PDF Studio
Comment=Organizar, converter ou aplicar OCR neste(s) arquivo(s)
Exec=/usr/bin/pdf-studio %F
Icon-Name=x-office-document
Selection=notnone
Extensions=pdf;docx;doc;odt;xlsx;xls;ods;pptx;ppt;odp;png;jpg;jpeg;
NEMO

# Arquivo de controle do pacote .deb
cat << CONTROL > "$PKG_DIR/DEBIAN/control"
Package: $APP_NAME
Version: $VERSION
Section: utils
Priority: optional
Architecture: $ARCH
Maintainer: MFeltrin Solucoes em TI <contato@mfeltrin.com.br>
Depends: python3, python3-pyqt5, python3-pyqt5.qtsvg, ghostscript, ocrmypdf, tesseract-ocr-por, libreoffice-writer, libreoffice-calc, libreoffice-impress
Description: PDF Studio - Organizar, Converter e OCR
 Suite leve em Python/PyQt5 para organizar paginas, converter documentos
 Office/LibreOffice em lote, aplicar OCR, carimbos, tarja preta e criptografia.
CONTROL

# Gera o .deb
dpkg-deb --build --root-owner-group "$PKG_DIR" "$DIST_DIR/${APP_NAME}_${VERSION}_${ARCH}.deb"
echo "OK - Pacote .deb gerado em: $DIST_DIR/${APP_NAME}_${VERSION}_${ARCH}.deb"

# Gera o .rpm via alien (se instalado)
if command -v alien >/dev/null 2>&1; then
    cd "$DIST_DIR"
    sudo alien --to-rpm --scripts "${APP_NAME}_${VERSION}_${ARCH}.deb"
    sudo chown "$USER:$USER" ./*.rpm
    echo "OK - Pacote .rpm gerado em: $DIST_DIR/"
else
    echo "AVISO - 'alien' não instalado. Rode: sudo apt install -y alien"
fi

#!/bin/bash
set -e

INSTALL_DIR="$HOME/.local/share/pdf-studio"
VENV_DIR="$INSTALL_DIR/venv"
ICON_DIR="$HOME/.local/share/icons"
APP_DIR="$HOME/.local/share/applications"
NEMO_DIR="$HOME/.local/share/nemo/actions"

echo "1. Instalando dependências do sistema (PyQt5 e Ghostscript)..."
sudo apt update && sudo apt install -y python3-pyqt5 python3-venv python3-full ghostscript

echo "2. Copiando arquivos do PDF Studio..."
mkdir -p "$INSTALL_DIR" "$ICON_DIR" "$APP_DIR" "$NEMO_DIR"
cp pdf_studio.py "$INSTALL_DIR/pdf_studio.py"
cp pdf-studio.svg "$ICON_DIR/pdf-studio.svg"

echo "3. Criando ambiente virtual Python..."
python3 -m venv --system-site-packages "$VENV_DIR"
"$VENV_DIR/bin/pip" install --upgrade pip -r requirements.txt

echo "4. Criando atalho no Menu Iniciar..."
cat << EOL > "$APP_DIR/pdf-studio.desktop"
[Desktop Entry]
Name=PDF Studio
GenericName=Organizador e Compactador de PDF
Comment=Organize, gire, una e compacte arquivos PDF
Exec=$VENV_DIR/bin/python $INSTALL_DIR/pdf_studio.py %F
Icon=$ICON_DIR/pdf-studio.svg
Terminal=false
Type=Application
Categories=Office;Utility;
MimeType=application/pdf;
StartupNotify=true
EOL
chmod +x "$APP_DIR/pdf-studio.desktop"
update-desktop-database "$APP_DIR" || true

echo "5. Configurando ação no gerenciador de arquivos Nemo..."
cat << EOL > "$NEMO_DIR/pdf-studio.nemo_action"
[Nemo Action]
Name=Abrir no PDF Studio (Organizar e Compactar)...
Comment=Reordena, gira, exclui páginas e compacta o PDF final
Exec=$VENV_DIR/bin/python $INSTALL_DIR/pdf_studio.py %F
Icon-Name=$ICON_DIR/pdf-studio.svg
Selection=notnone
Extensions=pdf;
Quote=double
EOL

nemo -q 2>/dev/null || true
echo "Instalação concluída! Procure por 'PDF Studio' no Menu Iniciar ou clique com o botão direito em um PDF no Nemo."

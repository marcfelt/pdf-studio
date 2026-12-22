import sys
import os
import shutil
import tempfile
import subprocess
from xml.sax.saxutils import escape as xml_escape
import pymupdf
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QListWidget, QListWidgetItem,
    QToolBar, QFileDialog, QComboBox, QLabel, QMessageBox,
    QAbstractItemView, QAction, QShortcut, QProgressDialog,
    QToolButton
)
from PyQt5.QtGui import QIcon, QPixmap, QImage, QKeySequence, QDesktopServices, QPainter
from PyQt5.QtCore import Qt, QSize, QThread, pyqtSignal, QUrl, QByteArray
from PyQt5.QtSvg import QSvgRenderer

try:
    from pdf2docx import Converter as DocxConverter
    HAS_PDF2DOCX = True
except ImportError:
    HAS_PDF2DOCX = False

HAS_OCRMYPDF = shutil.which("ocrmypdf") is not None
ONLYOFFICE_X2T = "/opt/onlyoffice/desktopeditors/converter/x2t"
HAS_ONLYOFFICE_X2T = False
HAS_LIBREOFFICE = shutil.which("libreoffice") is not None
APP_VERSION = "1.4.2"


# --- Ícones SVG minimalistas embutidos (sem dependências externas) ---
SVG_ICONS = {
    "add": '<path d="M12 5v14M5 12h14"/>',
    "batch": '<path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/><path d="M12 11v6M9.5 14.5L12 17l2.5-2.5"/>',
    "undo": '<path d="M9 14L4 9l5-5"/><path d="M20 20v-7a4 4 0 0 0-4-4H4"/>',
    "redo": '<path d="M15 14l5-5-5-5"/><path d="M4 20v-7a4 4 0 0 1 4-4h12"/>',
    "rot_l": '<path d="M3 12a9 9 0 1 0 3-6.7L3 8"/><path d="M3 3v5h5"/>',
    "rot_r": '<path d="M21 12a9 9 0 1 1-3-6.7L21 8"/><path d="M21 3v5h-5"/>',
    "copy": '<rect x="9" y="9" width="13" height="13" rx="2" ry="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/>',
    "trash": '<path d="M3 6h18"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/><path d="M10 11v6M14 11v6"/><path d="M9 6V4a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v2"/>',
    "zoom_out": '<circle cx="11" cy="11" r="7"/><path d="M21 21l-4.35-4.35M8 11h6"/>',
    "zoom_in": '<circle cx="11" cy="11" r="7"/><path d="M21 21l-4.35-4.35M11 8v6M8 11h6"/>',
    "save": '<path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z"/><path d="M17 21v-8H7v8M7 3v5h8"/>',
    "ocr": '<path d="M3 7V5a2 2 0 0 1 2-2h2M17 3h2a2 2 0 0 1 2 2v2M21 17v2a2 2 0 0 1-2 2h-2M7 21H5a2 2 0 0 1-2-2v-2"/><path d="M7 12h10M9 8h6M9 16h4"/>',
    "word": '<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M14 2v6h6"/><path d="M8 13l1.5 5 1.5-4 1.5 4 1.5-5"/>',
}


def make_svg_icon(name, color="#2C3E50", size=22):
    body = SVG_ICONS[name]
    svg = (
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{size}" height="{size}" '
        f'viewBox="0 0 24 24" fill="none" stroke="{color}" stroke-width="2" '
        f'stroke-linecap="round" stroke-linejoin="round">{body}</svg>'
    )
    renderer = QSvgRenderer(QByteArray(svg.encode("utf-8")))
    pixmap = QPixmap(size, size)
    pixmap.fill(Qt.transparent)
    painter = QPainter(pixmap)
    renderer.render(painter)
    painter.end()
    return QIcon(pixmap)


class BatchToPdfWorker(QThread):
    status = pyqtSignal(str)
    finished = pyqtSignal(list, list)

    def __init__(self, file_paths, out_dir):
        super().__init__()
        self.file_paths = file_paths
        self.out_dir = out_dir

    def _convert_with_x2t(self, src_path, out_pdf_path):
        converter_dir = os.path.dirname(ONLYOFFICE_X2T)
        env = os.environ.copy()
        ld_path = env.get("LD_LIBRARY_PATH", "")
        env["LD_LIBRARY_PATH"] = f"{converter_dir}:{ld_path}" if ld_path else converter_dir

        return subprocess.run(
            [ONLYOFFICE_X2T, src_path, out_pdf_path],
            capture_output=True,
            text=True,
            env=env,
            cwd=converter_dir
        )

    def _convert_with_libreoffice(self, src_path):
        cmd = [
            "libreoffice",
            "--headless",
            "--convert-to", "pdf",
            "--outdir", self.out_dir,
            src_path
        ]
        return subprocess.run(cmd, capture_output=True, text=True)

    def run(self):
        generated = []
        failed = []
        total = len(self.file_paths)
        engine_label = "OnlyOffice" if HAS_ONLYOFFICE_X2T else "LibreOffice"

        for idx, src_path in enumerate(self.file_paths, start=1):
            name = os.path.basename(src_path)
            base = os.path.splitext(name)[0]
            expected_pdf = os.path.join(self.out_dir, f"{base}.pdf")
            self.status.emit(f"Convertendo ({idx}/{total}) via {engine_label}:\n{name}")

            try:
                if HAS_ONLYOFFICE_X2T:
                    res = self._convert_with_x2t(src_path, expected_pdf)
                else:
                    res = self._convert_with_libreoffice(src_path)

                if res.returncode == 0 and os.path.isfile(expected_pdf):
                    generated.append(expected_pdf)
                else:
                    err = res.stderr.strip() or res.stdout.strip() or f"Código de saída {res.returncode}"
                    failed.append(f"{name}: {err}")
            except Exception as e:
                failed.append(f"{name}: {e}")

        self.finished.emit(generated, failed)


class DocxExportWorker(QThread):
    status = pyqtSignal(str)
    finished = pyqtSignal(str, bool)
    error = pyqtSignal(str)

    def __init__(self, temp_pdf_path, out_docx_path, run_ocr=False):
        super().__init__()
        self.temp_pdf_path = temp_pdf_path
        self.out_docx_path = out_docx_path
        self.run_ocr = run_ocr

    def run(self):
        ocr_pdf_path = None
        source_for_docx = self.temp_pdf_path
        ocr_applied = False

        try:
            if self.run_ocr:
                self.status.emit("Aplicando reconhecimento de texto (OCR em português)...\nIsso pode levar alguns segundos.")
                with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as tmp_ocr:
                    ocr_pdf_path = tmp_ocr.name

                cmd = [
                    "ocrmypdf",
                    "-l", "por",
                    "--skip-text",
                    "--optimize", "1",
                    self.temp_pdf_path,
                    ocr_pdf_path
                ]
                res = subprocess.run(cmd, capture_output=True, text=True)
                if res.returncode != 0:
                    raise RuntimeError(res.stderr.strip() or "Falha ao executar ocrmypdf.")

                source_for_docx = ocr_pdf_path
                ocr_applied = True

            self.status.emit("Convertendo estrutura para Word editável (.docx)...")
            cv = DocxConverter(source_for_docx)
            cv.convert(self.out_docx_path)
            cv.close()

            self.finished.emit(self.out_docx_path, ocr_applied)
        except Exception as e:
            self.error.emit(str(e))
        finally:
            for p in (self.temp_pdf_path, ocr_pdf_path):
                if p and os.path.exists(p):
                    try:
                        os.remove(p)
                    except OSError:
                        pass


class OcrPdfWorker(QThread):
    finished = pyqtSignal(str)
    error = pyqtSignal(str)

    def __init__(self, temp_pdf_path, out_pdf_path):
        super().__init__()
        self.temp_pdf_path = temp_pdf_path
        self.out_pdf_path = out_pdf_path

    def run(self):
        try:
            cmd = [
                "ocrmypdf",
                "-l", "por",
                "--skip-text",
                "--optimize", "1",
                self.temp_pdf_path,
                self.out_pdf_path
            ]
            res = subprocess.run(cmd, capture_output=True, text=True)
            if res.returncode != 0:
                raise RuntimeError(res.stderr.strip() or "Falha ao aplicar OCR no PDF.")
            self.finished.emit(self.out_pdf_path)
        except Exception as e:
            self.error.emit(str(e))
        finally:
            if os.path.exists(self.temp_pdf_path):
                try:
                    os.remove(self.temp_pdf_path)
                except OSError:
                    pass


class PageListWidget(QListWidget):
    def __init__(self, zoom_callback, before_drop_callback=None, parent=None):
        super().__init__(parent)
        self.zoom_callback = zoom_callback
        self.before_drop_callback = before_drop_callback

    def wheelEvent(self, event):
        if event.modifiers() & Qt.ControlModifier:
            delta = event.angleDelta().y()
            if delta > 0:
                self.zoom_callback(0.15)
            elif delta < 0:
                self.zoom_callback(-0.15)
            event.accept()
        else:
            super().wheelEvent(event)

    def dropEvent(self, event):
        if event.source() == self and self.before_drop_callback:
            self.before_drop_callback()
        super().dropEvent(event)


class PDFStudio(QMainWindow):
    def __init__(self, initial_files=None):
        super().__init__()
        self.setWindowTitle(f"PDF Studio v{APP_VERSION} - Organizar, Converter & OCR")
        self.resize(1180, 720)
        self.zoom_factor = 1.0

        self._undo_stack = []
        self._redo_stack = []
        self._max_history = 50
        self._icon_cache = {}
        self._worker = None
        self._progress_dialog = None
        self._last_batch_out_dir = ""

        self._apply_modern_style()

        self.list_widget = PageListWidget(
            self.change_zoom,
            before_drop_callback=self._record_undo_state
        )
        self.list_widget.setViewMode(QListWidget.IconMode)
        self.list_widget.setResizeMode(QListWidget.Adjust)
        self.list_widget.setMovement(QListWidget.Snap)
        self.list_widget.setDragDropMode(QAbstractItemView.InternalMove)
        self.list_widget.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.list_widget.setSpacing(12)
        self._apply_grid_dimensions()
        self.setCentralWidget(self.list_widget)

        # Atalhos de teclado
        self.shortcut_open = QShortcut(QKeySequence.Open, self)
        self.shortcut_open.activated.connect(self.dialog_add_pdfs)

        self.shortcut_save = QShortcut(QKeySequence.Save, self)
        self.shortcut_save.activated.connect(self.save_pdf)

        self.shortcut_select_all = QShortcut(QKeySequence.SelectAll, self.list_widget)
        self.shortcut_select_all.activated.connect(self.list_widget.selectAll)

        self.shortcut_delete = QShortcut(QKeySequence(Qt.Key_Delete), self.list_widget)
        self.shortcut_delete.activated.connect(self.remove_selected)

        self.shortcut_undo = QShortcut(QKeySequence.Undo, self)
        self.shortcut_undo.activated.connect(self.undo)

        self.shortcut_redo = QShortcut(QKeySequence.Redo, self)
        self.shortcut_redo.activated.connect(self.redo)

        self.shortcut_redo_alt = QShortcut(QKeySequence("Ctrl+Y"), self)
        self.shortcut_redo_alt.activated.connect(self.redo)

        self.shortcut_duplicate = QShortcut(QKeySequence("Ctrl+D"), self.list_widget)
        self.shortcut_duplicate.activated.connect(self.duplicate_selected)

        self._setup_toolbar()
        self._update_history_actions()

        if initial_files:
            for f in initial_files:
                if os.path.isfile(f) and f.lower().endswith(".pdf"):
                    self.load_pdf(f, record_history=False)

    def _apply_modern_style(self):
        self.setStyleSheet("""
            QToolBar {
                background-color: #F4F6F9;
                border-bottom: 1px solid #D5DCE6;
                padding: 5px 8px;
                spacing: 4px;
            }
            QToolBar::separator {
                background-color: #CBD3DE;
                width: 1px;
                margin: 5px 6px;
            }
            QToolButton {
                background-color: transparent;
                border: 1px solid transparent;
                border-radius: 6px;
                padding: 5px 8px;
                color: #1F2937;
                font-size: 12px;
                font-weight: 500;
            }
            QToolButton:hover {
                background-color: #E3E8F0;
                border-color: #CBD5E1;
            }
            QToolButton:pressed {
                background-color: #D1D9E6;
            }
            QToolButton:disabled {
                color: #9CA3AF;
            }
            QComboBox {
                background-color: #FFFFFF;
                border: 1px solid #CBD5E1;
                border-radius: 6px;
                padding: 4px 8px;
                color: #1F2937;
                font-size: 12px;
                min-height: 22px;
            }
            QComboBox:hover {
                border-color: #3B82F6;
            }
            QLabel {
                color: #374151;
                font-size: 12px;
                font-weight: 500;
            }
            QListWidget {
                background-color: #ECEFF4;
                border: none;
                padding: 10px;
            }
            QListWidget::item {
                border-radius: 6px;
                padding: 6px;
                color: #1F2937;
            }
            QListWidget::item:selected {
                background-color: #DBEAFE;
                border: 1px solid #3B82F6;
                color: #1E3A8A;
            }
            QListWidget::item:hover:!selected {
                background-color: #E2E8F0;
            }
        """)

    def _apply_grid_dimensions(self):
        icon_w = int(150 * self.zoom_factor)
        icon_h = int(210 * self.zoom_factor)
        self.list_widget.setIconSize(QSize(icon_w, icon_h))
        self.list_widget.setGridSize(QSize(icon_w + 30, icon_h + 45))

    def _add_tb_action(self, tb, icon_name, text, tooltip, callback, color="#334155", icon_only=False):
        icon = make_svg_icon(icon_name, color=color, size=19)
        action = QAction(icon, "" if icon_only else text, self)
        action.setToolTip(tooltip)
        action.triggered.connect(callback)
        tb.addAction(action)
        btn = tb.widgetForAction(action)
        if isinstance(btn, QToolButton):
            if icon_only:
                btn.setToolButtonStyle(Qt.ToolButtonIconOnly)
                btn.setFixedSize(34, 32)
            else:
                btn.setToolButtonStyle(Qt.ToolButtonTextBesideIcon)
        return action

    def _setup_toolbar(self):
        tb = QToolBar("Ferramentas")
        tb.setMovable(False)
        tb.setIconSize(QSize(19, 19))
        self.addToolBar(tb)

        self._add_tb_action(
            tb, "add", "Adicionar PDFs", "Adicionar arquivos PDF (Ctrl+O)",
            self.dialog_add_pdfs, color="#2563EB"
        )

        self._add_tb_action(
            tb, "batch", "Lote → PDF",
            "Converter vários arquivos do Office/LibreOffice para PDF em lote (via OnlyOffice)",
            self.batch_convert_to_pdf, color="#0F766E"
        )

        tb.addSeparator()

        self.act_undo = self._add_tb_action(
            tb, "undo", "", "Desfazer última ação (Ctrl+Z)",
            self.undo, color="#475569", icon_only=True
        )

        self.act_redo = self._add_tb_action(
            tb, "redo", "", "Refazer ação desfeita (Ctrl+Y)",
            self.redo, color="#475569", icon_only=True
        )

        tb.addSeparator()

        self._add_tb_action(
            tb, "rot_l", "-90°", "Girar páginas selecionadas 90° à esquerda",
            lambda: self.rotate_selected(-90), color="#334155"
        )

        self._add_tb_action(
            tb, "rot_r", "+90°", "Girar páginas selecionadas 90° à direita",
            lambda: self.rotate_selected(90), color="#334155"
        )

        self._add_tb_action(
            tb, "copy", "", "Duplicar páginas selecionadas (Ctrl+D)",
            self.duplicate_selected, color="#334155", icon_only=True
        )

        self._add_tb_action(
            tb, "trash", "", "Remover páginas selecionadas (Del)",
            self.remove_selected, color="#DC2626", icon_only=True
        )

        tb.addSeparator()

        self._add_tb_action(
            tb, "zoom_out", "", "Diminuir zoom (Ctrl + Scroll)",
            lambda: self.change_zoom(-0.15), color="#475569", icon_only=True
        )

        self.lbl_zoom = QLabel(" 100% ")
        tb.addWidget(self.lbl_zoom)

        self._add_tb_action(
            tb, "zoom_in", "", "Aumentar zoom (Ctrl + Scroll)",
            lambda: self.change_zoom(0.15), color="#475569", icon_only=True
        )

        tb.addSeparator()
        tb.addWidget(QLabel("  Qualidade: "))

        self.combo_quality = QComboBox()
        self.combo_quality.addItem("Original (Sem compactar)", None)
        self.combo_quality.addItem("Alta - 300 dpi (Leve)", "/printer")
        self.combo_quality.addItem("Média - 150 dpi (Padrão)", "/ebook")
        self.combo_quality.addItem("Baixa - 72 dpi (Máxima)", "/screen")
        tb.addWidget(self.combo_quality)

        tb.addSeparator()

        self._add_tb_action(
            tb, "save", "", "Salvar PDF final (Ctrl+S)",
            self.save_pdf, color="#2563EB", icon_only=True
        )

        self._add_tb_action(
            tb, "ocr", "OCR",
            "Aplicar reconhecimento de texto (OCR em português) e salvar PDF pesquisável",
            self.export_searchable_pdf, color="#7C3AED"
        )

        self._add_tb_action(
            tb, "word", "Word (.docx)",
            "Converter páginas atuais para Word editável (com OCR automático se escaneado)",
            self.export_docx, color="#1D4ED8"
        )

    # --- Histórico (Desfazer / Refazer) ---

    def _capture_state(self):
        state = []
        for i in range(self.list_widget.count()):
            item = self.list_widget.item(i)
            meta = dict(item.data(Qt.UserRole))
            state.append({
                "text": item.text(),
                "meta": meta
            })
        return state

    def _record_undo_state(self):
        state = self._capture_state()
        if self._undo_stack and self._undo_stack[-1] == state:
            return
        self._undo_stack.append(state)
        if len(self._undo_stack) > self._max_history:
            self._undo_stack.pop(0)
        self._redo_stack.clear()
        self._update_history_actions()

    def _restore_state(self, state):
        self.list_widget.clear()
        opened_docs = {}
        for entry in state:
            meta = dict(entry["meta"])
            icon = self._get_icon(meta["path"], meta["page"], meta["rotation"], opened_docs)
            item = QListWidgetItem(icon, entry["text"])
            item.setData(Qt.UserRole, meta)
            self.list_widget.addItem(item)
        for d in opened_docs.values():
            d.close()

    def _update_history_actions(self):
        self.act_undo.setEnabled(len(self._undo_stack) > 0)
        self.act_redo.setEnabled(len(self._redo_stack) > 0)

    def undo(self):
        if not self._undo_stack:
            return
        current_state = self._capture_state()
        self._redo_stack.append(current_state)
        previous_state = self._undo_stack.pop()
        self._restore_state(previous_state)
        self._update_history_actions()

    def redo(self):
        if not self._redo_stack:
            return
        current_state = self._capture_state()
        self._undo_stack.append(current_state)
        next_state = self._redo_stack.pop()
        self._restore_state(next_state)
        self._update_history_actions()

    # --- Renderização e Cache ---

    def _get_icon(self, filepath, page_num, rotation, opened_docs=None):
        cache_key = (filepath, page_num, rotation, self.zoom_factor)
        if cache_key in self._icon_cache:
            return self._icon_cache[cache_key]

        scale = 0.35 * self.zoom_factor
        close_after = False
        if opened_docs is not None:
            if filepath not in opened_docs:
                opened_docs[filepath] = pymupdf.open(filepath)
            doc = opened_docs[filepath]
        else:
            doc = pymupdf.open(filepath)
            close_after = True

        page = doc[page_num]
        page.set_rotation(rotation)
        pix = page.get_pixmap(matrix=pymupdf.Matrix(scale, scale))
        img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888)
        icon = QIcon(QPixmap.fromImage(img))

        if close_after:
            doc.close()

        self._icon_cache[cache_key] = icon
        return icon

    def change_zoom(self, delta):
        new_zoom = round(max(0.55, min(2.2, self.zoom_factor + delta)), 2)
        if new_zoom == self.zoom_factor:
            return
        self.zoom_factor = new_zoom
        self.lbl_zoom.setText(f" {int(self.zoom_factor * 100)}% ")
        self._apply_grid_dimensions()

        opened_docs = {}
        for i in range(self.list_widget.count()):
            item = self.list_widget.item(i)
            meta = item.data(Qt.UserRole)
            icon = self._get_icon(meta["path"], meta["page"], meta["rotation"], opened_docs)
            item.setIcon(icon)

        for d in opened_docs.values():
            d.close()

    # --- Manipulação de Páginas ---

    def dialog_add_pdfs(self):
        files, _ = QFileDialog.getOpenFileNames(
            self, "Selecionar Arquivos PDF", "", "Arquivos PDF (*.pdf)"
        )
        if not files:
            return
        self._record_undo_state()
        for f in files:
            self.load_pdf(f, record_history=False)

    def load_pdf(self, filepath, record_history=True):
        if record_history:
            self._record_undo_state()
        doc = pymupdf.open(filepath)
        filename = os.path.basename(filepath)
        opened_docs = {filepath: doc}
        for page_num in range(len(doc)):
            initial_rot = doc[page_num].rotation % 360
            icon = self._get_icon(filepath, page_num, initial_rot, opened_docs)
            item = QListWidgetItem(icon, f"{filename}\nPág. {page_num + 1}")
            item.setData(Qt.UserRole, {
                "path": filepath,
                "page": page_num,
                "rotation": initial_rot
            })
            self.list_widget.addItem(item)
        doc.close()

    def rotate_selected(self, angle):
        selected = self.list_widget.selectedItems()
        if not selected:
            return
        self._record_undo_state()
        opened_docs = {}
        for item in selected:
            meta = dict(item.data(Qt.UserRole))
            meta["rotation"] = (meta["rotation"] + angle) % 360
            item.setData(Qt.UserRole, meta)
            item.setIcon(self._get_icon(meta["path"], meta["page"], meta["rotation"], opened_docs))
        for d in opened_docs.values():
            d.close()

    def duplicate_selected(self):
        selected = self.list_widget.selectedItems()
        if not selected:
            return
        self._record_undo_state()

        rows = sorted([self.list_widget.row(item) for item in selected], reverse=True)
        self.list_widget.clearSelection()

        inserted_items = []
        for row in rows:
            orig_item = self.list_widget.item(row)
            meta = dict(orig_item.data(Qt.UserRole))
            clone_item = QListWidgetItem(orig_item.icon(), orig_item.text())
            clone_item.setData(Qt.UserRole, meta)
            self.list_widget.insertItem(row + 1, clone_item)
            inserted_items.append(clone_item)

        for clone in inserted_items:
            clone.setSelected(True)

    def remove_selected(self):
        selected = self.list_widget.selectedItems()
        if not selected:
            return
        self._record_undo_state()
        for item in selected:
            self.list_widget.takeItem(self.list_widget.row(item))

    # --- Conversão em Lote (OnlyOffice x2t -> PDF, fallback LibreOffice) ---

    def batch_convert_to_pdf(self):
        if not HAS_ONLYOFFICE_X2T and not HAS_LIBREOFFICE:
            QMessageBox.critical(
                self, "Conversor não encontrado",
                "Nem o OnlyOffice (x2t) nem o LibreOffice foram encontrados no sistema."
            )
            return

        filtro = (
            "Documentos Office / LibreOffice ("
            "*.docx *.doc *.odt *.rtf *.xlsx *.xls *.ods *.pptx *.ppt *.odp *.csv *.txt);;"
            "Todos os arquivos (*.*)"
        )
        files, _ = QFileDialog.getOpenFileNames(
            self, "Selecionar arquivos para converter em PDF", "", filtro
        )
        if not files:
            return

        default_dir = os.path.dirname(files[0])
        out_dir = QFileDialog.getExistingDirectory(
            self, "Escolher pasta para salvar os PDFs gerados", default_dir
        )
        if not out_dir:
            return

        self._last_batch_out_dir = out_dir
        self._show_progress(
            "Convertendo em Lote",
            f"Preparando conversão de {len(files)} arquivo(s) para PDF..."
        )

        self._worker = BatchToPdfWorker(files, out_dir)
        self._worker.status.connect(self._progress_dialog.setLabelText)
        self._worker.finished.connect(self._on_batch_finished)
        self._worker.start()

    def _on_batch_finished(self, generated, failed):
        self._close_progress()

        msg = f"Conversão concluída!\n\nPDFs gerados: {len(generated)}"
        if failed:
            detalhes = "\n".join(failed[:5])
            if len(failed) > 5:
                detalhes += f"\n... e mais {len(failed) - 5} erro(s)."
            msg += f"\nFalhas: {len(failed)}\n\n{detalhes}"

        if generated:
            msg += "\n\nDeseja carregar os PDFs gerados na grade do PDF Studio agora?"
            resp = QMessageBox.question(
                self, "Conversão em Lote", msg,
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No
            )
            if resp == QMessageBox.Yes:
                self._record_undo_state()
                for pdf_path in generated:
                    self.load_pdf(pdf_path, record_history=False)
            elif self._last_batch_out_dir:
                QDesktopServices.openUrl(QUrl.fromLocalFile(self._last_batch_out_dir))
        else:
            QMessageBox.warning(self, "Conversão em Lote", msg)

    # --- Exportação & OCR ---

    def _build_assembled_document(self):
        out_doc = pymupdf.open()
        opened_docs = {}
        pages_without_text = 0

        for i in range(self.list_widget.count()):
            meta = self.list_widget.item(i).data(Qt.UserRole)
            src_path = meta["path"]
            if src_path not in opened_docs:
                opened_docs[src_path] = pymupdf.open(src_path)
            out_doc.insert_pdf(opened_docs[src_path], from_page=meta["page"], to_page=meta["page"])
            out_doc[-1].set_rotation(meta["rotation"])
            if len(out_doc[-1].get_text("text").strip()) < 10:
                pages_without_text += 1

        for d in opened_docs.values():
            d.close()

        is_scanned = (pages_without_text > 0)
        return out_doc, is_scanned

    def _default_output_basename(self):
        if self.list_widget.count() > 0:
            first_meta = self.list_widget.item(0).data(Qt.UserRole)
            if first_meta and first_meta.get("path"):
                return os.path.splitext(os.path.basename(first_meta["path"]))[0]
        return "Documento_Final"

    def _show_progress(self, title, text):
        self._progress_dialog = QProgressDialog(text, None, 0, 0, self)
        self._progress_dialog.setWindowTitle(title)
        self._progress_dialog.setWindowModality(Qt.WindowModal)
        self._progress_dialog.setCancelButton(None)
        self._progress_dialog.show()

    def _close_progress(self):
        if self._progress_dialog:
            self._progress_dialog.close()
            self._progress_dialog = None

    def save_pdf(self):
        if self.list_widget.count() == 0:
            QMessageBox.warning(self, "Aviso", "Nenhuma página para salvar.")
            return

        out_path, _ = QFileDialog.getSaveFileName(
            self, "Salvar PDF Final", f"{self._default_output_basename()}_Final.pdf", "Arquivos PDF (*.pdf)"
        )
        if not out_path:
            return
        if not out_path.lower().endswith(".pdf"):
            out_path += ".pdf"

        out_doc, _ = self._build_assembled_document()

        preset = self.combo_quality.currentData()
        if preset is None:
            out_doc.save(out_path, garbage=4, deflate=True)
            out_doc.close()
        else:
            with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as tmp:
                tmp_path = tmp.name
            out_doc.save(tmp_path)
            out_doc.close()

            cmd = [
                "gs", "-sDEVICE=pdfwrite", "-dCompatibilityLevel=1.4",
                f"-dPDFSETTINGS={preset}", "-dNOPAUSE", "-dQUIET", "-dBATCH",
                f"-sOutputFile={out_path}", tmp_path
            ]
            subprocess.run(cmd, check=True)
            os.remove(tmp_path)

        size_mb = os.path.getsize(out_path) / (1024 * 1024)
        QMessageBox.information(
            self, "Concluído", f"PDF salvo com sucesso!\nTamanho final: {size_mb:.2f} MB"
        )

    def export_searchable_pdf(self):
        if not HAS_OCRMYPDF:
            QMessageBox.critical(
                self, "OCR Indisponível",
                "O programa 'ocrmypdf' não foi encontrado.\nInstale via terminal: sudo apt install ocrmypdf tesseract-ocr-por"
            )
            return

        if self.list_widget.count() == 0:
            QMessageBox.warning(self, "Aviso", "Nenhuma página para processar.")
            return

        out_path, _ = QFileDialog.getSaveFileName(
            self, "Salvar PDF Pesquisável (OCR)", f"{self._default_output_basename()}_OCR.pdf", "Arquivos PDF (*.pdf)"
        )
        if not out_path:
            return
        if not out_path.lower().endswith(".pdf"):
            out_path += ".pdf"

        out_doc, _ = self._build_assembled_document()
        with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as tmp:
            tmp_pdf_path = tmp.name
        out_doc.save(tmp_pdf_path)
        out_doc.close()

        self._show_progress(
            "Aplicando OCR",
            "Reconhecendo texto das páginas (OCR em português)...\nAguarde alguns instantes."
        )

        self._worker = OcrPdfWorker(tmp_pdf_path, out_path)
        self._worker.finished.connect(self._on_ocr_pdf_finished)
        self._worker.error.connect(self._on_worker_error)
        self._worker.start()

    def _on_ocr_pdf_finished(self, out_path):
        self._close_progress()
        size_mb = os.path.getsize(out_path) / (1024 * 1024)
        resp = QMessageBox.question(
            self,
            "OCR Concluído",
            f"PDF pesquisável salvo com sucesso!\nTamanho: {size_mb:.2f} MB\n\nDeseja abrir o arquivo agora?",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.Yes
        )
        if resp == QMessageBox.Yes:
            QDesktopServices.openUrl(QUrl.fromLocalFile(out_path))

    def export_docx(self):
        if not HAS_PDF2DOCX:
            QMessageBox.critical(
                self, "Dependência Ausente",
                "A biblioteca 'pdf2docx' não está instalada no ambiente virtual."
            )
            return

        if self.list_widget.count() == 0:
            QMessageBox.warning(self, "Aviso", "Nenhuma página para converter.")
            return

        out_path, _ = QFileDialog.getSaveFileName(
            self, "Exportar para Word (.docx)", f"{self._default_output_basename()}.docx", "Documentos Word (*.docx)"
        )
        if not out_path:
            return
        if not out_path.lower().endswith(".docx"):
            out_path += ".docx"

        out_doc, is_scanned = self._build_assembled_document()
        run_ocr = False

        if is_scanned:
            if HAS_OCRMYPDF:
                reply = QMessageBox.question(
                    self,
                    "PDF Escaneado Detectado",
                    "Uma ou mais páginas parecem ser imagens escaneadas (sem texto selecionável).\n\n"
                    "Deseja aplicar OCR em português automaticamente antes de converter para Word?",
                    QMessageBox.Yes | QMessageBox.No | QMessageBox.Cancel,
                    QMessageBox.Yes
                )
                if reply == QMessageBox.Cancel:
                    out_doc.close()
                    return
                run_ocr = (reply == QMessageBox.Yes)
            else:
                QMessageBox.warning(
                    self,
                    "PDF Escaneado",
                    "Este PDF parece ser escaneado e o 'ocrmypdf' não está instalado.\n"
                    "O arquivo Word será gerado apenas com imagens."
                )

        with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as tmp:
            tmp_pdf_path = tmp.name
        out_doc.save(tmp_pdf_path)
        out_doc.close()

        self._show_progress(
            "Exportando para Word",
            "Preparando conversão para Word editável (.docx)..."
        )

        self._worker = DocxExportWorker(tmp_pdf_path, out_path, run_ocr=run_ocr)
        self._worker.status.connect(self._progress_dialog.setLabelText)
        self._worker.finished.connect(self._on_docx_finished)
        self._worker.error.connect(self._on_worker_error)
        self._worker.start()

    def _on_docx_finished(self, out_path, ocr_applied):
        self._close_progress()
        size_mb = os.path.getsize(out_path) / (1024 * 1024)
        extra = "\n(OCR em português aplicado antes da conversão)" if ocr_applied else ""

        resp = QMessageBox.question(
            self,
            "Conversão Concluída",
            f"Documento Word salvo com sucesso!\nTamanho: {size_mb:.2f} MB{extra}\n\n"
            "Deseja abrir o arquivo agora?",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.Yes
        )
        if resp == QMessageBox.Yes:
            QDesktopServices.openUrl(QUrl.fromLocalFile(out_path))

    def _on_worker_error(self, err_msg):
        self._close_progress()
        QMessageBox.critical(
            self, "Erro no Processamento", f"Ocorreu um erro durante a operação:\n{err_msg}"
        )


if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = PDFStudio(sys.argv[1:])
    window.showMaximized()
    sys.exit(app.exec_())

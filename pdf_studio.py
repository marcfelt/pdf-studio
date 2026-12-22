import sys
import os
import json
import shutil
import tempfile
import subprocess
from datetime import datetime
import pymupdf
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QListWidget, QListWidgetItem,
    QToolBar, QFileDialog, QComboBox, QLabel, QMessageBox,
    QAbstractItemView, QAction, QShortcut, QProgressDialog,
    QToolButton, QMenu, QDialog, QVBoxLayout, QHBoxLayout,
    QPushButton, QScrollArea, QInputDialog, QStatusBar, QLineEdit,
    QFormLayout, QCheckBox, QDialogButtonBox
)
from PyQt5.QtGui import (
    QIcon, QPixmap, QImage, QKeySequence, QDesktopServices, QPainter, QTransform, QColor
)
from PyQt5.QtCore import Qt, QSize, QThread, pyqtSignal, QUrl, QByteArray, QTranslator, QLocale, QLibraryInfo
from PyQt5.QtSvg import QSvgRenderer

try:
    from pdf2docx import Converter as DocxConverter
    HAS_PDF2DOCX = True
except ImportError:
    HAS_PDF2DOCX = False

HAS_OCRMYPDF = shutil.which("ocrmypdf") is not None
HAS_LIBREOFFICE = shutil.which("libreoffice") is not None
APP_VERSION = "1.9.0"

IMAGE_EXTS = (".png", ".jpg", ".jpeg", ".bmp", ".webp", ".tif", ".tiff")
CONFIG_DIR = os.path.expanduser("~/.config/pdf-studio")
RECENT_FILE = os.path.join(CONFIG_DIR, "recent.json")
SETTINGS_FILE = os.path.join(CONFIG_DIR, "settings.json")
SESSION_FILE = os.path.join(CONFIG_DIR, "session.json")

SVG_ICONS = {
    "add": '<path d="M12 5v14M5 12h14"/>',
    "batch": '<path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/><path d="M12 11v6M9.5 14.5L12 17l2.5-2.5"/>',
    "tools": '<path d="M14.7 6.3a1 1 0 0 0 0 1.4l1.6 1.6a1 1 0 0 0 1.4 0l3.77-3.77a6 6 0 0 1-7.94 7.94l-6.91 6.91a2.12 2.12 0 0 1-3-3l6.91-6.91a6 6 0 0 1 7.94-7.94l-3.76 3.76z"/>',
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
    "moon": '<path d="M21 12.79A9 9 0 1 1 11.21 3 7 7 0 0 0 21 12.79z"/>',
    "sun": '<circle cx="12" cy="12" r="5"/><path d="M12 1v2M12 21v2M4.22 4.22l1.42 1.42M18.36 18.36l1.42 1.42M1 12h2M21 12h2M4.22 19.78l1.42-1.42M18.36 5.64l1.42-1.42"/>',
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


def make_blank_page_icon(width=150, height=210):
    pix = QPixmap(width, height)
    pix.fill(Qt.white)
    painter = QPainter(pix)
    painter.setPen(Qt.lightGray)
    painter.drawRect(0, 0, width - 1, height - 1)
    painter.end()
    return QIcon(pix)


class PagePreviewDialog(QDialog):
    def __init__(self, list_widget, current_row, rotate_callback, parent=None):
        super().__init__(parent)
        self.list_widget = list_widget
        self.current_row = current_row
        self.rotate_callback = rotate_callback
        self.scale = 1.0
        self.fit_mode = True
        self.resize(960, 920)

        self.setStyleSheet("""
            QDialog { background-color: #2B303A; }
            QPushButton {
                background-color: #3B4252; color: #ECEFF4;
                border: 1px solid #4C566A; border-radius: 6px;
                padding: 5px 10px; font-size: 12px; font-weight: 500;
            }
            QPushButton:hover { background-color: #4C566A; }
            QPushButton:disabled { color: #6B7280; background-color: #323844; }
            QPushButton#btn_close {
                background-color: #3B82F6; border-color: #2563EB; color: #FFFFFF;
            }
            QPushButton#btn_close:hover { background-color: #2563EB; }
            QLabel#lbl_info { color: #E5E9F0; font-size: 12px; font-weight: 600; }
            QScrollArea, QWidget#scroll_content { background-color: #2B303A; border: none; }
        """)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 10, 12, 12)
        layout.setSpacing(10)

        bar = QHBoxLayout()
        bar.setSpacing(6)

        self.btn_prev = QPushButton("◀ Anterior")
        self.btn_prev.clicked.connect(lambda: self._step(-1))
        self.btn_next = QPushButton("Próxima ▶")
        self.btn_next.clicked.connect(lambda: self._step(1))

        self.btn_rot_l = QPushButton("-90°")
        self.btn_rot_l.setIcon(make_svg_icon("rot_l", color="#ECEFF4", size=15))
        self.btn_rot_l.clicked.connect(lambda: self._rotate_current(-90))

        self.btn_rot_r = QPushButton("+90°")
        self.btn_rot_r.setIcon(make_svg_icon("rot_r", color="#ECEFF4", size=15))
        self.btn_rot_r.clicked.connect(lambda: self._rotate_current(90))

        btn_copy_txt = QPushButton("Copiar texto")
        btn_copy_txt.setIcon(make_svg_icon("copy", color="#ECEFF4", size=15))
        btn_copy_txt.clicked.connect(self._copy_page_text)

        btn_out = QPushButton("−")
        btn_out.clicked.connect(lambda: self._zoom(-0.2))
        self.lbl_zoom = QLabel("100%")
        self.lbl_zoom.setObjectName("lbl_info")
        self.lbl_zoom.setMinimumWidth(42)
        self.lbl_zoom.setAlignment(Qt.AlignCenter)
        btn_in = QPushButton("+")
        btn_in.clicked.connect(lambda: self._zoom(0.2))
        btn_fit = QPushButton("Ajustar")
        btn_fit.clicked.connect(self._fit_to_window)

        btn_close = QPushButton("Fechar (Esc)")
        btn_close.setObjectName("btn_close")
        btn_close.clicked.connect(self.close)

        for w in (self.btn_prev, self.btn_next, self.btn_rot_l, self.btn_rot_r, btn_copy_txt):
            bar.addWidget(w)
        bar.addStretch()
        for w in (btn_out, self.lbl_zoom, btn_in, btn_fit, btn_close):
            bar.addWidget(w)
        layout.addLayout(bar)

        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.scroll.setAlignment(Qt.AlignCenter)
        self.scroll_content = QWidget()
        self.scroll_content.setObjectName("scroll_content")
        sc_layout = QVBoxLayout(self.scroll_content)
        sc_layout.setAlignment(Qt.AlignCenter)
        sc_layout.setContentsMargins(20, 14, 20, 14)

        self.lbl_img = QLabel()
        self.lbl_img.setAlignment(Qt.AlignCenter)
        self.lbl_img.setStyleSheet("background-color: #FFFFFF; border: 1px solid #1E222A;")
        sc_layout.addWidget(self.lbl_img)
        self.scroll.setWidget(self.scroll_content)
        layout.addWidget(self.scroll)

        QShortcut(QKeySequence(Qt.Key_Left), self).activated.connect(lambda: self._step(-1))
        QShortcut(QKeySequence(Qt.Key_Right), self).activated.connect(lambda: self._step(1))

        self._render()

    def _current_item(self):
        return self.list_widget.item(self.current_row)

    def _step(self, delta):
        new_row = self.current_row + delta
        if 0 <= new_row < self.list_widget.count():
            self.current_row = new_row
            self.fit_mode = True
            self._render()

    def _rotate_current(self, angle):
        item = self._current_item()
        if not item:
            return
        self.rotate_callback(item, angle)
        self._render()

    def _copy_page_text(self):
        item = self._current_item()
        if not item:
            return
        meta = item.data(Qt.UserRole)
        if meta.get("type", "pdf") != "pdf":
            QMessageBox.information(self, "Copiar texto", "Esta página não é um PDF com texto.")
            return
        doc = pymupdf.open(meta["path"])
        text = doc[meta["page"]].get_text("text").strip()
        doc.close()
        if text:
            QApplication.clipboard().setText(text)
            QMessageBox.information(self, "Copiar texto", "Texto da página copiado para a área de transferência!")
        else:
            QMessageBox.information(self, "Copiar texto", "Nenhum texto selecionável encontrado nesta página.")

    def _fit_to_window(self):
        self.fit_mode = True
        self._render()

    def _zoom(self, delta):
        self.fit_mode = False
        self.scale = max(0.4, min(3.5, round(self.scale + delta, 2)))
        self._render()

    def wheelEvent(self, event):
        if event.modifiers() & Qt.ControlModifier:
            delta = event.angleDelta().y()
            self._zoom(0.15 if delta > 0 else -0.15)
            event.accept()
        else:
            super().wheelEvent(event)

    def _render(self):
        total = self.list_widget.count()
        self.btn_prev.setEnabled(self.current_row > 0)
        self.btn_next.setEnabled(self.current_row < total - 1)

        item = self._current_item()
        if not item:
            return
        meta = item.data(Qt.UserRole)
        title = item.text().replace("\n", " — ")
        self.setWindowTitle(f"Pré-visualização ({self.current_row + 1}/{total}): {title}")

        kind = meta.get("type", "pdf")
        avail_w = max(400, self.scroll.viewport().width() - 60)
        avail_h = max(400, self.scroll.viewport().height() - 50)

        if kind == "blank":
            if self.fit_mode:
                self.scale = min(avail_w / 595.0, avail_h / 842.0)
            pix = QPixmap(int(595 * self.scale), int(842 * self.scale))
            pix.fill(Qt.white)
            self.lbl_img.setPixmap(pix)
            self.lbl_zoom.setText(f"{int(self.scale * 100)}%")
            return

        if kind == "image":
            img = QImage(meta["path"])
            if not img.isNull():
                pix = QPixmap.fromImage(img)
                if meta.get("rotation", 0) % 360 != 0:
                    pix = pix.transformed(QTransform().rotate(meta["rotation"]))
                if self.fit_mode:
                    self.scale = min(avail_w / max(1, pix.width()), avail_h / max(1, pix.height()), 1.0)
                target_w = max(120, int(pix.width() * self.scale))
                self.lbl_img.setPixmap(pix.scaledToWidth(target_w, Qt.SmoothTransformation))
                self.lbl_zoom.setText(f"{int(self.scale * 100)}%")
            return

        doc = pymupdf.open(meta["path"])
        page = doc[meta["page"]]
        page.set_rotation(meta["rotation"])
        rect = page.rect
        if self.fit_mode:
            self.scale = min(avail_w / max(1, rect.width), avail_h / max(1, rect.height))
        self.scale = max(0.4, min(3.5, self.scale))
        pm = page.get_pixmap(matrix=pymupdf.Matrix(self.scale, self.scale))
        qimg = QImage(pm.samples, pm.width, pm.height, pm.stride, QImage.Format_RGB888)
        self.lbl_img.setPixmap(QPixmap.fromImage(qimg))
        self.lbl_zoom.setText(f"{int(self.scale * 100)}%")
        doc.close()


class ComparePdfsDialog(QDialog):
    def __init__(self, path_a, path_b, parent=None):
        super().__init__(parent)
        self.setWindowTitle(
            f"Comparar PDFs: {os.path.basename(path_a)}  vs  {os.path.basename(path_b)}"
        )
        self.resize(1280, 860)
        self.doc_a = pymupdf.open(path_a)
        self.doc_b = pymupdf.open(path_b)
        self.page_idx = 0
        self.max_pages = max(len(self.doc_a), len(self.doc_b))

        self.setStyleSheet("""
            QDialog { background-color: #2B303A; }
            QPushButton {
                background-color: #3B4252; color: #ECEFF4;
                border: 1px solid #4C566A; border-radius: 6px;
                padding: 5px 12px; font-size: 12px; font-weight: 500;
            }
            QPushButton:hover { background-color: #4C566A; }
            QLabel { color: #E5E9F0; font-size: 12px; font-weight: 600; }
            QScrollArea { background-color: #2B303A; border: 1px solid #3B4252; }
        """)

        layout = QVBoxLayout(self)
        bar = QHBoxLayout()
        self.btn_prev = QPushButton("◀ Anterior")
        self.btn_prev.clicked.connect(lambda: self._step(-1))
        self.btn_next = QPushButton("Próxima ▶")
        self.btn_next.clicked.connect(lambda: self._step(1))
        self.lbl_pos = QLabel()
        btn_close = QPushButton("Fechar")
        btn_close.clicked.connect(self.close)
        bar.addWidget(self.btn_prev)
        bar.addWidget(self.btn_next)
        bar.addWidget(self.lbl_pos)
        bar.addStretch()
        bar.addWidget(btn_close)
        layout.addLayout(bar)

        panes = QHBoxLayout()
        self.lbl_a = QLabel()
        self.lbl_a.setAlignment(Qt.AlignCenter)
        self.lbl_b = QLabel()
        self.lbl_b.setAlignment(Qt.AlignCenter)
        sc_a = QScrollArea()
        sc_a.setWidgetResizable(True)
        sc_a.setWidget(self.lbl_a)
        sc_b = QScrollArea()
        sc_b.setWidgetResizable(True)
        sc_b.setWidget(self.lbl_b)
        panes.addWidget(sc_a)
        panes.addWidget(sc_b)
        layout.addLayout(panes)

        QShortcut(QKeySequence(Qt.Key_Left), self).activated.connect(lambda: self._step(-1))
        QShortcut(QKeySequence(Qt.Key_Right), self).activated.connect(lambda: self._step(1))
        self._render()

    def _step(self, delta):
        new_idx = self.page_idx + delta
        if 0 <= new_idx < self.max_pages:
            self.page_idx = new_idx
            self._render()

    def _render_doc_page(self, doc, idx):
        if idx >= len(doc):
            return None
        pm = doc[idx].get_pixmap(matrix=pymupdf.Matrix(1.15, 1.15))
        qimg = QImage(pm.samples, pm.width, pm.height, pm.stride, QImage.Format_RGB888)
        return QPixmap.fromImage(qimg)

    def _render(self):
        self.btn_prev.setEnabled(self.page_idx > 0)
        self.btn_next.setEnabled(self.page_idx < self.max_pages - 1)
        self.lbl_pos.setText(f"Página {self.page_idx + 1} de {self.max_pages}")
        pa = self._render_doc_page(self.doc_a, self.page_idx)
        pb = self._render_doc_page(self.doc_b, self.page_idx)
        if pa:
            self.lbl_a.setPixmap(pa)
        else:
            self.lbl_a.setText("(Sem esta página)")
        if pb:
            self.lbl_b.setPixmap(pb)
        else:
            self.lbl_b.setText("(Sem esta página)")

    def closeEvent(self, event):
        self.doc_a.close()
        self.doc_b.close()
        super().closeEvent(event)


class SaveOptionsDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Opções de Salvamento do PDF")
        self.resize(440, 290)

        layout = QVBoxLayout(self)
        form = QFormLayout()

        self.chk_num = QCheckBox("Adicionar numeração (Página X de Y)")
        form.addRow(self.chk_num)

        self.chk_wm = QCheckBox("Adicionar marca d'água diagonal")
        form.addRow(self.chk_wm)

        self.edit_wm = QLineEdit("CONFIDENCIAL")
        self.edit_wm.setEnabled(False)
        self.chk_wm.toggled.connect(self.edit_wm.setEnabled)
        form.addRow("Texto da marca:", self.edit_wm)

        self.chk_clean_meta = QCheckBox("Remover metadados (autor, título, datas ocultas)")
        form.addRow(self.chk_clean_meta)

        self.chk_separate = QCheckBox("Salvar em PDFs separados (um por arquivo original)")
        form.addRow(self.chk_separate)

        self.chk_pwd = QCheckBox("Proteger PDF com senha (AES-256)")
        form.addRow(self.chk_pwd)

        self.edit_pwd = QLineEdit()
        self.edit_pwd.setEchoMode(QLineEdit.Password)
        self.edit_pwd.setEnabled(False)
        self.chk_pwd.toggled.connect(self.edit_pwd.setEnabled)
        form.addRow("Senha:", self.edit_pwd)

        layout.addLayout(form)

        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def get_options(self):
        return {
            "page_numbers": self.chk_num.isChecked(),
            "watermark": self.edit_wm.text().strip() if self.chk_wm.isChecked() else "",
            "clean_meta": self.chk_clean_meta.isChecked(),
            "separate": self.chk_separate.isChecked(),
            "password": self.edit_pwd.text() if self.chk_pwd.isChecked() else "",
        }


class BatchToPdfWorker(QThread):
    status = pyqtSignal(str)
    finished = pyqtSignal(list, list)

    def __init__(self, file_paths, out_dir):
        super().__init__()
        self.file_paths = file_paths
        self.out_dir = out_dir

    def run(self):
        generated, failed = [], []
        total = len(self.file_paths)
        for idx, src_path in enumerate(self.file_paths, start=1):
            name = os.path.basename(src_path)
            base = os.path.splitext(name)[0]
            expected_pdf = os.path.join(self.out_dir, f"{base}.pdf")
            self.status.emit(f"Convertendo ({idx}/{total}) via LibreOffice:\n{name}")
            cmd = ["libreoffice", "--headless", "--convert-to", "pdf", "--outdir", self.out_dir, src_path]
            try:
                res = subprocess.run(cmd, capture_output=True, text=True)
                if res.returncode == 0 and os.path.isfile(expected_pdf):
                    generated.append(expected_pdf)
                else:
                    err = res.stderr.strip() or res.stdout.strip() or f"Código {res.returncode}"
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
                self.status.emit("Aplicando reconhecimento de texto (OCR em português)...")
                with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as tmp_ocr:
                    ocr_pdf_path = tmp_ocr.name
                cmd = ["ocrmypdf", "-l", "por", "--skip-text", "--optimize", "1", self.temp_pdf_path, ocr_pdf_path]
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
            cmd = ["ocrmypdf", "-l", "por", "--skip-text", "--optimize", "1", self.temp_pdf_path, self.out_pdf_path]
            res = subprocess.run(cmd, capture_output=True, text=True)
            if res.returncode != 0:
                raise RuntimeError(res.stderr.strip() or "Falha ao aplicar OCR.")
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
    def __init__(self, zoom_callback, before_drop_callback=None, after_drop_callback=None,
                 external_files_callback=None, parent=None):
        super().__init__(parent)
        self.zoom_callback = zoom_callback
        self.before_drop_callback = before_drop_callback
        self.after_drop_callback = after_drop_callback
        self.external_files_callback = external_files_callback
        self.setAcceptDrops(True)

    def wheelEvent(self, event):
        if event.modifiers() & Qt.ControlModifier:
            delta = event.angleDelta().y()
            self.zoom_callback(0.15 if delta > 0 else -0.15)
            event.accept()
        else:
            super().wheelEvent(event)

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            super().dragEnterEvent(event)

    def dragMoveEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            super().dragMoveEvent(event)

    def dropEvent(self, event):
        if event.mimeData().hasUrls() and event.source() != self:
            paths = [u.toLocalFile() for u in event.mimeData().urls() if u.isLocalFile()]
            if paths and self.external_files_callback:
                self.external_files_callback(paths)
            event.acceptProposedAction()
            return
        if event.source() == self and self.before_drop_callback:
            self.before_drop_callback()
        super().dropEvent(event)
        if self.after_drop_callback:
            self.after_drop_callback()


class PDFStudio(QMainWindow):
    def __init__(self, initial_files=None):
        super().__init__()
        self.setWindowTitle(f"PDF Studio v{APP_VERSION} - Organizar, Converter & OCR")
        self.resize(1240, 760)
        self._settings = self._load_settings()
        self.zoom_factor = float(self._settings.get('zoom_factor', 1.0))
        self.dark_mode = bool(self._settings.get('dark_mode', False))
        self._last_dir = self._settings.get('last_dir', '')

        self._undo_stack = []
        self._redo_stack = []
        self._max_history = 50
        self._icon_cache = {}
        self._tb_icon_specs = []
        self._worker = None
        self._progress_dialog = None
        self._last_batch_out_dir = ""
        self._recent_files = self._load_recent_files()

        self.list_widget = PageListWidget(
            self.change_zoom,
            before_drop_callback=self._record_undo_state,
            after_drop_callback=self._renumber_items,
            external_files_callback=self.handle_external_files
        )
        self.list_widget.setViewMode(QListWidget.IconMode)
        self.list_widget.setResizeMode(QListWidget.Adjust)
        self.list_widget.setMovement(QListWidget.Snap)
        self.list_widget.setDragDropMode(QAbstractItemView.InternalMove)
        self.list_widget.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.list_widget.setSpacing(12)
        self.list_widget.itemSelectionChanged.connect(self._update_status_bar)
        self.list_widget.itemDoubleClicked.connect(self.preview_item)
        self.list_widget.setContextMenuPolicy(Qt.CustomContextMenu)
        self.list_widget.customContextMenuRequested.connect(self._show_item_context_menu)
        self._apply_grid_dimensions()
        self.setCentralWidget(self.list_widget)

        self.status_bar = QStatusBar()
        self.setStatusBar(self.status_bar)
        self.lbl_status = QLabel("Total: 0 página(s)  |  Selecionadas: 0")
        self.status_bar.addPermanentWidget(self.lbl_status)

        QShortcut(QKeySequence.Open, self).activated.connect(self.dialog_add_files)
        QShortcut(QKeySequence.Save, self).activated.connect(self.save_pdf)
        QShortcut(QKeySequence.SelectAll, self.list_widget).activated.connect(self.list_widget.selectAll)
        QShortcut(QKeySequence(Qt.Key_Delete), self.list_widget).activated.connect(self.remove_selected)
        QShortcut(QKeySequence.Undo, self).activated.connect(self.undo)
        QShortcut(QKeySequence.Redo, self).activated.connect(self.redo)
        QShortcut(QKeySequence("Ctrl+Y"), self).activated.connect(self.redo)
        QShortcut(QKeySequence("Ctrl+D"), self.list_widget).activated.connect(self.duplicate_selected)
        QShortcut(QKeySequence.Find, self).activated.connect(self.search_text_in_pages)

        self._apply_theme()
        self._setup_toolbar()
        self._update_history_actions()
        self._update_status_bar()

        if initial_files:
            self.handle_external_files(initial_files, record_history=False)

    # --- Recentes ---

    def _load_recent_files(self):
        try:
            if os.path.isfile(RECENT_FILE):
                with open(RECENT_FILE, "r", encoding="utf-8") as f:
                    data = json.load(f)
                    return [p for p in data if os.path.isfile(p)][:5]
        except Exception:
            pass
        return []

    def _add_recent_file(self, path):
        if not path or not os.path.isfile(path):
            return
        if path in self._recent_files:
            self._recent_files.remove(path)
        self._recent_files.insert(0, path)
        self._recent_files = self._recent_files[:5]
        try:
            os.makedirs(CONFIG_DIR, exist_ok=True)
            with open(RECENT_FILE, "w", encoding="utf-8") as f:
                json.dump(self._recent_files, f)
        except Exception:
            pass
        self._rebuild_recent_menu()

    def _rebuild_recent_menu(self):
        if not hasattr(self, "recent_menu"):
            return
        self.recent_menu.clear()
        if not self._recent_files:
            empty = self.recent_menu.addAction("(Nenhum arquivo recente)")
            empty.setEnabled(False)
            return
        for path in self._recent_files:
            act = self.recent_menu.addAction(os.path.basename(path))
            act.setToolTip(path)
            act.triggered.connect(lambda checked=False, p=path: self.load_pdf(p))

    # --- Tema Claro / Escuro ---

    def _apply_theme(self):
        if self.dark_mode:
            self.setStyleSheet("""
                QMainWindow { background-color: #1E222A; }
                QDialog, QMessageBox {
                    background-color: #252A34; color: #E5E9F0;
                }
                QMessageBox QLabel, QDialog QLabel {
                    color: #E5E9F0; background: transparent;
                }
                QMessageBox QPushButton, QDialog QPushButton {
                    background-color: #3B4252; color: #ECEFF4;
                    border: 1px solid #4C566A; border-radius: 6px;
                    padding: 5px 14px; font-size: 12px;
                }
                QMessageBox QPushButton:hover, QDialog QPushButton:hover {
                    background-color: #4C566A;
                }
                QMenuBar {
                    background-color: #1F242D; color: #E5E9F0;
                    border-bottom: 1px solid #3B4252; padding: 2px 6px; font-size: 12px;
                }
                QMenuBar::item { background: transparent; padding: 4px 10px; border-radius: 4px; }
                QMenuBar::item:selected { background-color: #323946; }
                QMenu {
                    background-color: #252A34; color: #E5E9F0;
                    border: 1px solid #4C566A; padding: 4px; font-size: 12px;
                }
                QMenu::item { padding: 5px 18px; border-radius: 4px; }
                QMenu::item:selected { background-color: #3B82F6; color: #FFFFFF; }
                QToolButton::menu-button { border: none; width: 14px; background: transparent; }
                QToolButton::menu-indicator { image: none; width: 0px; }
                QToolBar {
                    background-color: #252A34; border-bottom: 1px solid #3B4252;
                    padding: 5px 8px; spacing: 4px;
                }
                QToolBar::separator { background-color: #3B4252; width: 1px; margin: 5px 6px; }
                QToolButton {
                    background-color: transparent; border: 1px solid transparent;
                    border-radius: 6px; padding: 5px 8px; color: #E5E9F0;
                    font-size: 12px; font-weight: 500;
                }
                QToolButton:hover { background-color: #323946; border-color: #4C566A; }
                QToolButton:disabled { color: #6B7280; }
                
                QCheckBox {
                    color: #E5E9F0; spacing: 8px; font-size: 12px;
                }
                QCheckBox::indicator {
                    width: 16px; height: 16px; border-radius: 4px;
                    border: 1px solid #6B7280; background-color: #2E3440;
                }
                QCheckBox::indicator:hover {
                    border-color: #60A5FA;
                }
                QCheckBox::indicator:checked {
                    background-color: #3B82F6; border: 1px solid #60A5FA;
                }
                QLineEdit {
                    background-color: #2E3440; color: #E5E9F0;
                    border: 1px solid #4C566A; border-radius: 5px; padding: 4px 8px;
                }
                QLineEdit:disabled {
                    background-color: #232832; color: #6B7280; border-color: #3B4252;
                }
                QComboBox QAbstractItemView {
                    background-color: #252A34; color: #E5E9F0;
                    border: 1px solid #4C566A; selection-background-color: #3B82F6;
                    selection-color: #FFFFFF; outline: none;
                }
                QComboBox {
                    background-color: #2E3440; border: 1px solid #4C566A;
                    border-radius: 6px; padding: 4px 8px; color: #E5E9F0; font-size: 12px;
                }
                QLabel { color: #E5E9F0; font-size: 12px; font-weight: 500; }
                QListWidget { background-color: #1E222A; border: none; padding: 10px; }
                QListWidget::item { border-radius: 6px; padding: 6px; color: #E5E9F0; }
                QListWidget::item:selected {
                    background-color: #2C4A70; border: 1px solid #60A5FA; color: #FFFFFF;
                }
                QListWidget::item:hover:!selected { background-color: #2A303C; }
                QStatusBar {
                    background-color: #252A34; border-top: 1px solid #3B4252;
                    color: #CBD5E1; font-size: 12px; padding: 2px 8px;
                }
            """)
        else:
            self.setStyleSheet("""
                
                
                QDialog, QMessageBox {
                    background-color: #FFFFFF; color: #1F2937;
                }
                QMessageBox QLabel, QDialog QLabel {
                    color: #1F2937; background: transparent;
                }
                QMenuBar {
                    background-color: #FFFFFF; color: #1F2937;
                    border-bottom: 1px solid #E2E8F0; padding: 2px 6px; font-size: 12px;
                }
                QMenuBar::item { background: transparent; padding: 4px 10px; border-radius: 4px; }
                QMenuBar::item:selected { background-color: #E2E8F0; }
                QMenu {
                    background-color: #FFFFFF; color: #1F2937;
                    border: 1px solid #CBD5E1; padding: 4px; font-size: 12px;
                }
                QMenu::item { padding: 5px 18px; border-radius: 4px; }
                QMenu::item:selected { background-color: #DBEAFE; color: #1E3A8A; }
                QToolButton::menu-button { border: none; width: 14px; background: transparent; }
                QToolButton::menu-indicator { image: none; width: 0px; }
                QToolBar {
                    background-color: #F4F6F9; border-bottom: 1px solid #D5DCE6;
                    padding: 5px 8px; spacing: 4px;
                }
                QToolBar::separator { background-color: #CBD3DE; width: 1px; margin: 5px 6px; }
                QToolButton {
                    background-color: transparent; border: 1px solid transparent;
                    border-radius: 6px; padding: 5px 8px; color: #1F2937;
                    font-size: 12px; font-weight: 500;
                }
                QToolButton:hover { background-color: #E3E8F0; border-color: #CBD5E1; }
                QToolButton:pressed { background-color: #D1D9E6; }
                QToolButton:disabled { color: #9CA3AF; }
                
                QCheckBox {
                    color: #1F2937; spacing: 8px; font-size: 12px;
                }
                QCheckBox::indicator {
                    width: 16px; height: 16px; border-radius: 4px;
                    border: 1px solid #94A3B8; background-color: #FFFFFF;
                }
                QCheckBox::indicator:hover {
                    border-color: #3B82F6;
                }
                QCheckBox::indicator:checked {
                    background-color: #2563EB; border: 1px solid #2563EB;
                }
                QLineEdit {
                    background-color: #FFFFFF; color: #1F2937;
                    border: 1px solid #CBD5E1; border-radius: 5px; padding: 4px 8px;
                }
                QLineEdit:disabled {
                    background-color: #F1F5F9; color: #94A3B8;
                }
                QComboBox QAbstractItemView {
                    background-color: #FFFFFF; color: #1F2937;
                    border: 1px solid #CBD5E1; selection-background-color: #DBEAFE;
                    selection-color: #1E3A8A; outline: none;
                }
                QComboBox {
                    background-color: #FFFFFF; border: 1px solid #CBD5E1;
                    border-radius: 6px; padding: 4px 8px; color: #1F2937; font-size: 12px;
                }
                QComboBox:hover { border-color: #3B82F6; }
                QLabel { color: #374151; font-size: 12px; font-weight: 500; }
                QListWidget { background-color: #ECEFF4; border: none; padding: 10px; }
                QListWidget::item { border-radius: 6px; padding: 6px; color: #1F2937; }
                QListWidget::item:selected {
                    background-color: #DBEAFE; border: 1px solid #3B82F6; color: #1E3A8A;
                }
                QListWidget::item:hover:!selected { background-color: #E2E8F0; }
                QStatusBar {
                    background-color: #F4F6F9; border-top: 1px solid #D5DCE6;
                    color: #475569; font-size: 12px; padding: 2px 8px;
                }
            """)

    def toggle_dark_mode(self):
        self.dark_mode = not self.dark_mode
        self._apply_theme()
        self._save_settings()
        self._refresh_tb_icons()

    def _apply_grid_dimensions(self):
        icon_w = int(150 * self.zoom_factor)
        icon_h = int(210 * self.zoom_factor)
        self.list_widget.setIconSize(QSize(icon_w, icon_h))
        self.list_widget.setGridSize(QSize(icon_w + 30, icon_h + 48))

    def _dark_color_for(self, light_color):
        mapping = {
            "#2563EB": "#60A5FA",  # Adicionar / Salvar
            "#0F766E": "#2DD4BF",  # Lote -> PDF
            "#475569": "#E5E9F0",  # Desfazer / Refazer / Zoom / Tema
            "#334155": "#E5E9F0",  # Girar / Duplicar
            "#DC2626": "#F87171",  # Remover
            "#7C3AED": "#A78BFA",  # OCR
            "#1D4ED8": "#60A5FA",  # Word
        }
        return mapping.get(light_color, "#E5E9F0")

    def _add_tb_action(self, tb, icon_name, text, tooltip, callback, color="#334155", icon_only=False):
        dark_col = self._dark_color_for(color)
        use_color = dark_col if self.dark_mode else color
        icon = make_svg_icon(icon_name, color=use_color, size=19)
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
        self._tb_icon_specs.append((action, icon_name, color, dark_col))
        return action

    def _refresh_tb_icons(self):
        for action, icon_name, light_col, dark_col in self._tb_icon_specs:
            if action is getattr(self, "act_theme", None):
                action.setIcon(
                    make_svg_icon(
                        "sun" if self.dark_mode else "moon",
                        color="#FBBF24" if self.dark_mode else "#475569",
                        size=19
                    )
                )
            else:
                action.setIcon(
                    make_svg_icon(icon_name, color=dark_col if self.dark_mode else light_col, size=19)
                )

    def _setup_toolbar(self):
        menubar = self.menuBar()
        menubar.clear()

        # --- Menu Arquivo ---
        m_file = menubar.addMenu("Arquivo")
        m_file.addAction("Adicionar Arquivos… (Ctrl+O)", self.dialog_add_files)
        m_file.addAction("Inserir imagem(ns) como página…", self.dialog_add_images)
        if hasattr(self, "merge_folder_alphabetical"):
            m_file.addAction("Mesclar pasta inteira (ordem alfabética)…", self.merge_folder_alphabetical)
        self.recent_menu = m_file.addMenu("Arquivos recentes")
        self._rebuild_recent_menu()
        m_file.addSeparator()
        m_file.addAction("Conversão em Lote (Office → PDF)…", self.batch_convert_to_pdf)
        m_file.addSeparator()
        m_file.addAction("Salvar PDF final… (Ctrl+S)", self.save_pdf)
        m_file.addAction("Salvar PDF Pesquisável (OCR)…", self.export_searchable_pdf)
        m_file.addAction("Exportar para Word (.docx)…", self.export_docx)
        m_file.addAction("Exportar páginas para imagem (PNG/JPG)…", self.export_to_images)
        m_file.addSeparator()
        m_file.addAction("Imprimir direto…", self.print_assembled_pdf)
        m_file.addSeparator()
        m_file.addAction("Sair", self.close)

        # --- Menu Editar ---
        m_edit = menubar.addMenu("Editar")
        m_edit.addAction("Desfazer (Ctrl+Z)", self.undo)
        m_edit.addAction("Refazer (Ctrl+Y)", self.redo)
        m_edit.addSeparator()
        m_edit.addAction("Girar -90°", lambda: self.rotate_selected(-90))
        m_edit.addAction("Girar +90°", lambda: self.rotate_selected(90))
        m_edit.addAction("Duplicar selecionadas (Ctrl+D)", self.duplicate_selected)
        m_edit.addAction("Remover selecionadas (Del)", self.remove_selected)
        m_edit.addSeparator()
        m_edit.addAction("Selecionar todas (Ctrl+A)", self.list_widget.selectAll)
        m_edit.addAction("Selecionar páginas ímpares", lambda: self.select_parity(odd=True))
        m_edit.addAction("Selecionar páginas pares", lambda: self.select_parity(odd=False))
        m_edit.addAction("Mover selecionadas para o início", self.move_selected_to_start)
        m_edit.addAction("Mover selecionadas para o fim", self.move_selected_to_end)
        m_edit.addAction("Inverter ordem das páginas", self.reverse_order)
        m_edit.addSeparator()
        m_edit.addAction("Limpar todas as páginas", self.clear_all_pages)

        # --- Menu Ferramentas ---
        m_tools = menubar.addMenu("Ferramentas")
        m_tools.addAction("Extrair páginas selecionadas…", self.extract_selected_pdf)
        m_tools.addAction("Dividir PDF em vários arquivos…", self.split_pdf)
        m_tools.addAction("Inserir página em branco (A4)", self.insert_blank_page)
        m_tools.addAction("Gerar página de capa (A4)…", self.insert_cover_page)
        m_tools.addAction("Exportar N-up (2 ou 4 págs por folha)…", self.export_nup_pdf)
        m_tools.addAction("Recortar margens brancas (Auto-Crop)", self.toggle_autocrop_selected)
        m_tools.addSeparator()
        m_tools.addAction("Carimbo de texto (PAGO, CONFERIDO…)…", self.apply_text_stamp)
        m_tools.addAction("Carimbar assinatura (PNG)…", self.apply_signature_image)
        if hasattr(self, "apply_redaction_term"):
            m_tools.addAction("Censurar texto com tarja preta…", self.apply_redaction_term)
        if hasattr(self, "search_text_in_pages") or hasattr(self, "compare_two_pdfs"):
            m_tools.addSeparator()
        if hasattr(self, "search_text_in_pages"):
            m_tools.addAction("Buscar texto nas páginas (Ctrl+F)…", self.search_text_in_pages)
        if hasattr(self, "compare_two_pdfs"):
            m_tools.addAction("Comparar 2 PDFs lado a lado…", self.compare_two_pdfs)
        if hasattr(self, "tag_selected"):
            tag_menu = m_tools.addMenu("Etiquetar selecionadas")
            tag_menu.addAction("Amarelo — Revisar", lambda: self.tag_selected("revisar"))
            tag_menu.addAction("Verde — Aprovado", lambda: self.tag_selected("aprovado"))
            tag_menu.addAction("Vermelho — Descartar", lambda: self.tag_selected("descartar"))
            tag_menu.addAction("Limpar etiqueta", lambda: self.tag_selected(None))

        # --- Menu Exibir ---
        m_view = menubar.addMenu("Exibir")
        m_view.addAction("Aumentar zoom", lambda: self.change_zoom(0.15))
        m_view.addAction("Diminuir zoom", lambda: self.change_zoom(-0.15))
        m_view.addSeparator()
        m_view.addAction("Alternar Modo Claro / Escuro", self.toggle_dark_mode)
        m_view.addSeparator()
        fmenu = m_view.addMenu("Filtrar por etiqueta")
        fmenu.addAction("Mostrar todas", lambda: self.filter_by_tag(None))
        fmenu.addAction("Apenas Amarelo — Revisar", lambda: self.filter_by_tag("revisar"))
        fmenu.addAction("Apenas Verde — Aprovado", lambda: self.filter_by_tag("aprovado"))
        fmenu.addAction("Apenas Vermelho — Descartar", lambda: self.filter_by_tag("descartar"))

        # --- Menu Ajuda ---
        m_help = menubar.addMenu("Ajuda")
        m_help.addAction("Atualizar pelo GitHub…", self.update_from_github)
        m_help.addSeparator()
        m_help.addAction("Sobre o PDF Studio…", self.show_about_dialog)

        # --- Barra de Ferramentas enxuta (sem quebrar linha) ---
        tb = QToolBar("Ferramentas")
        tb.setMovable(False)
        tb.setIconSize(QSize(18, 18))
        self.addToolBar(tb)

        self._add_tb_action(
            tb, "add", "Adicionar Arquivos", "Adicionar PDFs, imagens, Word, planilhas ou apresentações (Ctrl+O)",
            self.dialog_add_files, color="#2563EB"
        )

        tb.addSeparator()

        self.act_undo = self._add_tb_action(
            tb, "undo", "", "Desfazer (Ctrl+Z)", self.undo, color="#475569", icon_only=True
        )
        self.act_redo = self._add_tb_action(
            tb, "redo", "", "Refazer (Ctrl+Y)", self.redo, color="#475569", icon_only=True
        )

        tb.addSeparator()

        self._add_tb_action(
            tb, "rot_l", "-90°", "Girar selecionadas -90°",
            lambda: self.rotate_selected(-90), color="#334155"
        )
        self._add_tb_action(
            tb, "rot_r", "+90°", "Girar selecionadas +90°",
            lambda: self.rotate_selected(90), color="#334155"
        )
        self._add_tb_action(
            tb, "copy", "", "Duplicar selecionadas (Ctrl+D)",
            self.duplicate_selected, color="#334155", icon_only=True
        )
        self._add_tb_action(
            tb, "trash", "", "Remover selecionadas (Del)",
            self.remove_selected, color="#DC2626", icon_only=True
        )

        tb.addSeparator()

        self._add_tb_action(
            tb, "zoom_out", "", "Diminuir zoom", lambda: self.change_zoom(-0.15), color="#475569", icon_only=True
        )
        self.lbl_zoom = QLabel(" 100% ")
        tb.addWidget(self.lbl_zoom)
        self._add_tb_action(
            tb, "zoom_in", "", "Aumentar zoom", lambda: self.change_zoom(0.15), color="#475569", icon_only=True
        )

        tb.addSeparator()
        tb.addWidget(QLabel(" Qualidade: "))
        self.combo_quality = QComboBox()
        self.combo_quality.addItem("Original", None)
        self.combo_quality.addItem("Alta (300 dpi)", "/printer")
        self.combo_quality.addItem("Média (150 dpi)", "/ebook")
        self.combo_quality.addItem("Baixa (72 dpi)", "/screen")
        tb.addWidget(self.combo_quality)

        tb.addSeparator()

        self._add_tb_action(
            tb, "save", "", "Salvar PDF final (Ctrl+S)", self.save_pdf, color="#2563EB", icon_only=True
        )
        self._add_tb_action(
            tb, "ocr", "OCR", "Salvar PDF pesquisável (OCR)", self.export_searchable_pdf, color="#7C3AED"
        )
        self._add_tb_action(
            tb, "word", "Word", "Exportar para Word (.docx)", self.export_docx, color="#1D4ED8"
        )

        tb.addSeparator()

        self.act_theme = self._add_tb_action(
            tb, "moon", "", "Alternar Modo Claro / Escuro",
            self.toggle_dark_mode, color="#475569", icon_only=True
        )
        self._refresh_tb_icons()


    def _renumber_items(self):
        for i in range(self.list_widget.count()):
            item = self.list_widget.item(i)
            meta = item.data(Qt.UserRole)
            base_label = meta.get("label", item.text().split("\n", 1)[-1])
            badges = []
            for st in meta.get("stamps", []):
                if st.get("kind") == "text" and "CARIMBO" not in badges:
                    badges.append("CARIMBO")
                elif st.get("kind") == "signature" and "ASSINADO" not in badges:
                    badges.append("ASSINADO")
                elif st.get("kind") == "redact" and "TARJA" not in badges:
                    badges.append("TARJA")
                elif st.get("kind") == "crop" and "CROP" not in badges:
                    badges.append("CROP")
            suffix = f"\n[{' • '.join(badges)}]" if badges else ""
            item.setText(f"#{i + 1}  {base_label}{suffix}")
        self._update_status_bar()

    def _update_status_bar(self):
        total = self.list_widget.count()
        sel = len(self.list_widget.selectedItems())
        paths = set()
        for i in range(total):
            p = self.list_widget.item(i).data(Qt.UserRole).get("path", "")
            if p and os.path.isfile(p):
                paths.add(p)
        total_mb = sum(os.path.getsize(p) for p in paths) / (1024 * 1024)
        extra = f"  |  Origem: ~{total_mb:.2f} MB" if total_mb > 0 else ""
        self.lbl_status.setText(f"Total: {total} página(s)  |  Selecionadas: {sel}{extra}")

    # --- Histórico ---

    def _capture_state(self):
        return [
            {"text": self.list_widget.item(i).text(), "meta": dict(self.list_widget.item(i).data(Qt.UserRole))}
            for i in range(self.list_widget.count())
        ]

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
            item = QListWidgetItem(self._get_icon_for_meta(meta, opened_docs), entry["text"])
            item.setData(Qt.UserRole, meta)
            self.list_widget.addItem(item)
        for d in opened_docs.values():
            d.close()
        self._renumber_items()

    def _update_history_actions(self):
        self.act_undo.setEnabled(len(self._undo_stack) > 0)
        self.act_redo.setEnabled(len(self._redo_stack) > 0)

    def undo(self):
        if not self._undo_stack:
            return
        self._redo_stack.append(self._capture_state())
        self._restore_state(self._undo_stack.pop())
        self._update_history_actions()

    def redo(self):
        if not self._redo_stack:
            return
        self._undo_stack.append(self._capture_state())
        self._restore_state(self._redo_stack.pop())
        self._update_history_actions()

    # --- Renderização ---

    def _get_icon_for_meta(self, meta, opened_docs=None):
        kind = meta.get("type", "pdf")
        if kind == "blank":
            return make_blank_page_icon(int(150 * self.zoom_factor), int(210 * self.zoom_factor))
        if kind == "image":
            rot = meta.get("rotation", 0) % 360
            cache_key = ("img", meta["path"], rot, self.zoom_factor)
            if cache_key in self._icon_cache:
                return self._icon_cache[cache_key]
            pix = QPixmap(meta["path"])
            if rot != 0:
                pix = pix.transformed(QTransform().rotate(rot))
            pix = pix.scaled(int(150 * self.zoom_factor), int(210 * self.zoom_factor),
                             Qt.KeepAspectRatio, Qt.SmoothTransformation)
            icon = QIcon(pix)
            self._icon_cache[cache_key] = icon
            return icon
        return self._get_icon(meta["path"], meta["page"], meta["rotation"], opened_docs)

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
        self._save_settings()
        self.lbl_zoom.setText(f" {int(self.zoom_factor * 100)}% ")
        self._apply_grid_dimensions()
        opened_docs = {}
        for i in range(self.list_widget.count()):
            item = self.list_widget.item(i)
            item.setIcon(self._get_icon_for_meta(item.data(Qt.UserRole), opened_docs))
        for d in opened_docs.values():
            d.close()

    def _rotate_single_item(self, item, angle):
        meta = dict(item.data(Qt.UserRole))
        if meta.get("type", "pdf") == "blank":
            return
        self._record_undo_state()
        meta["rotation"] = (meta.get("rotation", 0) + angle) % 360
        item.setData(Qt.UserRole, meta)
        item.setIcon(self._get_icon_for_meta(meta))

    def preview_item(self, item):
        row = self.list_widget.row(item)
        dlg = PagePreviewDialog(self.list_widget, row, self._rotate_single_item, parent=self)
        dlg.exec_()

    # --- Entrada de Arquivos ---

    def handle_external_files(self, paths, record_history=True):
        valid_pdfs = [p for p in paths if os.path.isfile(p) and p.lower().endswith(".pdf")]
        valid_imgs = [p for p in paths if os.path.isfile(p) and p.lower().endswith(IMAGE_EXTS)]
        if not valid_pdfs and not valid_imgs:
            return
        if record_history:
            self._record_undo_state()
        for p in valid_pdfs:
            self.load_pdf(p, record_history=False)
        for p in valid_imgs:
            self.load_image(p, record_history=False)
        self._renumber_items()


    def dialog_add_files(self):
        filtro = (
            "Todos os suportados (*.pdf *.docx *.doc *.odt *.rtf *.txt *.xlsx *.xls *.ods *.csv *.pptx *.ppt *.odp *.png *.jpg *.jpeg *.bmp *.webp *.tif *.tiff);;"
            "Arquivos PDF (*.pdf);;"
            "Textos / Word (*.docx *.doc *.odt *.rtf *.txt);;"
            "Planilhas / Excel (*.xlsx *.xls *.ods *.csv);;"
            "Apresentações (*.pptx *.ppt *.odp);;"
            "Imagens (*.png *.jpg *.jpeg *.bmp *.webp *.tif *.tiff);;"
            "Todos os arquivos (*.*)"
        )
        start_dir = self._last_dir or os.path.expanduser("~")
        files, _ = QFileDialog.getOpenFileNames(
            self, "Adicionar Arquivos ao PDF Studio", start_dir, filtro
        )
        if not files:
            return
        self._last_dir = os.path.dirname(files[0])
        self._save_settings()

        pdfs = [f for f in files if f.lower().endswith(".pdf")]
        imgs = [f for f in files if f.lower().endswith(IMAGE_EXTS)]
        office = [f for f in files if f not in pdfs and f not in imgs]

        if pdfs or imgs:
            self._record_undo_state()
            for p in pdfs:
                self.load_pdf(p, record_history=False)
            for im in imgs:
                self.load_image(im, record_history=False)
            self._renumber_items()

        if office:
            if not HAS_LIBREOFFICE:
                QMessageBox.critical(
                    self, "LibreOffice não encontrado",
                    "Para importar documentos Office/LibreOffice, instale:\n"
                    "sudo apt install libreoffice-writer libreoffice-calc libreoffice-impress"
                )
                return
            tmp_dir = tempfile.mkdtemp(prefix="pdfstudio_batch_")
            self._batch_tmp_dir = tmp_dir
            self._show_progress("Convertendo Arquivos", f"Convertendo {len(office)} arquivo(s) para PDF...")
            self._worker = BatchToPdfWorker(office, tmp_dir)
            self._worker.status.connect(self._progress_dialog.setLabelText)
            self._worker.finished.connect(self._on_batch_finished)
            self._worker.start()

    def dialog_add_pdfs(self):
        files, _ = QFileDialog.getOpenFileNames(self, "Selecionar Arquivos PDF", "", "Arquivos PDF (*.pdf)")
        if not files:
            return
        self._record_undo_state()
        for f in files:
            self.load_pdf(f, record_history=False)
        self._renumber_items()

    def dialog_add_images(self):
        files, _ = QFileDialog.getOpenFileNames(
            self, "Selecionar Imagens", "", "Imagens (*.png *.jpg *.jpeg *.bmp *.webp *.tif *.tiff)"
        )
        if not files:
            return
        self._record_undo_state()
        for f in files:
            self.load_image(f, record_history=False)
        self._renumber_items()

    def load_pdf(self, filepath, record_history=True):
        if record_history:
            self._record_undo_state()
        self._add_recent_file(filepath)
        doc = pymupdf.open(filepath)
        filename = os.path.basename(filepath)
        opened_docs = {filepath: doc}
        for page_num in range(len(doc)):
            initial_rot = doc[page_num].rotation % 360
            label = f"{filename}\nPág. {page_num + 1}"
            icon = self._get_icon(filepath, page_num, initial_rot, opened_docs)
            item = QListWidgetItem(icon, label)
            item.setData(Qt.UserRole, {
                "type": "pdf", "path": filepath, "page": page_num,
                "rotation": initial_rot, "label": label
            })
            self.list_widget.addItem(item)
        doc.close()
        self._renumber_items()

    def load_image(self, filepath, record_history=True):
        if record_history:
            self._record_undo_state()
        filename = os.path.basename(filepath)
        label = f"{filename}\n(Imagem)"
        meta = {"type": "image", "path": filepath, "page": 0, "rotation": 0, "label": label}
        item = QListWidgetItem(self._get_icon_for_meta(meta), label)
        item.setData(Qt.UserRole, meta)
        self.list_widget.addItem(item)
        self._renumber_items()

    def insert_blank_page(self):
        self._record_undo_state()
        label = "Página em\nbranco (A4)"
        meta = {"type": "blank", "path": "", "page": 0, "rotation": 0, "label": label}
        item = QListWidgetItem(self._get_icon_for_meta(meta), label)
        item.setData(Qt.UserRole, meta)
        self.list_widget.addItem(item)
        self._renumber_items()

    # --- Manipulação & Organização Inteligente ---

    def rotate_selected(self, angle):
        selected = self.list_widget.selectedItems()
        if not selected:
            return
        self._record_undo_state()
        opened_docs = {}
        for item in selected:
            meta = dict(item.data(Qt.UserRole))
            if meta.get("type", "pdf") == "blank":
                continue
            meta["rotation"] = (meta.get("rotation", 0) + angle) % 360
            item.setData(Qt.UserRole, meta)
            item.setIcon(self._get_icon_for_meta(meta, opened_docs))
        for d in opened_docs.values():
            d.close()

    def duplicate_selected(self):
        selected = self.list_widget.selectedItems()
        if not selected:
            return
        self._record_undo_state()
        rows = sorted([self.list_widget.row(item) for item in selected], reverse=True)
        self.list_widget.clearSelection()
        inserted = []
        for row in rows:
            orig = self.list_widget.item(row)
            clone = QListWidgetItem(orig.icon(), orig.text())
            clone.setData(Qt.UserRole, dict(orig.data(Qt.UserRole)))
            self.list_widget.insertItem(row + 1, clone)
            inserted.append(clone)
        for c in inserted:
            c.setSelected(True)
        self._renumber_items()

    def remove_selected(self):
        selected = self.list_widget.selectedItems()
        if not selected:
            return
        self._record_undo_state()
        for item in selected:
            self.list_widget.takeItem(self.list_widget.row(item))
        self._renumber_items()

    def reverse_order(self):
        if self.list_widget.count() < 2:
            return
        self._record_undo_state()
        state = list(reversed(self._capture_state()))
        self._restore_state(state)

    def select_parity(self, odd=True):
        self.list_widget.clearSelection()
        for i in range(self.list_widget.count()):
            is_odd = ((i + 1) % 2 == 1)
            if is_odd == odd:
                self.list_widget.item(i).setSelected(True)

    def clear_all_pages(self):
        if self.list_widget.count() == 0:
            return
        resp = QMessageBox.question(
            self, "Limpar grade", "Deseja remover todas as páginas da tela?",
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No
        )
        if resp == QMessageBox.Yes:
            self._record_undo_state()
            self.list_widget.clear()
            self._update_status_bar()

    # --- Carimbos & Assinatura ---

    def apply_text_stamp(self):
        if self.list_widget.count() == 0:
            QMessageBox.warning(self, "Aviso", "Nenhuma página carregada.")
            return
        stamp_text, ok = QInputDialog.getItem(
            self, "Carimbo de Texto", "Escolha ou digite o carimbo:",
            ["PAGO", "CONFERIDO", "RECEBIDO", "CÓPIA FIEL", "CONFIDENCIAL"], 0, True
        )
        if not ok or not stamp_text.strip():
            return
        include_date = QMessageBox.question(
            self, "Data no carimbo", f"Incluir a data de hoje ({datetime.now().strftime('%d/%m/%Y')})?",
            QMessageBox.Yes | QMessageBox.No, QMessageBox.Yes
        ) == QMessageBox.Yes

        targets = self.list_widget.selectedItems() or [
            self.list_widget.item(i) for i in range(self.list_widget.count())
        ]
        self._record_undo_state()
        for item in targets:
            meta = dict(item.data(Qt.UserRole))
            stamps = list(meta.get("stamps", []))
            stamps.append({
                "kind": "text",
                "text": stamp_text.strip().upper(),
                "date": datetime.now().strftime("%d/%m/%Y") if include_date else ""
            })
            meta["stamps"] = stamps
            item.setData(Qt.UserRole, meta)
        self._renumber_items()
        QMessageBox.information(
            self, "Carimbo aplicado",
            f"Carimbo configurado em {len(targets)} página(s). Ele será gravado ao salvar o PDF!"
        )

    def apply_signature_image(self):
        if self.list_widget.count() == 0:
            QMessageBox.warning(self, "Aviso", "Nenhuma página carregada.")
            return
        saved_sig = self._settings.get("signature_path", "")
        if saved_sig and os.path.isfile(saved_sig):
            use_saved = QMessageBox.question(
                self, "Assinatura salva",
                f"Usar a assinatura salva anteriormente?\n{saved_sig}",
                QMessageBox.Yes | QMessageBox.No | QMessageBox.Cancel, QMessageBox.Yes
            )
            if use_saved == QMessageBox.Cancel:
                return
            sig_path = saved_sig if use_saved == QMessageBox.Yes else ""
        else:
            sig_path = ""
        if not sig_path:
            sig_path, _ = QFileDialog.getOpenFileName(
                self, "Selecionar assinatura (PNG transparente)", self._last_dir, "Imagens (*.png *.jpg *.jpeg)"
            )
            if not sig_path:
                return
            self._settings["signature_path"] = sig_path
            self._last_dir = os.path.dirname(sig_path)
            self._save_settings()
        targets = self.list_widget.selectedItems() or [
            self.list_widget.item(self.list_widget.count() - 1)
        ]
        self._record_undo_state()
        for item in targets:
            meta = dict(item.data(Qt.UserRole))
            stamps = list(meta.get("stamps", []))
            stamps.append({"kind": "signature", "path": sig_path})
            meta["stamps"] = stamps
            item.setData(Qt.UserRole, meta)
        self._renumber_items()
        QMessageBox.information(
            self, "Assinatura aplicada",
            f"Assinatura posicionada no canto inferior direito de {len(targets)} página(s). "
            "Ela será gravada ao salvar o PDF!"
        )

    # --- Montagem de Documentos ---

    def _build_document_from_items(self, items, page_numbers=False, watermark=""):
        out_doc = pymupdf.open()
        opened_docs = {}
        pages_without_text = 0

        for item in items:
            meta = item.data(Qt.UserRole)
            kind = meta.get("type", "pdf")

            if kind == "blank":
                page = out_doc.new_page(width=595, height=842)
            elif kind == "cover":
                page = out_doc.new_page(width=595, height=842)
                title = meta.get("cover_title", "DOCUMENTO")
                subtitle = meta.get("cover_subtitle", "")
                date_str = meta.get("cover_date", datetime.now().strftime("%d/%m/%Y"))
                page.draw_rect(pymupdf.Rect(42, 42, 553, 800), color=(0.2, 0.3, 0.45), width=2)
                page.insert_textbox(
                    pymupdf.Rect(64, 290, 531, 390), title,
                    fontsize=28, fontname="hebo", color=(0.12, 0.18, 0.28),
                    align=pymupdf.TEXT_ALIGN_CENTER
                )
                if subtitle:
                    page.insert_textbox(
                        pymupdf.Rect(74, 400, 521, 470), subtitle,
                        fontsize=15, fontname="helv", color=(0.3, 0.35, 0.42),
                        align=pymupdf.TEXT_ALIGN_CENTER
                    )
                page.insert_textbox(
                    pymupdf.Rect(74, 710, 521, 750), f"Gerado em {date_str}",
                    fontsize=11, fontname="helv", color=(0.4, 0.45, 0.5),
                    align=pymupdf.TEXT_ALIGN_CENTER
                )
            elif kind == "image":
                img_doc = pymupdf.open(meta["path"])
                pdf_bytes = img_doc.convert_to_pdf()
                img_doc.close()
                single = pymupdf.open("pdf", pdf_bytes)
                out_doc.insert_pdf(single)
                single.close()
                page = out_doc[-1]
                page.set_rotation(meta.get("rotation", 0))
                pages_without_text += 1
            else:
                src_path = meta["path"]
                if src_path not in opened_docs:
                    opened_docs[src_path] = pymupdf.open(src_path)
                out_doc.insert_pdf(opened_docs[src_path], from_page=meta["page"], to_page=meta["page"])
                page = out_doc[-1]
                page.set_rotation(meta["rotation"])
                if len(page.get_text("text").strip()) < 10:
                    pages_without_text += 1

            if any(st.get("kind") == "crop" for st in meta.get("stamps", [])) and kind == "pdf":
                blocks = page.get_text("blocks")
                if blocks:
                    x0 = min(b[0] for b in blocks)
                    y0 = min(b[1] for b in blocks)
                    x1 = max(b[2] for b in blocks)
                    y1 = max(b[3] for b in blocks)
                    pad = 16
                    cb = pymupdf.Rect(
                        max(page.rect.x0, x0 - pad), max(page.rect.y0, y0 - pad),
                        min(page.rect.x1, x1 + pad), min(page.rect.y1, y1 + pad)
                    )
                    if cb.width > 50 and cb.height > 50:
                        page.set_cropbox(cb)

            # Aplica carimbos e assinaturas
            rect = page.rect
            for st in meta.get("stamps", []):
                if st["kind"] == "text":
                    box = pymupdf.Rect(rect.width - 190, 28, rect.width - 28, 76)
                    page.draw_rect(box, color=(0.78, 0.12, 0.12), width=2)
                    label = st["text"] + (f"\n{st['date']}" if st.get("date") else "")
                    page.insert_textbox(
                        box, label, fontsize=11, fontname="hebo",
                        color=(0.78, 0.12, 0.12), align=pymupdf.TEXT_ALIGN_CENTER
                    )
                elif st["kind"] == "redact" and st.get("term"):
                    hits = page.search_for(st["term"])
                    for rect_hit in hits:
                        page.add_redact_annot(rect_hit, fill=(0, 0, 0))
                    if hits:
                        page.apply_redactions()
                elif st["kind"] == "signature" and os.path.isfile(st["path"]):
                    sig_box = pymupdf.Rect(rect.width - 210, rect.height - 105, rect.width - 36, rect.height - 40)
                    page.insert_image(sig_box, filename=st["path"], keep_proportion=True, overlay=True)

        for d in opened_docs.values():
            d.close()

        total_pages = len(out_doc)
        for idx, page in enumerate(out_doc, start=1):
            rect = page.rect
            if page_numbers:
                page.insert_textbox(
                    pymupdf.Rect(rect.width - 170, rect.height - 32, rect.width - 24, rect.height - 10),
                    f"Página {idx} de {total_pages}", fontsize=9, fontname="helv",
                    color=(0.35, 0.35, 0.35), align=pymupdf.TEXT_ALIGN_RIGHT
                )
            if watermark:
                tw = pymupdf.get_text_length(watermark, fontname="helv", fontsize=48)
                center = pymupdf.Point((rect.width - tw * 0.5) / 2, rect.height * 0.55)
                page.insert_text(
                    center, watermark, fontsize=48, fontname="helv",
                    color=(0.75, 0.75, 0.75), rotate=45, overlay=True
                )

        return out_doc, (pages_without_text > 0)

    def _build_assembled_document(self, page_numbers=False, watermark=""):
        items = [self.list_widget.item(i) for i in range(self.list_widget.count())]
        return self._build_document_from_items(items, page_numbers=page_numbers, watermark=watermark)


    def _ask_save_file(self, title, default_name, file_filter, ext):
        start_dir = self._last_dir or os.path.expanduser("~")
        default_path = os.path.join(start_dir, default_name)
        out_path, _ = QFileDialog.getSaveFileName(self, title, default_path, file_filter)
        if not out_path:
            return ""
        if not out_path.lower().endswith(ext):
            out_path += ext
        self._last_dir = os.path.dirname(out_path)
        self._save_settings()
        return out_path

    def _ask_save_folder(self, title):
        start_dir = self._last_dir or os.path.expanduser("~")
        out_dir = QFileDialog.getExistingDirectory(self, title, start_dir)
        if not out_dir:
            return ""
        self._last_dir = out_dir
        self._save_settings()
        return out_dir

    def _default_output_basename(self):
        for i in range(self.list_widget.count()):
            meta = self.list_widget.item(i).data(Qt.UserRole)
            if meta and meta.get("path"):
                return os.path.splitext(os.path.basename(meta["path"]))[0]
        return "Documento_Final"

    # --- Extrair, Dividir & Exportar Imagens ---

    def extract_selected_pdf(self):
        selected = self.list_widget.selectedItems()
        if not selected:
            QMessageBox.information(self, "Aviso", "Selecione ao menos uma página para extrair.")
            return
        selected_sorted = sorted(selected, key=lambda it: self.list_widget.row(it))
        out_path = self._ask_save_file(
            "Salvar páginas extraídas", f"{self._default_output_basename()}_Extrato.pdf",
            "Arquivos PDF (*.pdf)", ".pdf"
        )
        if not out_path:
            return
        out_doc, _ = self._build_document_from_items(selected_sorted)
        out_doc.save(out_path, garbage=4, deflate=True)
        out_doc.close()
        QMessageBox.information(self, "Concluído", f"{len(selected_sorted)} página(s) extraída(s)!")

    def split_pdf(self):
        total = self.list_widget.count()
        if total == 0:
            return
        step, ok = QInputDialog.getInt(self, "Dividir PDF", "Páginas por arquivo:", value=1, min=1, max=total)
        if not ok:
            return
        base, ok_b = QInputDialog.getText(
            self, "Dividir PDF", "Nome base para os arquivos:", text=self._default_output_basename()
        )
        if not ok_b or not base.strip():
            return
        base = base.strip()
        out_dir = self._ask_save_folder("Salvar PDFs divididos — Escolher pasta")
        if not out_dir:
            return
        items = [self.list_widget.item(i) for i in range(total)]
        created = 0
        for part_idx, start in enumerate(range(0, total, step), start=1):
            doc_part, _ = self._build_document_from_items(items[start:start + step])
            doc_part.save(os.path.join(out_dir, f"{base}_parte_{part_idx:03d}.pdf"), garbage=4, deflate=True)
            doc_part.close()
            created += 1
        QMessageBox.information(self, "Divisão Concluída", f"PDF dividido em {created} arquivo(s)!")
        QDesktopServices.openUrl(QUrl.fromLocalFile(out_dir))

    def export_to_images(self):
        selected = self.list_widget.selectedItems()
        items = (sorted(selected, key=lambda it: self.list_widget.row(it))
                 if selected else [self.list_widget.item(i) for i in range(self.list_widget.count())])
        if not items:
            return
        fmt, ok = QInputDialog.getItem(self, "Formato", "Formato de saída:", ["PNG", "JPG"], 0, False)
        if not ok:
            return
        base, ok_b = QInputDialog.getText(
            self, "Exportar imagens", "Nome base para as imagens:", text=self._default_output_basename()
        )
        if not ok_b or not base.strip():
            return
        base = base.strip()
        out_dir = self._ask_save_folder("Salvar imagens — Escolher pasta")
        if not out_dir:
            return
        doc, _ = self._build_document_from_items(items)
        for idx, page in enumerate(doc, start=1):
            page.get_pixmap(matrix=pymupdf.Matrix(2.0, 2.0)).save(
                os.path.join(out_dir, f"{base}_pag_{idx:03d}.{fmt.lower()}")
            )
        doc.close()
        QMessageBox.information(self, "Concluído", f"{len(items)} imagem(ns) {fmt} salva(s)!")
        QDesktopServices.openUrl(QUrl.fromLocalFile(out_dir))

    # --- Conversão em Lote (LibreOffice oculto) ---

    def batch_convert_to_pdf(self):
        if not HAS_LIBREOFFICE:
            QMessageBox.critical(
                self, "LibreOffice não encontrado",
                "Instale: sudo apt install libreoffice-writer libreoffice-calc libreoffice-impress"
            )
            return
        filtro = (
            "Documentos Office / LibreOffice ("
            "*.docx *.doc *.odt *.rtf *.xlsx *.xls *.ods *.pptx *.ppt *.odp *.csv *.txt);;"
            "Todos os arquivos (*.*)"
        )
        files, _ = QFileDialog.getOpenFileNames(self, "Selecionar arquivos para PDF", "", filtro)
        if not files:
            return
        self._batch_merge_output = None
        if len(files) == 1:
            base = os.path.splitext(os.path.basename(files[0]))[0]
            default_out = os.path.join(os.path.dirname(files[0]), f"{base}.pdf")
            out_path, _ = QFileDialog.getSaveFileName(
                self, "Salvar PDF convertido", default_out, "Arquivos PDF (*.pdf)"
            )
            if not out_path:
                return
            if not out_path.lower().endswith(".pdf"):
                out_path += ".pdf"
            self._batch_merge_output = out_path
            out_dir = tempfile.mkdtemp(prefix="pdfstudio_batch_")
        else:
            dlg = QFileDialog(self, "Escolher pasta de destino para os PDFs", os.path.dirname(files[0]))
            dlg.setFileMode(QFileDialog.Directory)
            dlg.setOption(QFileDialog.ShowDirsOnly, True)
            dlg.setOption(QFileDialog.DontUseNativeDialog, True)
            dlg.setLabelText(QFileDialog.Accept, "Salvar nesta pasta")
            dlg.setLabelText(QFileDialog.Reject, "Cancelar")
            if dlg.exec_() != QDialog.Accepted:
                return
            out_dir = dlg.selectedFiles()[0]

        self._last_batch_out_dir = os.path.dirname(self._batch_merge_output) if self._batch_merge_output else out_dir
        self._show_progress("Convertendo em Lote", f"Preparando {len(files)} arquivo(s)...")
        self._worker = BatchToPdfWorker(files, out_dir)
        self._worker.status.connect(self._progress_dialog.setLabelText)
        self._worker.finished.connect(self._on_batch_finished)
        self._worker.start()

    def _on_batch_finished(self, generated, failed):
        self._close_progress()
        merge_out = getattr(self, "_batch_merge_output", None)
        self._batch_merge_output = None

        if merge_out and generated:
            if len(generated) == 1:
                shutil.move(generated[0], merge_out)
            else:
                merged = pymupdf.open()
                for p in generated:
                    doc = pymupdf.open(p)
                    merged.insert_pdf(doc)
                    doc.close()
                merged.save(merge_out, garbage=4, deflate=True)
                merged.close()
            tmp_dir = os.path.dirname(generated[0])
            if tmp_dir.startswith(tempfile.gettempdir()):
                shutil.rmtree(tmp_dir, ignore_errors=True)
            generated = [merge_out]

        msg = f"Conversão concluída!\n\nPDFs gerados: {len(generated)}"
        if failed:
            msg += f"\nFalhas: {len(failed)}\n\n" + "\n".join(failed[:5])
        if generated:
            resp = QMessageBox.question(
                self, "Conversão em Lote",
                msg + "\n\nCarregar os PDFs gerados na grade agora?",
                QMessageBox.Yes | QMessageBox.No, QMessageBox.No
            )
            if resp == QMessageBox.Yes:
                self._record_undo_state()
                for p in generated:
                    self.load_pdf(p, record_history=False)
            elif self._last_batch_out_dir:
                QDesktopServices.openUrl(QUrl.fromLocalFile(self._last_batch_out_dir))
        else:
            QMessageBox.warning(self, "Conversão em Lote", msg)

    # --- Progresso & Exportação ---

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
        opts_dlg = SaveOptionsDialog(parent=self)
        if opts_dlg.exec_() != QDialog.Accepted:
            return
        opts = opts_dlg.get_options()
        if opts.get("separate"):
            out_dir = self._ask_save_folder("Salvar PDFs separados — Escolher pasta")
            if not out_dir:
                return
            groups = {}
            order = []
            for i in range(self.list_widget.count()):
                it = self.list_widget.item(i)
                src = it.data(Qt.UserRole).get("path", "") or f"sem_arquivo_{i}"
                if src not in groups:
                    groups[src] = []
                    order.append(src)
                groups[src].append(it)
            saved = 0
            for src in order:
                base = os.path.splitext(os.path.basename(src))[0] if os.path.isfile(src) else f"Documento_{saved + 1}"
                out_file = os.path.join(out_dir, f"{base}.pdf")
                doc_part, _ = self._build_document_from_items(
                    groups[src], page_numbers=opts["page_numbers"], watermark=opts["watermark"]
                )
                if opts["clean_meta"]:
                    doc_part.set_metadata({})
                skw = {"garbage": 4, "deflate": True}
                if opts["password"]:
                    skw.update({"encryption": pymupdf.PDF_ENCRYPT_AES_256, "user_pw": opts["password"], "owner_pw": opts["password"]})
                doc_part.save(out_file, **skw)
                doc_part.close()
                saved += 1
            QMessageBox.information(
                self, "Concluído", f"{saved} arquivo(s) PDF salvo(s) separadamente em:\n{out_dir}"
            )
            QDesktopServices.openUrl(QUrl.fromLocalFile(out_dir))
            return

        out_path = self._ask_save_file(
            "Salvar PDF", f"{self._default_output_basename()}_Final.pdf",
            "Arquivos PDF (*.pdf)", ".pdf"
        )
        if not out_path:
            return

        out_doc, _ = self._build_assembled_document(
            page_numbers=opts["page_numbers"], watermark=opts["watermark"]
        )
        if opts["clean_meta"]:
            out_doc.set_metadata({})

        preset = self.combo_quality.currentData()
        pwd = opts["password"]
        save_kwargs = {"garbage": 4, "deflate": True}
        if pwd:
            save_kwargs.update({"encryption": pymupdf.PDF_ENCRYPT_AES_256, "user_pw": pwd, "owner_pw": pwd})

        if preset is None:
            out_doc.save(out_path, **save_kwargs)
            out_doc.close()
        else:
            with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as tmp:
                tmp_path = tmp.name
            with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as tmp_c:
                tmp_comp = tmp_c.name
            out_doc.save(tmp_path)
            out_doc.close()
            subprocess.run([
                "gs", "-sDEVICE=pdfwrite", "-dCompatibilityLevel=1.4",
                f"-dPDFSETTINGS={preset}", "-dNOPAUSE", "-dQUIET", "-dBATCH",
                f"-sOutputFile={tmp_comp}", tmp_path
            ], check=True)
            os.remove(tmp_path)
            if pwd or opts["clean_meta"]:
                enc = pymupdf.open(tmp_comp)
                if opts["clean_meta"]:
                    enc.set_metadata({})
                enc.save(out_path, **save_kwargs)
                enc.close()
                os.remove(tmp_comp)
            else:
                shutil.move(tmp_comp, out_path)

        size_mb = os.path.getsize(out_path) / (1024 * 1024)
        QMessageBox.information(self, "Concluído", f"PDF salvo com sucesso!\nTamanho: {size_mb:.2f} MB")

    def export_searchable_pdf(self):
        if not HAS_OCRMYPDF:
            QMessageBox.critical(self, "OCR Indisponível", "Instale: sudo apt install ocrmypdf tesseract-ocr-por")
            return
        if self.list_widget.count() == 0:
            return
        out_path = self._ask_save_file(
            "Salvar PDF pesquisável (OCR)", f"{self._default_output_basename()}_OCR.pdf",
            "Arquivos PDF (*.pdf)", ".pdf"
        )
        if not out_path:
            return
        out_doc, _ = self._build_assembled_document()
        with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as tmp:
            tmp_pdf_path = tmp.name
        out_doc.save(tmp_pdf_path)
        out_doc.close()
        self._show_progress("Aplicando OCR", "Reconhecendo texto (OCR em português)...")
        self._worker = OcrPdfWorker(tmp_pdf_path, out_path)
        self._worker.finished.connect(self._on_ocr_pdf_finished)
        self._worker.error.connect(self._on_worker_error)
        self._worker.start()

    def _on_ocr_pdf_finished(self, out_path):
        self._close_progress()
        size_mb = os.path.getsize(out_path) / (1024 * 1024)
        if QMessageBox.question(self, "OCR Concluído",
                                f"PDF pesquisável salvo!\nTamanho: {size_mb:.2f} MB\n\nAbrir agora?",
                                QMessageBox.Yes | QMessageBox.No, QMessageBox.Yes) == QMessageBox.Yes:
            QDesktopServices.openUrl(QUrl.fromLocalFile(out_path))

    def export_docx(self):
        if not HAS_PDF2DOCX:
            QMessageBox.critical(self, "Dependência Ausente", "Biblioteca 'pdf2docx' não encontrada.")
            return
        if self.list_widget.count() == 0:
            return
        out_path = self._ask_save_file(
            "Salvar como Word (.docx)", f"{self._default_output_basename()}.docx",
            "Documentos Word (*.docx)", ".docx"
        )
        if not out_path:
            return
        out_doc, is_scanned = self._build_assembled_document()
        run_ocr = False
        if is_scanned and HAS_OCRMYPDF:
            reply = QMessageBox.question(
                self, "PDF Escaneado Detectado",
                "Aplicar OCR em português antes de converter para Word?",
                QMessageBox.Yes | QMessageBox.No | QMessageBox.Cancel, QMessageBox.Yes
            )
            if reply == QMessageBox.Cancel:
                out_doc.close()
                return
            run_ocr = (reply == QMessageBox.Yes)
        with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as tmp:
            tmp_pdf_path = tmp.name
        out_doc.save(tmp_pdf_path)
        out_doc.close()
        self._show_progress("Exportando para Word", "Preparando conversão para .docx...")
        self._worker = DocxExportWorker(tmp_pdf_path, out_path, run_ocr=run_ocr)
        self._worker.status.connect(self._progress_dialog.setLabelText)
        self._worker.finished.connect(self._on_docx_finished)
        self._worker.error.connect(self._on_worker_error)
        self._worker.start()

    def _on_docx_finished(self, out_path, ocr_applied):
        self._close_progress()
        size_mb = os.path.getsize(out_path) / (1024 * 1024)
        extra = "\n(OCR em português aplicado)" if ocr_applied else ""
        if QMessageBox.question(self, "Conversão Concluída",
                                f"Word salvo!\nTamanho: {size_mb:.2f} MB{extra}\n\nAbrir agora?",
                                QMessageBox.Yes | QMessageBox.No, QMessageBox.Yes) == QMessageBox.Yes:
            QDesktopServices.openUrl(QUrl.fromLocalFile(out_path))

    def _on_worker_error(self, err_msg):
        self._close_progress()
        QMessageBox.critical(self, "Erro no Processamento", f"Ocorreu um erro:\n{err_msg}")



    # --- Recursos v1.7.0 ---

    def search_text_in_pages(self):
        if self.list_widget.count() == 0:
            QMessageBox.information(self, "Buscar texto", "Nenhuma página carregada.")
            return
        term, ok = QInputDialog.getText(
            self, "Buscar texto (Ctrl+F)", "Digite a palavra, nome ou número para procurar:"
        )
        if not ok or not term.strip():
            return
        needle = term.strip().lower()
        self.list_widget.clearSelection()
        opened_docs = {}
        found_rows = []
        for i in range(self.list_widget.count()):
            item = self.list_widget.item(i)
            meta = item.data(Qt.UserRole)
            if meta.get("type", "pdf") != "pdf":
                continue
            p = meta["path"]
            if p not in opened_docs:
                opened_docs[p] = pymupdf.open(p)
            txt = opened_docs[p][meta["page"]].get_text("text").lower()
            if needle in txt:
                item.setSelected(True)
                found_rows.append(i + 1)
        for d in opened_docs.values():
            d.close()
        if found_rows:
            QMessageBox.information(
                self, "Busca concluída",
                f"Texto encontrado em {len(found_rows)} página(s):\n" +
                ", ".join(f"#{r}" for r in found_rows[:25])
            )
        else:
            QMessageBox.information(self, "Busca concluída", f"Nenhuma página contém '{term.strip()}'.")

    def merge_folder_alphabetical(self):
        folder = QFileDialog.getExistingDirectory(self, "Selecionar pasta com PDFs")
        if not folder:
            return
        pdfs = sorted(
            [os.path.join(folder, f) for f in os.listdir(folder) if f.lower().endswith(".pdf")],
            key=lambda p: os.path.basename(p).lower()
        )
        if not pdfs:
            QMessageBox.information(self, "Aviso", "Nenhum arquivo PDF encontrado nessa pasta.")
            return
        self._record_undo_state()
        for p in pdfs:
            self.load_pdf(p, record_history=False)
        self._renumber_items()
        QMessageBox.information(
            self, "Pasta carregada", f"{len(pdfs)} PDF(s) adicionado(s) em ordem alfabética."
        )

    def compare_two_pdfs(self):
        p1, _ = QFileDialog.getOpenFileName(self, "Escolher o PRIMEIRO PDF", "", "Arquivos PDF (*.pdf)")
        if not p1:
            return
        p2, _ = QFileDialog.getOpenFileName(self, "Escolher o SEGUNDO PDF", os.path.dirname(p1), "Arquivos PDF (*.pdf)")
        if not p2:
            return
        dlg = ComparePdfsDialog(p1, p2, parent=self)
        dlg.exec_()

    def apply_redaction_term(self):
        if self.list_widget.count() == 0:
            QMessageBox.warning(self, "Aviso", "Nenhuma página carregada.")
            return
        term, ok = QInputDialog.getText(
            self, "Tarja Preta (Censura Permanente)",
            "Digite o texto exato (ex.: CPF, telefone, nome) para ocultar com tarja preta:"
        )
        if not ok or not term.strip():
            return
        targets = self.list_widget.selectedItems() or [
            self.list_widget.item(i) for i in range(self.list_widget.count())
        ]
        self._record_undo_state()
        for item in targets:
            meta = dict(item.data(Qt.UserRole))
            stamps = list(meta.get("stamps", []))
            stamps.append({"kind": "redact", "term": term.strip()})
            meta["stamps"] = stamps
            item.setData(Qt.UserRole, meta)
        self._renumber_items()
        QMessageBox.information(
            self, "Censura agendada",
            f"O termo '{term.strip()}' será coberto com tarja preta e removido permanentemente "
            f"em {len(targets)} página(s) ao salvar o PDF."
        )

    def tag_selected(self, tag_name):
        selected = self.list_widget.selectedItems()
        if not selected:
            QMessageBox.information(self, "Etiquetas", "Selecione ao menos uma página.")
            return
        colors = {
            "revisar": QColor("#FEF08A"),
            "aprovado": QColor("#BBF7D0"),
            "descartar": QColor("#FECACA"),
        }
        for item in selected:
            meta = dict(item.data(Qt.UserRole))
            if tag_name in colors:
                meta["tag"] = tag_name
                item.setBackground(colors[tag_name])
                item.setForeground(QColor("#111827"))
            else:
                meta.pop("tag", None)
                item.setBackground(QColor(0, 0, 0, 0))
                item.setForeground(QColor("#E5E9F0" if self.dark_mode else "#1F2937"))
            item.setData(Qt.UserRole, meta)



    # --- Recursos v1.8.0 ---

    def _load_settings(self):
        try:
            if os.path.isfile(SETTINGS_FILE):
                with open(SETTINGS_FILE, "r", encoding="utf-8") as f:
                    return json.load(f)
        except Exception:
            pass
        return {}

    def _save_settings(self):
        try:
            os.makedirs(CONFIG_DIR, exist_ok=True)
            self._settings["zoom_factor"] = self.zoom_factor
            self._settings["dark_mode"] = self.dark_mode
            self._settings["last_dir"] = getattr(self, "_last_dir", "")
            with open(SETTINGS_FILE, "w", encoding="utf-8") as f:
                json.dump(self._settings, f, indent=2)
        except Exception:
            pass

    def _show_item_context_menu(self, pos):
        item = self.list_widget.itemAt(pos)
        if not item:
            return
        if not item.isSelected():
            self.list_widget.clearSelection()
            item.setSelected(True)
        menu = QMenu(self)
        menu.addAction("Pré-visualizar página", lambda: self.preview_item(item))
        menu.addSeparator()
        menu.addAction("Girar -90°", lambda: self.rotate_selected(-90))
        menu.addAction("Girar +90°", lambda: self.rotate_selected(90))
        menu.addAction("Mover para o início", self.move_selected_to_start)
        menu.addAction("Mover para o fim", self.move_selected_to_end)
        menu.addAction("Duplicar selecionadas", self.duplicate_selected)
        menu.addSeparator()
        menu.addAction("Extrair selecionadas…", self.extract_selected_pdf)
        if hasattr(self, "tag_selected"):
            tmenu = menu.addMenu("Etiquetar")
            tmenu.addAction("Amarelo — Revisar", lambda: self.tag_selected("revisar"))
            tmenu.addAction("Verde — Aprovado", lambda: self.tag_selected("aprovado"))
            tmenu.addAction("Vermelho — Descartar", lambda: self.tag_selected("descartar"))
            tmenu.addAction("Limpar etiqueta", lambda: self.tag_selected(None))
        menu.addSeparator()
        menu.addAction("Remover selecionadas", self.remove_selected)
        menu.exec_(self.list_widget.viewport().mapToGlobal(pos))

    def move_selected_to_start(self):
        selected = self.list_widget.selectedItems()
        if not selected:
            return
        self._record_undo_state()
        sel_rows = set(self.list_widget.row(it) for it in selected)
        state = self._capture_state()
        moved = [state[i] for i in range(len(state)) if i in sel_rows]
        rest = [state[i] for i in range(len(state)) if i not in sel_rows]
        self._restore_state(moved + rest)

    def move_selected_to_end(self):
        selected = self.list_widget.selectedItems()
        if not selected:
            return
        self._record_undo_state()
        sel_rows = set(self.list_widget.row(it) for it in selected)
        state = self._capture_state()
        moved = [state[i] for i in range(len(state)) if i in sel_rows]
        rest = [state[i] for i in range(len(state)) if i not in sel_rows]
        self._restore_state(rest + moved)

    def show_about_dialog(self):
        gs_ok = shutil.which("gs") is not None
        status_lines = [
            f"PyMuPDF: OK",
            f"Ghostscript (compactação): {'OK' if gs_ok else 'Ausente'}",
            f"OCRmyPDF (OCR PT-BR): {'OK' if HAS_OCRMYPDF else 'Ausente'}",
            f"pdf2docx (Word): {'OK' if HAS_PDF2DOCX else 'Ausente'}",
            f"LibreOffice (lote): {'OK' if HAS_LIBREOFFICE else 'Ausente'}",
        ]
        msg = (
            f"<h3>PDF Studio v{APP_VERSION}</h3>"
            f"<p><b>Desenvolvido por MFeltrin Soluções em TI</b></p>"
            f"<p>Organizar, girar, dividir, converter em lote, aplicar OCR, carimbos e criptografia.</p>"
            f"<p><b>Integrações detectadas:</b><br>" + "<br>".join(status_lines) + "</p>"
            f"<p><b>Atalhos rápidos:</b><br>"
            f"Ctrl+O Abrir | Ctrl+S Salvar | Ctrl+F Buscar | Ctrl+D Duplicar | "
            f"Ctrl+Z/Y Desfazer/Refazer | Del Remover</p>"
        )
        QMessageBox.about(self, "Sobre o PDF Studio", msg)



    # --- Recursos v1.9.0 ---

    def insert_cover_page(self):
        title, ok = QInputDialog.getText(self, "Gerar Página de Capa", "Título principal da capa:")
        if not ok or not title.strip():
            return
        subtitle, _ = QInputDialog.getText(self, "Gerar Página de Capa", "Subtítulo (opcional):")
        self._record_undo_state()
        date_str = datetime.now().strftime("%d/%m/%Y")
        label = f"Capa:\n{title.strip()[:18]}"
        meta = {
            "type": "cover", "path": "", "page": 0, "rotation": 0,
            "label": label, "cover_title": title.strip(),
            "cover_subtitle": subtitle.strip(), "cover_date": date_str
        }
        icon = make_blank_page_icon(int(150 * self.zoom_factor), int(210 * self.zoom_factor))
        item = QListWidgetItem(icon, label)
        item.setData(Qt.UserRole, meta)
        self.list_widget.insertItem(0, item)
        self._renumber_items()

    def export_nup_pdf(self):
        total = self.list_widget.count()
        if total == 0:
            QMessageBox.warning(self, "N-up", "Nenhuma página carregada.")
            return
        choice, ok = QInputDialog.getItem(
            self, "Exportar N-up", "Páginas por folha A4:", ["2 páginas por folha", "4 páginas por folha"], 0, False
        )
        if not ok:
            return
        per_sheet = 2 if choice.startswith("2") else 4
        out_path = self._ask_save_file(
            "Salvar PDF (N-up)", f"{self._default_output_basename()}_{per_sheet}up.pdf",
            "Arquivos PDF (*.pdf)", ".pdf"
        )
        if not out_path:
            return

        src_doc, _ = self._build_assembled_document()
        dst_doc = pymupdf.open()
        w, h = (842, 595) if per_sheet == 2 else (595, 842)
        slots = (
            [pymupdf.Rect(16, 16, w / 2 - 8, h - 16), pymupdf.Rect(w / 2 + 8, 16, w - 16, h - 16)]
            if per_sheet == 2 else
            [
                pymupdf.Rect(14, 14, w / 2 - 7, h / 2 - 7),
                pymupdf.Rect(w / 2 + 7, 14, w - 14, h / 2 - 7),
                pymupdf.Rect(14, h / 2 + 7, w / 2 - 7, h - 14),
                pymupdf.Rect(w / 2 + 7, h / 2 + 7, w - 14, h - 14),
            ]
        )

        for i in range(0, len(src_doc), per_sheet):
            sheet = dst_doc.new_page(width=w, height=h)
            for j, slot in enumerate(slots):
                if i + j < len(src_doc):
                    sheet.show_pdf_page(slot, src_doc, i + j)

        dst_doc.save(out_path, garbage=4, deflate=True)
        dst_doc.close()
        src_doc.close()
        QMessageBox.information(self, "N-up Concluído", f"PDF {per_sheet} por folha salvo com sucesso!")

    def toggle_autocrop_selected(self):
        targets = self.list_widget.selectedItems()
        if not targets:
            QMessageBox.information(self, "Auto-Crop", "Selecione ao menos uma página PDF.")
            return
        self._record_undo_state()
        for item in targets:
            meta = dict(item.data(Qt.UserRole))
            if meta.get("type", "pdf") != "pdf":
                continue
            stamps = list(meta.get("stamps", []))
            if any(st.get("kind") == "crop" for st in stamps):
                stamps = [st for st in stamps if st.get("kind") != "crop"]
            else:
                stamps.append({"kind": "crop"})
            meta["stamps"] = stamps
            item.setData(Qt.UserRole, meta)
        self._renumber_items()
        QMessageBox.information(
            self, "Auto-Crop",
            "Recorte automático de margens brancas alternado nas páginas selecionadas (aplicado ao salvar)."
        )

    def print_assembled_pdf(self):
        if self.list_widget.count() == 0:
            QMessageBox.warning(self, "Imprimir", "Nenhuma página carregada.")
            return
        if shutil.which("lp") is None:
            QMessageBox.critical(self, "Imprimir", "Comando 'lp' (CUPS) não encontrado no sistema.")
            return
        out_doc, _ = self._build_assembled_document()
        with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as tmp:
            tmp_pdf = tmp.name
        out_doc.save(tmp_pdf)
        out_doc.close()
        res = subprocess.run(["lp", tmp_pdf], capture_output=True, text=True)
        if res.returncode == 0:
            QMessageBox.information(self, "Impressão", "Documento enviado para a impressora padrão!")
        else:
            QMessageBox.critical(self, "Erro ao imprimir", res.stderr.strip() or "Falha no comando lp.")

    def filter_by_tag(self, tag_name):
        for i in range(self.list_widget.count()):
            item = self.list_widget.item(i)
            meta = item.data(Qt.UserRole)
            if tag_name is None:
                item.setHidden(False)
            else:
                item.setHidden(meta.get("tag") != tag_name)

    def update_from_github(self):
        repo_dir = os.path.expanduser("~/Apps/pdf-studio")
        if not os.path.isdir(repo_dir):
            QMessageBox.warning(self, "Atualizar", f"Repositório não encontrado em {repo_dir}.")
            return
        res = subprocess.run(["git", "-C", repo_dir, "pull"], capture_output=True, text=True)
        if res.returncode != 0:
            QMessageBox.critical(self, "Erro ao atualizar", res.stderr.strip() or res.stdout.strip())
            return
        src = os.path.join(repo_dir, "pdf_studio.py")
        dst = os.path.expanduser("~/bin/pdf-studio.py")
        if os.path.isfile(src):
            shutil.copy2(src, dst)
        QMessageBox.information(
            self, "Atualização",
            f"Concluído:\n{res.stdout.strip()}\n\nFeche e abra o PDF Studio para usar a versão atualizada."
        )

    def _save_session(self):
        paths = []
        seen = set()
        for i in range(self.list_widget.count()):
            p = self.list_widget.item(i).data(Qt.UserRole).get("path", "")
            if p and os.path.isfile(p) and p not in seen:
                seen.add(p)
                paths.append(p)
        try:
            os.makedirs(CONFIG_DIR, exist_ok=True)
            with open(SESSION_FILE, "w", encoding="utf-8") as f:
                json.dump(paths, f, indent=2)
        except Exception:
            pass

    def closeEvent(self, event):
        self._save_session()
        self._save_settings()
        super().closeEvent(event)


if __name__ == "__main__":
    app = QApplication(sys.argv)
    translator = QTranslator(app)
    tr_path = QLibraryInfo.location(QLibraryInfo.TranslationsPath)
    if translator.load(QLocale("pt_BR"), "qtbase", "_", tr_path) or translator.load(QLocale("pt_BR"), "qt", "_", tr_path):
        app.installTranslator(translator)
    window = PDFStudio(sys.argv[1:])
    window.showMaximized()
    sys.exit(app.exec_())

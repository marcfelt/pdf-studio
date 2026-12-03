import sys
import os
import tempfile
import subprocess
import pymupdf
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QListWidget, QListWidgetItem,
    QToolBar, QFileDialog, QComboBox, QLabel, QMessageBox,
    QAbstractItemView, QAction, QShortcut
)
from PyQt5.QtGui import QIcon, QPixmap, QImage, QKeySequence
from PyQt5.QtCore import Qt, QSize


class PageListWidget(QListWidget):
    def __init__(self, zoom_callback, parent=None):
        super().__init__(parent)
        self.zoom_callback = zoom_callback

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


class PDFStudio(QMainWindow):
    def __init__(self, initial_files=None):
        super().__init__()
        self.setWindowTitle("PDF Studio - Organizar & Compactar")
        self.resize(1100, 720)
        self.zoom_factor = 1.0

        self.list_widget = PageListWidget(self.change_zoom)
        self.list_widget.setViewMode(QListWidget.IconMode)
        self.list_widget.setResizeMode(QListWidget.Adjust)
        self.list_widget.setMovement(QListWidget.Snap)
        self.list_widget.setDragDropMode(QAbstractItemView.InternalMove)
        self.list_widget.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.list_widget.setSpacing(10)
        self._apply_grid_dimensions()
        self.setCentralWidget(self.list_widget)

        # Atalho da tecla Delete para remover páginas selecionadas
        self.shortcut_delete = QShortcut(QKeySequence(Qt.Key_Delete), self.list_widget)
        self.shortcut_delete.activated.connect(self.remove_selected)

        self._setup_toolbar()

        if initial_files:
            for f in initial_files:
                if os.path.isfile(f) and f.lower().endswith(".pdf"):
                    self.load_pdf(f)

    def _apply_grid_dimensions(self):
        icon_w = int(150 * self.zoom_factor)
        icon_h = int(210 * self.zoom_factor)
        self.list_widget.setIconSize(QSize(icon_w, icon_h))
        self.list_widget.setGridSize(QSize(icon_w + 30, icon_h + 45))

    def _setup_toolbar(self):
        tb = QToolBar("Ferramentas")
        tb.setMovable(False)
        self.addToolBar(tb)

        act_add = QAction("➕ Adicionar PDFs", self)
        act_add.triggered.connect(self.dialog_add_pdfs)
        tb.addAction(act_add)

        act_rot_l = QAction("↺ Girar -90°", self)
        act_rot_l.triggered.connect(lambda: self.rotate_selected(-90))
        tb.addAction(act_rot_l)

        act_rot_r = QAction("↻ Girar +90°", self)
        act_rot_r.triggered.connect(lambda: self.rotate_selected(90))
        tb.addAction(act_rot_r)

        act_del = QAction("🗑️ Remover (Del)", self)
        act_del.triggered.connect(self.remove_selected)
        tb.addAction(act_del)

        tb.addSeparator()

        act_zoom_out = QAction("🔍-", self)
        act_zoom_out.setToolTip("Diminuir zoom (Ctrl + Scroll)")
        act_zoom_out.triggered.connect(lambda: self.change_zoom(-0.15))
        tb.addAction(act_zoom_out)

        self.lbl_zoom = QLabel(" 100% ")
        tb.addWidget(self.lbl_zoom)

        act_zoom_in = QAction("🔍+", self)
        act_zoom_in.setToolTip("Aumentar zoom (Ctrl + Scroll)")
        act_zoom_in.triggered.connect(lambda: self.change_zoom(0.15))
        tb.addAction(act_zoom_in)

        tb.addSeparator()
        tb.addWidget(QLabel("  Compactação: "))

        self.combo_quality = QComboBox()
        self.combo_quality.addItem("Original (Sem compactar)", None)
        self.combo_quality.addItem("Alta Qualidade - 300 dpi (Compactação leve)", "/printer")
        self.combo_quality.addItem("Média Qualidade - 150 dpi (Padrão / E-book)", "/ebook")
        self.combo_quality.addItem("Baixa Qualidade - 72 dpi (Compactação máxima)", "/screen")
        tb.addWidget(self.combo_quality)

        tb.addSeparator()
        act_save = QAction("💾 Salvar PDF Final", self)
        act_save.triggered.connect(self.save_pdf)
        tb.addAction(act_save)

    def _render_icon(self, filepath, page_num, rotation):
        scale = 0.35 * self.zoom_factor
        doc = pymupdf.open(filepath)
        page = doc[page_num]
        page.set_rotation(rotation)
        pix = page.get_pixmap(matrix=pymupdf.Matrix(scale, scale))
        img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888)
        icon = QIcon(QPixmap.fromImage(img))
        doc.close()
        return icon

    def change_zoom(self, delta):
        new_zoom = round(max(0.55, min(2.2, self.zoom_factor + delta)), 2)
        if new_zoom == self.zoom_factor:
            return
        self.zoom_factor = new_zoom
        self.lbl_zoom.setText(f" {int(self.zoom_factor * 100)}% ")
        self._apply_grid_dimensions()

        opened_docs = {}
        scale = 0.35 * self.zoom_factor
        for i in range(self.list_widget.count()):
            item = self.list_widget.item(i)
            meta = item.data(Qt.UserRole)
            src = meta["path"]
            if src not in opened_docs:
                opened_docs[src] = pymupdf.open(src)
            page = opened_docs[src][meta["page"]]
            page.set_rotation(meta["rotation"])
            pix = page.get_pixmap(matrix=pymupdf.Matrix(scale, scale))
            img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888)
            item.setIcon(QIcon(QPixmap.fromImage(img)))

        for d in opened_docs.values():
            d.close()

    def dialog_add_pdfs(self):
        files, _ = QFileDialog.getOpenFileNames(
            self, "Selecionar Arquivos PDF", "", "Arquivos PDF (*.pdf)"
        )
        for f in files:
            self.load_pdf(f)

    def load_pdf(self, filepath):
        doc = pymupdf.open(filepath)
        filename = os.path.basename(filepath)
        scale = 0.35 * self.zoom_factor
        for page_num in range(len(doc)):
            page = doc[page_num]
            pix = page.get_pixmap(matrix=pymupdf.Matrix(scale, scale))
            img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888)
            icon = QIcon(QPixmap.fromImage(img))

            item = QListWidgetItem(icon, f"{filename}\nPág. {page_num + 1}")
            item.setData(Qt.UserRole, {
                "path": filepath,
                "page": page_num,
                "rotation": 0
            })
            self.list_widget.addItem(item)
        doc.close()

    def rotate_selected(self, angle):
        for item in self.list_widget.selectedItems():
            meta = item.data(Qt.UserRole)
            meta["rotation"] = (meta["rotation"] + angle) % 360
            item.setData(Qt.UserRole, meta)
            item.setIcon(self._render_icon(meta["path"], meta["page"], meta["rotation"]))

    def remove_selected(self):
        for item in self.list_widget.selectedItems():
            self.list_widget.takeItem(self.list_widget.row(item))

    def save_pdf(self):
        if self.list_widget.count() == 0:
            QMessageBox.warning(self, "Aviso", "Nenhuma página para salvar.")
            return

        out_path, _ = QFileDialog.getSaveFileName(
            self, "Salvar PDF Final", "Documento_Final.pdf", "Arquivos PDF (*.pdf)"
        )
        if not out_path:
            return
        if not out_path.lower().endswith(".pdf"):
            out_path += ".pdf"

        out_doc = pymupdf.open()
        opened_docs = {}

        for i in range(self.list_widget.count()):
            meta = self.list_widget.item(i).data(Qt.UserRole)
            src_path = meta["path"]
            if src_path not in opened_docs:
                opened_docs[src_path] = pymupdf.open(src_path)
            out_doc.insert_pdf(opened_docs[src_path], from_page=meta["page"], to_page=meta["page"])
            if meta["rotation"] != 0:
                out_doc[-1].set_rotation(meta["rotation"])

        for d in opened_docs.values():
            d.close()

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


if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = PDFStudio(sys.argv[1:])
    window.show()
    sys.exit(app.exec_())

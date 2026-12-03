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

APP_VERSION = "1.1.0"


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
        self.setWindowTitle(f"PDF Studio v{APP_VERSION} - Organizar & Compactar")
        self.resize(1180, 720)
        self.zoom_factor = 1.0

        self._undo_stack = []
        self._redo_stack = []
        self._max_history = 50
        self._icon_cache = {}

        self.list_widget = PageListWidget(
            self.change_zoom,
            before_drop_callback=self._record_undo_state
        )
        self.list_widget.setViewMode(QListWidget.IconMode)
        self.list_widget.setResizeMode(QListWidget.Adjust)
        self.list_widget.setMovement(QListWidget.Snap)
        self.list_widget.setDragDropMode(QAbstractItemView.InternalMove)
        self.list_widget.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.list_widget.setSpacing(10)
        self._apply_grid_dimensions()
        self.setCentralWidget(self.list_widget)

        # Atalhos de teclado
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

        tb.addSeparator()

        self.act_undo = QAction("↩️ Desfazer", self)
        self.act_undo.setToolTip("Desfazer última ação (Ctrl+Z)")
        self.act_undo.triggered.connect(self.undo)
        tb.addAction(self.act_undo)

        self.act_redo = QAction("↪️ Refazer", self)
        self.act_redo.setToolTip("Refazer ação desfeita (Ctrl+Y)")
        self.act_redo.triggered.connect(self.redo)
        tb.addAction(self.act_redo)

        tb.addSeparator()

        act_rot_l = QAction("↺ Girar -90°", self)
        act_rot_l.triggered.connect(lambda: self.rotate_selected(-90))
        tb.addAction(act_rot_l)

        act_rot_r = QAction("↻ Girar +90°", self)
        act_rot_r.triggered.connect(lambda: self.rotate_selected(90))
        tb.addAction(act_rot_r)

        act_dup = QAction("📑 Duplicar", self)
        act_dup.setToolTip("Duplicar páginas selecionadas (Ctrl+D)")
        act_dup.triggered.connect(self.duplicate_selected)
        tb.addAction(act_dup)

        act_del = QAction("🗑️ Remover", self)
        act_del.setToolTip("Remover páginas selecionadas (Del)")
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

    # --- Exportação ---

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

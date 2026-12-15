# -*- coding: utf-8 -*-
"""Dialoog "Bestanden omzetten": lijst met afbeeldingen/PDF's plus de keuze
waar ze naar omgezet worden. Het omzetten zelf doet convert.convert_files,
aangestuurd vanuit MainWindow._convert_files.
"""

import os

from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QListWidget,
    QMessageBox,
    QPushButton,
    QVBoxLayout,
)

from . import convert
from .i18n import tr


class ConvertDialog(QDialog):
    def __init__(self, parent, initial_paths=None):
        super().__init__(parent)
        self.setWindowTitle(tr("Bestanden omzetten"))
        self.setMinimumSize(520, 460)
        self.setAcceptDrops(True)
        self.file_paths = []

        layout = QVBoxLayout(self)
        intro = QLabel(tr(
            "Zet afbeeldingen (JPG, PNG, BMP, GIF, TIFF, WEBP) om naar PDF of naar een ander "
            "afbeeldingsformaat, of sla de pagina's van een PDF op als afbeelding.\n"
            "Voeg bestanden toe of sleep ze in dit venster."
        ))
        intro.setWordWrap(True)
        layout.addWidget(intro)

        self.list_widget = QListWidget(self)
        self.list_widget.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        layout.addWidget(self.list_widget)

        button_row = QHBoxLayout()
        add_btn = QPushButton(tr("Toevoegen..."), self)
        add_btn.clicked.connect(self._add_files)
        button_row.addWidget(add_btn)
        remove_btn = QPushButton(tr("Verwijderen"), self)
        remove_btn.clicked.connect(self._remove_selected)
        button_row.addWidget(remove_btn)
        up_btn = QPushButton(tr("Omhoog"), self)
        up_btn.clicked.connect(lambda: self._move_selected(-1))
        button_row.addWidget(up_btn)
        down_btn = QPushButton(tr("Omlaag"), self)
        down_btn.clicked.connect(lambda: self._move_selected(1))
        button_row.addWidget(down_btn)
        button_row.addStretch()
        layout.addLayout(button_row)

        form = QFormLayout()
        self.output_combo = QComboBox(self)
        self.output_combo.addItem(tr("PDF - alles in één bestand"), convert.OUTPUT_PDF_SINGLE)
        self.output_combo.addItem(tr("PDF - elke afbeelding een eigen bestand"), convert.OUTPUT_PDF_EACH)
        self.output_combo.addItem(tr("JPG-afbeelding"), "jpg")
        self.output_combo.addItem(tr("PNG-afbeelding"), "png")
        self.output_combo.addItem(tr("TIFF-afbeelding"), "tiff")
        self.output_combo.addItem(tr("BMP-afbeelding"), "bmp")
        self.output_combo.addItem(tr("WEBP-afbeelding"), "webp")
        self.output_combo.currentIndexChanged.connect(self._update_options)
        form.addRow(tr("Omzetten naar:"), self.output_combo)

        self.page_label = QLabel(tr("Paginaformaat:"), self)
        self.page_combo = QComboBox(self)
        self.page_combo.addItem(tr("A4, afbeelding passend"), convert.PAGE_A4)
        self.page_combo.addItem(tr("A4 met witte rand"), convert.PAGE_A4_MARGIN)
        self.page_combo.addItem(tr("Even groot als de afbeelding"), convert.PAGE_IMAGE)
        form.addRow(self.page_label, self.page_combo)

        self.dpi_label = QLabel(tr("Scherpte van PDF-pagina's:"), self)
        self.dpi_combo = QComboBox(self)
        self.dpi_combo.addItem(tr("Scherm (100 dpi)"), 100)
        self.dpi_combo.addItem(tr("Normaal (150 dpi)"), 150)
        self.dpi_combo.addItem(tr("Afdrukkwaliteit (300 dpi)"), 300)
        self.dpi_combo.setCurrentIndex(1)
        form.addRow(self.dpi_label, self.dpi_combo)
        layout.addLayout(form)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel, self
        )
        buttons.button(QDialogButtonBox.StandardButton.Ok).setText(tr("Omzetten"))
        buttons.button(QDialogButtonBox.StandardButton.Cancel).setText(tr("Annuleren"))
        buttons.accepted.connect(self._on_accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

        self.add_paths(initial_paths or [])
        self._update_options()

    # ── Lijst ────────────────────────────────────────────────────────

    def add_paths(self, paths):
        """Voeg ondersteunde bestanden toe; geeft de overgeslagen paden terug."""
        skipped = []
        known = {os.path.normcase(os.path.abspath(p)) for p in self.file_paths}
        for path in paths:
            if not convert.is_supported(path):
                skipped.append(path)
                continue
            key = os.path.normcase(os.path.abspath(path))
            if key not in known:
                known.add(key)
                self.file_paths.append(path)
        self._refresh_list()
        self._update_options()
        return skipped

    def _add_files(self):
        start_dir = os.path.dirname(self.file_paths[-1]) if self.file_paths else ""
        paths, _ = QFileDialog.getOpenFileNames(self, tr("Bestanden toevoegen"), start_dir, convert.open_filter())
        self.add_paths(paths)

    def _selected_rows(self):
        return sorted(index.row() for index in self.list_widget.selectedIndexes())

    def _remove_selected(self):
        rows = self._selected_rows()
        for row in reversed(rows):
            self.file_paths.pop(row)
        self._refresh_list()
        if rows and self.file_paths:
            self.list_widget.setCurrentRow(min(rows[0], len(self.file_paths) - 1))
        self._update_options()

    def _move_selected(self, delta):
        rows = self._selected_rows()
        if len(rows) != 1:
            return
        row = rows[0]
        new_row = row + delta
        if not (0 <= new_row < len(self.file_paths)):
            return
        self.file_paths[row], self.file_paths[new_row] = self.file_paths[new_row], self.file_paths[row]
        self._refresh_list()
        self.list_widget.setCurrentRow(new_row)

    def _refresh_list(self):
        self.list_widget.clear()
        for path in self.file_paths:
            self.list_widget.addItem(os.path.basename(path))
            self.list_widget.item(self.list_widget.count() - 1).setToolTip(os.path.normpath(path))

    def _update_options(self):
        """Toon alleen de instelling die bij de gekozen uitvoer hoort."""
        to_pdf = self.get_output() in (convert.OUTPUT_PDF_SINGLE, convert.OUTPUT_PDF_EACH)
        has_pdf = any(convert.is_pdf(path) for path in self.file_paths)
        self.page_label.setVisible(to_pdf)
        self.page_combo.setVisible(to_pdf)
        self.dpi_label.setVisible(not to_pdf)
        self.dpi_combo.setVisible(not to_pdf)
        self.dpi_label.setEnabled(has_pdf)
        self.dpi_combo.setEnabled(has_pdf)

    # ── Slepen vanuit de Verkenner ───────────────────────────────────

    @staticmethod
    def _dropped_files(event):
        mime = event.mimeData()
        if not mime.hasUrls():
            return []
        return [url.toLocalFile() for url in mime.urls() if url.isLocalFile() and os.path.isfile(url.toLocalFile())]

    def dragEnterEvent(self, event):
        if self._dropped_files(event):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragMoveEvent(self, event):
        self.dragEnterEvent(event)

    def dropEvent(self, event):
        files = self._dropped_files(event)
        if not files:
            event.ignore()
            return
        event.acceptProposedAction()
        self.add_paths(files)

    # ── Resultaat ────────────────────────────────────────────────────

    def _on_accept(self):
        if not self.file_paths:
            QMessageBox.warning(self, tr("Geen bestanden"), tr("Voeg eerst één of meer bestanden toe."))
            return
        output = self.get_output()
        if output == convert.OUTPUT_PDF_EACH and all(convert.is_pdf(path) for path in self.file_paths):
            QMessageBox.warning(
                self, tr("Bestanden omzetten"),
                tr("De lijst bevat alleen PDF's; die hoeven niet naar PDF te worden omgezet."),
            )
            return
        self.accept()

    def get_file_paths(self):
        return list(self.file_paths)

    def get_output(self):
        return self.output_combo.currentData()

    def get_page_mode(self):
        return self.page_combo.currentData()

    def get_dpi(self):
        return self.dpi_combo.currentData()

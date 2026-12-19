# -*- coding: utf-8 -*-
"""PDF-render-widget: doorlopend scrollen, lazy render van zichtbare pagina's.

Qt-analogie van PDFTab/_render_visible_pages uit NVict_Reader.py: één
QGraphicsPixmapItem per zichtbare pagina op vaste scene-coördinaten, met
lichte placeholder-rects voor niet-zichtbare pagina's zodat de scrollbars
meteen de juiste documentgrootte kennen.
"""

import webbrowser

from PySide6.QtCore import QBuffer, QEvent, QIODevice, QRectF, Qt, QTimer, Signal
from PySide6.QtGui import QBrush, QColor, QFont, QImage, QPainter, QPen, QPixmap
from PySide6.QtWidgets import (
    QApplication,
    QGraphicsItem,
    QGraphicsPixmapItem,
    QGraphicsRectItem,
    QGraphicsScene,
    QGraphicsSimpleTextItem,
    QGraphicsView,
    QMenu,
    QMessageBox,
)

from . import document_tools, form_overlay, page_pixmap, plain_text, rendering, save_pdf, security, signature_store, windows_hello
from .annotations import HIGHLIGHT_COLOR, HighlightAnnotation, SignatureAnnotation, TextAnnotation
from .document import NoPages, PasswordRequired, get_fitz
from .signature_dialog import SignatureDialog
from .text_annotation_dialog import TextAnnotationDialog
from .i18n import tr

RENDER_DEBOUNCE_MS = 60
PLACEHOLDER_COLOR = QColor("#d9d9d9")
DRAG_SELECTION_BRUSH = QBrush(QColor(173, 216, 230, 100))
DRAG_SELECTION_PEN = QPen(QColor(100, 150, 200, 200))
FIELD_HIGHLIGHT_BRUSH = QBrush(QColor(208, 232, 255, 110))
FIELD_HIGHLIGHT_PEN = QPen(QColor(128, 184, 255))
FORM_WIDGETS_CACHE_PAGES = 20
LINKS_CACHE_PAGES = 20
SEARCH_HIGHLIGHT_PEN = QPen(QColor(255, 140, 0, 255))  # oranje, zoals NVict_Reader.py:2990
SEARCH_HIGHLIGHT_PEN.setWidth(3)
SEARCH_CURRENT_BRUSH = QBrush(QColor(255, 140, 0, 90))

_FONT_FAMILY_BY_CODE = {"helv": "Arial", "tiro": "Times New Roman", "cour": "Courier New"}


def _qcolor_from_pdf(hex_color: str) -> QColor:
    return QColor(hex_color or "#000000")


def _qimage_to_png_bytes(image: QImage) -> bytes:
    buffer = QBuffer()
    buffer.open(QIODevice.OpenModeFlag.WriteOnly)
    image.save(buffer, "PNG")
    return bytes(buffer.data())


class _SignatureItem(QGraphicsPixmapItem):
    """Geplaatste handtekening: verslepen, en met de greep rechtsonder
    groter/kleiner maken (verhouding blijft gelijk).

    Houdt annotation.pdf_x/pdf_y/width/height bij, zodat een her-render
    (zoomen) en "Opslaan als" de nieuwe positie en maat gebruiken. Elke
    verplaatsing of formaatwijziging is met Ctrl+Z terug te draaien.
    """

    HANDLE = 12        # zijde van de greep, in schermpixels
    MIN_WIDTH_PT = 30  # kleiner wordt onleesbaar

    def __init__(self, pixmap, annotation, view):
        super().__init__(pixmap)
        self.annotation = annotation
        self._view = view
        self._source = QImage.fromData(annotation.image_bytes)
        self._press_state = None  # (modus, oude pdf-waarden) tijdens slepen
        self._hovered = False
        self.setFlag(QGraphicsItem.GraphicsItemFlag.ItemIsMovable, True)
        self.setFlag(QGraphicsItem.GraphicsItemFlag.ItemSendsGeometryChanges, True)
        self.setAcceptHoverEvents(True)
        self.setCursor(Qt.CursorShape.SizeAllCursor)
        # Getekende handtekeningen hebben een transparante achtergrond tussen
        # de penseelstreken door - zonder dit zou hit-testing (klikken om te
        # verslepen/verwijderen) alleen op de inkt zelf reageren, niet op de
        # hele omkaderde afbeelding zoals de gebruiker die ziet.
        self.setShapeMode(QGraphicsPixmapItem.ShapeMode.BoundingRectShape)

    def _handle_rect(self):
        rect = self.boundingRect()
        return QRectF(rect.right() - self.HANDLE, rect.bottom() - self.HANDLE, self.HANDLE, self.HANDLE)

    def paint(self, painter, option, widget=None):
        super().paint(painter, option, widget)
        if self._hovered or self._press_state is not None:
            pen = QPen(QColor(16, 162, 221), 1, Qt.PenStyle.DashLine)
            painter.setPen(pen)
            painter.setBrush(Qt.BrushStyle.NoBrush)
            painter.drawRect(self.boundingRect().adjusted(0, 0, -1, -1))
            painter.setPen(QPen(QColor(16, 162, 221), 1))
            painter.setBrush(QBrush(QColor(255, 255, 255)))
            painter.drawRect(self._handle_rect().adjusted(0, 0, -1, -1))

    def hoverEnterEvent(self, event):
        self._hovered = True
        self.update()
        super().hoverEnterEvent(event)

    def hoverMoveEvent(self, event):
        on_handle = self._handle_rect().contains(event.pos())
        self.setCursor(Qt.CursorShape.SizeFDiagCursor if on_handle else Qt.CursorShape.SizeAllCursor)
        super().hoverMoveEvent(event)

    def hoverLeaveEvent(self, event):
        self._hovered = False
        self.update()
        super().hoverLeaveEvent(event)

    def _snapshot(self):
        a = self.annotation
        return (a.pdf_x, a.pdf_y, a.width, a.height)

    def mousePressEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton and self._handle_rect().contains(event.pos()):
            self._press_state = ("resize", self._snapshot())
            event.accept()
            return
        self._press_state = ("move", self._snapshot())
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event):
        if self._press_state is not None and self._press_state[0] == "resize":
            zoom = self._view.zoom_level or 1.0
            new_width_px = max(self.MIN_WIDTH_PT * zoom, event.pos().x())
            self.set_size_pt(new_width_px / zoom)
            event.accept()
            return
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event):
        state, self._press_state = self._press_state, None
        if state is None or state[0] != "resize":
            super().mouseReleaseEvent(event)
        if state is not None and self._snapshot() != state[1]:
            description = "handtekening verplaatsen" if state[0] == "move" else "handtekening vergroten/verkleinen"
            self._view.set_undo(
                description, lambda ann=self.annotation, old=state[1]: self._view._restore_signature(ann, old)
            )
            self._view.stateChanged.emit()
        self.update()

    def set_size_pt(self, width_pt):
        """Nieuwe breedte in PDF-punten; hoogte volgt de verhouding."""
        a = self.annotation
        aspect = a.height / a.width if a.width else 1.0
        a.width = max(self.MIN_WIDTH_PT, width_pt)
        a.height = a.width * aspect
        self._rescale()

    def restore(self, values):
        a = self.annotation
        a.pdf_x, a.pdf_y, a.width, a.height = values
        self._rescale()
        entry = self._view._layout_by_page.get(a.page_num)
        if entry is not None:
            zoom = self._view.zoom_level
            self.setPos(entry.x + a.pdf_x * zoom, entry.y + a.pdf_y * zoom)
        self._view.stateChanged.emit()

    def _rescale(self):
        zoom = self._view.zoom_level or 1.0
        self.prepareGeometryChange()
        self.setPixmap(QPixmap.fromImage(self._source).scaled(
            max(1, round(self.annotation.width * zoom)), max(1, round(self.annotation.height * zoom)),
            Qt.AspectRatioMode.IgnoreAspectRatio, Qt.TransformationMode.SmoothTransformation,
        ))

    def itemChange(self, change, value):
        if change == QGraphicsItem.GraphicsItemChange.ItemPositionHasChanged:
            entry = self._view._layout_by_page.get(self.annotation.page_num)
            if entry is not None and self._view.zoom_level:
                self.annotation.pdf_x = (value.x() - entry.x) / self._view.zoom_level
                self.annotation.pdf_y = (value.y() - entry.y) / self._view.zoom_level
        return super().itemChange(change, value)


class _TextItem(QGraphicsSimpleTextItem):
    """Versleepbare, zelf toegevoegde tekst - zelfde aanpak als _SignatureItem:
    Qt doet het slepen, itemChange houdt annotation.pdf_x/pdf_y bij."""

    def __init__(self, text, annotation, view):
        super().__init__(text)
        self.annotation = annotation
        self._view = view
        self.setFlag(QGraphicsItem.GraphicsItemFlag.ItemIsMovable, True)
        self.setFlag(QGraphicsItem.GraphicsItemFlag.ItemSendsGeometryChanges, True)
        self.setCursor(Qt.CursorShape.SizeAllCursor)

    def itemChange(self, change, value):
        if change == QGraphicsItem.GraphicsItemChange.ItemPositionHasChanged:
            entry = self._view._layout_by_page.get(self.annotation.page_num)
            if entry is not None and self._view.zoom_level:
                self.annotation.pdf_x = (value.x() - entry.x) / self._view.zoom_level
                self.annotation.pdf_y = (value.y() - entry.y) / self._view.zoom_level
        return super().itemChange(change, value)


# Minder dan dit aantal pixels bewogen = een klik (bewerken), geen verslepen.
_TEXT_DRAG_THRESHOLD_PX = 3


class PdfGraphicsView(QGraphicsView):
    """Toont één PDF-document met doorlopend scrollen en lazy rendering."""

    zoomChanged = Signal(float)
    pageChanged = Signal(int)
    stateChanged = Signal()      # fase 10: emit bij elke wijziging die has_unsaved_changes() kan beïnvloeden
    undoAvailable = Signal(bool)  # fase 10: single-step undo
    structureChanged = Signal()   # pagina's verwijderd/verplaatst/ingevoegd: panelen herbouwen

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setScene(QGraphicsScene(self))
        self.setRenderHint(QPainter.RenderHint.Antialiasing, False)
        self.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform, True)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOn)
        self.setAlignment(Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignTop)
        # Nodig zodat mouseMoveEvent ook zonder ingedrukte knop binnenkomt,
        # voor de link-hovercursor (fase 6).
        self.setMouseTracking(True)
        # Bestanden die op het document gesleept worden laat het hoofdvenster
        # openen; QGraphicsView zou ze anders zelf "accepteren" en negeren.
        self.setAcceptDrops(False)
        self.viewport().setAcceptDrops(False)

        self.pdf_document = None
        self.file_path = None
        self.zoom_level = 1.0
        self.zoom_mode = "fit_width"
        self.current_page = 0
        self.book_mode = False
        self.security_info = ""
        self.password = None  # nodig om het bestand voor opslaan/printen opnieuw te openen
        self.owner_password = None
        self.is_protected = False
        self.owner_unlocked = True

        self.page_layout = []
        self._layout_by_page = {}
        self._pixmap_items = {}
        self._placeholder_items = {}
        self._pixmap_cache = {}
        self._rendered_pages = None

        self._render_timer = QTimer(self)
        self._render_timer.setSingleShot(True)
        self._render_timer.timeout.connect(self.render_visible_pages)

        self.verticalScrollBar().valueChanged.connect(self._schedule_render)
        self.horizontalScrollBar().valueChanged.connect(self._schedule_render)

        # ── Annotatie/markeer-state (fase 2) ──
        self.tool_mode = None  # None / "text_annotate" / "highlight"
        self.text_annotations = []       # list[TextAnnotation]
        self.highlight_annotations = []  # list[HighlightAnnotation]
        self._text_overlay_items = []    # list[(TextAnnotation, QGraphicsSimpleTextItem)]
        self._word_cache = {}            # page_num -> list[WordBox], lazy per gebruik
        self._drag_rect_item = None
        self._text_press = None  # (annotatie, item, scene-pos, oude pdf-positie) tijdens indrukken op eigen tekst
        self._drag_start_scene = None

        # ── Bewerken-menu-state (fase 3) ──
        self.pending_rotations = {}  # page_num -> graden, nog niet naar schijf geschreven
        self.page_ops = []  # paginabewerkingen (zie document_tools.apply_page_op), in volgorde
        self._original_page_rotations = {}  # page_num -> rotatie vóór de eerste wijziging deze sessie

        # ── Formuliervelden (fase 4) ──
        self.form_mode = False           # apart van tool_mode: geen klik-plaats-tool, aanhoudende weergave
        self.form_field_values = {}      # xref -> waarde (bool voor checkbox/radio, str voor tekst/combobox)
        self._form_overlay_items = []    # list[QGraphicsProxyWidget], alleen actief tijdens form_mode
        self._radio_groups = {}          # field_name -> QButtonGroup
        self._widgets_cache = {}         # page_num -> list[Widget], lazy per pagina
        self._field_highlight_items = {}  # page_num -> list[QGraphicsItem], passieve indicator

        # ── Handtekening (fase 5) ──
        self.signature_annotations = []   # list[SignatureAnnotation]
        self._signature_overlay_items = []  # list[_SignatureItem]

        # ── Tekstselectie & hyperlinks (fase 6) ──
        self._selected_text = ""
        self._selection_overlay_items = []  # list[QGraphicsRectItem], blijft staan tot nieuwe sleep/render
        self._links_cache = {}              # page_num -> list[dict], lazy per pagina
        self._hovering_link = False

        # ── Zoeken (fase 10) ──
        self._search_overlay_items = []  # list[QGraphicsRectItem], oranje omkadering rond treffers
        self.search_hits = []            # list[(page_num, fitz.Rect)] voor de zoekbalk
        self._search_index = -1

        # ── Undo (fase 10, single-step) ──
        self._undo_action = None  # (beschrijving, callback) of None

    def set_undo(self, description, callback):
        """Onthoud de laatst uitgevoerde actie zodat undo() die kan terugdraaien.

        Bewust single-step (gebruikerskeuze fase 10): elke nieuwe actie
        overschrijft de vorige undo-slot, geen volledige stack.
        """
        self._undo_action = (description, callback)
        self.undoAvailable.emit(True)

    def can_undo(self):
        return self._undo_action is not None

    def undo(self):
        if self._undo_action is None:
            return
        _description, callback = self._undo_action
        self._undo_action = None
        self.undoAvailable.emit(False)
        callback()

    def has_unsaved_changes(self):
        return bool(self.page_ops) or self.has_other_changes()

    def has_other_changes(self):
        """Alle niet-opgeslagen wijzigingen behalve paginabewerkingen."""
        return (
            bool(self.text_annotations) or bool(self.highlight_annotations)
            or bool(self.pending_rotations) or bool(self.form_field_values)
            or bool(self.signature_annotations)
        )

    def build_modified_copy(self):
        """Tijdelijke PDF met alle niet-opgeslagen wijzigingen (of None).
        Eén plek, zodat opslaan/printen/mailen/beveiligen allemaal precies
        hetzelfde resultaat krijgen."""
        return save_pdf.build_modified_pdf(
            self.file_path, self.text_annotations, self.highlight_annotations,
            self.pending_rotations, self.form_field_values, self.signature_annotations,
            password=self.source_password, page_ops=self.page_ops,
        )

    def clear_saved_changes(self):
        """Na succesvol 'Opslaan als': wis de pending-state.

        Tekst-annotaties waren nog geen echte PDF-annotatie, dus hun overlay
        moet ook van het scherm; highlights en rotaties stonden al op het
        live fitz-document en blijven dus gewoon zichtbaar (alleen de
        boekhoudlijsten worden gewist, zoals in NVict_Reader.py:4179-4183).
        Formulierwaarden worden ook gewist (zelfde gedrag als tkinter) - de
        passieve waarde-tekst-indicator verdwijnt daardoor weer, ook al staat
        de waarde inmiddels veilig in het opgeslagen bestand.
        """
        for _annotation, item in self._text_overlay_items:
            self.scene().removeItem(item)
        self._text_overlay_items = []
        for item in self._signature_overlay_items:
            self.scene().removeItem(item)
        self._signature_overlay_items = []
        self.text_annotations = []
        self.highlight_annotations = []
        self.pending_rotations = {}
        self._original_page_rotations = {}
        self.page_ops = []
        self.form_field_values = {}
        self.signature_annotations = []
        self._refresh_field_highlights()
        # Onduidelijk/verwarrend om iets uit vóór het opslaan terug te draaien
        # als het al (elders) is vastgelegd - undo-slot dus ook wissen.
        self._undo_action = None
        self.undoAvailable.emit(False)
        self.stateChanged.emit()

    # ── Paginabewerkingen: verwijderen, verplaatsen, invoegen ─────────
    # Werken direct op het levende document én worden bijgehouden in
    # page_ops, zodat "Opslaan als" ze op het verse bestand herhaalt. Ze
    # mogen alleen als er geen andere niet-opgeslagen wijzigingen zijn
    # (MainWindow controleert dat): die zijn gekoppeld aan paginanummers
    # die door de bewerking zouden verschuiven.

    def delete_pages(self, page_nums):
        doc = self.pdf_document
        page_nums = sorted(set(page_nums))
        # Kopie van de pagina's bewaren voor ongedaan maken.
        backup = get_fitz().open()
        for page_num in page_nums:
            backup.insert_pdf(doc, from_page=page_num, to_page=page_num)
        op = ("delete", page_nums)
        document_tools.apply_page_op(doc, op)
        self.page_ops.append(op)

        def undo(pages=page_nums, saved=backup):
            for index, page_num in enumerate(pages):
                self.pdf_document.insert_pdf(saved, from_page=index, to_page=index, start_at=page_num)
            saved.close()
            self.page_ops.pop()
            self._after_structure_change(pages[0])

        self.set_undo("pagina's verwijderen", undo)
        self._after_structure_change(min(page_nums[0], len(doc) - 1))

    def move_page(self, source, target):
        if source == target:
            return
        op = ("move", source, target)
        document_tools.apply_page_op(self.pdf_document, op)
        self.page_ops.append(op)

        def undo(src=source, dst=target):
            document_tools.move_page_to(self.pdf_document, dst, src)
            self.page_ops.pop()
            self._after_structure_change(src)

        self.set_undo("pagina verplaatsen", undo)
        self._after_structure_change(target)

    def insert_pdf(self, path, password, at):
        op = ("insert", path, password, at)
        count = document_tools.apply_page_op(self.pdf_document, op)
        self.page_ops.append(op)

        def undo(start=at, n=count):
            self.pdf_document.delete_pages(list(range(start, start + n)))
            self.page_ops.pop()
            self._after_structure_change(max(0, start - 1))

        self.set_undo("pagina's invoegen", undo)
        self._after_structure_change(at)
        return count

    def _after_structure_change(self, show_page):
        """Alles wat per paginanummer gecachet is, klopt niet meer."""
        self._pixmap_cache = {}
        self._word_cache = {}
        self._widgets_cache = {}
        self._links_cache = {}
        self._original_page_rotations = {}
        self.clear_search()
        self.current_page = max(0, min(show_page, len(self.pdf_document) - 1))
        if self.zoom_mode == "fit_width":
            self._recompute_fit_width_zoom()
        self.rebuild_layout(force_render=False)
        self.go_to_page(self.current_page)
        self.pageChanged.emit(self.current_page)
        self.structureChanged.emit()
        self.stateChanged.emit()

    def rotate_pages(self, page_nums, degrees, _record_undo=True):
        """Roteer de gegeven pagina's direct op het levende document.

        Poort van NVict_Reader.py:5402-5404 (page.set_rotation, absolute
        hoek). Zichtbaar via de bestaande render, zelfde patroon als
        highlights - en bijgehouden in pending_rotations zodat 'Opslaan als'
        de rotatie kan repliceren (dat heropent het bestand vers vanaf
        schijf, zie save_pdf.py).
        """
        old_rotations = {page_num: self.pdf_document[page_num].rotation for page_num in page_nums}
        for page_num in page_nums:
            self._original_page_rotations.setdefault(page_num, old_rotations[page_num])
            self.pdf_document[page_num].set_rotation(degrees)
            self._set_pending_rotation(page_num, degrees)
            self._pixmap_cache.pop(page_num, None)
        self.rebuild_layout(force_render=True)
        if _record_undo:
            self.set_undo(
                "paginarotatie",
                lambda pages=list(page_nums), old=old_rotations: self._undo_rotate_pages(pages, old),
            )
        self.stateChanged.emit()

    def _set_pending_rotation(self, page_num, degrees):
        """Houd `pending_rotations` bij als afwijking t.o.v. de rotatie waarmee
        de pagina deze sessie begon - anders zou undo terug naar de
        oorspronkelijke rotatie de pagina onterecht als "gewijzigd" blijven
        boekhouden (has_unsaved_changes() bleef dan True na een volledige
        undo)."""
        baseline = self._original_page_rotations.get(page_num)
        if baseline is not None and degrees == baseline:
            self.pending_rotations.pop(page_num, None)
        else:
            self.pending_rotations[page_num] = degrees

    def _undo_rotate_pages(self, page_nums, old_rotations):
        self._apply_specific_rotations({page_num: old_rotations.get(page_num, 0) for page_num in page_nums})

    def _apply_specific_rotations(self, rotations: dict):
        """Zet elke pagina naar zijn eigen rotatiewaarde (voor undo, waar
        verschillende pagina's naar verschillende oude waarden teruggaan)."""
        for page_num, degrees in rotations.items():
            self.pdf_document[page_num].set_rotation(degrees)
            self._set_pending_rotation(page_num, degrees)
            self._pixmap_cache.pop(page_num, None)
        self.rebuild_layout(force_render=True)
        self.stateChanged.emit()

    # ── Document lifecycle ────────────────────────────────────────────

    def open_document(self, file_path, password=None):
        """Open een PDF-bestand en toon pagina 1."""
        self.close_document()
        fitz = get_fitz()
        document = fitz.open(file_path)
        # Zonder deze controle opende een PDF met openingswachtwoord nooit:
        # het eerste paginabezoek gaf "document closed or encrypted".
        auth = 0
        if document.needs_pass:
            auth = document.authenticate(password) if password else 0
            if not auth:
                document.close()
                raise PasswordRequired(wrong=bool(password))
        if len(document) == 0:
            document.close()
            raise NoPages()

        self.pdf_document = document
        self.file_path = file_path
        self.password = password
        # Beveiligd = versleuteld (met of zonder openingswachtwoord). Eigenaars-
        # rechten heeft de gebruiker als het ingevoerde wachtwoord het
        # eigenaarswachtwoord was (bit 4) - of als het document niet beveiligd is.
        self.is_protected = bool(document.metadata.get("encryption")) or document.is_encrypted
        self.owner_unlocked = (not self.is_protected) or bool(auth & 4)
        self.owner_password = password if auth & 4 else None
        self.current_page = 0
        self.zoom_mode = "fit_width"
        self.security_info = self._compute_security_info()
        self._recompute_fit_width_zoom()
        self.rebuild_layout()

    # ── Beveiliging: beperkingen van de maker respecteren ─────────────

    def permission_allowed(self, flag) -> bool:
        """Mag dit (PDF_PERM_*-vlag) zonder eigenaarswachtwoord? Voor een
        onbeveiligd document of na ontgrendelen altijd."""
        if self.owner_unlocked or not self.pdf_document:
            return True
        return bool(self.pdf_document.permissions & flag)

    def unlock_owner(self, password) -> bool:
        """Probeer het eigenaarswachtwoord; bij succes zijn alle bewerkingen
        toegestaan (en mag een kopie zonder beveiliging opgeslagen worden)."""
        if self.pdf_document is None or not password:
            return False
        if not self.pdf_document.authenticate(password) & 4:
            return False
        self.owner_unlocked = True
        self.owner_password = password
        self.security_info = self._compute_security_info()
        self.stateChanged.emit()
        return True

    @property
    def source_password(self):
        """Wachtwoord om het bestand opnieuw van schijf te openen met de
        rechten die de gebruiker nu heeft."""
        return self.owner_password or self.password

    def _detect_signatures(self) -> bool:
        try:
            for page_num in range(len(self.pdf_document)):
                for annot in self.pdf_document[page_num].annots() or []:
                    if annot and annot.info.get("subtype") == "Sig":
                        return True
        except Exception:
            pass
        return False

    def _compute_security_info(self) -> str:
        """Poort van NVict_Reader.py:654-689 (_get_security_info) - toont
        wachtwoordbeveiliging, permissie-beperkingen (afdrukken/bewerken/
        kopiëren/annotaties) en digitale ondertekening van het document."""
        info = []
        try:
            # Na authenticate() is is_encrypted False; het wachtwoord weten we nog.
            if self.pdf_document.is_encrypted or self.password:
                info.append("🔒 " + tr("Beveiligd (wachtwoord)"))

            perms = -1 if self.owner_unlocked else self.pdf_document.permissions
            restrictions = []
            if not (perms & 4):
                restrictions.append(tr("afdrukken"))
            if not (perms & 8):
                restrictions.append(tr("bewerken"))
            if not (perms & 16):
                restrictions.append(tr("kopiëren"))
            if not (perms & 32):
                restrictions.append(tr("annotaties"))
            if restrictions:
                info.append("🔐 " + tr("Beperkt ({items})", items=", ".join(restrictions)))
            elif self.is_protected and self.owner_password:
                info.append("🔓 " + tr("Bewerken ontgrendeld"))

            if self._detect_signatures():
                info.append("🔏 " + tr("Digitaal ondertekend"))
        except Exception:
            pass
        return " | ".join(info)

    def close_document(self):
        if self.pdf_document is not None:
            try:
                self.pdf_document.close()
            except Exception:
                pass
        self.pdf_document = None
        self.security_info = ""
        self.scene().clear()
        self.page_layout = []
        self._layout_by_page = {}
        self._pixmap_items = {}
        self._placeholder_items = {}
        self._pixmap_cache = {}
        self._rendered_pages = None
        self.text_annotations = []
        self.highlight_annotations = []
        self._text_overlay_items = []
        self._word_cache = {}
        self._drag_rect_item = None
        self._drag_start_scene = None
        self.pending_rotations = {}
        self._original_page_rotations = {}
        self.form_mode = False
        self.form_field_values = {}
        self._form_overlay_items = []
        self._radio_groups = {}
        self._widgets_cache = {}
        self._field_highlight_items = {}
        self.signature_annotations = []
        self._signature_overlay_items = []
        self._selected_text = ""
        self._selection_overlay_items = []
        self._links_cache = {}
        self._hovering_link = False
        self._search_overlay_items = []
        self._undo_action = None

    # ── Layout & rendering ───────────────────────────────────────────

    def rebuild_layout(self, force_render=True):
        """Herbereken pagina-posities en herbouw de scene (placeholders)."""
        if not self.pdf_document:
            return

        self.scene().clear()
        self._pixmap_items = {}
        self._placeholder_items = {}
        self._pixmap_cache = {}
        self._rendered_pages = None
        self._text_overlay_items = []
        self._drag_rect_item = None
        self._form_overlay_items = []
        self._radio_groups = {}
        self._field_highlight_items = {}
        self._signature_overlay_items = []
        # Zelfde reset als tkinter's display_page (tab.selected_text = ""):
        # een volledige her-render (zoom/navigatie) wist de tekstselectie.
        self._selected_text = ""
        self._selection_overlay_items = []
        self._search_overlay_items = []

        layout, total_width, total_height = rendering.compute_page_layout(
            self.pdf_document, self.zoom_level, self.book_mode
        )
        self.page_layout = layout
        self._layout_by_page = {entry.page_num: entry for entry in layout}
        self.scene().setSceneRect(0, 0, total_width, total_height)

        for entry in layout:
            placeholder = QGraphicsRectItem(0, 0, entry.width, entry.height)
            placeholder.setPos(entry.x, entry.y)
            placeholder.setBrush(QBrush(PLACEHOLDER_COLOR))
            placeholder.setPen(QPen(Qt.PenStyle.NoPen))
            self.scene().addItem(placeholder)
            self._placeholder_items[entry.page_num] = placeholder

        for annotation in self.text_annotations:
            self._add_text_annotation_overlay(annotation)

        for annotation in self.signature_annotations:
            self._add_signature_overlay(annotation)

        if self.form_mode:
            self._build_form_overlays()

        # Na zoomen/draaien de zoekkaders op de nieuwe posities terugzetten.
        self._draw_search_overlay()

        if force_render:
            self.render_visible_pages(force=True)

    def _schedule_render(self, *_args):
        self._render_timer.start(RENDER_DEBOUNCE_MS)

    def render_visible_pages(self, force=False):
        """Render alleen de pagina's die in beeld staan (plus marge)."""
        if not self.pdf_document or not self.page_layout:
            return

        viewport_rect = self.mapToScene(self.viewport().rect()).boundingRect()
        wanted = rendering.visible_page_numbers(
            self.page_layout, viewport_rect.top(), viewport_rect.height(), self.current_page
        )
        if not force and wanted == self._rendered_pages:
            return

        wanted_set = set(wanted)

        for page_num in list(self._pixmap_items.keys()):
            if page_num not in wanted_set:
                item = self._pixmap_items.pop(page_num)
                self.scene().removeItem(item)
                self._restore_placeholder(page_num)
                self._remove_field_highlights(page_num)

        for page_num in wanted:
            if page_num in self._pixmap_items:
                continue
            pixmap = self._pixmap_cache.get(page_num)
            if pixmap is None or pixmap.devicePixelRatio() != self.devicePixelRatioF():
                pixmap = self._render_page_pixmap(page_num)
                self._pixmap_cache[page_num] = pixmap

            placeholder = self._placeholder_items.pop(page_num, None)
            if placeholder is not None:
                self.scene().removeItem(placeholder)

            entry = self._layout_by_page[page_num]
            item = QGraphicsPixmapItem(pixmap)
            item.setPos(entry.x, entry.y)
            item.setZValue(1)
            self.scene().addItem(item)
            self._pixmap_items[page_num] = item
            self._add_field_highlights(page_num)

        self._rendered_pages = wanted
        anchor = wanted[0] if wanted else self.current_page
        rendering.trim_page_cache(self._pixmap_cache, wanted, anchor)

        new_current = self.current_page_number()
        if new_current != self.current_page:
            self.current_page = new_current
            self.pageChanged.emit(new_current)

    def _restore_placeholder(self, page_num):
        if page_num in self._placeholder_items:
            return
        entry = self._layout_by_page.get(page_num)
        if entry is None:
            return
        placeholder = QGraphicsRectItem(0, 0, entry.width, entry.height)
        placeholder.setPos(entry.x, entry.y)
        placeholder.setBrush(QBrush(PLACEHOLDER_COLOR))
        placeholder.setPen(QPen(Qt.PenStyle.NoPen))
        self.scene().addItem(placeholder)
        self._placeholder_items[page_num] = placeholder

    def _render_page_pixmap(self, page_num) -> QPixmap:
        page = self.pdf_document[page_num]
        return page_pixmap.render_page(page, self.zoom_level, self.devicePixelRatioF())

    # ── Zoom & navigatie ─────────────────────────────────────────────

    def _recompute_fit_width_zoom(self):
        viewport_width = self.viewport().width()
        if viewport_width <= 1:
            viewport_width = 800
        self.zoom_level = rendering.fit_width_zoom(self.pdf_document, viewport_width, self.book_mode)

    def _rebuild_layout_keep_page(self):
        """rebuild_layout() herbouwt de scene op scherm-pixelcoördinaten die
        bij een andere zoom/boek-modus totaal anders liggen - zonder dit
        bleef de schuifbalk op zijn oude pixelwaarde staan, wat na het
        zoomen of wisselen van boek-modus naar een compleet andere pagina
        sprong (bv. van pagina 30 naar 24 na zoom in). Renderen we dus met
        force_render=False en scrollen we expliciet terug naar de pagina
        waar de gebruiker was."""
        current = self.current_page
        self.rebuild_layout(force_render=False)
        self.go_to_page(current)

    def set_zoom_mode_fit_width(self):
        if not self.pdf_document:
            return
        self.zoom_mode = "fit_width"
        self._recompute_fit_width_zoom()
        self._rebuild_layout_keep_page()
        self.zoomChanged.emit(self.zoom_level)

    def toggle_book_mode(self):
        """Wissel boek-modus (twee pagina's naast elkaar) aan/uit.

        Poort van NVict_Reader.py:6521-6538 (toggle_book_mode)."""
        if not self.pdf_document:
            return
        self.book_mode = not self.book_mode
        if self.zoom_mode == "fit_width":
            self._recompute_fit_width_zoom()
        self._rebuild_layout_keep_page()
        self.zoomChanged.emit(self.zoom_level)

    def zoom_in(self):
        self._set_manual_zoom(self.zoom_level * 1.25)

    def zoom_out(self):
        self._set_manual_zoom(self.zoom_level * 0.8)

    def _set_manual_zoom(self, new_zoom):
        if not self.pdf_document:
            return
        self.zoom_mode = "manual"
        self.zoom_level = max(0.1, min(new_zoom, 8.0))
        self._rebuild_layout_keep_page()
        self.zoomChanged.emit(self.zoom_level)

    def current_page_number(self):
        if not self.page_layout:
            return 0
        viewport_rect = self.mapToScene(self.viewport().rect()).boundingRect()
        top = viewport_rect.top()
        for entry in self.page_layout:
            if entry.y + entry.height > top:
                return entry.page_num
        return self.page_layout[-1].page_num

    def go_to_page(self, page_num):
        if not self.page_layout:
            return
        page_num = max(0, min(page_num, len(self.page_layout) - 1))
        entry = self._layout_by_page[page_num]
        self.centerOn(entry.x + entry.width / 2, entry.y + self.viewport().height() / 3)
        # render_visible_pages() herberekent zelf ook current_page via de
        # "bovenste zichtbare pagina"-heuristiek (current_page_number) -
        # bij een korte pagina die nog net met een randje in beeld blijft
        # na het scrollen kan dat de net aangevraagde pagina overschrijven
        # met de vorige. Daarom hier NA het renderen alsnog forceren naar
        # de daadwerkelijk aangevraagde pagina.
        self.render_visible_pages(force=True)
        if self.current_page != page_num:
            self.current_page = page_num
            self.pageChanged.emit(page_num)

    def next_page(self):
        self.go_to_page(self.current_page + 1)

    def prev_page(self):
        self.go_to_page(self.current_page - 1)

    def first_page(self):
        self.go_to_page(0)

    def last_page(self):
        if self.page_layout:
            self.go_to_page(len(self.page_layout) - 1)

    # ── Zoeken (fase 10) ─────────────────────────────────────────────

    def _clear_search_overlay(self):
        for item in self._search_overlay_items:
            self.scene().removeItem(item)
        self._search_overlay_items = []

    def search_all(self, term):
        """Zoek alle treffers van `term` in het hele document. De eerste
        next_search_hit(+1) springt naar de eerste treffer vanaf de huidige
        pagina, zodat zoeken niet steeds bij pagina 1 begint."""
        self._clear_search_overlay()
        self.search_hits = []
        self._search_index = -1
        if not self.pdf_document or not term:
            return
        for page_num in range(len(self.pdf_document)):
            for rect in self.pdf_document[page_num].search_for(term):
                self.search_hits.append((page_num, rect))
        # Startpunt: net vóór de eerste treffer op of na de huidige pagina.
        for index, (page_num, _rect) in enumerate(self.search_hits):
            if page_num >= self.current_page:
                self._search_index = index - 1
                break

    def next_search_hit(self, step) -> int:
        """Ga naar de volgende (+1) of vorige (-1) treffer, rondlopend.
        Geeft de index van de getoonde treffer terug (-1 = geen treffers)."""
        if not self.search_hits:
            self._clear_search_overlay()
            return -1
        self._search_index = (self._search_index + step) % len(self.search_hits)
        page_num, rect = self.search_hits[self._search_index]
        if page_num != self.current_page:
            self.go_to_page(page_num)
        entry = self._layout_by_page.get(page_num)
        if entry is not None:
            # Treffer in beeld brengen (ook als hij onderaan een pagina staat).
            self.ensureVisible(
                entry.x + rect.x0 * self.zoom_level, entry.y + rect.y0 * self.zoom_level,
                (rect.x1 - rect.x0) * self.zoom_level, (rect.y1 - rect.y0) * self.zoom_level,
                60, 120,
            )
        self._draw_search_overlay()
        return self._search_index

    def clear_search(self):
        self.search_hits = []
        self._search_index = -1
        self._clear_search_overlay()

    def _draw_search_overlay(self):
        """Oranje kaders om alle treffers op de pagina van de huidige
        treffer; de huidige treffer zelf ook gevuld."""
        self._clear_search_overlay()
        if not (0 <= self._search_index < len(self.search_hits)):
            return
        current_page, _ = self.search_hits[self._search_index]
        entry = self._layout_by_page.get(current_page)
        if entry is None:
            return
        for index, (page_num, rect) in enumerate(self.search_hits):
            if page_num != current_page:
                continue
            x0 = entry.x + rect.x0 * self.zoom_level
            y0 = entry.y + rect.y0 * self.zoom_level
            item = QGraphicsRectItem(0, 0, (rect.x1 - rect.x0) * self.zoom_level, (rect.y1 - rect.y0) * self.zoom_level)
            item.setPos(x0, y0)
            item.setPen(SEARCH_HIGHLIGHT_PEN)
            if index == self._search_index:
                item.setBrush(SEARCH_CURRENT_BRUSH)
            else:
                item.setBrush(QBrush(Qt.BrushStyle.NoBrush))
            item.setZValue(3)
            self.scene().addItem(item)
            self._search_overlay_items.append(item)

    # ── Annotaties: tekst & markeren (fase 2) ──────────────────────────

    def set_tool_mode(self, mode):
        """Zet de actieve tool ("text_annotate"/"highlight"/None), exclusief.

        Exclusief met form_mode (fase 4): een klik-tool en de aanhoudende
        formulier-overlay-weergave kunnen niet gelijktijdig actief zijn,
        zelfde exclusiviteit als in NVict_Reader.py (punt 7 van het
        fase-4-onderzoek).
        """
        self.tool_mode = mode
        if mode is not None and self.form_mode:
            self.set_form_mode(False)
        if mode == "text_annotate":
            self.setCursor(Qt.CursorShape.IBeamCursor)
        elif mode in ("highlight", "signature"):
            self.setCursor(Qt.CursorShape.CrossCursor)
        else:
            self.unsetCursor()

    def _page_at_scene_pos(self, pos):
        """Geef de PageLayoutEntry terug waar `pos` (scene-coördinaten) binnen valt."""
        for entry in self.page_layout:
            if entry.x <= pos.x() <= entry.x + entry.width and entry.y <= pos.y() <= entry.y + entry.height:
                return entry
        return None

    def _words_for_page(self, page_num):
        words = self._word_cache.get(page_num)
        if words is None:
            words = rendering.get_page_words(self.pdf_document, page_num)
            self._word_cache[page_num] = words
            rendering.trim_page_cache(self._word_cache, keep=[page_num], anchor=self.current_page,
                                       max_pages=rendering.WORD_CACHE_PAGES)
        return words

    # ── Tekst-annotaties ──

    def _add_text_annotation_overlay(self, annotation: TextAnnotation):
        entry = self._layout_by_page.get(annotation.page_num)
        if entry is None:
            return
        item = _TextItem(annotation.text, annotation, self)
        font = QFont(_FONT_FAMILY_BY_CODE.get(annotation.fontname, "Arial"))
        font.setPixelSize(max(1, round(annotation.font_size * self.zoom_level)))
        item.setFont(font)
        item.setBrush(QBrush(_qcolor_from_pdf(annotation.color)))
        item.setPos(entry.x + annotation.pdf_x * self.zoom_level, entry.y + annotation.pdf_y * self.zoom_level)
        item.setZValue(2)
        self.scene().addItem(item)
        self._text_overlay_items.append((annotation, item))

    def _text_annotation_at(self, pos):
        for annotation, item in self._text_overlay_items:
            if item.contains(item.mapFromScene(pos)):
                return annotation, item
        return None

    def _remove_text_annotation_overlay(self, annotation):
        for pair in list(self._text_overlay_items):
            if pair[0] is annotation:
                self._text_overlay_items.remove(pair)
                self.scene().removeItem(pair[1])
                return

    def _undo_add_text_annotation(self, annotation):
        """Undo van 'tekst toevoegen': verwijder de net toegevoegde annotatie."""
        self._remove_text_annotation_overlay(annotation)
        if annotation in self.text_annotations:
            self.text_annotations.remove(annotation)
        self.stateChanged.emit()

    def _undo_remove_text_annotation(self, annotation):
        """Undo van 'tekst verwijderen': voeg de annotatie terug toe."""
        self.text_annotations.append(annotation)
        self._add_text_annotation_overlay(annotation)
        self.stateChanged.emit()

    def _undo_edit_text_annotation(self, annotation, old_values):
        """Undo van 'tekst bewerken': herstel de vorige waarden."""
        self._remove_text_annotation_overlay(annotation)
        annotation.text = old_values["text"]
        annotation.font_size = old_values["font_size"]
        annotation.color = old_values["color"]
        annotation.fontname = old_values["fontname"]
        self._add_text_annotation_overlay(annotation)
        self.stateChanged.emit()

    def _remove_text_annotation(self, annotation, item):
        if annotation in self.text_annotations:
            self.text_annotations.remove(annotation)
        if (annotation, item) in self._text_overlay_items:
            self._text_overlay_items.remove((annotation, item))
        self.scene().removeItem(item)
        self.set_undo("tekst verwijderen", lambda ann=annotation: self._undo_remove_text_annotation(ann))
        self.stateChanged.emit()

    def _edit_text_annotation(self, annotation, item):
        existing = {
            "text": annotation.text, "font_size": annotation.font_size,
            "color": annotation.color, "fontname": annotation.fontname,
        }
        dialog = TextAnnotationDialog(self, existing=existing)
        if not dialog.exec():
            return
        if dialog.delete_requested():
            self._remove_text_annotation(annotation, item)
            return
        result = dialog.get_result()
        if result["text"]:
            old_values = dict(existing)
            annotation.text = result["text"]
            annotation.font_size = result["font_size"]
            annotation.color = result["color"]
            annotation.fontname = result["fontname"]
            self._text_overlay_items.remove((annotation, item))
            self.scene().removeItem(item)
            self._add_text_annotation_overlay(annotation)
            self.set_undo(
                "tekst bewerken",
                lambda ann=annotation, old=old_values: self._undo_edit_text_annotation(ann, old),
            )
            self.stateChanged.emit()

    def _undo_move_text_annotation(self, annotation, old_pos):
        annotation.pdf_x, annotation.pdf_y = old_pos
        self._remove_text_annotation_overlay(annotation)
        self._add_text_annotation_overlay(annotation)
        self.stateChanged.emit()

    def _finish_text_press(self, release_scene_pos):
        """Loslaten na indrukken op eigen tekst: bewogen = verplaatst
        (ongedaan te maken), niet bewogen = klik = bewerken/verwijderen."""
        annotation, item, press_scene_pos, old_pos = self._text_press
        self._text_press = None
        moved = (release_scene_pos - press_scene_pos).manhattanLength() * self.transform().m11()
        if moved >= _TEXT_DRAG_THRESHOLD_PX:
            self.set_undo("tekst verplaatsen", lambda ann=annotation, pos=old_pos: self._undo_move_text_annotation(ann, pos))
            self.stateChanged.emit()
        else:
            annotation.pdf_x, annotation.pdf_y = old_pos
            self._edit_text_annotation(annotation, item)

    def _handle_text_annotate_click(self, scene_pos):
        entry = self._page_at_scene_pos(scene_pos)
        if entry is None:
            return
        pdf_x = (scene_pos.x() - entry.x) / self.zoom_level
        pdf_y_click = (scene_pos.y() - entry.y) / self.zoom_level

        dialog = TextAnnotationDialog(self)
        if dialog.exec():
            result = dialog.get_result()
            if result["text"]:
                # Y-correctie zodat het klikpunt de onderkant van de tekst is,
                # zelfde correctie als NVict_Reader.py:4722.
                annotation = TextAnnotation(
                    page_num=entry.page_num, pdf_x=pdf_x, pdf_y=pdf_y_click - result["font_size"],
                    text=result["text"], font_size=result["font_size"],
                    color=result["color"], fontname=result["fontname"],
                )
                self.text_annotations.append(annotation)
                self._add_text_annotation_overlay(annotation)
                self.set_undo("tekst toevoegen", lambda ann=annotation: self._undo_add_text_annotation(ann))
                self.stateChanged.emit()

    # ── Markeren (highlight) ──

    def _handle_highlight_press(self, scene_pos):
        self._drag_start_scene = scene_pos
        self._drag_rect_item = QGraphicsRectItem(scene_pos.x(), scene_pos.y(), 0, 0)
        self._drag_rect_item.setBrush(DRAG_SELECTION_BRUSH)
        self._drag_rect_item.setPen(DRAG_SELECTION_PEN)
        self._drag_rect_item.setZValue(3)
        self.scene().addItem(self._drag_rect_item)

    def _handle_highlight_move(self, scene_pos):
        if self._drag_rect_item is None or self._drag_start_scene is None:
            return
        x1, y1 = self._drag_start_scene.x(), self._drag_start_scene.y()
        x2, y2 = scene_pos.x(), scene_pos.y()
        rect_x, rect_y = min(x1, x2), min(y1, y2)
        self._drag_rect_item.setRect(rect_x, rect_y, abs(x2 - x1), abs(y2 - y1))

    def _handle_highlight_release(self, scene_pos):
        if self._drag_rect_item is not None:
            self.scene().removeItem(self._drag_rect_item)
            self._drag_rect_item = None
        if self._drag_start_scene is None:
            return

        left = min(self._drag_start_scene.x(), scene_pos.x())
        right = max(self._drag_start_scene.x(), scene_pos.x())
        top = min(self._drag_start_scene.y(), scene_pos.y())
        bottom = max(self._drag_start_scene.y(), scene_pos.y())
        self._drag_start_scene = None

        fitz = get_fitz()
        for entry in self.page_layout:
            page_right = entry.x + entry.width
            page_bottom = entry.y + entry.height
            if entry.x > right or page_right < left or entry.y > bottom or page_bottom < top:
                continue

            quads = []
            for word in self._words_for_page(entry.page_num):
                wx0 = entry.x + word.x0 * self.zoom_level
                wy0 = entry.y + word.y0 * self.zoom_level
                wx1 = entry.x + word.x1 * self.zoom_level
                wy1 = entry.y + word.y1 * self.zoom_level
                if wx1 < left or wx0 > right or wy1 < top or wy0 > bottom:
                    continue
                quads.append(fitz.Rect(word.x0, word.y0, word.x1, word.y1).quad)

            if quads:
                self._apply_highlight(entry.page_num, quads)

    def _invalidate_page_render(self, page_num):
        """Gooi de cache weg én het al getekende item (als dat er is).

        render_visible_pages slaat een pagina die al in _pixmap_items staat
        over ("continue"), ook als de onderliggende cache-pixmap net
        ongeldig is gemaakt - zonder deze stap bleef een highlight/rotatie
        pas zichtbaar na een volledige her-render (bv. door te zoomen).
        """
        self._pixmap_cache.pop(page_num, None)
        item = self._pixmap_items.pop(page_num, None)
        if item is not None:
            self.scene().removeItem(item)
            self._restore_placeholder(page_num)
            # Het her-renderen voegt de veld-markeringen opnieuw toe; de oude
            # moeten dus weg, anders liggen ze dubbel over elkaar.
            self._remove_field_highlights(page_num)

    def _apply_highlight(self, page_num, quads, record_undo=True):
        page = self.pdf_document[page_num]
        annot = page.add_highlight_annot(quads)
        annot.set_colors(stroke=HIGHLIGHT_COLOR)
        annot.update()
        highlight = HighlightAnnotation(page_num=page_num, quads=quads, xref=annot.xref)
        self.highlight_annotations.append(highlight)
        self._invalidate_page_render(page_num)
        self.render_visible_pages(force=True)
        if record_undo:
            self.set_undo("markering toevoegen", lambda h=highlight: self._remove_highlight(h, record_undo=False))
        self.stateChanged.emit()

    def _highlight_at(self, entry, scene_pos):
        pdf_x = (scene_pos.x() - entry.x) / self.zoom_level
        pdf_y = (scene_pos.y() - entry.y) / self.zoom_level
        for highlight in self.highlight_annotations:
            if highlight.page_num != entry.page_num:
                continue
            for quad in highlight.quads:
                rect = quad.rect
                if rect.x0 <= pdf_x <= rect.x1 and rect.y0 <= pdf_y <= rect.y1:
                    return highlight
        return None

    def _remove_highlight(self, highlight, record_undo=True):
        page = self.pdf_document[highlight.page_num]
        try:
            annot = page.load_annot(highlight.xref)
            page.delete_annot(annot)
        except Exception:
            pass
        if highlight in self.highlight_annotations:
            self.highlight_annotations.remove(highlight)
        self._invalidate_page_render(highlight.page_num)
        self.render_visible_pages(force=True)
        if record_undo:
            self.set_undo(
                "markering verwijderen",
                lambda pn=highlight.page_num, q=highlight.quads: self._apply_highlight(pn, q, record_undo=False),
            )
        self.stateChanged.emit()

    def _handle_right_click(self, scene_pos):
        entry = self._page_at_scene_pos(scene_pos)
        if entry is None:
            return

        text_hit = self._text_annotation_at(scene_pos)
        if text_hit is not None:
            annotation, item = text_hit
            menu = QMenu(self)
            edit_action = menu.addAction(tr("Tekst bewerken..."))
            remove_action = menu.addAction(tr("Tekst verwijderen"))
            chosen = menu.exec(self.viewport().mapToGlobal(self.mapFromScene(scene_pos)))
            if chosen == edit_action:
                self._edit_text_annotation(annotation, item)
            elif chosen == remove_action:
                self._remove_text_annotation(annotation, item)
            return

        highlight = self._highlight_at(entry, scene_pos)
        if highlight is not None:
            menu = QMenu(self)
            remove_action = menu.addAction(tr("Markering verwijderen"))
            chosen = menu.exec(self.viewport().mapToGlobal(self.mapFromScene(scene_pos)))
            if chosen == remove_action:
                self._remove_highlight(highlight)
            return

        signature_hit = self._signature_at(scene_pos)
        if signature_hit is not None:
            annotation, item = signature_hit
            menu = QMenu(self)
            bigger_action = menu.addAction(tr("Groter"))
            smaller_action = menu.addAction(tr("Kleiner"))
            menu.addSeparator()
            save_action = menu.addAction(tr("Bewaren voor de volgende keer"))
            menu.addSeparator()
            remove_action = menu.addAction(tr("Handtekening verwijderen"))
            chosen = menu.exec(self.viewport().mapToGlobal(self.mapFromScene(scene_pos)))
            if chosen in (bigger_action, smaller_action):
                old = item._snapshot()
                item.set_size_pt(annotation.width * (1.25 if chosen == bigger_action else 0.8))
                self.set_undo("handtekening vergroten/verkleinen", lambda ann=annotation, o=old: self._restore_signature(ann, o))
                self.stateChanged.emit()
            elif chosen == save_action:
                signature_store.save(QImage.fromData(annotation.image_bytes))
            elif chosen == remove_action:
                self._remove_signature(annotation, item)

    # ── Hyperlinks (fase 6) ──────────────────────────────────────────────

    def _links_for_page(self, page_num):
        links = self._links_cache.get(page_num)
        if links is None:
            links = list(self.pdf_document[page_num].get_links())
            self._links_cache[page_num] = links
            rendering.trim_page_cache(self._links_cache, keep=[page_num], anchor=self.current_page,
                                       max_pages=LINKS_CACHE_PAGES)
        return links

    def _link_at_scene_pos(self, scene_pos):
        entry = self._page_at_scene_pos(scene_pos)
        if entry is None:
            return None
        pdf_x = (scene_pos.x() - entry.x) / self.zoom_level
        pdf_y = (scene_pos.y() - entry.y) / self.zoom_level
        for link in self._links_for_page(entry.page_num):
            rect = link.get("from")
            if rect is not None and rect.x0 <= pdf_x <= rect.x1 and rect.y0 <= pdf_y <= rect.y1:
                return link
        return None

    def _handle_link_click(self, link):
        uri = link.get("uri")
        if uri:
            self._open_external_link(uri)
            return
        target_page = link.get("page")
        if target_page is not None and target_page >= 0:
            self.go_to_page(target_page)

    def _open_external_link(self, uri):
        if not security.is_safe_link_url(uri):
            QMessageBox.warning(
                self, tr("Link geblokkeerd"),
                tr("Deze link is niet geopend omdat het geen gewone web- of e-mailkoppeling is.\n\n"
                   "Alleen http, https en mailto worden toegestaan."),
            )
            return

        # De URL komt uit de PDF: platte tekst, anders rendert Qt er HTML van.
        answer = plain_text.message(
            self, QMessageBox.Icon.Question, tr("Link openen"),
            tr("Weet je zeker dat je deze link wilt openen?") + "\n\n" + security.shorten_for_display(uri),
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if answer == QMessageBox.StandardButton.Yes:
            try:
                webbrowser.open(uri)
            except Exception as exc:
                QMessageBox.critical(self, tr("Fout"), tr("Kan de link niet openen:") + f"\n{exc}")

    # ── Tekstselectie & kopiëren (fase 6) ────────────────────────────────

    def copy_selected_text(self):
        if self._selected_text:
            QApplication.clipboard().setText(self._selected_text)

    def _clear_text_selection(self):
        for item in self._selection_overlay_items:
            self.scene().removeItem(item)
        self._selection_overlay_items = []
        self._selected_text = ""

    def _handle_text_select_release(self, scene_pos):
        if self._drag_rect_item is not None:
            self.scene().removeItem(self._drag_rect_item)
            self._drag_rect_item = None
        if self._drag_start_scene is None:
            return

        left = min(self._drag_start_scene.x(), scene_pos.x())
        right = max(self._drag_start_scene.x(), scene_pos.x())
        top = min(self._drag_start_scene.y(), scene_pos.y())
        bottom = max(self._drag_start_scene.y(), scene_pos.y())
        self._drag_start_scene = None

        selected_words = []  # (text, wx0, wy0, wx1, wy1) in scene-coördinaten
        for entry in self.page_layout:
            page_right = entry.x + entry.width
            page_bottom = entry.y + entry.height
            if entry.x > right or page_right < left or entry.y > bottom or page_bottom < top:
                continue
            for word in self._words_for_page(entry.page_num):
                wx0 = entry.x + word.x0 * self.zoom_level
                wy0 = entry.y + word.y0 * self.zoom_level
                wx1 = entry.x + word.x1 * self.zoom_level
                wy1 = entry.y + word.y1 * self.zoom_level
                if wx1 < left or wx0 > right or wy1 < top or wy0 > bottom:
                    continue
                selected_words.append((word.text, wx0, wy0, wx1, wy1))

        if not selected_words:
            return

        # Sorteer leesvolgorde: eerst op regel (y), dan van links naar rechts.
        selected_words.sort(key=lambda w: (round(w[2]), w[1]))
        text_parts = []
        last_y = None
        for text, wx0, wy0, wx1, wy1 in selected_words:
            if last_y is not None and abs(wy0 - last_y) > 5:
                text_parts.append("\n")
            elif text_parts:
                text_parts.append(" ")
            text_parts.append(text)
            last_y = wy0

            rect_item = QGraphicsRectItem(0, 0, wx1 - wx0, wy1 - wy0)
            rect_item.setPos(wx0, wy0)
            rect_item.setBrush(DRAG_SELECTION_BRUSH)
            rect_item.setPen(DRAG_SELECTION_PEN)
            rect_item.setZValue(3)
            self.scene().addItem(rect_item)
            self._selection_overlay_items.append(rect_item)

        self._selected_text = "".join(text_parts).strip()

    # ── Formuliervelden (fase 4) ────────────────────────────────────────

    def _widgets_for_page(self, page_num):
        widgets = self._widgets_cache.get(page_num)
        if widgets is None:
            widgets = list(self.pdf_document[page_num].widgets())
            self._widgets_cache[page_num] = widgets
            rendering.trim_page_cache(self._widgets_cache, keep=[page_num], anchor=self.current_page,
                                       max_pages=FORM_WIDGETS_CACHE_PAGES)
        return widgets

    def _document_has_widgets(self):
        if not self.pdf_document:
            return False
        return any(self._widgets_for_page(page_num) for page_num in range(len(self.pdf_document)))

    def set_form_mode(self, enabled):
        """Schakel de formulier-invulmodus in/uit.

        Geeft False terug als inschakelen niet kan omdat het document geen
        enkel formulierveld heeft (aanroeper toont dan de melding, zoals
        NVict_Reader.py:4223-4226) - form_mode blijft in dat geval uit.
        """
        if enabled:
            if not self._document_has_widgets():
                return False
            self.form_mode = True
            self.set_tool_mode(None)
            self._build_form_overlays()
        else:
            self.form_mode = False
            self._clear_form_overlays()
            self._refresh_field_highlights()
        return True

    def _build_form_overlays(self):
        self._clear_form_overlays()
        for page_num, entry in self._layout_by_page.items():
            for widget in self._widgets_for_page(page_num):
                rect = widget.rect
                x = entry.x + rect.x0 * self.zoom_level
                y = entry.y + rect.y0 * self.zoom_level
                w = max((rect.x1 - rect.x0) * self.zoom_level, 30)
                h = max((rect.y1 - rect.y0) * self.zoom_level, 20)

                field_widget = form_overlay.create_field_widget(widget, self._on_form_value_changed, self._radio_groups)
                field_widget.resize(int(w), int(h))
                proxy = self.scene().addWidget(field_widget)
                proxy.setPos(x, y)
                proxy.setZValue(4)
                self._form_overlay_items.append(proxy)

    def _clear_form_overlays(self):
        for proxy in self._form_overlay_items:
            self.scene().removeItem(proxy)
        self._form_overlay_items = []
        self._radio_groups = {}

    def _on_form_value_changed(self, xref, value):
        self.form_field_values[xref] = value
        # Geen undo hiervoor (fase-10-scope): dit vuurt per toets/toggle, dus
        # "laatste actie ongedaan maken" zou alleen het laatste tekentje
        # terugdraaien - niet nuttig bij single-step undo.
        self.stateChanged.emit()

    def _add_field_highlights(self, page_num):
        entry = self._layout_by_page.get(page_num)
        widgets = self._widgets_for_page(page_num)
        if entry is None or not widgets:
            return
        items = []
        for widget in widgets:
            rect = widget.rect
            x = entry.x + rect.x0 * self.zoom_level
            y = entry.y + rect.y0 * self.zoom_level
            w = (rect.x1 - rect.x0) * self.zoom_level
            h = (rect.y1 - rect.y0) * self.zoom_level

            highlight = QGraphicsRectItem(0, 0, w, h)
            highlight.setPos(x, y)
            highlight.setBrush(FIELD_HIGHLIGHT_BRUSH)
            highlight.setPen(FIELD_HIGHLIGHT_PEN)
            highlight.setZValue(1.5)
            self.scene().addItem(highlight)
            items.append(highlight)

            if not self.form_mode and widget.xref in self.form_field_values:
                value = self.form_field_values[widget.xref]
                if widget.field_type in (form_overlay.FIELD_TYPE_CHECKBOX, form_overlay.FIELD_TYPE_RADIOBUTTON):
                    text = "✓" if value else ""
                else:
                    text = str(value)
                if text:
                    text_item = QGraphicsSimpleTextItem(text)
                    font = QFont("Arial")
                    font.setPixelSize(max(1, round(min(h, 16) * 0.8)))
                    text_item.setFont(font)
                    text_item.setPos(x + 2, y)
                    text_item.setZValue(1.6)
                    self.scene().addItem(text_item)
                    items.append(text_item)

        self._field_highlight_items[page_num] = items

    def _remove_field_highlights(self, page_num):
        for item in self._field_highlight_items.pop(page_num, []):
            self.scene().removeItem(item)

    def _refresh_field_highlights(self):
        for page_num in list(self._pixmap_items.keys()):
            self._remove_field_highlights(page_num)
            self._add_field_highlights(page_num)

    # ── Handtekening (fase 5) ────────────────────────────────────────────

    def _add_signature_overlay(self, annotation: SignatureAnnotation):
        entry = self._layout_by_page.get(annotation.page_num)
        if entry is None:
            return
        image = QImage.fromData(annotation.image_bytes)
        if image.isNull():
            return
        pixmap = QPixmap.fromImage(image).scaled(
            max(1, round(annotation.width * self.zoom_level)),
            max(1, round(annotation.height * self.zoom_level)),
            Qt.AspectRatioMode.IgnoreAspectRatio, Qt.TransformationMode.SmoothTransformation,
        )
        item = _SignatureItem(pixmap, annotation, self)
        item.setPos(entry.x + annotation.pdf_x * self.zoom_level, entry.y + annotation.pdf_y * self.zoom_level)
        item.setZValue(2)
        self.scene().addItem(item)
        self._signature_overlay_items.append(item)

    def _restore_signature(self, annotation, values):
        """Undo van verplaatsen/schalen: het item kan sinds die actie opnieuw
        aangemaakt zijn (zoomen), dus via de annotatie het huidige zoeken."""
        for item in self._signature_overlay_items:
            if item.annotation is annotation:
                item.restore(values)
                return
        annotation.pdf_x, annotation.pdf_y, annotation.width, annotation.height = values
        self.stateChanged.emit()

    def _signature_at(self, scene_pos):
        for item in self._signature_overlay_items:
            if item.contains(item.mapFromScene(scene_pos)):
                return item.annotation, item
        return None

    def _remove_signature(self, annotation, item, record_undo=True):
        if annotation in self.signature_annotations:
            self.signature_annotations.remove(annotation)
        if item in self._signature_overlay_items:
            self._signature_overlay_items.remove(item)
        self.scene().removeItem(item)
        if record_undo:
            self.set_undo("handtekening verwijderen", lambda ann=annotation: self._undo_remove_signature(ann))
        self.stateChanged.emit()

    def _undo_remove_signature(self, annotation):
        self.signature_annotations.append(annotation)
        self._add_signature_overlay(annotation)
        self.stateChanged.emit()

    def _undo_place_signature(self, annotation):
        item = None
        for it in self._signature_overlay_items:
            if it.annotation is annotation:
                item = it
                break
        if item is not None:
            self._remove_signature(annotation, item, record_undo=False)

    def _handle_signature_click(self, scene_pos):
        entry = self._page_at_scene_pos(scene_pos)
        if entry is None:
            return

        # Bewaarde handtekeningen alleen na Windows Hello als de beveiliging aan staat
        show_saved = (not signature_store.has_saved()) or windows_hello.unlock_signatures(
            tr("Bevestig dat u het bent om uw bewaarde handtekening te gebruiken")
        )
        dialog = SignatureDialog(self, show_saved=show_saved)
        if not dialog.exec():
            return
        image = dialog.get_image()
        if image is None:
            return

        target_width = dialog.get_target_width_pt()
        aspect = image.height() / image.width() if image.width() else 1.0
        target_height = target_width * aspect

        pdf_x = (scene_pos.x() - entry.x) / self.zoom_level
        pdf_y = (scene_pos.y() - entry.y) / self.zoom_level

        annotation = SignatureAnnotation(
            page_num=entry.page_num, pdf_x=pdf_x, pdf_y=pdf_y,
            width=target_width, height=target_height,
            image_bytes=_qimage_to_png_bytes(image),
        )
        self.signature_annotations.append(annotation)
        self._add_signature_overlay(annotation)
        self.set_undo("handtekening plaatsen", lambda ann=annotation: self._undo_place_signature(ann))
        self.stateChanged.emit()

    # ── Qt events ────────────────────────────────────────────────────

    def wheelEvent(self, event):
        # Ctrl + scrollwiel = zoomen, zoals in vrijwel elk ander programma.
        if event.modifiers() & Qt.KeyboardModifier.ControlModifier and self.pdf_document:
            delta = event.angleDelta().y()
            if delta > 0:
                self.zoom_in()
            elif delta < 0:
                self.zoom_out()
            event.accept()
            return
        super().wheelEvent(event)

    def mousePressEvent(self, event):
        if not self.pdf_document:
            super().mousePressEvent(event)
            return

        scene_pos = self.mapToScene(event.position().toPoint())

        if event.button() == Qt.MouseButton.RightButton:
            self._handle_right_click(scene_pos)
            return

        if event.button() == Qt.MouseButton.LeftButton:
            # Eigen toegevoegde tekst: versleepbaar (en klikbaar om te
            # bewerken) in de normale modus en met het tekst-hulpmiddel.
            if self.tool_mode in (None, "text_annotate"):
                text_hit = self._text_annotation_at(scene_pos)
                if text_hit is not None:
                    annotation, item = text_hit
                    self._text_press = (annotation, item, scene_pos, (annotation.pdf_x, annotation.pdf_y))
                    super().mousePressEvent(event)  # Qt's item-drag
                    return
            if self.tool_mode == "text_annotate":
                self._handle_text_annotate_click(scene_pos)
                return
            if self.tool_mode == "highlight":
                self._handle_highlight_press(scene_pos)
                return
            if self.tool_mode == "signature":
                # Klik op een bestaande handtekening: laat Qt's ingebouwde
                # item-drag het overnemen (verslepen) i.p.v. een nieuwe te
                # plaatsen.
                hit_item = self.itemAt(event.position().toPoint())
                if isinstance(hit_item, _SignatureItem):
                    super().mousePressEvent(event)
                    return
                self._handle_signature_click(scene_pos)
                return
            if self.tool_mode is None and isinstance(self.itemAt(event.position().toPoint()), _SignatureItem):
                super().mousePressEvent(event)  # handtekening verslepen/schalen
                return
            if self.tool_mode is None:
                # Normale modus: eerst linkklik checken (stopt daar, net als
                # tkinter's on_click), anders een nieuwe tekstselectie starten.
                link = self._link_at_scene_pos(scene_pos)
                if link is not None:
                    self._clear_text_selection()
                    self._handle_link_click(link)
                    return
                self._clear_text_selection()
                self._handle_highlight_press(scene_pos)  # zelfde sleep-rechthoek-opzet
                return

        super().mousePressEvent(event)

    def mouseMoveEvent(self, event):
        scene_pos = self.mapToScene(event.position().toPoint())

        if self._drag_rect_item is not None:
            self._handle_highlight_move(scene_pos)
            return

        if self.tool_mode is None and self.pdf_document:
            hovering = self._link_at_scene_pos(scene_pos) is not None
            if hovering != self._hovering_link:
                self._hovering_link = hovering
                if hovering:
                    self.setCursor(Qt.CursorShape.PointingHandCursor)
                else:
                    self.unsetCursor()

        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event):
        if self._text_press is not None:
            super().mouseReleaseEvent(event)
            self._finish_text_press(self.mapToScene(event.position().toPoint()))
            return
        if self._drag_rect_item is not None:
            scene_pos = self.mapToScene(event.position().toPoint())
            if self.tool_mode == "highlight":
                self._handle_highlight_release(scene_pos)
            else:
                self._handle_text_select_release(scene_pos)
            return
        super().mouseReleaseEvent(event)

    def event(self, event):
        # Venster naar een scherm met een andere schaal gesleept (of de
        # Windows-schaal gewijzigd): opnieuw renderen, anders blijven de al
        # getekende pagina's op de oude resolutie staan.
        if event.type() == QEvent.Type.DevicePixelRatioChange:
            for page_num in list(self._pixmap_items.keys()):
                self._invalidate_page_render(page_num)
            self._pixmap_cache = {}
            self._rendered_pages = None
            self._schedule_render()
        return super().event(event)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        if self.pdf_document and self.zoom_mode == "fit_width":
            self._recompute_fit_width_zoom()
            self._rebuild_layout_keep_page()

# -*- coding: utf-8 -*-
"""Bestanden omzetten: afbeeldingen naar PDF, afbeeldingen naar een ander
afbeeldingsformaat en PDF-pagina's naar afbeeldingen.

Afbeeldingen worden gelezen en geschreven met Qt (QImageReader/-Writer: JPG,
PNG, BMP, GIF, TIFF, WEBP, ICO), de PDF's gemaakt en gerenderd met PyMuPDF.
Er is dus geen extra bibliotheek (PIL) nodig.

Geen dialogen hier: de aanroeper (MainWindow._convert_files) vraagt het doel
en toont de voortgang; fouten per bestand komen terug in ConvertResult.
"""

import os
import tempfile
from dataclasses import dataclass, field

from PySide6.QtCore import QBuffer, QByteArray, QIODevice, Qt
from PySide6.QtGui import QImage, QImageIOHandler, QImageReader, QImageWriter, QPainter

from .document import get_fitz
from .i18n import tr

IMAGE_EXTENSIONS = ("jpg", "jpeg", "jfif", "png", "bmp", "gif", "tif", "tiff", "webp", "ico")
PDF_EXTENSION = "pdf"

# Uitvoer
OUTPUT_PDF_SINGLE = "pdf_single"
OUTPUT_PDF_EACH = "pdf_each"
IMAGE_OUTPUTS = ("jpg", "png", "tiff", "bmp", "webp")
# Extensies die hetzelfde formaat zijn als de gekozen uitvoer.
_SAME_FORMAT = {
    "jpg": ("jpg", "jpeg", "jfif"),
    "png": ("png",),
    "tiff": ("tif", "tiff"),
    "bmp": ("bmp",),
    "webp": ("webp",),
}
_OUTPUT_EXTENSION = {"jpg": "jpg", "png": "png", "tiff": "tif", "bmp": "bmp", "webp": "webp"}

# Paginaformaat van een PDF die uit afbeeldingen wordt gemaakt
PAGE_A4 = "a4"
PAGE_A4_MARGIN = "a4_margin"
PAGE_IMAGE = "image"

A4_MARGIN_PT = 28.35  # 10 mm
DEFAULT_DPI = 96
JPEG_QUALITY = 90
MAX_PAGE_PT = 14400  # grens van het PDF-formaat (200 inch)
ALLOCATION_LIMIT_MB = 1024  # Qt weigert standaard afbeeldingen boven 256 MB


class ConvertError(Exception):
    """Fout met een voor de gebruiker leesbare (al vertaalde) melding."""


class Cancelled(Exception):
    pass


@dataclass
class ConvertResult:
    created: list = field(default_factory=list)   # paden van gemaakte bestanden
    errors: list = field(default_factory=list)    # (pad, melding)
    cancelled: bool = False


def extension(path) -> str:
    return os.path.splitext(path)[1].lower().lstrip(".")


def is_image(path) -> bool:
    return extension(path) in IMAGE_EXTENSIONS


def is_pdf(path) -> bool:
    return extension(path) == PDF_EXTENSION


def is_supported(path) -> bool:
    return is_image(path) or is_pdf(path)


def open_filter() -> str:
    """Filter voor QFileDialog met alle invoerformaten."""
    images = " ".join(f"*.{ext}" for ext in IMAGE_EXTENSIONS)
    return ";;".join((
        tr("Afbeeldingen en PDF's") + f" ({images} *.pdf)",
        tr("Afbeeldingen") + f" ({images})",
        tr("PDF-bestanden (*.pdf)"),
    ))


# ── Afbeeldingen lezen ────────────────────────────────────────────────

def _read_frames(path):
    """Alle beelden uit een afbeeldingsbestand, rechtop gezet volgens de
    EXIF-oriëntatie. Een TIFF kan meerdere pagina's hebben (scans); van een
    bewegende GIF wordt alleen het eerste beeld genomen."""
    if not os.path.isfile(path):
        raise FileNotFoundError(path)
    QImageReader.setAllocationLimit(ALLOCATION_LIMIT_MB)
    reader = QImageReader(path)
    reader.setDecideFormatFromContent(True)
    reader.setAutoTransform(True)
    count = 1
    if bytes(reader.format()).lower() in (b"tiff", b"tif"):
        count = max(1, reader.imageCount())
    frames = []
    for index in range(count):
        if index and not reader.jumpToImage(index):
            break
        image = reader.read()
        if image.isNull():
            break
        frames.append(image)
    if not frames:
        raise ConvertError(tr("Dit is geen afbeelding die het programma kan lezen."))
    return frames


def _is_plain_jpeg(path) -> bool:
    """JPEG die ongewijzigd in de PDF kan (geen EXIF-draaiing nodig): dan
    blijft de oorspronkelijke compressie behouden, zonder kwaliteitsverlies."""
    reader = QImageReader(path)
    reader.setDecideFormatFromContent(True)
    return (
        bytes(reader.format()).lower() in (b"jpeg", b"jpg")
        and reader.transformation() == QImageIOHandler.Transformation.TransformationNone
    )


def _image_dpi(image) -> float:
    dpi = image.dotsPerMeterX() * 0.0254
    return dpi if 50 <= dpi <= 2400 else DEFAULT_DPI


def _encode(image, fmt, quality=-1) -> bytes:
    data = QByteArray()
    buffer = QBuffer(data)
    buffer.open(QIODevice.OpenModeFlag.WriteOnly)
    ok = image.save(buffer, fmt, quality)
    buffer.close()
    if not ok:
        raise ConvertError(tr("De afbeelding kon niet worden verwerkt."))
    return bytes(data)


def _flatten(image) -> QImage:
    """Doorzichtige delen wit maken (JPG en BMP kennen geen transparantie)."""
    if not image.hasAlphaChannel():
        return image
    flat = QImage(image.size(), QImage.Format.Format_RGB32)
    flat.setDotsPerMeterX(image.dotsPerMeterX())
    flat.setDotsPerMeterY(image.dotsPerMeterY())
    flat.fill(Qt.GlobalColor.white)
    painter = QPainter(flat)
    painter.drawImage(0, 0, image)
    painter.end()
    return flat


# ── Afbeeldingen -> PDF ───────────────────────────────────────────────

def page_layout(width_px, height_px, dpi, page_mode):
    """Geeft ((paginabreedte, paginahoogte), (x0, y0, x1, y1)) in punten.

    PAGE_IMAGE: de pagina is precies zo groot als de afbeelding.
    PAGE_A4 / PAGE_A4_MARGIN: A4, staand of liggend naar de vorm van de
    afbeelding; de afbeelding wordt passend verkleind en gecentreerd, maar
    nooit groter gemaakt dan zijn eigen formaat (kleine plaatjes worden niet
    korrelig opgeblazen).
    """
    width = width_px * 72.0 / dpi
    height = height_px * 72.0 / dpi
    if page_mode == PAGE_IMAGE:
        scale = min(1.0, MAX_PAGE_PT / max(width, height))
        width, height = max(width * scale, 3.0), max(height * scale, 3.0)
        return (width, height), (0.0, 0.0, width, height)

    page_w, page_h = get_fitz().paper_size("a4")
    if width > height:
        page_w, page_h = page_h, page_w
    margin = A4_MARGIN_PT if page_mode == PAGE_A4_MARGIN else 0.0
    scale = min((page_w - 2 * margin) / width, (page_h - 2 * margin) / height, 1.0)
    width, height = width * scale, height * scale
    x0, y0 = (page_w - width) / 2, (page_h - height) / 2
    return (page_w, page_h), (x0, y0, x0 + width, y0 + height)


def add_image_pages(doc, path, page_mode=PAGE_A4) -> int:
    """Voeg de afbeelding (elk beeld van een meerpagina-TIFF apart) als
    pagina('s) achteraan `doc` toe. Geeft het aantal pagina's terug."""
    fitz = get_fitz()
    frames = _read_frames(path)
    plain_jpeg = len(frames) == 1 and _is_plain_jpeg(path)
    for image in frames:
        (page_w, page_h), rect = page_layout(image.width(), image.height(), _image_dpi(image), page_mode)
        page = doc.new_page(width=page_w, height=page_h)
        if plain_jpeg:
            page.insert_image(fitz.Rect(*rect), filename=path)
        else:
            # PNG is verliesvrij en bewaart transparantie.
            page.insert_image(fitz.Rect(*rect), stream=_encode(image, "PNG"))
    return len(frames)


def _save_pdf(doc, target_path):
    """Via een tijdelijk bestand naast het doel, zodat een mislukte
    opslag geen half bestand achterlaat."""
    handle, tmp_path = tempfile.mkstemp(suffix=".pdf", dir=os.path.dirname(os.path.abspath(target_path)))
    os.close(handle)
    try:
        doc.save(tmp_path, garbage=3, deflate=True)
        os.replace(tmp_path, target_path)
    except Exception:
        try:
            os.remove(tmp_path)
        except OSError:
            pass
        raise


def _open_pdf(path):
    """Open een PDF als bron. Beveiligde PDF's worden hier geweigerd: de
    gebruiker kan ze eerst openen en de beveiliging verwijderen."""
    doc = get_fitz().open(path)
    if doc.is_encrypted or doc.needs_pass:
        doc.close()
        raise ConvertError(tr(
            "Deze PDF is beveiligd. Open hem eerst en verwijder de beveiliging "
            "(Bewerken > Beveiliging verwijderen)."
        ))
    if len(doc) == 0:
        doc.close()
        raise ConvertError(tr("Het document bevat geen pagina's."))
    return doc


# ── Naar afbeelding ───────────────────────────────────────────────────

def _write_image(image, target_path, fmt):
    if fmt in ("jpg", "bmp"):
        image = _flatten(image)
    writer = QImageWriter(target_path, fmt.encode("ascii"))
    if fmt in ("jpg", "webp"):
        writer.setQuality(JPEG_QUALITY)
    if not writer.write(image):
        try:
            os.remove(target_path)
        except OSError:
            pass
        raise ConvertError(tr("Het bestand kon niet worden opgeslagen: {error}", error=writer.errorString()))


def _render_page(page, dpi) -> QImage:
    pix = page.get_pixmap(dpi=dpi, alpha=False)
    image = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format.Format_RGB888).copy()
    dots_per_meter = round(dpi / 0.0254)
    image.setDotsPerMeterX(dots_per_meter)
    image.setDotsPerMeterY(dots_per_meter)
    return image


def unique_path(folder, base, ext, taken) -> str:
    """Pad in `folder` dat nog niet bestaat en in deze ronde nog niet is
    uitgegeven: bestaande bestanden worden nooit overschreven."""
    candidate = os.path.join(folder, f"{base}.{ext}")
    number = 2
    while os.path.exists(candidate) or os.path.normcase(candidate) in taken:
        candidate = os.path.join(folder, f"{base} ({number}).{ext}")
        number += 1
    taken.add(os.path.normcase(candidate))
    return candidate


def _friendly(exc) -> str:
    if isinstance(exc, ConvertError):
        return str(exc)
    if isinstance(exc, FileNotFoundError):
        return tr("Het bestand bestaat niet (meer) op deze locatie.")
    if isinstance(exc, PermissionError):
        return tr("Geen toegang tot dit bestand. Mogelijk is het in gebruik door een ander programma.")
    if isinstance(exc, MemoryError):
        return tr("Te weinig geheugen voor dit bestand.")
    return tr("Onbekende fout: {error}", error=exc)


# ── Hoofdfunctie ──────────────────────────────────────────────────────

def convert_files(paths, output, target, page_mode=PAGE_A4, dpi=150, progress=None) -> ConvertResult:
    """Zet `paths` (afbeeldingen en/of PDF's) om.

    output: OUTPUT_PDF_SINGLE (target = pad van de ene PDF), OUTPUT_PDF_EACH
    of een van IMAGE_OUTPUTS (target = map waarin de bestanden komen).
    page_mode geldt voor afbeelding -> PDF, dpi voor PDF -> afbeelding.
    progress(index, totaal, pad) wordt per bestand (en per PDF-pagina)
    aangeroepen; False teruggeven breekt af.

    Een bestand dat mislukt wordt overgeslagen en gemeld in result.errors;
    de rest gaat door.
    """
    result = ConvertResult()
    total = len(paths)

    def tick(index, path):
        if progress is not None and progress(index, total, path) is False:
            raise Cancelled()

    try:
        if output == OUTPUT_PDF_SINGLE:
            _to_single_pdf(paths, target, page_mode, tick, result)
        elif output == OUTPUT_PDF_EACH:
            _to_separate_pdfs(paths, target, page_mode, tick, result)
        elif output in IMAGE_OUTPUTS:
            _to_images(paths, output, target, dpi, tick, result)
        else:
            raise ValueError(f"Onbekende uitvoer: {output}")
    except Cancelled:
        result.cancelled = True
    return result


def _to_single_pdf(paths, target_path, page_mode, tick, result):
    doc = get_fitz().open()
    try:
        for index, path in enumerate(paths):
            tick(index, path)
            try:
                if is_pdf(path):
                    source = _open_pdf(path)
                    try:
                        doc.insert_pdf(source)
                    finally:
                        source.close()
                else:
                    add_image_pages(doc, path, page_mode)
            except Cancelled:
                raise
            except Exception as exc:
                result.errors.append((path, _friendly(exc)))
        if len(doc) == 0:
            return
        tick(len(paths), target_path)
        try:
            _save_pdf(doc, target_path)
        except Exception as exc:
            result.errors.append((target_path, _friendly(exc)))
            return
        result.created.append(target_path)
    finally:
        doc.close()


def _to_separate_pdfs(paths, folder, page_mode, tick, result):
    taken = set()
    for index, path in enumerate(paths):
        tick(index, path)
        if is_pdf(path):
            result.errors.append((path, tr("Dit bestand is al een PDF.")))
            continue
        doc = get_fitz().open()
        try:
            add_image_pages(doc, path, page_mode)
            target_path = unique_path(folder, os.path.splitext(os.path.basename(path))[0], "pdf", taken)
            _save_pdf(doc, target_path)
            result.created.append(target_path)
        except Exception as exc:
            result.errors.append((path, _friendly(exc)))
        finally:
            doc.close()


def _to_images(paths, fmt, folder, dpi, tick, result):
    ext = _OUTPUT_EXTENSION[fmt]
    taken = set()
    for index, path in enumerate(paths):
        tick(index, path)
        base = os.path.splitext(os.path.basename(path))[0]
        try:
            if is_pdf(path):
                source = _open_pdf(path)
                try:
                    digits = len(str(len(source)))
                    for page_num in range(len(source)):
                        tick(index, path)
                        image = _render_page(source[page_num], dpi)
                        name = base if len(source) == 1 else f"{base}_{page_num + 1:0{digits}d}"
                        target_path = unique_path(folder, name, ext, taken)
                        _write_image(image, target_path, fmt)
                        result.created.append(target_path)
                finally:
                    source.close()
                continue

            if extension(path) in _SAME_FORMAT[fmt]:
                result.errors.append((path, tr("Dit bestand heeft al het gekozen formaat.")))
                continue
            frames = _read_frames(path)
            digits = len(str(len(frames)))
            for number, image in enumerate(frames, start=1):
                name = base if len(frames) == 1 else f"{base}_{number:0{digits}d}"
                target_path = unique_path(folder, name, ext, taken)
                _write_image(image, target_path, fmt)
                result.created.append(target_path)
        except Cancelled:
            raise
        except Exception as exc:
            result.errors.append((path, _friendly(exc)))

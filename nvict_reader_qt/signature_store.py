# -*- coding: utf-8 -*-
"""Bewaarde handtekeningen, zodat de gebruiker ze niet elke keer opnieuw
hoeft te tekenen. In de lokale app-gegevensmap van deze gebruiker (niet in
het register: dat is voor afbeeldingen niet bedoeld).

Sinds 3.4 versleuteld met Windows DPAPI (CryptProtectData): alleen dit
Windows-account op deze pc kan ze lezen; een losse kopie van de map is
onbruikbaar. Oude, onversleutelde PNG's worden bij het lezen omgezet.
"""

import ctypes
import hashlib
import os
import sys

from PySide6.QtCore import QByteArray, QBuffer, QIODevice, QStandardPaths
from PySide6.QtGui import QImage

MAX_SAVED = 8
_EXT = ".sig"
_MAGIC = b"NVSIG1"


def _folder() -> str:
    base = QStandardPaths.writableLocation(QStandardPaths.StandardLocation.AppLocalDataLocation)
    return os.path.join(base, "handtekeningen")


# ── DPAPI ───────────────────────────────────────────────────────────────

if sys.platform == "win32":
    from ctypes import wintypes

    class _Blob(ctypes.Structure):
        _fields_ = [("cbData", wintypes.DWORD), ("pbData", ctypes.POINTER(ctypes.c_char))]

    _crypt32 = ctypes.windll.crypt32
    _kernel32 = ctypes.windll.kernel32
    _CRYPTPROTECT_UI_FORBIDDEN = 0x1

    def _dpapi(data: bytes, encrypt: bool) -> bytes:
        buffer = ctypes.create_string_buffer(data, len(data))
        blob_in = _Blob(len(data), ctypes.cast(buffer, ctypes.POINTER(ctypes.c_char)))
        blob_out = _Blob()
        func = _crypt32.CryptProtectData if encrypt else _crypt32.CryptUnprotectData
        if encrypt:
            ok = func(ctypes.byref(blob_in), "NVict Reader handtekening", None, None, None,
                      _CRYPTPROTECT_UI_FORBIDDEN, ctypes.byref(blob_out))
        else:
            ok = func(ctypes.byref(blob_in), None, None, None, None,
                      _CRYPTPROTECT_UI_FORBIDDEN, ctypes.byref(blob_out))
        if not ok:
            raise OSError("DPAPI mislukt")
        try:
            return ctypes.string_at(blob_out.pbData, blob_out.cbData)
        finally:
            _kernel32.LocalFree(blob_out.pbData)
else:  # ontwikkelen buiten Windows: geen versleuteling beschikbaar
    def _dpapi(data: bytes, encrypt: bool) -> bytes:
        return data


def _png_bytes(image: QImage) -> bytes:
    data = QByteArray()
    buffer = QBuffer(data)
    buffer.open(QIODevice.OpenModeFlag.WriteOnly)
    image.save(buffer, "PNG")
    buffer.close()
    return bytes(data)


def _write(path: str, png: bytes):
    tmp = path + ".tmp"
    with open(tmp, "wb") as handle:
        handle.write(_MAGIC + _dpapi(png, encrypt=True))
    os.replace(tmp, path)


def _read(path: str):
    with open(path, "rb") as handle:
        raw = handle.read()
    if not raw.startswith(_MAGIC):
        return None
    image = QImage.fromData(_dpapi(raw[len(_MAGIC):], encrypt=False))
    return None if image.isNull() else image


def _migrate(folder: str):
    """Onversleutelde PNG's (tot en met 3.3) versleutelen."""
    for name in os.listdir(folder):
        if not name.lower().endswith(".png"):
            continue
        png_path = os.path.join(folder, name)
        try:
            with open(png_path, "rb") as handle:
                png = handle.read()
            target = os.path.join(folder, os.path.splitext(name)[0] + _EXT)
            if not os.path.exists(target):
                _write(target, png)
            os.utime(target, (os.path.getatime(png_path), os.path.getmtime(png_path)))
            os.remove(png_path)
        except OSError:
            pass


# ── openbare functies ───────────────────────────────────────────────────

def has_saved() -> bool:
    folder = _folder()
    return os.path.isdir(folder) and any(
        name.endswith(_EXT) or name.lower().endswith(".png") for name in os.listdir(folder)
    )


def list_saved():
    """[(id, QImage)], nieuwste eerst. Het id is voor delete()."""
    folder = _folder()
    if not os.path.isdir(folder):
        return []
    _migrate(folder)
    paths = [os.path.join(folder, name) for name in os.listdir(folder) if name.endswith(_EXT)]
    paths.sort(key=os.path.getmtime, reverse=True)
    result = []
    for path in paths:
        try:
            image = _read(path)
        except OSError:
            image = None  # bijv. van een ander Windows-account: onleesbaar
        if image is not None:
            result.append((path, image))
    return result


def save(image: QImage) -> str:
    """Bewaar een handtekening (dubbele worden niet opnieuw opgeslagen).
    Houdt maximaal MAX_SAVED handtekeningen; de oudste vervalt."""
    raw = _png_bytes(image)
    folder = _folder()
    os.makedirs(folder, exist_ok=True)
    path = os.path.join(folder, hashlib.sha1(raw).hexdigest()[:16] + _EXT)
    _write(path, raw)
    for old_path, _image in list_saved()[MAX_SAVED:]:
        delete(old_path)
    return path


def delete(path: str):
    try:
        os.remove(path)
    except OSError:
        pass

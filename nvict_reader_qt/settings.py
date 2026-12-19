# -*- coding: utf-8 -*-
"""Persistente venstergeometrie via QSettings.

Eigen store ("NVict Service" / "NVict Reader Qt"), niet het bestaande
settings.json van de tkinter-app - voorkomt cross-contaminatie zolang beide
apps naast elkaar bestaan.
"""

from PySide6.QtCore import QSettings


def get_settings() -> QSettings:
    return QSettings("NVict Service", "NVict Reader Qt")


def save_window_state(window):
    settings = get_settings()
    settings.setValue("geometry", window.saveGeometry())
    settings.setValue("maximized", window.isMaximized())


def restore_window_state(window):
    settings = get_settings()
    geometry = settings.value("geometry")
    if geometry is not None:
        window.restoreGeometry(geometry)
    if settings.value("maximized", False, type=bool):
        window.showMaximized()


def get_theme_mode() -> str:
    return get_settings().value("theme", "Systeemstandaard", type=str)


def save_theme_mode(mode: str):
    get_settings().setValue("theme", mode)


def get_true_black() -> bool:
    """Donker thema met echt zwarte achtergrond (OLED)."""
    return get_settings().value("true_black", False, type=bool)


def save_true_black(value: bool):
    get_settings().setValue("true_black", value)


def get_protect_signatures() -> bool:
    """Bewaarde handtekeningen alleen tonen/gebruiken na Windows Hello."""
    return get_settings().value("protect_signatures", False, type=bool)


def save_protect_signatures(value: bool):
    get_settings().setValue("protect_signatures", value)


def get_language() -> str:
    """"system" (volgt Windows), "nl" of "en" - zie i18n.py."""
    return get_settings().value("language", "system", type=str)


def save_language(language: str):
    get_settings().setValue("language", language)


MAX_RECENT_FILES = 10


def get_recent_files() -> list:
    """Poort van add_to_recent_files/recent_files uit NVict_Reader.py (regel
    1680-1692) - meest recent eerst, max MAX_RECENT_FILES bestanden."""
    recent = get_settings().value("recent_files", [], type=list)
    return [path for path in recent if path]


def add_recent_file(file_path: str):
    recent = get_recent_files()
    if file_path in recent:
        recent.remove(file_path)
    recent.insert(0, file_path)
    get_settings().setValue("recent_files", recent[:MAX_RECENT_FILES])


def remove_recent_file(file_path: str):
    recent = [path for path in get_recent_files() if path != file_path]
    get_settings().setValue("recent_files", recent)


def clear_recent_files():
    get_settings().setValue("recent_files", [])


def get_manual_duplex_reverse(printer_name: str) -> bool:
    """Per printer onthouden of de achterkanten bij handmatig dubbelzijdig
    in omgekeerde volgorde moeten (hangt af van hoe de printer de vellen
    uitvoert en weer invoert)."""
    reverse = get_settings().value("manual_duplex_reverse", {}) or {}
    return bool(reverse.get(printer_name, False))


def save_manual_duplex_reverse(printer_name: str, value: bool):
    reverse = dict(get_settings().value("manual_duplex_reverse", {}) or {})
    reverse[printer_name] = value
    get_settings().setValue("manual_duplex_reverse", reverse)


def get_show_thumbnails_default() -> bool:
    """Of het paginaminiaturen-paneel standaard getoond wordt bij het
    openen van een document - door de gebruiker instelbaar (Instellingen)."""
    return get_settings().value("show_thumbnails_default", True, type=bool)


def save_show_thumbnails_default(value: bool):
    get_settings().setValue("show_thumbnails_default", value)


MAX_LAST_PAGES = 200


def get_last_page(file_path: str) -> int:
    """Pagina (0-based) waar de gebruiker dit document de vorige keer
    verliet, of 0. Sleutel = genormaliseerd pad."""
    pages = get_settings().value("last_pages", {}) or {}
    try:
        return int(pages.get(_path_key(file_path), 0))
    except (TypeError, ValueError):
        return 0


def save_last_page(file_path: str, page_num: int):
    pages = dict(get_settings().value("last_pages", {}) or {})
    key = _path_key(file_path)
    pages.pop(key, None)
    if page_num > 0:
        pages[key] = page_num  # dict behoudt invoegvolgorde: nieuwste achteraan
    while len(pages) > MAX_LAST_PAGES:
        pages.pop(next(iter(pages)))
    get_settings().setValue("last_pages", pages)


def _path_key(file_path: str) -> str:
    import os
    return os.path.normcase(os.path.abspath(file_path))


def get_show_toc() -> bool:
    """Inhoudsopgave-paneel tonen bij documenten die er een hebben."""
    return get_settings().value("show_toc", True, type=bool)


def save_show_toc(value: bool):
    get_settings().setValue("show_toc", value)


def get_reading_mode() -> bool:
    """Leesmodus: pagina's met donkere achtergrond en lichte tekst."""
    return get_settings().value("reading_mode", False, type=bool)


def save_reading_mode(value: bool):
    get_settings().setValue("reading_mode", value)

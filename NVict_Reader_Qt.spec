# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller-spec voor de PySide6-editie (test-build, fase 8).

Nog geen installer/signing/release-pipeline - alleen een standalone
onedir-build om lokaal te draaien en te testen, analoog aan
NVict_Reader.spec maar zonder de pywin32/PIL-afhankelijkheden die de
tkinter-versie nodig had (print gaat via QPrinter, geen PIL meer nodig
sinds fase 1).
"""
import os
from PyInstaller.utils.hooks import collect_all

datas = [
    ('icons', 'icons'),
    ('favicon.ico', '.'),
    ('logo.png', '.'),
]
binaries = []
hiddenimports = []
tmp_ret = collect_all('pymupdf')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]

# pymupdf.layout (pakket pymupdf-layout, komt mee met pymupdf4llm) zit in
# dezelfde map en trekt via collect_all een ONNX-model plus OpenCV en
# onnxruntime mee (~170 MB). De reader gebruikt het niet en `import pymupdf`
# laadt het pas bij Page.get_layout(). Buiten de build houden.
def _not_layout(entry):
    return f"pymupdf{os.sep}layout" not in os.path.normpath(entry[0])
datas = [d for d in datas if _not_layout(d)]
binaries = [b for b in binaries if _not_layout(b)]
hiddenimports = [h for h in hiddenimports if not h.startswith('pymupdf.layout')]

# Windows Hello (handtekeningbeveiliging, 3.4): WinRT-projecties van pywinrt
for _pkg in ('winrt',):
    try:
        _ret = collect_all(_pkg)
        datas += _ret[0]; binaries += _ret[1]; hiddenimports += _ret[2]
    except Exception:
        pass
hiddenimports += ['winrt.windows.security.credentials.ui', 'winrt.windows.foundation', 'winrt.system']

# Nederlandse vertaling van Qt's eigen standaardknoppen (Ja/Nee/Annuleren/...),
# zie app.py::_install_dutch_translator (fase 9).
import PySide6
_qt_translations_dir = os.path.join(os.path.dirname(PySide6.__file__), 'translations')
_qtbase_nl = os.path.join(_qt_translations_dir, 'qtbase_nl.qm')
if os.path.exists(_qtbase_nl):
    datas += [(_qtbase_nl, 'PySide6/translations')]


# PyMuPDF's optionele tabel-export (pymupdf.table) trekt pandas/pyarrow/
# lxml/openpyxl mee binnen via collect_all('pymupdf'), maar die worden
# nooit aangeroepen (geen find_tables()/to_pandas() in deze app) -
# runtime-check bevestigt dat `import pymupdf` ze niet eager laadt.
# Uitsluiten scheelt ~250MB zonder functionaliteit te verliezen.
excludes = [
    'pandas', 'pyarrow', 'openpyxl', 'lxml', 'IPython', 'matplotlib', 'numba', 'scipy',
    # De Qt-app rendert al zonder PIL/numpy (pymupdf-pixmap -> QImage direct,
    # zie pdf_view.py); `import pymupdf` laadt ze niet eager (runtime-check),
    # dus ze zijn alleen bereikbaar via ongebruikte pymupdf-hulpfuncties.
    'PIL', 'numpy',
    # Alleen nodig voor pymupdf.layout (zie boven).
    'pymupdf.layout', 'pymupdf4llm', 'cv2', 'onnxruntime',
]

a = Analysis(
    ['NVict_Reader_Qt.py'],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    # Eigen hook-pymupdf.py: zonder pymupdf/layout (zie die hook).
    hookspath=['pyinstaller_hooks'],
    hooksconfig={},
    runtime_hooks=[],
    excludes=excludes,
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

# One-folder (onedir) build, zelfde reden als bij de tkinter-app: snellere
# opstart dan een onefile-build die zichzelf bij elke start moet uitpakken.
exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='NVict_Reader_Qt',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=['favicon.ico'],
    version='version_info_qt.txt',
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name='NVict_Reader_Qt',
)

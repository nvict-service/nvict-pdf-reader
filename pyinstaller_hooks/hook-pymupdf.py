# -*- coding: utf-8 -*-
"""Vervangt de standaard hook-pymupdf.py van pyinstaller-hooks-contrib.

Die haalt alle databestanden van pymupdf binnen, ook pymupdf/layout
(ONNX-modellen, ~50 MB) dat de reader niet gebruikt. Zie NVict_Reader_Qt.spec.
"""
import os

from PyInstaller.utils.hooks import collect_data_files

datas = [
    d for d in collect_data_files('pymupdf')
    if f"pymupdf{os.sep}layout" not in os.path.normpath(d[1] + os.sep)
]

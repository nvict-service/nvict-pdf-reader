# -*- coding: utf-8 -*-
"""Tekst uit een PDF veilig tonen in Qt.

Qt toont tekst in een QMessageBox, QLabel of tooltip standaard als HTML zodra
de eerste regel iets bevat dat op een tag lijkt (Qt::AutoText). Tekst uit een
PDF (link-URL, titel, bladwijzer, foutmelding van MuPDF) is in handen van wie
de PDF maakte: met ``<img src=//host/share/x.png>`` laat Windows zich dan
aanmelden bij een vreemde SMB-server (NTLM-hash weg), en een ``<a href=...>``
in een berichtvenster opent via de shell elk adres, buiten de linkcontrole om.

Daarom gaat zulke tekst altijd via deze helpers: berichtvensters met
``Qt.PlainText``, tooltips met ge-escapete HTML.
"""

import html

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QMessageBox

Icon = QMessageBox.Icon
Button = QMessageBox.StandardButton


def message(parent, icon, title, text, buttons=Button.Ok, default=None):
    """Berichtvenster dat ``text`` altijd als platte tekst toont.

    Geeft de gekozen knop terug (``QMessageBox.StandardButton``). Gebruik geen
    informativeText: dat label heeft een eigen opmaak en opent links.
    """
    box = QMessageBox(parent)
    box.setIcon(icon)
    box.setWindowTitle(title)
    box.setTextFormat(Qt.TextFormat.PlainText)
    box.setText(text)
    box.setStandardButtons(buttons)
    if default is not None:
        box.setDefaultButton(default)
    return QMessageBox.StandardButton(box.exec())


def critical(parent, title, text):
    return message(parent, Icon.Critical, title, text)


def information(parent, title, text):
    return message(parent, Icon.Information, title, text)


def tooltip(text):
    """Tooltip-tekst die Qt letterlijk toont, ook als er ``<``-tekens in staan."""
    escaped = html.escape(str(text), quote=False).replace("\n", "<br>")
    return f"<qt>{escaped}</qt>"

# -*- coding: utf-8 -*-
"""Bevestigen met Windows Hello (pincode, vingerafdruk of gezicht van Windows).

Gebruikt de WinRT-API UserConsentVerifier (pakketten winrt-runtime,
winrt-Windows.Foundation en winrt-Windows.Security.Credentials.UI). De
controle draait in een achtergrondthread; de Qt-interface blijft bruikbaar
via een lokale event-loop, zoals bij een modaal venster.

Ook het ontgrendelen van de bewaarde handtekeningen staat hier: na een
geslaagde bevestiging blijven ze UNLOCK_SECONDS ontgrendeld.
"""

import asyncio
import sys
import threading
import time

from PySide6.QtCore import QEventLoop, QTimer

UNLOCK_SECONDS = 5 * 60

try:
    from winrt.windows.security.credentials.ui import UserConsentVerifier
except Exception:  # niet geïnstalleerd of geen Windows
    UserConsentVerifier = None

_unlocked_until = 0.0


async def _await(operation):
    return await operation


def _run_blocking(make_operation):
    """Voer een WinRT-async-actie uit in een thread; Qt blijft intussen reageren."""
    result = {}

    def worker():
        com = None
        if sys.platform == "win32":
            import ctypes
            com = ctypes.windll.ole32
            com.CoInitializeEx(None, 0)  # COINIT_MULTITHREADED: WinRT in deze thread
        try:
            result["value"] = asyncio.run(_await(make_operation()))
        except Exception as exc:  # noqa: BLE001 - elke fout = niet bevestigd
            result["error"] = exc
        finally:
            if com is not None:
                com.CoUninitialize()

    thread = threading.Thread(target=worker, daemon=True)
    thread.start()
    loop = QEventLoop()
    timer = QTimer()
    timer.setInterval(50)
    timer.timeout.connect(lambda: None if thread.is_alive() else loop.quit())
    timer.start()
    loop.exec()
    timer.stop()
    if "error" in result:
        raise result["error"]
    return result.get("value")


def available() -> bool:
    """True als Windows Hello (pincode, vingerafdruk of gezicht) is ingesteld."""
    if UserConsentVerifier is None:
        return False
    try:
        # UserConsentVerifierAvailability.Available == 0
        return int(_run_blocking(UserConsentVerifier.check_availability_async)) == 0
    except Exception:  # noqa: BLE001
        return False


def _bring_dialog_forward():
    """Het Windows Hello-venster opent soms achter het programma; naar voren halen."""
    if sys.platform != "win32":
        return
    import ctypes
    user32 = ctypes.windll.user32
    for _ in range(60):
        hwnd = user32.FindWindowW("Credential Dialog Xaml Host", None)
        if hwnd:
            user32.SetForegroundWindow(hwnd)
            return
        time.sleep(0.05)


def verify(message: str) -> bool:
    """Vraag om Windows Hello. True als de gebruiker bevestigd is."""
    if UserConsentVerifier is None:
        return False
    threading.Thread(target=_bring_dialog_forward, daemon=True).start()
    try:
        result = _run_blocking(lambda: UserConsentVerifier.request_verification_async(message))
    except Exception:  # noqa: BLE001
        return False
    # UserConsentVerificationResult.Verified == 0
    return result is not None and int(result) == 0


# ── handtekeningen ontgrendelen ─────────────────────────────────────────

def signatures_unlocked() -> bool:
    return time.monotonic() < _unlocked_until


def mark_unlocked():
    global _unlocked_until
    _unlocked_until = time.monotonic() + UNLOCK_SECONDS


def unlock_signatures(message: str) -> bool:
    """True als de bewaarde handtekeningen getoond en gebruikt mogen worden.

    Beveiliging uit, of al ontgrendeld: direct True. Zonder Windows Hello
    op deze pc valt er niets te bevestigen: ook True (de bestanden zijn
    hoe dan ook versleuteld voor dit Windows-account)."""
    from . import settings
    if not settings.get_protect_signatures() or signatures_unlocked():
        return True
    if not available():
        return True
    if verify(message):
        mark_unlocked()
        return True
    return False

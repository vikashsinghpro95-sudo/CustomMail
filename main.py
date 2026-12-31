"""CutomMail desktop application entry point."""

from __future__ import annotations

import logging
import os
import sys

import webview

from app import __app_name__
from app.api import BridgeAPI
from app.logging_setup import setup_logging
from app.paths import resource_path
from app.storage import Storage


def _ensure_std_streams() -> None:
    """Guard against sys.stdout/stderr being None in windowed Windows PyInstaller builds."""
    if sys.stdout is None:
        sys.stdout = open(os.devnull, "w", encoding="utf-8")
    if sys.stderr is None:
        sys.stderr = open(os.devnull, "w", encoding="utf-8")


def _show_fatal_error(title: str, message: str) -> None:
    """Display a native OS error dialog if the WebView GUI fails to start."""
    if sys.platform == "win32":
        try:
            import ctypes

            ctypes.windll.user32.MessageBoxW(None, message, title, 0x10)
            return
        except Exception:
            pass
    sys.stderr.write(f"{title}: {message}\n")


def _run_runtime_self_check() -> int:
    """Verify frozen runtime dependencies (UI assets, SQLite, CLR/WebView2 on Windows) and exit."""
    log_path = setup_logging()
    logger = logging.getLogger("cutommail.selftest")
    index_path = resource_path("ui", "index.html")
    if not index_path.exists():
        raise FileNotFoundError(f"UI entry missing: {index_path}")

    import premailer  # noqa: F401
    import openpyxl  # noqa: F401

    if sys.platform == "win32":
        import clr  # noqa: F401
        import win32com.client.dynamic  # noqa: F401
        import pythoncom  # noqa: F401
        from webview.platforms import winforms as _wf  # noqa: F401

    logger.info("Frozen runtime self-check passed (log=%s)", log_path)
    return 0


def _compute_window_dimensions() -> tuple[int, int, tuple[int, int]]:
    """Compute initial and minimum window sizes that respect high-DPI Windows scaling."""
    min_w, min_h = 1100, 700
    width, height = 1280, 800

    try:
        screens = webview.screens
        if screens:
            primary = screens[0]
            sw = int(getattr(primary, "width", 1920) or 1920)
            sh = int(getattr(primary, "height", 1080) or 1080)
            if sh < 760:
                min_h = max(620, sh - 60)
                height = min(height, max(min_h, sh - 48))
            else:
                height = min(height, sh - 64)
            if sw < 1160:
                min_w = max(960, sw - 40)
            width = min(width, max(min_w, sw - 48))
    except Exception:
        pass

    return width, height, (min_w, min_h)


def create_app() -> tuple[webview.Window, BridgeAPI]:
    """Initialize storage, logging, API bridge, and main pywebview window."""
    _ensure_std_streams()
    log_path = setup_logging()
    logger = logging.getLogger("cutommail.main")
    logger.info("Starting %s on platform=%s frozen=%s", __app_name__, sys.platform, getattr(sys, "frozen", False))

    storage = Storage()
    api = BridgeAPI(storage=storage, log_path=log_path)

    index_path = resource_path("ui", "index.html")
    if not index_path.exists():
        raise FileNotFoundError(f"UI entry file not found at {index_path}")

    width, height, min_size = _compute_window_dimensions()

    window = webview.create_window(
        title=__app_name__,
        url=str(index_path),
        js_api=api,
        width=width,
        height=height,
        min_size=min_size,
        resizable=True,
        text_select=True,
        background_color="#F7F8FA",
    )
    api._set_window(window)

    def _on_closing() -> None:
        api._shutdown()

    window.events.closing += _on_closing
    return window, api


def main() -> int:
    """Launch CutomMail desktop window."""
    _ensure_std_streams()
    if "--check-runtime" in sys.argv:
        try:
            return _run_runtime_self_check()
        except Exception as exc:
            logging.getLogger("cutommail.selftest").exception("Self-check failed: %s", exc)
            _show_fatal_error(f"{__app_name__} Runtime Check Error", str(exc))
            return 1

    try:
        create_app()
        debug = os.environ.get("CUTOMMAIL_DEBUG", "").strip() == "1"
        webview.start(http_server=True, debug=debug)
        return 0
    except Exception as exc:
        logger = logging.getLogger("cutommail.main")
        logger.exception("Fatal startup error: %s", exc)
        err_text = str(exc)
        lowered = err_text.lower()
        hint = ""
        if sys.platform == "win32":
            if "python.runtime" in lowered or "clr" in lowered:
                hint = (
                    "\n\nIf you extracted CutomMail from a .zip download, Windows may have blocked its DLLs. "
                    "Use the CutomMail-Setup-Windows-x64.exe installer, or right-click the .zip -> Properties -> Unblock "
                    "before extracting (or run: Get-ChildItem -Recurse . | Unblock-File in PowerShell)."
                )
            else:
                hint = (
                    "\n\nIf Microsoft Edge WebView2 Runtime is missing, install it from Microsoft and restart CutomMail."
                )
        _show_fatal_error(f"{__app_name__} Startup Error", f"{err_text}{hint}")
        return 1


if __name__ == "__main__":
    raise SystemExit(main())

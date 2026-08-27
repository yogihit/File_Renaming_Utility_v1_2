import sys


def _enable_windows_dpi_awareness() -> None:
    """Ask Windows for per-monitor DPI awareness before Tk creates any windows."""
    if not sys.platform.startswith("win"):
        return
    try:
        import ctypes
        user32 = ctypes.windll.user32
        try:
            # Windows 10 1703+: PER_MONITOR_AWARE_V2
            user32.SetProcessDpiAwarenessContext(ctypes.c_void_p(-4))
            return
        except Exception:
            pass
        try:
            # Windows 8.1+
            ctypes.windll.shcore.SetProcessDpiAwareness(2)
            return
        except Exception:
            pass
        try:
            # Legacy fallback
            user32.SetProcessDPIAware()
        except Exception:
            pass
    except Exception:
        pass


_enable_windows_dpi_awareness()

from src.ui import run


if __name__ == "__main__":
    run()

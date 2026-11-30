# main.py
import ctypes
import logging
import sys
import tkinter as tk

from gui import GhostscriptGUI

logger = logging.getLogger(__name__)


def setup_logging():
    logging.basicConfig(
        level=logging.WARNING,
        format='%(asctime)s - %(levelname)s - [%(module)s.%(funcName)s:%(lineno)d] - %(message)s',
        encoding='utf-8'
    )

def set_dpi_awareness():
    if sys.platform == 'win32':
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(2)
        except (AttributeError, OSError):
            try:
                ctypes.windll.user32.SetProcessDPIAware()
            except (AttributeError, OSError) as e:
                logger.warning(f"Failed to set DPI awareness: {e}")

def main():
    setup_logging()
    set_dpi_awareness()
    try:
        root = tk.Tk()
        _app = GhostscriptGUI(root)
        root.mainloop()
    except Exception:
        logger.critical("An unhandled exception occurred in the main application.", exc_info=True)

if __name__ == "__main__":
    main()

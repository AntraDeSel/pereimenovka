import ctypes
import os
import sys
from app.config_manager import ConfigManager
from app.ui.main_window import MainWindow


def get_base_dir() -> str:
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def enable_high_dpi() -> None:
    if sys.platform == "win32":
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            try:
                ctypes.windll.user32.SetProcessDPIAware()
            except Exception:
                pass


def main() -> None:
    enable_high_dpi()
    base_dir = get_base_dir()
    config_manager = ConfigManager(base_dir)
    window = MainWindow(config_manager)
    window.mainloop()


if __name__ == "__main__":
    main()


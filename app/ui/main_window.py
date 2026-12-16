from tkinter import ttk
from tkinterdnd2 import TkinterDnD

from app.config_manager import ConfigManager
from app.ui.tab_dictionaries import DictionariesTab
from app.ui.tab_process import ProcessTab
from app.ui.theme import AppTheme


class MainWindow(TkinterDnD.Tk):
    """Главное окно, объединяющее вкладку обработки и единую вкладку справочников."""

    def __init__(self, config_manager: ConfigManager):
        super().__init__()
        self.cfg = config_manager

        self.title("Менеджер переименования заявок и превью")
        self.geometry("940x740")
        self.minsize(820, 630)

        AppTheme.apply(self)
        self._build_tabs()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    def _build_tabs(self) -> None:
        notebook = ttk.Notebook(self)
        notebook.pack(fill="both", expand=True, padx=12, pady=12)

        self.tab_process = ProcessTab(notebook, self.cfg)
        self.tab_dicts = DictionariesTab(notebook, self.cfg)

        notebook.add(self.tab_process, text="  1. Обработка файлов  ")
        notebook.add(self.tab_dicts, text="  2. Справочники и настройки  ")

    def _on_close(self) -> None:
        self.tab_process.sync_to_config()
        self.tab_dicts.sync_to_config()
        self.cfg.save_config()
        self.destroy()
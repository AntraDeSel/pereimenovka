from tkinter import ttk
from tkinterdnd2 import TkinterDnD

from app.config_manager import ConfigManager
from app.ui.tab_dictionaries import DictionariesTab
from app.ui.tab_process import ProcessTab


class MainWindow(TkinterDnD.Tk):
    """Главное окно, объединяющее вкладку обработки и единую вкладку справочников."""

    BG_MAIN = "#f1f5f9"
    BG_CARD = "#ffffff"
    ACCENT = "#4f46e5"
    TEXT_PRIMARY = "#0f172a"
    TEXT_MUTED = "#475569"

    def __init__(self, config_manager: ConfigManager):
        super().__init__()
        self.cfg = config_manager

        self.title("Менеджер переименования заявок и превью")
        self.geometry("960x750")
        self.minsize(820, 630)
        self.configure(bg=self.BG_MAIN)

        self._setup_styles()
        self._build_tabs()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    def _setup_styles(self) -> None:
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass

        style.configure(".", font=("Segoe UI", 9), background=self.BG_MAIN, foreground=self.TEXT_PRIMARY)
        style.configure("TFrame", background=self.BG_MAIN)
        style.configure("Card.TFrame", background=self.BG_CARD)

        style.configure(
            "TLabelframe",
            background=self.BG_CARD,
            bordercolor="#cbd5e1",
            relief="solid",
            borderwidth=1,
        )
        style.configure(
            "TLabelframe.Label",
            background=self.BG_CARD,
            foreground=self.ACCENT,
            font=("Segoe UI", 9, "bold"),
        )

        style.configure("TLabel", background=self.BG_CARD, foreground=self.TEXT_PRIMARY)
        style.configure("Muted.TLabel", background=self.BG_CARD, foreground=self.TEXT_MUTED)
        style.configure("TCheckbutton", background=self.BG_CARD, foreground=self.TEXT_PRIMARY, font=("Segoe UI", 9))
        style.configure("TRadiobutton", background=self.BG_CARD, foreground=self.TEXT_PRIMARY, font=("Segoe UI", 9))

        style.configure(
            "TEntry",
            fieldbackground="#f8fafc",
            bordercolor="#cbd5e1",
            lightcolor=self.ACCENT,
            padding=4,
        )
        style.configure(
            "TCombobox",
            fieldbackground="#f8fafc",
            bordercolor="#cbd5e1",
            padding=3,
        )

        style.configure("TNotebook", background=self.BG_MAIN, borderwidth=0)
        style.configure(
            "TNotebook.Tab",
            padding=[16, 8],
            font=("Segoe UI", 10, "bold"),
            background="#e2e8f0",
            foreground=self.TEXT_MUTED,
        )
        style.map(
            "TNotebook.Tab",
            background=[("selected", self.BG_CARD)],
            foreground=[("selected", self.ACCENT)],
        )

        style.configure(
            "Treeview",
            background="#ffffff",
            fieldbackground="#ffffff",
            foreground=self.TEXT_PRIMARY,
            rowheight=25,
            bordercolor="#cbd5e1",
            font=("Segoe UI", 9),
        )
        style.configure(
            "Treeview.Heading",
            background="#e2e8f0",
            foreground="#1e293b",
            font=("Segoe UI", 9, "bold"),
            relief="flat",
        )
        style.map("Treeview", background=[("selected", "#e0e7ff")], foreground=[("selected", "#1e1b4b")])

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
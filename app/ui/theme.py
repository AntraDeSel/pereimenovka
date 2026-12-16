import tkinter as tk
from tkinter import ttk


class AppTheme:
    """Единая современная цветовая палитра и настройка стилей ttk."""

    BG_MAIN = "#F3F5F8"
    BG_CARD = "#FFFFFF"
    BG_INPUT = "#FFFFFF"
    BG_DISABLED = "#ECEFF4"
    BORDER = "#D8DEE9"

    TEXT_PRIMARY = "#1E293B"
    TEXT_MUTED = "#64748B"

    ACCENT = "#1F6FEB"
    ACCENT_HOVER = "#1A5BC4"
    SUCCESS = "#0F766E"
    WARNING = "#B45309"
    DANGER = "#DC2626"

    LOG_BG = "#161B22"
    LOG_FG = "#E6EDF3"

    FONT_FAMILY = "Segoe UI"
    FONT_MONO = "Consolas"

    @classmethod
    def apply(cls, root: tk.Tk) -> None:
        root.configure(bg=cls.BG_MAIN)
        style = ttk.Style(root)
        style.theme_use("clam")

        style.configure(".", background=cls.BG_MAIN, foreground=cls.TEXT_PRIMARY, font=(cls.FONT_FAMILY, 9))
        style.configure("TFrame", background=cls.BG_MAIN)
        style.configure("Card.TFrame", background=cls.BG_CARD)

        style.configure(
            "TLabelframe",
            background=cls.BG_CARD,
            bordercolor=cls.BORDER,
            relief="solid",
            borderwidth=1,
        )
        style.configure(
            "TLabelframe.Label",
            background=cls.BG_CARD,
            foreground=cls.ACCENT,
            font=(cls.FONT_FAMILY, 9, "bold"),
        )

        style.configure("TLabel", background=cls.BG_CARD, foreground=cls.TEXT_PRIMARY)
        style.configure("Main.TLabel", background=cls.BG_MAIN, foreground=cls.TEXT_PRIMARY)
        style.configure("Muted.TLabel", background=cls.BG_CARD, foreground=cls.TEXT_MUTED)

        style.configure("TCheckbutton", background=cls.BG_CARD, foreground=cls.TEXT_PRIMARY)
        style.map("TCheckbutton", background=[("active", cls.BG_CARD)])

        style.configure("TNotebook", background=cls.BG_MAIN, borderwidth=0)
        style.configure(
            "TNotebook.Tab",
            padding=[14, 7],
            font=(cls.FONT_FAMILY, 10),
            background="#E2E8F0",
            foreground=cls.TEXT_PRIMARY,
            borderwidth=0,
        )
        style.map(
            "TNotebook.Tab",
            background=[("selected", cls.BG_CARD), ("active", "#CBD5E1")],
            foreground=[("selected", cls.ACCENT)],
            font=[("selected", (cls.FONT_FAMILY, 10, "bold"))],
        )

        style.configure(
            "TButton",
            padding=[10, 5],
            background="#E2E8F0",
            foreground=cls.TEXT_PRIMARY,
            bordercolor=cls.BORDER,
            relief="flat",
        )
        style.map("TButton", background=[("active", "#CBD5E1"), ("disabled", "#F1F5F9")])

        style.configure(
            "Primary.TButton",
            padding=[14, 9],
            background=cls.ACCENT,
            foreground="#FFFFFF",
            font=(cls.FONT_FAMILY, 10, "bold"),
        )
        style.map(
            "Primary.TButton",
            background=[("active", cls.ACCENT_HOVER), ("disabled", "#94A3B8")],
            foreground=[("disabled", "#F8FAFC")],
        )

        style.configure(
            "Treeview",
            background=cls.BG_CARD,
            fieldbackground=cls.BG_CARD,
            foreground=cls.TEXT_PRIMARY,
            rowheight=24,
            bordercolor=cls.BORDER,
        )
        style.configure(
            "Treeview.Heading",
            background="#E2E8F0",
            foreground=cls.TEXT_PRIMARY,
            font=(cls.FONT_FAMILY, 9, "bold"),
            relief="flat",
        )
        style.map("Treeview", background=[("selected", "#DBEAFE")], foreground=[("selected", cls.TEXT_PRIMARY)])

        style.configure("Horizontal.TProgressbar", troughcolor="#E2E8F0", background=cls.ACCENT, thickness=8)


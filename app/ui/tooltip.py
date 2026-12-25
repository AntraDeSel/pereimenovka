import tkinter as tk
from typing import Optional


class ToolTip:
    """Всплывающая подсказка при наведении курсора на элемент интерфейса."""

    def __init__(self, widget: tk.Widget, text: str, delay_ms: int = 350):
        self.widget = widget
        self.text = text
        self.delay_ms = delay_ms
        self._after_id: Optional[str] = None
        self._tip_window: Optional[tk.Toplevel] = None

        self.widget.bind("<Enter>", self._schedule_show, add="+")
        self.widget.bind("<Leave>", self._hide, add="+")
        self.widget.bind("<ButtonPress>", self._hide, add="+")

    def _schedule_show(self, _event: tk.Event) -> None:
        self._cancel_schedule()
        self._after_id = self.widget.after(self.delay_ms, self._show)

    def _cancel_schedule(self) -> None:
        if self._after_id is not None:
            self.widget.after_cancel(self._after_id)
            self._after_id = None

    def _show(self) -> None:
        if self._tip_window or not self.text:
            return

        x = self.widget.winfo_rootx() + 14
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 6

        self._tip_window = tw = tk.Toplevel(self.widget)
        tw.wm_overrideredirect(True)
        tw.wm_geometry(f"+{x}+{y}")
        tw.attributes("-topmost", True)

        label = tk.Label(
            tw,
            text=self.text,
            justify="left",
            background="#1e293b",
            foreground="#f8fafc",
            relief="solid",
            borderwidth=1,
            font=("Segoe UI", 9),
            padx=8,
            pady=5,
            wraplength=320,
        )
        label.pack()

    def _hide(self, _event: Optional[tk.Event] = None) -> None:
        self._cancel_schedule()
        if self._tip_window:
            self._tip_window.destroy()
            self._tip_window = None


def attach_tooltip(widget: tk.Widget, text: str) -> ToolTip:
    """Удобная функция для привязки подсказки в одну строку."""
    return ToolTip(widget, text)


def create_colored_button(
    parent: tk.Misc,
    text: str,
    command,
    bg: str,
    hover_bg: str,
    fg: str = "#ffffff",
    font: tuple = ("Segoe UI", 9, "bold"),
    padx: int = 10,
    pady: int = 5,
    width: Optional[int] = None,
) -> tk.Button:
    """Создаёт цветную кнопку с плавной подсветкой при наведении курсора."""
    btn = tk.Button(
        parent,
        text=text,
        command=command,
        bg=bg,
        fg=fg,
        activebackground=hover_bg,
        activeforeground=fg,
        font=font,
        relief="flat",
        cursor="hand2",
        padx=padx,
        pady=pady,
        bd=0,
    )
    if width is not None:
        btn.configure(width=width)

    btn.bind("<Enter>", lambda _e: btn.configure(bg=hover_bg) if btn["state"] != "disabled" else None)
    btn.bind("<Leave>", lambda _e: btn.configure(bg=bg) if btn["state"] != "disabled" else None)
    return btn

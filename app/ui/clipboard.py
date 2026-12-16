import tkinter as tk


class ClipboardHelper:
    """Обеспечивает работу Ctrl+V, Ctrl+C, Ctrl+X и Ctrl+A независимо от раскладки клавиатуры."""

    @staticmethod
    def bind_entry(widget: tk.Entry) -> None:
        widget.bind("<Control-KeyPress>", ClipboardHelper._on_key_press)

    @staticmethod
    def _on_key_press(event: tk.Event) -> str | None:
        # Физические keycode в Windows: 86 = V (М), 67 = C (С), 88 = X (Ч), 65 = A (Ф)
        if event.keycode == 86:  # Ctrl + V
            event.widget.event_generate("<<Paste>>")
            return "break"
        if event.keycode == 67:  # Ctrl + C
            event.widget.event_generate("<<Copy>>")
            return "break"
        if event.keycode == 88:  # Ctrl + X
            event.widget.event_generate("<<Cut>>")
            return "break"
        if event.keycode == 65:  # Ctrl + A
            event.widget.select_range(0, "end")
            event.widget.icursor("end")
            return "break"
        return None


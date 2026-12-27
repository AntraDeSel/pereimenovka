import tkinter as tk


class ClipboardHelper:
    """Обеспечивает работу Ctrl+V, Ctrl+C, Ctrl+X и Ctrl+A на русской раскладке без дублирования на английской."""

    LATIN_KEYS = {"v", "V", "c", "C", "x", "X", "a", "A"}

    @staticmethod
    def bind_entry(widget: tk.Entry) -> None:
        widget.bind("<Control-KeyPress>", ClipboardHelper._on_entry_key_press, add="+")

    @staticmethod
    def bind_text(widget: tk.Text) -> None:
        widget.bind("<Control-KeyPress>", ClipboardHelper._on_text_key_press, add="+")

    @staticmethod
    def _on_entry_key_press(event: tk.Event) -> str | None:
        # Если раскладка латинская — отдаём обработку стандартному биндингу Entry
        if event.keysym in ClipboardHelper.LATIN_KEYS:
            return None

        # Физические keycode в Windows: 86 = V (М), 67 = C (С), 88 = X (Ч), 65 = A (Ф)
        if event.keycode == 86:  # Ctrl + М -> Вставить
            event.widget.event_generate("<<Paste>>")
            return "break"
        if event.keycode == 67:  # Ctrl + С -> Копировать
            event.widget.event_generate("<<Copy>>")
            return "break"
        if event.keycode == 88:  # Ctrl + Ч -> Вырезать
            event.widget.event_generate("<<Cut>>")
            return "break"
        if event.keycode == 65:  # Ctrl + Ф -> Выделить всё
            event.widget.select_range(0, "end")
            event.widget.icursor("end")
            return "break"
        return None

    @staticmethod
    def _on_text_key_press(event: tk.Event) -> str | None:
        if event.keysym in ClipboardHelper.LATIN_KEYS:
            return None

        if event.keycode == 67:  # Ctrl + С -> Копировать
            event.widget.event_generate("<<Copy>>")
            return "break"
        if event.keycode == 65:  # Ctrl + Ф -> Выделить всё
            event.widget.tag_add("sel", "1.0", "end")
            return "break"
        return None
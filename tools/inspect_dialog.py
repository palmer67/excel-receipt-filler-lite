"""Dump widget geometry for a dialog so layout problems can be measured, not guessed."""
from __future__ import annotations

import tkinter as tk

from excel_entry.app import App


def walk(widget, depth=0):
    for child in widget.winfo_children():
        manager = child.winfo_manager() or "-"
        extra = ""
        if isinstance(child, tk.Canvas):
            items = child.find_all()
            extra = f" items={len(items)} {[child.type(i) for i in items]}"
        print(f"{'  ' * depth}{type(child).__name__:16} {child.winfo_geometry():18} {manager}{extra}")
        walk(child, depth + 1)


def grab(window, path):
    import time

    from PIL import ImageGrab

    window.lift()
    window.attributes("-topmost", True)
    window.update()
    time.sleep(0.5)
    window.update()
    x, y = window.winfo_rootx(), window.winfo_rooty()
    width, height = window.winfo_width(), window.winfo_height()
    print(f"capture {path} bbox=({x},{y}) {width}x{height}")
    ImageGrab.grab(bbox=(x, y, x + width, y + height), all_screens=True).save(path)
    window.attributes("-topmost", False)


def main() -> None:
    app = App()
    app.after(400, app.edit_filename)

    def dump():
        for window in app.winfo_children():
            if isinstance(window, tk.Toplevel):
                print(f"=== {window.title()} {window.winfo_geometry()} ===")
                walk(window)
                grab(window, r"D:\work1116\screenshots\r21\dialog_client.png")
        app.destroy()

    app.after(2200, dump)
    app.mainloop()


if __name__ == "__main__":
    main()

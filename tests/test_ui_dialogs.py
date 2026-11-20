import tkinter as tk

from excel_entry.ui_dialogs import _base


def test_dialog_base_requests_visible_height():
    root = tk.Tk()
    root.withdraw()
    try:
        window, _, _ = _base("Self-check", root)
        window.update_idletasks()
        assert window.winfo_reqheight() >= 60
        assert window.minsize()[1] >= 100
        window.destroy()
    finally:
        root.destroy()

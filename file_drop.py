"""TkDND 註冊與原生拖放資料解析。"""
import tkinter as tk

from tkinterdnd2 import DND_FILES, TkinterDnD


def register_file_drop(root, widgets, callback):
    version = TkinterDnD.require(root)
    for widget in widgets:
        widget.drop_target_register(DND_FILES)
        widget.dnd_bind("<<Drop>>", callback)
    return version


def dropped_path(event):
    paths = event.widget.tk.splitlist(event.data)
    if len(paths) != 1:
        raise ValueError("請一次拖曳一個 Excel 活頁簿")
    return paths[0]


def verify_file_drop():
    root = tk.Tk()
    try:
        root.withdraw()
        area = tk.Frame(root)
        area.pack()
        root.update_idletasks()
        return register_file_drop(root, (area,), lambda event: "copy")
    finally:
        root.destroy()

import tkinter as tk

from print_assist.app import run
from print_assist.app_icon import use_taskbar_id


if __name__ == "__main__":
    use_taskbar_id()
    try:
        from tkinterdnd2 import TkinterDnD
        root = TkinterDnD.Tk()
    except Exception:
        root = tk.Tk()
    run(root)

"""Desktop palette shared by ttk widgets and document canvases."""
from tkinter import ttk, font

BASE = "#101526"
PANEL = "#182238"
FIELD = "#101a2c"
LINE = "#354663"
TEXT = "#e7efff"
MUTED = "#a8b9d4"
CYAN = "#64f5e1"
VIOLET = "#bdacff"
SELECT = "#314965"


def apply_theme(root):
    style = ttk.Style(root)
    style.theme_use("clam")
    font.nametofont("TkDefaultFont",root=root).configure(family="Microsoft YaHei UI",size=10)
    root.configure(background=BASE)
    root.attributes("-alpha", 0.96)
    style.configure(".", background=BASE, foreground=TEXT, bordercolor=LINE,
                    lightcolor=LINE, darkcolor=LINE, focuscolor=CYAN)
    style.configure("TLabel", foreground=MUTED)
    style.configure("TButton",background=PANEL,padding=(10,5),borderwidth=1)
    style.map("TButton",background=[("active",SELECT)],foreground=[("disabled","#79899f"),("active",CYAN)])
    style.configure("Accent.TButton",background=CYAN,foreground=BASE)
    style.map("Accent.TButton",background=[("active","#9affef")],foreground=[("active",BASE)])
    for widget in ("TEntry","TCombobox"):
        style.configure(widget,fieldbackground=FIELD,foreground=TEXT,insertcolor=TEXT,padding=5)
        style.map(widget,fieldbackground=[("readonly",FIELD)],bordercolor=[("focus",CYAN)])
    root.option_add("*TCombobox*Listbox.background",FIELD)
    root.option_add("*TCombobox*Listbox.foreground",TEXT)
    style.configure("Treeview",background=FIELD,fieldbackground=FIELD,rowheight=28,foreground=TEXT)
    style.map("Treeview",background=[("selected",SELECT)],foreground=[("selected",CYAN)])
    style.configure("Treeview.Heading",background=PANEL,foreground=CYAN,padding=5)
    style.map("Treeview.Heading",background=[("active",SELECT)])
    style.configure("TScrollbar",background=LINE,troughcolor=BASE,arrowcolor=MUTED)
    style.configure("Title.TLabel",foreground=TEXT,font=("Microsoft YaHei UI",15,"bold"))
    style.configure("Brand.TLabel",foreground=CYAN,font=("Segoe UI",18,"bold"))

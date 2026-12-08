"""Desktop palette shared by ttk widgets and document canvases."""
import tkinter as tk
from tkinter import ttk, font

BASE = "#dceff3"
PANEL = "#e9f7fb"
FIELD = "#fbfeff"
LINE = "#a6cbd4"
TEXT = "#143d53"
MUTED = "#41677a"
CYAN = "#07587c"
VIOLET = "#fff2a3"
SELECT = "#b8e9f5"


def color_at(first, last, ratio):
    return "#" + "".join(f"{round(a+(b-a)*ratio):02x}" for a,b in zip(first,last))


def add_masthead(root):
    banner = tk.Canvas(root,height=82,highlightthickness=0,borderwidth=0)
    banner.pack(fill="x")

    def redraw(event):
        w = event.width
        banner.delete("all")
        for y in range(82):
            top = y<42
            ink = color_at((241,253,255),(158,218,237),y/42) if top else (
                color_at((139,213,232),(118,193,151),(y-42)/40)
            )
            banner.create_line(0,y,w,y,fill=ink)
        banner.create_arc(w-370,1,w+145,180,start=35,extent=155,style="arc",outline="#e7fbef",width=2)
        for x,y,r in ((w-78,33,25),(w-145,51,13),(w-192,22,8)):
            banner.create_oval(x-r,y-r,x+r,y+r,fill="#b9edf0",outline="#edffff",width=2)
            banner.create_arc(x-r+4,y-r+4,x+r-4,y+r-4,start=50,extent=105,style="arc",
                              outline="#ffffff",width=2)
        banner.create_oval(20,16,71,67,fill="#397a65",outline="#ffffff",width=2)
        banner.create_oval(23,18,68,48,fill="#a3e38c",outline="")
        banner.create_rectangle(35,28,55,55,fill="#f9ffff",outline="#26757b",width=2)
        for y in (35,41,47):
            banner.create_line(39,y,51,y,fill="#4796a2",width=2)
        banner.create_text(85,41,anchor="w",text="DocSearch",font=("Segoe UI",25,"bold"),fill=TEXT)
    banner.bind("<Configure>",redraw)


def apply_theme(root):
    style = ttk.Style(root)
    style.theme_use("clam")
    font.nametofont("TkDefaultFont",root=root).configure(family="Segoe UI",size=10)
    root.configure(background=BASE)
    root.attributes("-alpha", 0.98)
    style.configure(".", background=BASE, foreground=TEXT, bordercolor=LINE,
                    lightcolor="#f3feff", darkcolor=LINE, focuscolor=CYAN)
    style.configure("TLabel", foreground=MUTED)
    style.configure("TButton",background=PANEL,padding=(10,5),borderwidth=1)
    style.map("TButton",background=[("active",SELECT)],foreground=[("disabled","#79899f"),("active",CYAN)])
    style.configure("Accent.TButton",background="#b6e9a2",foreground="#164a32",bordercolor="#6ca689")
    style.map("Accent.TButton",background=[("pressed","#8fcc89"),("active","#cfefb9")])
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
    style.configure("Library.TLabel",foreground=TEXT,font=("Segoe UI",12,"bold"))

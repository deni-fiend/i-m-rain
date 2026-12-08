"""DocSearch desktop entry point. Run this file from PyCharm."""
import argparse
import os
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from application.indexing import FileService, SearchService
from application.preview_service import PreviewService
from database.store import Store
from gui.preview_panel import PreviewPanel, tree_with_scroll
from gui.worker import Worker
from gui.theme import add_masthead, apply_theme


class App:
    def __init__(self,root,store):
        self.root = root
        apply_theme(root)
        root.title("DocSearch · 本地文档检索")
        root.geometry("1200x740")
        root.minsize(780,480)
        self.worker = Worker(root)
        root.protocol("WM_DELETE_WINDOW",self.close)
        self.search = SearchService(store)
        self.files = FileService(store)
        self.preview = PreviewService(store)
        self.busy = False
        self.offset = 0
        self.query = tk.StringVar()
        self.message = tk.StringVar()
        add_masthead(root)
        bar = ttk.Frame(root,padding=8)
        bar.pack(fill="x")
        self.import_button = ttk.Button(bar,text="导入文件",command=self.import_files)
        self.import_button.pack(side="left",padx=4)
        ttk.Label(bar,text="全文检索").pack(side="left",padx=(10,3))
        entry = ttk.Entry(bar,textvariable=self.query)
        entry.pack(side="left",fill="x",expand=True,padx=4)
        entry.bind("<Return>",lambda _:self.refresh())
        ttk.Button(bar,text="搜索",command=self.refresh,style="Accent.TButton").pack(side="left")
        ttk.Button(bar,text="所有文件",command=self.all_files).pack(side="left")
        body = ttk.Panedwindow(root,orient="horizontal")
        body.pack(fill="both",expand=True)
        left = ttk.Frame(body,padding=10)
        body.add(left,weight=1)
        ttk.Label(left,text="文件库",style="Library.TLabel").pack(anchor="w",pady=(0,5))
        frame,self.results = tree_with_scroll(left,columns=("file","match"),show="headings",selectmode="browse")
        for col,title,width in (("file","文件",130),("match","命中片段",140)):
            self.results.heading(col,text=title)
            self.results.column(col,width=width)
        frame.pack(fill="both",expand=True)
        self.results.bind("<<TreeviewSelect>>",self.selected)
        self.results.bind("<Button-3>",self.file_menu)
        self.context_menu = tk.Menu(root,tearoff=False)
        foot = ttk.Frame(left)
        foot.pack(fill="x")
        self.back = ttk.Button(foot,text="上一页",command=lambda:self.refresh(self.offset-100))
        self.forward = ttk.Button(foot,text="下一页",command=lambda:self.refresh(self.offset+100))
        self.back.pack(side="left")
        self.forward.pack(side="left")
        self.panel = PreviewPanel(body,self.preview,self.files,self.worker,self.modify)
        body.add(self.panel,weight=3)
        ttk.Label(root,textvariable=self.message,padding=4).pack(fill="x")
        self.records = []
        self.refresh()

    def all_files(self):
        self.query.set("")
        self.refresh()

    def refresh(self,offset=0,select_id=None):
        query = self.query.get()
        self.offset = max(0,offset)
        start = self.offset
        self.panel.clear()
        self.results.delete(*self.results.get_children())
        self.records = []
        def display(rows):
            self.records = rows[:100]
            for i,r in enumerate(self.records):
                label = ("★ " if r["pinned"] else "") + r["file_name"]
                self.results.insert("","end",iid=str(i),values=(label,(r["body"] or "")[:100]))
                if r["file_id"]==select_id and r["entity_type"]=="file":
                    self.results.selection_set(str(i))
            self.back.configure(state="normal" if start else "disabled")
            self.forward.configure(state="normal" if len(rows)>100 else "disabled")
            if not self.busy:
                self.message.set(f"显示 {len(self.records)} 条 · 起始位置 {start+1}" if rows else "无结果")
        self.worker.submit("search",lambda:self.search.search(query,start,101),display,
                           lambda exc:self.message.set(f"查询失败 · {exc}"))

    def selected(self,_):
        sel = self.results.selection()
        if sel:
            self.panel.select(self.records[int(sel[0])])

    def file_menu(self,event):
        iid = self.results.identify_row(event.y)
        if not iid or self.busy or self.results.identify_region(event.x,event.y) not in ("tree","cell"):
            return
        self.results.selection_set(iid)
        record = self.records[int(iid)]
        menu = self.context_menu
        menu.delete(0,"end")
        menu.add_command(label="取消固定" if record["pinned"] else "固定到顶部",
                         command=lambda:self.manage_file(record,False))
        menu.add_separator()
        menu.add_command(label="从文件库删除…",command=lambda:self.manage_file(record,True))
        try:
            menu.tk_popup(event.x_root,event.y_root)
        finally:
            menu.grab_release()

    def manage_file(self,record,remove):
        if self.busy:
            return
        fid = record["file_id"]
        if remove and not messagebox.askyesno("从文件库删除",
                f"删除《{record['file_name']}》及其全部索引？磁盘上的原文件会保留。",parent=self.root):
            return
        def work():
            if remove:
                self.files.remove_file(fid)
                self.preview.invalidate_cache(fid)
            else:
                self.files.set_pinned(fid,not record["pinned"])
            return ([] if remove else [fid]), []
        self.run_write(work,preserve_query=True)

    def import_files(self):
        if not self.busy:
            paths = filedialog.askopenfilenames(title="导入文档",filetypes=[
                ("支持的文档","*.docx *.pdf *.xlsx *.csv *.ppt *.pptx"),("全部文件","*.*")])
            if paths:
                def import_batch():
                    ids, errors = [], []
                    for path in paths:
                        try:
                            ids.append(self.files.index(path))
                        except Exception as exc:
                            errors.append(f"{Path(path).name} · {exc}")
                    return ids, errors
                self.run_write(import_batch)

    def modify(self,action,fid,path):
        if self.busy:
            self.message.set("索引任务进行中，请稍后再试")
            return
        def work():
            if action=="relocate":
                self.files.relocate(fid,path)
            else:
                self.files.index(path)
            self.preview.invalidate_cache(fid)
            return [fid], []
        self.run_write(work)

    def run_write(self,task,preserve_query=False):
        self.busy = True
        self.message.set("正在处理文件…")
        self.import_button.configure(state="disabled")
        def finish():
            self.busy = False
            self.import_button.configure(state="normal")
        def done(result):
            finish()
            ids, errors = result
            if not preserve_query:
                self.query.set("")
            self.refresh(select_id=ids[-1] if ids else None)
            if errors:
                from tkinter import messagebox
                messagebox.showwarning("导入结果",f"已完成 {len(ids)} 个文件\n" + "\n".join(errors))
        def error(exc):
            finish()
            self.message.set(f"文件处理失败 · {exc}")
        self.worker.submit("write",task,done,error)

    def close(self):
        self.worker.close()
        self.root.destroy()


def main():
    parser = argparse.ArgumentParser()
    default = Path(os.environ.get("LOCALAPPDATA",Path.home()))/"DocSearch"/"database"/"docsearch.db"
    parser.add_argument("--db",type=Path,default=default)
    args = parser.parse_args()
    store = Store(args.db)
    root = tk.Tk()
    App(root,store)
    root.mainloop()


if __name__ == "__main__":
    main()

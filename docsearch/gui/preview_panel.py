import os
import tkinter as tk
from pathlib import Path
from tkinter import ttk, filedialog
from openpyxl.utils import get_column_letter
from gui.word_table import WordTables
from gui.excel_grid import ExcelGrid
from gui import theme
from parsers.readers import PAGE_FORMATS, SLIDE_FORMATS


STATES = {"ready":"已就绪","loading":"正在加载…","empty":"没有可显示的内容",
          "stale":"源文件已变化，正在查看历史索引","missing":"原文件不可用",
          "unsupported":"格式不支持","error":"读取失败","idle":"请选择文件或搜索结果"}
SOURCES = {"database":"数据库","parser":"源文件","cache":"内存缓存"}


def tree_with_scroll(parent, **options):
    frame = ttk.Frame(parent)
    view = ttk.Treeview(frame,**options)
    for axis,side,fill in (("x","bottom","x"),("y","right","y")):
        bar = ttk.Scrollbar(frame,orient="horizontal" if axis=="x" else "vertical",
                            command=getattr(view,axis+"view"))
        view.configure(**{axis+"scrollcommand":bar.set})
        bar.pack(side=side,fill=fill)
    view.pack(fill="both",expand=True)
    return frame, view


class PreviewPanel(ttk.Frame):
    def __init__(self,parent,service,files,worker,changed):
        super().__init__(parent,padding=8)
        self.service,self.files,self.worker,self.changed = service,files,worker,changed
        self.page = self.file = None
        self.state = "idle"
        self.title = tk.StringVar(value="文档预览")
        self.status = tk.StringVar(value=STATES["idle"])
        ttk.Label(self,textvariable=self.title,style="Title.TLabel").pack(anchor="w")
        tools = ttk.Frame(self)
        tools.pack(fill="x",pady=5)
        for label,fn in (("打开原文件",self.open_original),("重新索引",self.reindex),("重新定位",self.relocate)):
            ttk.Button(tools,text=label,command=fn).pack(side="left")
        self.sheet = ttk.Combobox(self,state="readonly")
        self.sheet.bind("<<ComboboxSelected>>",lambda _:self.navigate(0))
        self.body = ttk.Panedwindow(self,orient="horizontal")
        self.body.pack(fill="both",expand=True)
        self.find_bar = ttk.Frame(self)
        ttk.Label(self.find_bar,text="文档内查找").pack(side="left")
        self.find_entry = ttk.Entry(self.find_bar,width=24)
        self.find_entry.pack(side="left",padx=4)
        self.find_entry.bind("<Return>",lambda _: self.find_word())
        self.find_entry.bind("<Shift-Return>",lambda _: self.find_word(True))
        ttk.Button(self.find_bar,text="上一处",command=lambda:self.find_word(True)).pack(side="left")
        ttk.Button(self.find_bar,text="下一处",command=self.find_word).pack(side="left")
        self.find_message = tk.StringVar()
        ttk.Label(self.find_bar,textvariable=self.find_message).pack(side="left",padx=4)
        self.find_key = self.find_cursor = None
        self.winfo_toplevel().bind("<Control-f>",self.focus_find,add="+")
        self.outline_frame,self.outline = tree_with_scroll(self.body,show="tree",selectmode="browse")
        self.outline.column("#0",width=145)
        self.outline.bind("<<TreeviewSelect>>",self.heading_selected)
        self.content = ttk.Frame(self.body)
        self.body.add(self.content,weight=4)
        self.text = tk.Text(self.content,wrap="word",state="disabled",padx=12,pady=10,
                            background=theme.FIELD,foreground=theme.TEXT,borderwidth=0,
                            selectbackground=theme.SELECT,insertbackground=theme.CYAN)
        self.text.tag_configure("hit",background=theme.SELECT,foreground=theme.CYAN)
        self.text.tag_configure("heading",font=("Microsoft YaHei UI",12,"bold"),foreground=theme.CYAN)
        self.text.tag_configure("slide_title",font=("Microsoft YaHei UI",14,"bold"),foreground=theme.CYAN)
        self.scroll = ttk.Scrollbar(self.content,command=self.text.yview)
        self.text.configure(yscrollcommand=self.scroll.set)
        self.text.bind("<Button-3>",self.copy_text_menu)
        self.copy_menu = tk.Menu(self,tearoff=False)
        self.hscroll = ttk.Scrollbar(self.content,orient="horizontal",command=self.text.xview)
        self.text.configure(xscrollcommand=self.hscroll.set)
        self.text.tag_configure("match",background=theme.VIOLET,foreground=theme.BASE)
        for tag in ("heading","paragraph","hit"):
            self.text.tag_configure(tag,wrap="word")
        self.grid_frame,self.grid_view = tree_with_scroll(self.content,show="headings",selectmode="browse")
        self.grid_view.tag_configure("hit",background=theme.SELECT,foreground=theme.CYAN)
        self.grid_view.bind("<<TreeviewSelect>>",self.row_selected)
        self.grid_view.bind("<ButtonRelease-1>",self.cell_selected)
        self.grid_view.bind("<Button-3>",self.copy_csv_menu)
        self.excel_grid = ExcelGrid(self.content,self.display_detail,self.copy_cells_menu)
        nav = ttk.Frame(self)
        nav.pack(fill="x",pady=4)
        self.prev = ttk.Button(nav,text="上一批",command=lambda:self.step(-1))
        self.next = ttk.Button(nav,text="下一批",command=lambda:self.step(1))
        for b in (self.prev,self.next):
            b.pack(side="left")
        self.position = tk.StringVar()
        ttk.Label(nav,textvariable=self.position).pack(side="left",padx=5)
        self.jump = ttk.Entry(nav,width=7)
        self.jump.pack(side="left")
        ttk.Button(nav,text="跳转",command=self.jump_to).pack(side="left")
        ttk.Label(self,textvariable=self.status,wraplength=760).pack(fill="x")

    def set_status(self,state,extra=""):
        self.state = state
        self.status.set(" · ".join(filter(None,(STATES[state],extra))))

    def copy(self,value):
        self.clipboard_clear()
        self.clipboard_append(value)

    def show_copy_menu(self,event,items):
        menu = self.copy_menu
        menu.delete(0,"end")
        for label,value in items:
            menu.add_command(label=label,command=lambda text=value:self.copy(text))
        try:
            menu.tk_popup(event.x_root,event.y_root)
        finally:
            menu.grab_release()
        return "break"

    def copy_text_menu(self,event):
        text = self.text.get("1.0","end-1c")
        selected = self.text.tag_ranges("sel")
        items = []
        if selected:
            items.append(("复制选中文本",self.text.get(*selected)))
        if text:
            items.append(("复制当前预览文本",text))
        if items:
            return self.show_copy_menu(event,items)

    def copy_cells_menu(self,event,cell,row):
        def value(item):
            return "" if item is None else str(item)
        items = [] if cell is None else [("复制单元格",value(cell))]
        items.append(("复制整行","\t".join(value(item) for item in row)))
        return self.show_copy_menu(event,items)

    def copy_csv_menu(self,event):
        if not self.page or self.grid_view.identify_region(event.x,event.y)!="cell":
            return
        iid = self.grid_view.identify_row(event.y)
        column = int(self.grid_view.identify_column(event.x)[1:])-1
        if iid:
            values = self.page.items[int(iid)]["values"]
            cell = values[column-1] if 0<column<=len(values) else None
            return self.copy_cells_menu(event,cell,values)

    def clear(self):
        self.worker.invalidate("preview")
        self.worker.invalidate("detail")
        self.file = self.page = None
        self.title.set("文档预览")
        self.position.set("")
        self.sheet.pack_forget()
        self.find_bar.pack_forget()
        self.hscroll.pack_forget()
        self.find_entry.delete(0,"end")
        self.find_key = self.find_cursor = None
        self.find_message.set("")
        self.outline.delete(*self.outline.get_children())
        if str(self.outline_frame) in self.body.panes():
            self.body.forget(self.outline_frame)
        self.grid_frame.pack_forget()
        self.excel_grid.pack_forget()
        self.grid_view.delete(*self.grid_view.get_children())
        self.replace_text("")
        self.set_status("idle")

    def replace_text(self,value):
        self.text.configure(state="normal")
        self.text.delete("1.0","end")
        self.text.insert("end",value)
        self.text.configure(state="disabled")

    def error(self,exc):
        self.set_status("error",str(exc))

    def select(self,result):
        self.clear()
        fid = result["file_id"]
        self.set_status("loading")
        def load():
            f = self.service.get_file_overview(fid)
            sheets,headings,page = [],[],None
            if f["state"] != "unsupported":
                if f["kind"] in ("csv","xlsx"):
                    sheets = self.service.get_sheet_list(fid)
                if f["kind"] == "docx":
                    headings = self.service.get_headings(fid)
                if result.get("entity_type") != "file":
                    page = self.service.locate_search_result(result)
                elif sheets:
                    page = self.service.get_sheet_preview(file_id=fid,sheet_name=sheets[0]["sheet_name"])
                elif f["kind"] in PAGE_FORMATS | {"docx"}:
                    page = self.service.get_document_page(fid)
            return f,sheets,headings,page

        def loaded(data):
            self.file,sheets,headings,page = data
            self.title.set(f'{self.file["file_name"]}  ·  {self.file["kind"].upper()}')
            if self.file["kind"]=="docx":
                self.find_bar.pack(before=self.body,fill="x",pady=3)
            if sheets:
                self.sheet.configure(values=[s["sheet_name"] for s in sheets])
                self.sheet.pack(before=self.body,fill="x",pady=3)
            if headings:
                self.body.insert(0,self.outline_frame,weight=1)
                stack = {}
                for h in headings:
                    stack = {k:v for k,v in stack.items() if k<h["level"]}
                    parent = stack[max(stack)] if stack else ""
                    stack[h["level"]] = self.outline.insert(parent,"end",iid=str(h["id"]),text=h["text"][:120],open=True)
            if page:
                self.show(page)
            else:
                self.set_status(self.file["state"] if self.file["state"]!="ready" else "empty")
        self.worker.submit("preview",load,loaded,self.error)

    def focus_find(self,event=None):
        if self.file and self.file["kind"]=="docx":
            self.find_entry.focus_set()
            self.find_entry.selection_range(0,"end")
            return "break"

    def find_word(self,backwards=False):
        query = self.find_entry.get()
        if not self.file or not query:
            self.find_message.set("请输入查找内容")
            return
        fid = self.file["id"]
        key = (fid,query)
        cursor = self.find_cursor if self.find_key==key else None
        self.find_message.set("正在查找…")
        def found(page):
            if page is None:
                self.find_message.set("全文无匹配")
                return
            self.find_key,self.find_cursor = key,page.hit["find_cursor"]
            self.show(page)
            self.find_message.set("已循环至另一端" if page.hit["wrapped"] else "已定位")
        self.worker.submit("preview",lambda:self.service.find_docx(fid,query,cursor,backwards),found,self.error)

    def heading_selected(self,_):
        selection = self.outline.selection()
        if self.file and selection:
            fid,chunk = self.file["id"],int(selection[0])
            self.request(lambda:self.service.get_docx_section(fid,chunk_id=chunk))

    def request(self,task):
        self.worker.invalidate("detail")
        self.set_status("loading")
        self.worker.submit("preview",task,self.show,self.error)

    def navigate(self,offset):
        if not self.file:
            return
        fid,kind = self.file["id"],self.file["kind"]
        if kind in ("xlsx","csv"):
            name = self.sheet.get()
            self.request(lambda:self.service.get_sheet_preview(file_id=fid,sheet_name=name,offset=offset))
        elif kind in PAGE_FORMATS:
            self.request(lambda:self.service.get_paged_document(fid,offset+1))
        elif kind == "docx":
            self.request(lambda:self.service.get_docx_blocks(fid,offset))

    def step(self,direction):
        if self.page:
            if self.page.page_no:
                self.navigate(self.page.page_no-1+direction)
            else:
                size = len(self.page.items) if direction>0 else 100
                self.navigate(max(0,self.page.offset+direction*size))

    def jump_to(self):
        if not self.file:
            return
        try:
            number = int(self.jump.get())
            if number<1:
                raise ValueError
        except ValueError:
            self.error("请输入正整数")
            return
        fid = self.file["id"]
        if self.file["kind"] in PAGE_FORMATS:
            self.navigate(number-1)
        elif self.file["kind"]=="docx":
            self.request(lambda:self.service.get_docx_section(fid,paragraph_no=number))
        else:
            name = self.sheet.get()
            self.request(lambda:self.service.locate_search_result(dict(file_id=fid,locator=dict(sheet_name=name,row_number=number))))

    def show(self,page):
        self.page = page
        self.text.pack_forget()
        self.scroll.pack_forget()
        self.hscroll.pack_forget()
        self.grid_frame.pack_forget()
        self.excel_grid.pack_forget()
        self.replace_text("")
        if page.sheet_name:
            self.text.configure(wrap="word")
            self.sheet.set(page.sheet_name)
            if self.file["kind"]=="xlsx":
                self.excel_grid.pack(fill="both",expand=True)
                self.excel_grid.draw(page)
                matched = next((r for r in page.items if r["number"]==page.hit.get("row_number")),None)
                if matched:
                    self.display_detail(matched,page.hit.get("cell_address"))
            else:
                self.grid_frame.pack(fill="both",expand=True)
                self.draw_grid(page)
            self.text.configure(height=5)
            self.text.pack(fill="x")
        else:
            is_word = self.file["kind"]=="docx"
            tables = WordTables(self.text,page.items,self.copy_cells_menu) if is_word else None
            self.text.configure(wrap="none" if is_word else "word")
            if is_word:
                self.hscroll.pack(side="bottom",fill="x")
            self.scroll.pack(side="right",fill="y")
            self.text.pack(fill="both",expand=True)
            self.text.configure(state="normal")
            target = None
            for block in page.items:
                loc = block["locator"]
                hit = bool(page.hit and (block.get("id")==page.hit.get("chunk_id") or
                           (loc.get("block_no") is not None and loc["block_no"]==page.hit.get("block_no"))))
                if hit:
                    target = self.text.index("end-1c")
                match = page.hit.get("find_cursor") if hit else None
                if tables and block["kind"]=="table_row" and "columns" in loc:
                    tables.insert_row(block,page.hit if hit else {},match)
                    continue
                label = f'表 {loc["table_no"]} · 行 {loc.get("table_row","")}  ' if loc.get("table_no") else ""
                content = block["text"][:max(30000,page.hit["find_end"] if match else 0)]
                if block["kind"]=="slide" and loc.get("title"):
                    self.text.insert("end",loc["title"]+"\n\n","slide_title")
                    prefix = loc["title"]+"\n\n"
                    if content.startswith(prefix):
                        content = content[len(prefix):]
                self.text.insert("end",label+(content or "（无文本）")+"\n\n",
                                 ("hit",) if hit else (block["kind"],))
                if match:
                    begin = f"{target}+{len(label)+match[2]}c"
                    self.text.tag_add("match",begin,f"{target}+{len(label)+page.hit['find_end']}c")
                    target = begin
            self.text.configure(state="disabled")
            if target:
                self.text.see(target)
        pages = self.file.get("pages") or 0
        if page.page_no:
            unit = "张幻灯片" if self.file["kind"] in SLIDE_FORMATS else "页"
            self.position.set(f"第 {page.page_no} / {pages or '?'} {unit}")
        else:
            unit = "行" if page.sheet_name else "块"
            self.position.set(f"第 {page.offset+1}–{page.offset+len(page.items)} {unit}" if page.items else "")
        self.prev.configure(state="normal" if (page.page_no or 1)>1 or page.offset else "disabled")
        self.next.configure(state="normal" if page.has_more or (page.page_no and page.page_no<pages) else "disabled")
        state = page.file["state"]
        if state == "ready" and not any(i.get("text") or i.get("values") for i in page.items):
            state = "empty"
        options = page.file["options"]
        info = (f'编码 {options.get("encoding","未知")} · 分隔符 {options.get("delimiter","未知")!r}'
                if self.file["kind"]=="csv" else "")
        if page.source=="parser" and state=="stale":
            state="ready"
            info="索引已过期，此处显示当前源文件  " + info
        self.set_status(state," · ".join(filter(None,[SOURCES[page.source],page.file["status"],info,
                        *page.warnings,page.file["file_path"]])))

    def draw_grid(self,page):
        grid = self.grid_view
        grid.delete(*grid.get_children())
        width = min(64,max([len(page.columns),*(len(r["values"]) for r in page.items)]))
        names = ["row",*(get_column_letter(i) for i in range(1,width+1))]
        grid.configure(columns=names)
        for i,col in enumerate(names):
            label = page.columns[i-1] if 0<i<=len(page.columns) else col
            grid.heading(col,text="原始行" if not i else f"{col}  {label}" if label!=col else col)
            grid.column(col,width=70 if not i else 120,stretch=False)
        for i,r in enumerate(page.items):
            hit = r["number"] == page.hit.get("row_number")
            iid = grid.insert("","end",iid=str(i),values=[r["number"],*[str(v)[:400] for v in r["values"][:width]]],
                              tags=("hit",) if hit else ())
            if hit:
                grid.selection_set(iid)
                grid.see(iid)

    def row_selected(self,_):
        selected = self.grid_view.selection()
        if not selected or not self.page or not self.page.sheet_name:
            return
        row = self.page.items[int(selected[0])]
        self.display_detail(row)

    def cell_selected(self,event):
        if not self.page or self.grid_view.identify_region(event.x,event.y)!="cell":
            return
        iid = self.grid_view.identify_row(event.y)
        column = int(self.grid_view.identify_column(event.x)[1:])-1
        if iid and column>0:
            row = self.page.items[int(iid)]
            self.display_detail(row,f"{get_column_letter(column)}{row['number']}")

    def display_detail(self,row,address_filter=None):
        marks = set(self.page.hit.get("cell_addresses",[]))
        marks.add(self.page.hit.get("cell_address"))
        def details():
            cells = self.service.get_row_detail(row["id"])["cells"] if row.get("id") else row.get("cells",[])
            lines = [address_filter or f'第 {row["number"]} 行']
            for c in cells:
                address = c["cell_address"]
                if address_filter and address!=address_filter:
                    continue
                line = f'{"【命中】" if address in marks else ""}{address}  {c["value_text"]}  [{c["value_type"]}]'
                if c["formula_text"]:
                    line += f'  公式缓存：{c["cached_value_text"] if c["cached_value_text"] is not None else "无缓存值"}'
                lines.append(line)
            if not cells or len(lines)==1:
                for i,v in enumerate(row["values"],1):
                    address = f"{get_column_letter(i)}{row['number']}"
                    if not address_filter or address_filter==address:
                        lines.append(f"{address}  {v if v is not None else ''}")
            return "\n".join(lines)
        self.worker.submit("detail",details,self.replace_text,self.error)

    def open_original(self):
        if self.file:
            path = self.file["file_path"]
            if Path(path).suffix.lower() not in {".pdf",".docx",".xlsx",".csv",".doc",".xls",".ppt",".pptx",".odt",".ods"}:
                self.error("此文件类型不支持从预览打开")
                return
            try:
                os.startfile(path)
            except OSError as exc:
                self.error(exc)

    def reindex(self):
        if self.file:
            self.changed("index",self.file["id"],self.file["file_path"])

    def relocate(self):
        if self.file:
            path = filedialog.askopenfilename(title="选择移动后的同一文件")
            if path:
                self.changed("relocate",self.file["id"],path)

from bisect import bisect_right
from itertools import accumulate
import re
import tkinter as tk
from tkinter import ttk
from tkinter.font import Font

from openpyxl.utils import get_column_letter
from gui import theme


def display_value(value, number_format):
    if value is None:
        return ""
    if isinstance(value,bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value,(int,float)) and number_format:
        pattern = number_format.split(";")[0]
        match = re.fullmatch(r"([#0,]+)(?:\.(0+))?(%)?",pattern)
        if match:
            whole,decimals,percent = match.groups()
            precision = len(decimals or "")
            if percent:
                return f"{value:.{precision}%}"
            if "," in whole:
                return f"{value:,.{precision}f}"
            if not decimals and whole.startswith("0") and len(whole)>1:
                return f"{int(value):0{len(whole)}d}"
            return f"{value:.{precision}f}"
    return str(value)


class ExcelGrid(ttk.Frame):
    def __init__(self, parent, select, copy_menu):
        super().__init__(parent)
        self.canvas = tk.Canvas(self,background="white",highlightthickness=0)
        self.fonts = {}
        self.canvas.grid(row=0,column=0,sticky="nsew")
        self.rowconfigure(0,weight=1)
        self.columnconfigure(0,weight=1)
        vertical = ttk.Scrollbar(self,command=self.canvas.yview)
        vertical.grid(row=0,column=1,sticky="ns")
        horizontal = ttk.Scrollbar(self,orient="horizontal",command=self.canvas.xview)
        horizontal.grid(row=1,column=0,sticky="ew")
        self.canvas.configure(yscrollcommand=vertical.set,xscrollcommand=horizontal.set)
        self.canvas.bind("<MouseWheel>",lambda e:self.canvas.yview_scroll(-int(e.delta/120)*3,"units"))
        self.canvas.bind("<Shift-MouseWheel>",lambda e:self.canvas.xview_scroll(-int(e.delta/120)*3,"units"))
        self.canvas.bind("<Button-1>",lambda e:self.pick(e,select))
        self.canvas.bind("<Button-3>",lambda e:self.pick(e,copy_menu,menu=True))

    def draw(self,page):
        canvas = self.canvas
        canvas.delete("all")
        self.data = {row["number"]:row for row in page.items}
        numbers = list(self.data)
        if page.header_row:
            self.data[page.header_row] = dict(number=page.header_row,values=page.columns)
            numbers.insert(0,page.header_row)
        self.numbers = [0,*numbers]
        width = min(64,max([len(page.columns),*(len(r["values"]) for r in page.items)]))
        widths, heights, merges = page.sheet_layout
        column_sizes = [88]*width
        for low,high,size in widths:
            for index in range(max(1,low),min(width,high)+1):
                column_sizes[index-1] = max(28,min(420,round(size*7+6)))
        self.x = [0,*accumulate([48,*column_sizes])]
        self.y = [0,*accumulate([25,*(max(20,min(260,round(heights.get(n,18)*4/3))) for n in numbers)])]
        self.anchors = {}
        extents = {}
        for left, top, right, bottom in merges:
            visible = [n for n in numbers if top<=n<=bottom]
            if not visible:
                continue
            origin = (visible[0],left)
            extents[origin] = (visible[-1],min(right,width))
            for number in visible:
                for col in range(left,min(right,width)+1):
                    self.anchors[number,col] = origin
        row_index = {number:index for index,number in enumerate(self.numbers)}
        for i,number in enumerate(self.numbers):
            for col in range(width+1):
                key = (number,col)
                if self.anchors.get(key,key)!=key:
                    continue
                end_row,end_col = extents.get(key,key)
                x0,y0 = self.x[col],self.y[i]
                x1,y1 = self.x[end_col+1],self.y[row_index[end_row]+1]
                style = page.cell_styles.get(key,{})
                guide = not number or not col
                hit = number and number==page.hit.get("row_number")
                raw = self.value(number,col) if not guide else number or (get_column_letter(col) if col else "")
                fill = theme.PANEL if guide else style.get("background") or "#ffffff"
                canvas.create_rectangle(x0,y0,x1,y1,fill=fill,outline=theme.CYAN if hit else "#cedce3")
                self.draw_cell((x0,y0,x1,y1),style,raw)
        canvas.configure(scrollregion=(0,0,self.x[-1],self.y[-1]))
        canvas.xview_moveto(0)
        hit_index = row_index.get(page.hit.get("row_number"),0)
        canvas.yview_moveto(self.y[max(0,hit_index-2)]/max(1,self.y[-1]))

    def draw_cell(self, bounds, style, raw):
        x0,y0,x1,y1 = bounds
        canvas = self.canvas
        number_format = style.get("number_format")
        label = display_value(raw,number_format)
        align = style.get("align")
        right = align=="right" or (not align and isinstance(raw,(float,int)) and not isinstance(raw,bool))
        centered = align in ("center","centerContinuous")
        font = (style.get("family") or "Segoe UI", max(8,min(28,int(style.get("size") or 10))),
                ("bold " if style.get("bold") else "")+("italic " if style.get("italic") else "")+
                ("underline" if style.get("underline") else ""))
        x = (x0+x1)/2 if centered else x1-4 if right else x0+4
        vertical = style.get("vertical")
        y = y0+2 if vertical=="top" else y1-2 if vertical=="bottom" else (y0+y1)/2
        anchor = ({"top":"n","bottom":"s"}.get(vertical,"")+
                  ("" if centered else "e" if right else "w")) or "center"
        if not style.get("wrap"):
            measure = self.measure_font(font)
            label = label.partition("\n")[0][:500]
            if measure(label)>x1-x0-8:
                limit = len(label)
                while limit and measure(label[:limit]+"…")>x1-x0-8:
                    limit -= 1
                label = label[:limit]+"…" if limit else ""
        elif len(label)>400:
            label = label[:400]+"…"
        canvas.create_text(x,y,anchor=anchor,text=label,font=font,fill=style.get("foreground") or theme.TEXT,
                           width=max(1,x1-x0-8) if style.get("wrap") else 0,
                           justify="center" if centered else "right" if right else "left")
        points = dict(top=(x0,y0,x1,y0),right=(x1,y0,x1,y1),bottom=(x0,y1,x1,y1),left=(x0,y0,x0,y1))
        for side,(stroke,kind) in style.get("borders",{}).items():
            canvas.create_line(*points[side],fill=stroke,width=2 if kind.startswith("medium") or kind in ("thick","double") else 1,
                               dash=(3,2) if "dash" in kind.lower() else (1,2) if kind=="dotted" else None)

    def measure_font(self, font):
        if font not in self.fonts:
            if len(self.fonts)>=128:
                self.fonts.clear()
            self.fonts[font] = Font(root=self.canvas,font=font)
        return self.fonts[font].measure

    def value(self,number,col):
        values = self.data[number]["values"]
        return values[col-1] if 0<col<=len(values) else ""

    def pick(self,event,callback,menu=False):
        col = bisect_right(self.x,self.canvas.canvasx(event.x))-1
        row = bisect_right(self.y,self.canvas.canvasy(event.y))-1
        if not (0<=col<len(self.x)-1 and 0<row<len(self.numbers)):
            return
        number,col = self.anchors.get((self.numbers[row],col),(self.numbers[row],col))
        values = self.data[number]["values"]
        if menu:
            callback(event,self.value(number,col) if col else None,values)
        else:
            callback(self.data[number],f"{get_column_letter(col)}{number}" if col else None)

"""Render the indexed Word cells in the document's normal vertical flow."""
import tkinter as tk
from tkinter import font
from functools import lru_cache
from gui import theme


class WordTables:
    def __init__(self, text, blocks, copy_menu):
        self.text = text
        self.copy_menu = copy_menu
        self.font = font.nametofont("TkDefaultFont", root=text)
        self.measure = lru_cache(maxsize=4096)(self.font.measure)
        self.widths = {}
        for block in blocks:
            loc = block["locator"]
            if block["kind"] != "table_row" or "columns" not in loc:
                continue
            widths = self.widths.setdefault(loc["table_no"], [])
            for col, value in enumerate(loc["columns"]):
                if col == len(widths):
                    widths.append(38)
                sample = max(value[:128].split("\n"), key=len)
                widths[col] = max(widths[col], min(210, self.measure(sample) + 14))
        available = text.master.winfo_width()-42
        for widths in self.widths.values():
            if available > 100 and sum(widths)>available:
                scale = available/sum(widths)
                widths[:] = [max(min(w,115),int(w*scale)) for w in widths]

    def lines(self, value, width):
        offset = 0
        for raw in value.split("\n"):
            start = 0
            if not raw:
                yield offset, ""
            while start < len(raw):
                if self.measure(raw[start:]) <= width:
                    yield offset+start, raw[start:]
                    break
                low, high = 1, min(len(raw)-start,width)
                while low < high:
                    mid = (low+high+1)//2
                    if self.measure(raw[start:start+mid]) <= width:
                        low = mid
                    else:
                        high = mid-1
                yield offset+start, raw[start:start+low]
                start += low
            offset += len(raw)+1

    def insert_row(self, block, hit, match):
        loc = block["locator"]
        widths = self.widths[loc["table_no"]]
        canvas = tk.Canvas(self.text, width=sum(widths)+1, highlightthickness=0,
                           borderwidth=0, background=theme.FIELD)
        x, bottom = 0, 0
        line_height = self.font.metrics("linespace")
        for col, width in enumerate(widths):
            value = loc["columns"][col] if col < len(loc["columns"]) else ""
            active = match and col == match[1]
            start = max(0, match[2]-100) if active and match[2]>1000 else 0
            excerpt = value[start:start+max(2000,hit.get("find_end",0)-start if active else 0)]
            y = 4
            for offset, line in self.lines(excerpt, width-10):
                if active:
                    a = max(0, match[2]-start-offset)
                    b = min(len(line), hit["find_end"]-start-offset)
                    if a < b:
                        canvas.create_rectangle(x+5+self.font.measure(line[:a]),y,
                                                x+5+self.font.measure(line[:b]),y+line_height,
                                                fill=theme.VIOLET,outline="")
                canvas.create_text(x+5,y,text=line,anchor="nw",font=self.font,
                                   fill=theme.CYAN if loc.get("table_row")==1 else theme.TEXT)
                y += line_height
            if start+len(excerpt)<len(value):
                canvas.create_text(x+5,y,text="…",anchor="nw",font=self.font,fill=theme.MUTED)
                y += line_height
            bottom = max(bottom,y+3)
            x += width
        canvas.configure(height=bottom+1)
        x = 0
        for width in widths:
            shade = theme.PANEL if loc.get("table_row",0)%2 else theme.FIELD
            rect = canvas.create_rectangle(x,0,x+width,bottom,outline=theme.LINE,
                                           fill=theme.SELECT if hit and not match else shade)
            canvas.tag_lower(rect)
            x += width
        canvas.bind("<MouseWheel>", lambda event: self.text.yview_scroll(-int(event.delta/120)*3,"units"))
        def context(event):
            right = 0
            for index,width in enumerate(widths):
                right += width
                if event.x < right:
                    values = loc["columns"]
                    return self.copy_menu(event,values[index] if index<len(values) else "",values)
        canvas.bind("<Button-3>",context)
        self.text.window_create("end-1c",window=canvas)
        self.text.insert("end","\n")

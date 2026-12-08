from threading import Event
from types import SimpleNamespace
import time
import tkinter as tk

from main import App
from database.store import Store
from docx import Document
import pymupdf
from openpyxl import Workbook
from pptx import Presentation


def wait(root,condition):
    deadline = time.monotonic()+8
    while not condition():
        root.update()
        if time.monotonic()>deadline:
            raise AssertionError("等待界面超时")
        time.sleep(.01)
    root.update()


def test_real_tk_navigation(tmp_path):
    root = tk.Tk()
    root.withdraw()
    app = App(root,Store(tmp_path/"ui.db"))
    errors = []
    root.report_callback_exception = lambda *args:errors.append(args)
    panel = app.panel
    release = Event()
    try:
        csv = tmp_path/"data.csv"
        csv.write_text("key,value\n"+"".join(f"{i},item{i}\n" for i in range(260)),encoding="utf-8")
        fid = app.files.index(csv,{"header":True})
        app.refresh(select_id=fid)
        wait(root,lambda:panel.page is not None)
        assert len(panel.grid_view.get_children())==100
        panel.step(1)
        wait(root,lambda:panel.page.offset==100)
        assert panel.page.items[0]["number"]==102
        panel.grid_view.selection_set("0")
        wait(root,lambda:"A102" in panel.text.get("1.0","end"))
        app.worker.submit("preview",lambda:release.wait(4),lambda _:errors.append("过期结果"),errors.append)
        doc = Document()
        doc.add_heading("索引",1)
        doc.add_paragraph("段落")
        for _ in range(102):
            doc.add_paragraph("说明")
        table = doc.add_table(rows=21,cols=3)
        table.cell(0,0).text = "代码"
        table.cell(20,0).text = "T_INS_TODO"
        table.cell(20,2).text = "待办任务 待办任务"
        path = tmp_path/"doc.docx"
        doc.save(path)
        did = app.files.index(path)
        panel.select(dict(file_id=did,entity_type="file"))
        wait(root,lambda:panel.file and panel.file["id"]==did)
        release.set()
        assert panel.outline.get_children()
        panel.outline.selection_set(panel.outline.get_children()[0])
        wait(root,lambda:bool(panel.text.tag_ranges("hit")))
        panel.find_entry.insert(0,"待办任务")
        panel.find_word()
        wait(root,lambda:panel.find_message.get()=="已定位")
        assert panel.page.offset>0
        assert len(panel.text.window_names())==21
        assert panel.find_cursor[1:]==(2,0)
        panel.find_word()
        wait(root,lambda:panel.find_cursor[2]==5)
        panel.find_word()
        wait(root,lambda:panel.find_message.get()=="已循环至另一端")
        assert panel.find_cursor[2]==0
        panel.find_word(True)
        wait(root,lambda:panel.find_cursor[2]==5)
        panel.find_entry.delete(0,"end")
        panel.find_entry.insert(0,"not-present")
        panel.find_word()
        wait(root,lambda:panel.find_message.get()=="全文无匹配")
        pdfpath = tmp_path/"p.pdf"
        with pymupdf.open() as pdf:
            pdf.new_page().insert_text((20,20),"Page one")
            pdf.new_page()
            pdf.save(pdfpath)
        pid = app.files.index(pdfpath)
        panel.select(dict(file_id=pid,entity_type="file"))
        wait(root,lambda:panel.page and panel.page.page_no==1)
        panel.step(1)
        wait(root,lambda:panel.page.page_no==2)
        assert panel.state=="empty"
        book = Workbook()
        book.active.append(["标题"])
        second = book.create_sheet("公式")
        second.append(["结果"])
        second.append(["=2+3"])
        x = tmp_path/"表.xlsx"
        book.save(x)
        xid = app.files.index(x)
        panel.select(dict(file_id=xid,entity_type="file"))
        wait(root,lambda:panel.page and panel.page.file["id"]==xid)
        panel.sheet.set("公式")
        panel.sheet.event_generate("<<ComboboxSelected>>")
        wait(root,lambda:panel.page.sheet_name=="公式")
        excel = panel.excel_grid
        event = SimpleNamespace(x=55,y=55)
        excel.pick(event,panel.display_detail)
        wait(root,lambda:"无缓存值" in panel.text.get("1.0","end"))
        copied = []
        excel.pick(event,lambda _,cell,row:copied.append((cell,row)),menu=True)
        assert copied==[("=2+3",["=2+3"])]
        with x.open("ab") as stream:
            stream.write(b" ")
        panel.select(dict(file_id=xid,entity_type="file"))
        assert panel.state=="loading"
        wait(root,lambda:panel.state=="stale")
        x.unlink()
        panel.select(dict(file_id=xid,entity_type="file"))
        wait(root,lambda:panel.state=="missing")
        panel.select(dict(file_id=-1,entity_type="file"))
        wait(root,lambda:panel.state=="error")
        with app.files.store.connection(write=True) as db:
            db.execute("UPDATE files SET file_ext='odp' WHERE id=?",(xid,))
        panel.select(dict(file_id=xid,entity_type="file"))
        wait(root,lambda:panel.state=="unsupported")
        deck = Presentation()
        deck.slides.add_slide(deck.slide_layouts[5]).shapes.title.text = "Slide news"
        deck.slides.add_slide(deck.slide_layouts[5]).shapes.title.text = "Next slide"
        slides = tmp_path/"slide.pptx"
        deck.save(slides)
        sid = app.files.index(slides)
        panel.select(dict(file_id=sid,entity_type="file"))
        wait(root,lambda:"Slide news" in panel.text.get("1.0","end"))
        panel.step(1)
        wait(root,lambda:"Next slide" in panel.text.get("1.0","end"))
        panel.text.tag_add("sel","1.0","1.4")
        menu_items = []
        panel.show_copy_menu = lambda _,items:menu_items.extend(items)
        panel.copy_text_menu(None)
        assert menu_items[0]==("复制选中文本","Next")
        assert not errors
    finally:
        release.set()
        app.close()

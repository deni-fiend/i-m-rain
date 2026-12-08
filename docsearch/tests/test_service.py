import pymupdf
import pytest
from docx import Document
from openpyxl import Workbook

from application.indexing import FileService, SearchService
from application.preview_service import PreviewService
from database.store import Store
from preview.preview_cache import PreviewCache


@pytest.fixture
def app(tmp_path):
    store = Store(tmp_path/"index.db")
    return FileService(store), PreviewService(store), SearchService(store)


def test_docx_order_locator_and_transaction(app,tmp_path):
    index,p,search = app
    path = tmp_path/"合同.docx"
    doc = Document()
    doc.add_heading("目录",1)
    doc.add_paragraph("采购合同")
    doc.add_table(1,1).cell(0,0).text = "金额"
    doc.add_paragraph("签章")
    doc.save(path)
    fid = index.index(path)
    page = p.get_document_page(fid,page_size=3)
    assert [r["kind"] for r in page.items] == ["heading","paragraph","table_row"]
    assert page.has_more and all(not b["locator"].get("page_no") for b in page.items)
    hit = next(r for r in search.search("采购") if r["entity_type"]=="document_chunk")
    assert p.locate_search_result(hit).hit["chunk_id"] == hit["entity_id"]
    assert p.get_docx_section(fid,paragraph_no=2).hit["chunk_id"] == hit["entity_id"]
    assert p.get_headings(fid)[0]["text"] == "目录"
    path.write_bytes(b"bad")
    with pytest.raises(Exception):
        index.index(path)
    assert p.get_document_page(fid).file["state"] == "stale"
    path.unlink()
    assert p.get_document_page(fid).items[-1]["text"] == "签章"


def test_pdf_pages(app,tmp_path):
    index,p,_ = app
    path = tmp_path/"sample.pdf"
    with pymupdf.open() as pdf:
        pdf.new_page().insert_text((30,30),"target")
        pdf.new_page()
        pdf.save(path)
    fid = index.index(path)
    assert p.get_file_overview(fid)["pages"] == 2
    assert p.get_pdf_page(fid,2).warnings
    assert p.get_pdf_page(fid,1,refresh=True).source == "parser"
    with pytest.raises(ValueError):
        p.get_pdf_page(fid,3)


def test_xlsx_sheets_and_cells(app,tmp_path):
    index,p,search = app
    path = tmp_path/"book.xlsx"
    book = Workbook()
    book.active.append(["x"])
    sheet = book.create_sheet("明细")
    sheet.append(["值","值"])
    sheet.append(["needle","=1+2"])
    book.save(path)
    fid = index.index(path)
    s = p.get_sheet_list(fid)[1]
    page = p.get_sheet_preview(s["id"])
    assert page.columns == ["值","值"]
    row = p.get_row_detail(page.items[0]["id"])
    cell = row["cells"][1]
    assert cell["formula_text"] == "=1+2" and cell["cached_value_text"] is None
    hit = p.locate_search_result(dict(file_id=fid,entity_type="cell",entity_id=cell["id"]))
    assert hit.hit["cell_address"] == "B2" and hit.items[0]["number"] == 2
    assert p.locate_search_result(search.search("needle")[0]).sheet_name == "明细"


def test_csv_versions_and_pages(app,tmp_path):
    index,p,search = app
    path = tmp_path/"data.csv"
    path.write_text('name;value\n"multi\nline";1\ntarget;2\n',encoding="utf-8-sig")
    fid = index.index(path,{"header":True,"delimiter":";"})
    sid = p.get_sheet_list(fid)[0]["id"]
    first = p.get_sheet_preview(sid,0,1)
    assert first.has_more and first.items[0]["number"] == 2
    assert p.get_sheet_preview(sid,1,1).items[0]["number"] == 4
    assert p.get_sheet_preview(sid,1,1).source == "cache"
    p.invalidate_cache(fid)
    assert p.get_sheet_preview(sid,1,1).source == "database"
    assert p.locate_search_result(search.search("target")[0]).hit["row_number"] == 4
    moved = path.rename(tmp_path/"new.csv")
    assert p.get_sheet_preview(sid).file["state"] == "missing"
    index.relocate(fid,moved)
    assert p.get_file_overview(fid)["state"] == "ready"
    moved.write_text("name;value\nupdated;3",encoding="utf-8")
    assert index.index(moved) == fid
    assert search.search("target") == []
    assert p.get_sheet_preview(p.get_sheet_list(fid)[0]["id"]).items[0]["values"] == ["updated","3"]
    with pytest.raises(ValueError):
        p.get_sheet_preview(file_id=fid,sheet_name="CSV",limit=501)


def test_unindexed_and_legacy(app,tmp_path):
    _,p,_ = app
    path = tmp_path/"fresh.csv"
    path.write_text("a,b\n1,2\n",encoding="utf-8")
    with p.store.connection(write=True) as db:
        fid = db.execute("INSERT INTO files(file_name,file_path,path_key,file_ext,file_type) VALUES(?,?,?,?,?)",
                         (path.name,str(path),str(path),".csv","spreadsheet")).lastrowid
    assert p.get_sheet_list(fid)[0]["sheet_name"] == "CSV"
    result = p.get_sheet_preview(file_id=fid,sheet_name="CSV")
    assert result.source == "parser" and result.items
    with p.store.connection(write=True) as db:
        sid = db.execute("INSERT INTO spreadsheet_sheets(file_id,sheet_name,headers_json) VALUES(?,?,?)",
                         (fid,"CSV",'["b","a"]')).lastrowid
        db.execute("INSERT INTO spreadsheet_rows(sheet_id,row_number,row_data_json) VALUES(?,?,?)",(sid,2,'{"a":1,"b":2}'))
    p.invalidate_cache(fid)
    assert p.get_sheet_preview(sid).items[0]["values"] == [2,1]


def test_library_pin_and_remove(app,tmp_path):
    files,preview,search = app
    first = tmp_path/"first.csv"
    second = tmp_path/"second.csv"
    for path in (first,second):
        path.write_text("label\nshared\n",encoding="utf-8")
    fid = files.index(first,{"header":True})
    files.set_pinned(fid,True)
    other = files.index(second,{"header":True})
    files.index(first)
    reopened = SearchService(Store(tmp_path/"index.db"))
    assert reopened.search(limit=1)[0]["file_id"]==fid
    assert reopened.search("shared",limit=1)[0]["file_id"]==fid
    files.set_pinned(fid,False)
    assert search.search(limit=1)[0]["file_id"]==other
    files.set_pinned(fid,True)
    files.remove_file(fid)
    assert first.read_text(encoding="utf-8")=="label\nshared\n"
    assert [r["file_id"] for r in search.search("shared")]==[other]
    with preview.store.connection() as db:
        assert not db.execute("SELECT 1 FROM spreadsheet_sheets WHERE file_id=?",(fid,)).fetchone()
        assert not db.execute("SELECT 1 FROM app_settings WHERE key IN (?,?)",(f"pin:{fid}",f"import:{fid}")).fetchone()
        assert db.execute("SELECT count(*) FROM search_fts").fetchone()[0]==db.execute("SELECT count(*) FROM search_items").fetchone()[0]


def test_cache_eviction():
    c = PreviewCache(2)
    for key in ((1,0),(2,0),(3,0)):
        c.put(key,[key])
    assert c.get((1,0)) is None
    c.invalidate(2)
    assert c.get((2,0)) is None

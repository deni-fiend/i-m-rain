from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from pptx import Presentation

from application.indexing import FileService, SearchService
from application.preview_service import PreviewService
from database.store import Store
from gui.excel_grid import display_value


def test_pptx_slide_search_and_navigation(tmp_path):
    deck = Presentation()
    deck.slides.add_slide(deck.slide_layouts[5]).shapes.title.text = "Quarterly overview"
    child = deck.slides.add_slide(deck.slide_layouts[1])
    child.shapes.title.text = "销售计划"
    child.placeholders[1].text = "预算明细"
    deck.slides.add_slide(deck.slide_layouts[6])
    source = tmp_path/"slides.pptx"
    deck.save(source)
    store = Store(tmp_path/"slides.db")
    fid = FileService(store).index(source)
    service = PreviewService(store)
    assert service.get_file_overview(fid)["pages"] == 3
    hit = SearchService(store).search("预算")[0]
    page = service.locate_search_result(hit)
    assert page.file["kind"] == "pptx" and page.page_no == 2
    assert page.items[0]["locator"]["title"] == "销售计划"
    source.unlink()
    assert service.get_paged_document(fid,3).items[0]["text"] == ""


def test_xlsx_preview_keeps_static_style(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet.append(["账目","占比","备注"])
    sheet.append(["合同",0.25,"合并备注"])
    sheet.append(["计划",0.5,None])
    cell = sheet["B2"]
    cell.fill = PatternFill("solid",fgColor="1234AB")
    cell.font = Font(bold=True,color="FFFFFF")
    cell.border = Border(bottom=Side(style="medium",color="335577"))
    cell.alignment = Alignment(horizontal="center")
    cell.number_format = "0.0%"
    sheet.column_dimensions["B"].width = 23
    sheet.row_dimensions[2].height = 26
    sheet.merge_cells("C2:C3")
    source = tmp_path/"style.xlsx"
    book.save(source)
    store = Store(tmp_path/"style.db")
    fid = FileService(store).index(source)
    service = PreviewService(store)
    page = service.get_sheet_preview(file_id=fid,sheet_name="Sheet")
    style = page.cell_styles[2,2]
    assert style["background"]=="#1234AB" and style["bold"]
    assert style["borders"]["bottom"]==("#335577","medium")
    assert style["align"]=="center"
    assert display_value(page.items[0]["values"][1],style["number_format"])=="25.0%"
    assert page.sheet_layout==([(2,2,23.0)],{2:26.0},[(3,2,3,3)])

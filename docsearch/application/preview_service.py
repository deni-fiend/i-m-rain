from pathlib import Path
from zipfile import BadZipFile
import json
import re

import pymupdf

from database.preview_repository import PreviewRepository, one
from parsers import readers
from parsers.excel_style import read_styles, sheet_layout
from preview.locator_resolver import LocatorResolver
from preview.models import PreviewPage
from preview.preview_cache import PreviewCache
from preview.preview_router import PreviewRouter


class PreviewService:
    def __init__(self, store):
        self.store = store
        self.repo = PreviewRepository()
        self.router = PreviewRouter()
        self.cache = PreviewCache()
        self.resolver = LocatorResolver()

    def get_file_overview(self, file_id):
        with self.store.connection() as db:
            f = self.repo.overview(db,file_id)
            stats = db.execute("SELECT count(*),max(page_no) FROM document_chunks WHERE file_id=?", (file_id,)).fetchone()
            f.update(chunks=stats[0], pages=stats[1], sheets=self.repo.sheets(db,file_id))
            if f["kind"] == "pdf" and not f["pages"] and f["signature"]:
                with pymupdf.open(f["file_path"]) as doc:
                    f["pages"] = len(doc)
            if f["kind"] in readers.SLIDE_FORMATS and not f["pages"] and f["signature"]:
                from contextlib import closing
                with closing(readers.document_blocks(Path(f["file_path"]), 1)) as slides:
                    f["pages"] = next(slides)[2]["total_pages"]
            return f

    def get_headings(self, file_id):
        with self.store.connection() as db:
            return [dict(id=r[0],text=r[1],level=json.loads(r[2] or "{}").get("level") or 1)
                    for r in db.execute("SELECT id,content,source_locator_json FROM document_chunks "
                                        "WHERE file_id=? AND chunk_type='heading' ORDER BY chunk_no",(file_id,))]

    def get_sheet_list(self, file_id):
        f = self.get_file_overview(file_id)
        if f["kind"] not in ("xlsx","csv"):
            raise ValueError("此文件不含工作表")
        if f["sheets"] or f["state"] == "missing":
            return f["sheets"]
        return [dict(file_id=file_id,sheet_name=n,id=None) for n in readers.sheet_names(Path(f["file_path"]))]

    def _page(self, fid, offset=0, limit=100, *, page=None, sheet=None, refresh=False, expected=None):
        if offset < 0 or not 1 <= limit <= 500 or (page is not None and page < 1):
            raise ValueError("分页参数超出范围")
        with self.store.connection() as db:
            f = self.repo.overview(db,fid)
            if expected and f["kind"] not in expected:
                raise ValueError("不支持此文件类型的预览操作")
            key = (fid,f["sha256"],f["indexed_at"],f["parser_version"],f["file_path"],f["signature"],
                   f["kind"],offset,limit,page,sheet,refresh)
            cached = self.cache.get(key)
            if cached is not None and not refresh:
                cached.source = "cache"
                return cached
            result = PreviewPage(f, [], offset, limit,page_no=page,sheet_name=sheet or "")
            available = False
            compatible = f["parser_version"] in (None,readers.VERSION)
            if not refresh and (compatible or f["state"] in ("stale","missing")):
                if sheet is not None:
                    rec = db.execute("SELECT * FROM spreadsheet_sheets WHERE file_id=? AND sheet_name=?", (fid,sheet)).fetchone()
                    if rec:
                        result.columns,result.items = self.repo.rows(db,rec,offset,limit+1)
                        result.header_row = rec["header_row"]
                        available = True
                else:
                    result.items = self.repo.blocks(db,fid,offset,limit+1,page)
                    available = bool(result.items)
                    if not available and page is None:
                        available = bool(db.execute("SELECT 1 FROM document_chunks WHERE file_id=? LIMIT 1",(fid,)).fetchone())
                        available |= f["status"] == "indexed" and f["parser_version"] == readers.VERSION
                    if page and not available:
                        maximum = db.execute("SELECT max(page_no) FROM document_chunks WHERE file_id=?", (fid,)).fetchone()[0]
                        if maximum and page > maximum and f["parser_version"] == readers.VERSION:
                            raise ValueError("页码超出范围")
        if not available:
            if f["state"] == "missing":
                result.warnings.append("原文件不可用，索引中无此内容")
            elif f["state"] == "stale" and not refresh and f["indexed_at"]:
                result.warnings.append("源文件已变化，此位置缺少历史索引")
            else:
                result = self.router.read_source(f,offset,limit,page,sheet)
        if page is None:
            result.has_more = len(result.items) > limit
            result.items = result.items[:limit]
        if page and any(b["kind"] == "empty_page" for b in result.items):
            result.warnings.append("此页没有可提取文本，可能是扫描页")
        if sheet is not None and f["kind"] == "xlsx" and f["state"] == "ready":
            numbers = {row["number"] for row in result.items}
            if result.header_row:
                numbers.add(result.header_row)
            # Read the header separately so a deep page does not request earlier rows twice.
            width = min(64,max([len(result.columns), *(len(row["values"]) for row in result.items)]))
            try:
                path = Path(f["file_path"])
                header = result.header_row
                body = numbers - {header}
                result.cell_styles = read_styles(path,sheet,body,width)
                if header:
                    result.cell_styles.update(read_styles(path,sheet,{header},width))
                widths,heights,merges = sheet_layout(path,sheet,f["signature"])
                result.sheet_layout = (widths,{n:heights[n] for n in numbers if n in heights},
                    [m for m in merges if m[0]<=width and any(m[1]<=n<=m[3] for n in numbers)])
                stat = path.stat()
                if f["signature"] != (stat.st_mtime_ns,stat.st_size):
                    result.cell_styles.clear()
                    result.sheet_layout = ([],{},[])
                    result.warnings.append("源文件读取期间发生变化，已显示索引值")
            except (OSError, KeyError, ValueError, BadZipFile):
                result.warnings.append("暂时无法读取原表样式，已显示索引值")
        self.cache.put(key,result)
        return result

    def get_docx_blocks(self,file_id,offset=0,limit=100):
        return self._page(file_id,offset,limit,expected={"docx"})

    def get_document_page(self,file_id,page=1,page_size=100,*,refresh=False):
        f = self.get_file_overview(file_id)
        if f["kind"] in readers.PAGE_FORMATS:
            return self.get_paged_document(file_id,page,refresh=refresh)
        return self._page(file_id,(page-1)*page_size,page_size,refresh=refresh,expected={"docx"})

    def get_pdf_page(self,file_id,page_no,*,refresh=False):
        return self._page(file_id,page=page_no,refresh=refresh,expected={"pdf"})

    def get_paged_document(self,file_id,page_no,*,refresh=False):
        return self._page(file_id,page=page_no,refresh=refresh,expected=readers.PAGE_FORMATS)

    def get_docx_section(self,file_id,chunk_id=None,paragraph_no=None):
        if chunk_id is None and paragraph_no is None:
            return self.get_document_page(file_id)
        return self.locate_search_result(dict(file_id=file_id,locator=dict(chunk_id=chunk_id,paragraph_no=paragraph_no)))

    def get_sheet_preview(self,sheet_id=None,offset=0,limit=100,*,file_id=None,sheet_name=None,refresh=False):
        if sheet_id is not None:
            with self.store.connection() as db:
                sheet = one(db,"SELECT file_id,sheet_name FROM spreadsheet_sheets WHERE id=?", (sheet_id,))
                file_id,sheet_name = sheet["file_id"],sheet["sheet_name"]
        if file_id is None or sheet_name is None:
            raise ValueError("缺少工作表定位")
        return self._page(file_id,offset,limit,sheet=sheet_name,refresh=refresh,expected={"xlsx","csv"})

    def get_row_detail(self,row_id):
        with self.store.connection() as db:
            row = one(db,"SELECT r.*,s.file_id,s.sheet_name,s.headers_json FROM spreadsheet_rows r "
                      "JOIN spreadsheet_sheets s ON s.id=r.sheet_id WHERE r.id=?", (row_id,))
            row["cells"] = [dict(c) for c in db.execute("SELECT * FROM spreadsheet_cells WHERE row_id=? ORDER BY column_index",(row_id,))]
            row["values"] = json.loads(row["row_data_json"] or "[]")
            return row

    def find_docx(self, file_id, query, cursor=None, backwards=False):
        """Find the next literal occurrence, including inside indexed table cells."""
        if not query:
            raise ValueError("请输入查找内容")
        pattern = re.compile(re.escape(query), re.IGNORECASE)
        with self.store.connection() as db:
            if self.repo.overview(db, file_id)["kind"] != "docx":
                raise ValueError("请选择 Word 文档")
            order = "DESC" if backwards else "ASC"
            for anchor in ([cursor, None] if cursor is not None else [None]):
                sql = ("SELECT id,chunk_no,chunk_type,content,source_locator_json "
                       "FROM document_chunks WHERE file_id=?")
                args = [file_id]
                if anchor is not None:
                    sql += " AND chunk_no<=?" if backwards else " AND chunk_no>=?"
                    args.append(anchor[0])
                for row in db.execute(sql + " ORDER BY chunk_no " + order, args):
                    cells = None
                    if row["chunk_type"] == "table_row":
                        cells = json.loads(row["source_locator_json"] or "{}").get("columns")
                    values = cells if cells is not None else [row["content"]]
                    indices = reversed(range(len(values))) if backwards else range(len(values))
                    for col in indices:
                        candidate = None
                        for m in pattern.finditer(values[col]):
                            pos = (row["chunk_no"], col, m.start())
                            if anchor is not None and (pos >= anchor if backwards else pos <= anchor):
                                continue
                            candidate = (pos,m.end())
                            if not backwards:
                                break
                        if candidate:
                            page = self.get_docx_section(file_id,chunk_id=row["id"])
                            page.hit.update(find_cursor=candidate[0],find_end=candidate[1],
                                            wrapped=cursor is not None and anchor is None)
                            return page
        return None

    def locate_search_result(self,result,context=None):
        default_context = context is None
        context = 2 if default_context else context
        if not 0 <= context <= 100:
            raise ValueError("上下文超出范围")
        fid = result["file_id"]
        with self.store.connection() as db:
            f = self.repo.overview(db,fid)
            loc = self.resolver.resolve(db,f,result)
        if not loc or result.get("entity_type") == "file":
            return PreviewPage(self.get_file_overview(fid),[])
        offset = max(0,loc.get("offset",0)-context)
        if loc.get("sheet_name"):
            page = self.get_sheet_preview(file_id=fid,sheet_name=loc["sheet_name"],offset=offset,limit=2*context+1)
        elif f["kind"] in readers.PAGE_FORMATS:
            page = self.get_paged_document(fid,loc["page_no"])
        else:
            if default_context and loc.get("table_row"):
                offset = max(0,loc["offset"]-min(98,loc["table_row"]))
            page = self._page(fid,offset,100 if default_context else 2*context+1,expected={"docx"})
        page.hit = loc
        return page

    def invalidate_cache(self,file_id):
        self.cache.invalidate(file_id)

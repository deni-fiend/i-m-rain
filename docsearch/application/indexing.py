import hashlib
import json
import os
from contextlib import closing
from datetime import datetime, timezone
from pathlib import Path

import jieba
from openpyxl.utils import get_column_letter

from parsers import readers


def dump(value):
    return json.dumps(value, ensure_ascii=False)


def tokens(text):
    return " ".join(t.strip() for t in jieba.cut_for_search(text) if t.strip())


def signature(path):
    stat = path.stat()
    return stat.st_size, stat.st_mtime_ns


def add_hit(db, fid, kind, entity, title, text, loc):
    item = db.execute("INSERT INTO search_items(file_id,entity_type,entity_id,title,body,locator_json) "
                      "VALUES(?,?,?,?,?,?)", (fid, kind, entity, title, text, dump(loc))).lastrowid
    db.execute("INSERT INTO search_fts(rowid,title_tokens,body_tokens) VALUES(?,?,?)",
               (item, tokens(title), tokens(text)))


class FileService:
    def __init__(self, store):
        self.store = store

    def index(self, source, options=None):
        path = Path(source).resolve(strict=True)
        ext = path.suffix.lower().lstrip(".")
        if ext not in readers.FORMATS:
            raise ValueError("不支持此格式，请打开原文件")
        group = "document" if ext in ("docx", "pdf") else "spreadsheet"
        key = os.path.normcase(str(path))
        with self.store.connection(write=True) as db:
            size, mtime = signature(path)
            with path.open("rb") as stream:
                digest = hashlib.file_digest(stream, "sha256").hexdigest()
            db.execute("INSERT INTO files(file_name,file_path,path_key,file_ext,file_type) VALUES(?,?,?,?,?) "
                       "ON CONFLICT(path_key) DO NOTHING", (path.name, str(path), key, ext, group))
            fid = db.execute("SELECT id FROM files WHERE path_key=?", (key,)).fetchone()[0]
            saved = db.execute("SELECT value FROM app_settings WHERE key=?", (f"import:{fid}",)).fetchone()
            options = options if options is not None else (json.loads(saved[0]) if saved else {})
            db.execute("DELETE FROM search_fts WHERE rowid IN (SELECT id FROM search_items WHERE file_id=?)", (fid,))
            for table in ("search_items", "spreadsheet_sheets", "document_chunks"):
                db.execute(f"DELETE FROM {table} WHERE file_id=?", (fid,))
            add_hit(db, fid, "file", fid, path.name, "", {})
            if group == "document":
                blocks = readers.docx_blocks(path) if ext == "docx" else readers.pdf_blocks(path)
                with closing(blocks):
                    for no, (kind, text, loc) in enumerate(blocks, 1):
                        chunk = db.execute(
                            "INSERT INTO document_chunks(file_id,chunk_no,chunk_type,page_no,paragraph_no,"
                            "heading_path,content,source_locator_json) VALUES(?,?,?,?,?,?,?,?)",
                            (fid, no, kind, loc.get("page_no"), loc.get("paragraph_no"),
                             " / ".join(loc.get("heading_path", [])), text, dump(loc))).lastrowid
                        if text:
                            add_hit(db, fid, "document_chunk", chunk, path.name, text, loc)
            else:
                if ext == "csv":
                    options = readers.csv_options(path, options)
                self._tables(db, fid, path, options)
            if signature(path) != (size, mtime):
                raise ValueError("解析期间文件发生变化，请重试")
            db.execute("INSERT OR REPLACE INTO app_settings(key,value) VALUES(?,?)", (f"import:{fid}", dump(options)))
            db.execute("UPDATE files SET status='indexed',sha256=?,mtime_ns=?,file_size=?,parser_name=?,"
                       "parser_version=?,indexed_at=? WHERE id=?", (digest, mtime, size, ext, readers.VERSION,
                       datetime.now(timezone.utc).isoformat(), fid))
        return fid

    def _tables(self, db, fid, path, options):
        for order, name in enumerate(readers.sheet_names(path)):
            headers, rows = readers.table_content(path, name, options)
            with closing(rows):
                sheet = db.execute("INSERT INTO spreadsheet_sheets(file_id,sheet_name,sheet_order,header_row,headers_json)"
                                   " VALUES(?,?,?,?,?)", (fid, name, order, 1 if headers else None, dump(headers))).lastrowid
                last, width = int(bool(headers)), len(headers)
                for number, cells in rows:
                    last, width = number, max(width, len(cells))
                    values = [c["value"] for c in cells]
                    text = " ".join(c["value_text"] for c in cells)
                    row = db.execute("INSERT INTO spreadsheet_rows(sheet_id,row_number,row_data_json,row_text)"
                                     " VALUES(?,?,?,?)", (sheet, number, dump(values), text)).lastrowid
                    for c in cells:
                        if not c["value_text"]:
                            continue
                        i = c["column_index"]
                        label = headers[i-1] if i <= len(headers) else get_column_letter(i)
                        db.execute("INSERT INTO spreadsheet_cells(sheet_id,row_id,column_name,column_index,cell_address,"
                                   "value_type,value_text,formula_text,cached_value_text,value_number,value_date)"
                                   " VALUES(?,?,?,?,?,?,?,?,?,?,?)",
                                   (sheet, row, label, i, c["cell_address"], c["value_type"], c["value_text"],
                                    c["formula_text"], c["cached_value_text"],
                                    c["value"] if c["value_type"]=="n" else None,
                                    c["value_text"] if c["value_type"]=="d" else None))
                    add_hit(db, fid, "sheet_row", row, name, text, dict(sheet_name=name,row_number=number))
                db.execute("UPDATE spreadsheet_sheets SET max_row=?,max_column=? WHERE id=?", (last, width, sheet))

    def set_pinned(self, fid, pinned):
        with self.store.connection(write=True) as db:
            key = f"pin:{fid}"
            if pinned:
                db.execute("INSERT OR IGNORE INTO app_settings(key,value) "
                           "SELECT ?, '1' FROM files WHERE id=?", (key,fid))
            else:
                db.execute("DELETE FROM app_settings WHERE key=?", (key,))

    def remove_file(self, fid):
        with self.store.connection(write=True) as db:
            db.execute("DELETE FROM search_fts WHERE rowid IN "
                       "(SELECT id FROM search_items WHERE file_id=?)", (fid,))
            db.execute("DELETE FROM app_settings WHERE key IN (?,?)", (f"pin:{fid}",f"import:{fid}"))
            db.execute("DELETE FROM files WHERE id=?", (fid,))

    def relocate(self, fid, source):
        path = Path(source).resolve(strict=True)
        with self.store.connection(write=True) as db:
            old = db.execute("SELECT sha256,file_ext FROM files WHERE id=?", (fid,)).fetchone()
            if not old or old["file_ext"].lstrip(".") != path.suffix.lower()[1:]:
                raise ValueError("文件类型不匹配")
            with path.open("rb") as stream:
                if hashlib.file_digest(stream, "sha256").hexdigest() != old["sha256"]:
                    raise ValueError("文件内容与索引不同，请作为新文件导入")
            db.execute("UPDATE files SET file_name=?,file_path=?,path_key=?,mtime_ns=? WHERE id=?",
                       (path.name,str(path),os.path.normcase(str(path)),path.stat().st_mtime_ns,fid))
            hit = db.execute("SELECT id FROM search_items WHERE file_id=? AND entity_type='file'", (fid,)).fetchone()
            if hit:
                db.execute("UPDATE search_items SET title=? WHERE id=?", (path.name,hit[0]))
                db.execute("UPDATE search_fts SET title_tokens=? WHERE rowid=?", (tokens(path.name),hit[0]))


class SearchService:
    def __init__(self, store):
        self.store = store

    def search(self, query="", offset=0, limit=100):
        if not 1 <= limit <= 500 or offset < 0:
            raise ValueError("分页参数无效")
        with self.store.connection() as db:
            if query.strip():
                terms = tokens(query).split()
                match = " AND ".join('"' + term.replace('"','""') + '"' for term in terms)
                records = db.execute("SELECT s.*,f.file_name,p.key IS NOT NULL AS pinned FROM search_fts JOIN search_items s "
                    "ON s.id=search_fts.rowid JOIN files f ON s.file_id=f.id "
                    "LEFT JOIN app_settings p ON p.key='pin:'||f.id WHERE search_fts MATCH ? "
                    "ORDER BY pinned DESC,rank,s.id LIMIT ? OFFSET ?", (match,limit,offset))
            else:
                records = db.execute("SELECT id AS file_id,id AS entity_id,'file' AS entity_type,"
                    "file_name,'' AS body,'{}' AS locator_json,p.key IS NOT NULL AS pinned FROM files "
                    "LEFT JOIN app_settings p ON p.key='pin:'||files.id ORDER BY pinned DESC,id DESC LIMIT ? OFFSET ?", (limit,offset))
            return [dict(dict(r), locator=json.loads(r["locator_json"] or "{}")) for r in records]

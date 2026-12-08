import json
from pathlib import Path
from parsers.readers import FORMATS


def one(db, sql, args):
    row = db.execute(sql, args).fetchone()
    if row is None:
        raise LookupError("记录不存在或索引已更新，请重新选择")
    return dict(row)


class PreviewRepository:
    @staticmethod
    def overview(db, fid):
        f = one(db, "SELECT * FROM files WHERE id=?", (fid,))
        f["kind"] = f["file_ext"].lower().lstrip(".")
        try:
            st = Path(f["file_path"]).stat()
            f["signature"] = (st.st_mtime_ns, st.st_size)
            changed = f["indexed_at"] is not None and f["signature"] != (f["mtime_ns"],f["file_size"])
            f["state"] = "stale" if changed else "ready"
        except FileNotFoundError:
            f.update(state="missing", signature=None)
        if f["kind"] not in FORMATS:
            f["state"] = "unsupported"
        settings = db.execute("SELECT value FROM app_settings WHERE key=?", (f"import:{fid}",)).fetchone()
        f["options"] = json.loads(settings[0]) if settings else {}
        return f

    @staticmethod
    def sheets(db, fid):
        return [dict(r) for r in db.execute("SELECT * FROM spreadsheet_sheets WHERE file_id=? "
                                            "ORDER BY sheet_order,id", (fid,))]

    @staticmethod
    def blocks(db, fid, offset, limit, page_no=None):
        if page_no is None:
            rows = db.execute("SELECT * FROM document_chunks WHERE file_id=? ORDER BY chunk_no LIMIT ? OFFSET ?",
                              (fid, limit, offset))
        else:
            rows = db.execute("SELECT * FROM document_chunks WHERE file_id=? AND page_no=? ORDER BY chunk_no",
                              (fid,page_no))
        return [dict(id=r["id"], kind=r["chunk_type"], text=r["content"],
                     locator={"paragraph_no":r["paragraph_no"],"page_no":r["page_no"],
                              **json.loads(r["source_locator_json"] or "{}")}) for r in rows]

    @staticmethod
    def rows(db, sheet, offset, limit):
        headers = json.loads(sheet["headers_json"] or "[]")
        result = []
        for row in db.execute("SELECT * FROM spreadsheet_rows WHERE sheet_id=? ORDER BY row_number LIMIT ? OFFSET ?",
                              (sheet["id"],limit,offset)):
            values = json.loads(row["row_data_json"] or "[]")
            if isinstance(values,dict):
                values = [values.get(h,"") for h in (headers or values)]
            result.append(dict(id=row["id"],number=row["row_number"],values=values))
        return headers,result

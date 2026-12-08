import json
from database.preview_repository import one


class LocatorResolver:
    def resolve(self, db, f, result):
        fid = f["id"]
        entity = result.get("entity_type")
        eid = result.get("entity_id")
        loc = dict(result.get("locator", result))
        if entity == "file":
            return {}
        if entity == "document_chunk" or loc.get("chunk_id") or loc.get("paragraph_no"):
            if eid is not None or loc.get("chunk_id"):
                field, value = "id", eid if eid is not None else loc["chunk_id"]
            else:
                field, value = "paragraph_no", loc["paragraph_no"]
            row = one(db, f"SELECT * FROM document_chunks WHERE file_id=? AND {field}=? ORDER BY chunk_no", (fid,value))
            offset = db.execute("SELECT count(*) FROM document_chunks WHERE file_id=? AND chunk_no<?",
                                (fid,row["chunk_no"])).fetchone()[0]
            source = json.loads(row["source_locator_json"] or "{}")
            return {**source, **loc, "chunk_id":row["id"], "offset":offset, "page_no":row["page_no"]}
        if entity in ("sheet_row","cell") or loc.get("row_number"):
            if entity == "cell" and eid is not None:
                cell = one(db,"SELECT row_id,cell_address FROM spreadsheet_cells WHERE id=?", (eid,))
                loc["cell_address"] = cell["cell_address"]
                eid = cell["row_id"]
            sql = ("SELECT r.id,r.row_number,r.sheet_id,s.sheet_name FROM spreadsheet_rows r JOIN spreadsheet_sheets s "
                   "ON s.id=r.sheet_id WHERE s.file_id=? AND ")
            if eid is not None:
                row = one(db,sql+"r.id=?", (fid,eid))
            else:
                row = one(db,sql+"s.sheet_name=? AND r.row_number=?", (fid,loc["sheet_name"],loc["row_number"]))
            offset = db.execute("SELECT count(*) FROM spreadsheet_rows WHERE sheet_id=? AND row_number<?",
                                (row["sheet_id"],row["row_number"])).fetchone()[0]
            return dict(loc, **{**row,"offset":offset})
        return loc

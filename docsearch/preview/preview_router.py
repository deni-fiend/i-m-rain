from contextlib import closing
from itertools import islice
from pathlib import Path
from parsers import readers
from preview.models import PreviewPage


class PreviewRouter:
    @staticmethod
    def options(f):
        path = Path(f["file_path"])
        return readers.csv_options(path, f["options"]) if f["kind"] == "csv" else f["options"]

    def read_source(self, f, offset, limit, page, sheet):
        path = Path(f["file_path"])
        result = PreviewPage(f, [], offset, limit, source="parser", sheet_name=sheet or "", page_no=page)
        if sheet is not None:
            result.columns, rows = readers.table_content(path,sheet,self.options(f))
            with closing(rows):
                for n, cells in islice(rows,offset,offset+limit+1):
                    result.items.append(dict(number=n,values=[c["value"] for c in cells],cells=cells))
        else:
            blocks = readers.pdf_blocks(path,page) if f["kind"] == "pdf" else readers.docx_blocks(path)
            with closing(blocks):
                for kind,text,loc in (blocks if page else islice(blocks,offset,offset+limit+1)):
                    result.items.append(dict(kind=kind,text=text,locator=loc))
        return result

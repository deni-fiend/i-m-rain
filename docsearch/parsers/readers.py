"""Shared read-only readers for indexing and bounded source previews."""
import csv
import codecs
import re
from contextlib import closing
from zipfile import ZipFile

import pymupdf
from charset_normalizer import from_bytes
from docx import Document
from docx.table import Table
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from parsers.slides import SLIDE_FORMATS, slide_blocks


PAGE_FORMATS = {"pdf"} | SLIDE_FORMATS
FORMATS = {"docx", "xlsx", "csv"} | PAGE_FORMATS
VERSION = "1.1"


def check_container(path):
    with ZipFile(path) as archive:
        members = archive.infolist()
        if (len(members) > 20000 or sum(m.file_size for m in members) > 512 * 1024**2
                or any(m.file_size > 1024**2 and m.file_size > 1000 * max(1, m.compress_size)
                       for m in members)):
            raise ValueError("文档超出轻量预览的解压限制，请打开原文件")


def docx_blocks(path):
    check_container(path)
    doc = Document(path)
    paragraph = table = 0
    headings = {}
    for element in doc.iter_inner_content():
        if isinstance(element, Table):
            table += 1
            for r, row in enumerate(element.rows, 1):
                values = [cell.text for cell in row.cells]
                yield "table_row", " │ ".join(values), dict(table_no=table, table_row=r,
                    columns=values, heading_path=list(headings.values()))
        else:
            paragraph += 1
            text = element.text
            level = re.fullmatch(r"Heading (\d+)", element.style.name or "")
            if level:
                depth = int(level[1])
                headings = {k: v for k, v in headings.items() if k < depth}
                headings[depth] = text
            yield "heading" if level else "paragraph", text, dict(
                paragraph_no=paragraph, heading_path=list(headings.values()),
                level=int(level[1]) if level else None)


def pdf_blocks(path, page_no=None):
    with pymupdf.open(path) as doc:
        if doc.needs_pass:
            raise ValueError("PDF 需要密码，请打开原文件")
        if page_no is not None and not 1 <= page_no <= len(doc):
            raise ValueError("页码超出范围")
        pages = range(len(doc)) if page_no is None else [page_no - 1]
        for index in pages:
            blocks = [b for b in doc[index].get_text("blocks", sort=True) if b[6] == 0 and b[4].strip()]
            if not blocks:
                yield "empty_page", "", {"page_no": index + 1}
            for block in blocks:
                yield "text", block[4], dict(page_no=index + 1, block_no=block[5], bbox=list(block[:4]))


def document_blocks(path, page_no=None):
    kind = path.suffix.lower().lstrip(".")
    if kind in SLIDE_FORMATS:
        return slide_blocks(path, check_container, page_no)
    if kind == "pdf":
        return pdf_blocks(path, page_no)
    return docx_blocks(path)


def csv_options(path, overrides=None):
    with open(path, "rb") as stream:
        sample = stream.read(65536)
    options = overrides or {}
    encoding = options.get("encoding")
    if not encoding:
        try:
            codecs.getincrementaldecoder("utf-8-sig")().decode(sample, final=False)
            encoding = "utf-8-sig"
        except UnicodeDecodeError:
            best = from_bytes(sample).best()
            if best is None:
                raise ValueError("无法识别 CSV 编码，请指定编码")
            encoding = best.encoding
    text = sample.decode(encoding, errors="replace")
    try:
        delimiter = csv.Sniffer().sniff(text, delimiters=",;\t|").delimiter
    except csv.Error:
        delimiter = ","
    try:
        header = csv.Sniffer().has_header(text)
    except csv.Error:
        header = False
    return dict(encoding=encoding, delimiter=options.get("delimiter", delimiter),
                header=options.get("header", header))


def sheet_names(path):
    if path.suffix.lower() == ".csv":
        return ["CSV"]
    check_container(path)
    with closing(load_workbook(path, read_only=True, keep_links=False)) as book:
        return [sheet.title for sheet in book.worksheets]


def sheet_rows(path, name, options):
    """Yield original 1-based row, cells. CSV uses the first physical line of a record."""
    if path.suffix.lower() == ".csv":
        if name != "CSV":
            raise ValueError("数据集不存在")
        with path.open(encoding=options["encoding"], newline="") as stream:
            reader = csv.reader(stream, delimiter=options["delimiter"])
            start = 1
            for values in reader:
                yield start, [cell_data(start, i, v, "s") for i, v in enumerate(values, 1)]
                start = reader.line_num + 1
        return
    check_container(path)
    with closing(load_workbook(path, read_only=True, keep_links=False)) as formulas, closing(
        load_workbook(path, read_only=True, data_only=True, keep_links=False)
    ) as values:
        for r, (row, caches) in enumerate(zip(formulas[name].rows, values[name].rows), 1):
            yield r, [cell_data(r, i, c.value, c.data_type, cached.value)
                      for i, (c, cached) in enumerate(zip(row, caches), 1)]


def cell_data(row, col, value, kind, cached=None):
    original = value if isinstance(value,(int,float,bool,str,type(None))) else str(value)
    return dict(column_index=col, cell_address=f"{get_column_letter(col)}{row}", value=original,
                value_text="" if value is None else str(value), value_type=kind,
                formula_text=str(value) if kind == "f" else None,
                cached_value_text=str(cached) if kind == "f" and cached is not None else None)


def table_content(path, name, options):
    """Return header and an open iterator; caller closes it after bounded reads."""
    rows = sheet_rows(path, name, options)
    header = next(rows, None) if options.get("header", True) else None
    return ([c["value_text"] for c in header[1]] if header else []), rows

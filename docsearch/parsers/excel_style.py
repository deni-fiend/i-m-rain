"""Extract the visible cells' formatting without opening a writable workbook."""
from contextlib import closing
from functools import lru_cache
from xml.etree import ElementTree as ET
from zipfile import ZipFile
import colorsys
import re

from openpyxl import load_workbook
from openpyxl.styles.colors import COLOR_INDEX
from openpyxl.utils.cell import range_boundaries

from parsers.readers import check_container


def palette(book):
    if not book.loaded_theme:
        return []
    ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
    scheme = ET.fromstring(book.loaded_theme).find(".//a:clrScheme", ns)
    if scheme is None:
        return []
    result = []
    for key in ("lt1", "dk1", "lt2", "dk2", *(f"accent{i}" for i in range(1,7)), "hlink", "folHlink"):
        holder = scheme.find(f"a:{key}", ns)
        entry = next(iter(holder), None) if holder is not None else None
        result.append((entry.get("lastClr") or entry.get("val")) if entry is not None else None)
    return result


def color(value, theme):
    if value is None:
        return None
    if value.type == "rgb":
        code = value.rgb
    elif value.type == "theme" and 0 <= value.theme < len(theme):
        code = theme[value.theme]
    elif value.type == "indexed" and 0 <= value.indexed < len(COLOR_INDEX):
        code = COLOR_INDEX[value.indexed]
    else:
        return None
    if not code or not re.fullmatch(r"(?:[0-9a-fA-F]{2})?[0-9a-fA-F]{6}", code):
        return None
    rgb = code[-6:]
    if value.tint:
        channels = [int(rgb[i:i+2],16)/255 for i in (0,2,4)]
        h,l,s = colorsys.rgb_to_hls(*channels)
        l = l*(1+value.tint) if value.tint<0 else l+(1-l)*value.tint
        rgb = "".join(f"{round(c*255):02x}" for c in colorsys.hls_to_rgb(h,l,s))
    return "#"+rgb


def read_styles(path, sheet, numbers, max_columns):
    if not numbers or not max_columns:
        return {}
    check_container(path)
    result = {}
    with closing(load_workbook(path,read_only=True,keep_links=False)) as book:
        theme = palette(book)
        rows = book[sheet].iter_rows(min_row=min(numbers),max_row=max(numbers),max_col=max_columns)
        styles = {}
        for number,cells in enumerate(rows,min(numbers)):
            if number not in numbers:
                continue
            for col,cell in enumerate(cells,1):
                if not getattr(cell,"has_style",False):
                    continue
                style_id = cell._style_id
                if style_id not in styles:
                    font, fill, align = cell.font, cell.fill, cell.alignment
                    borders = {}
                    for name in ("top","right","bottom","left"):
                        edge = getattr(cell.border,name)
                        if edge and edge.style:
                            borders[name] = (color(edge.color,theme) or "#263f52",edge.style)
                    styles[style_id] = dict(
                        foreground=color(font.color,theme), family=font.name, size=font.sz,
                        bold=font.b, italic=font.i, underline=bool(font.u),
                        background=color(fill.fgColor,theme) if fill.patternType=="solid" else None,
                        align=align.horizontal, vertical=align.vertical, wrap=align.wrap_text,
                        borders=borders, number_format=cell.number_format,
                    )
                result[number,col] = styles[style_id]
    return result


@lru_cache(maxsize=24)
def sheet_layout(path, sheet, signature):
    """Stream the worksheet XML once per saved file version."""
    check_container(path)
    with closing(load_workbook(path,read_only=True,keep_links=False)) as book:
        member = book[sheet]._worksheet_path
    columns, rows, merges = [], {}, []
    with ZipFile(path) as archive, archive.open(member) as xml:
        stack = []
        for event, node in ET.iterparse(xml, events=("start","end")):
            if event == "start":
                stack.append(node)
                continue
            tag = node.tag.rsplit("}",1)[-1]
            if tag == "col" and node.get("width"):
                columns.append((int(node.get("min")),int(node.get("max")),float(node.get("width"))))
            elif tag == "row" and node.get("ht") and node.get("r"):
                rows[int(node.get("r"))] = float(node.get("ht"))
            elif tag == "mergeCell" and node.get("ref"):
                merges.append(range_boundaries(node.get("ref")))
            stack.pop()
            if stack:
                stack[-1].remove(node)
    return columns,rows,merges

from dataclasses import dataclass, field
from typing import TypedDict


class PreviewLocator(TypedDict, total=False):
    file_id: int
    page_no: int
    paragraph_no: int
    chunk_id: int
    block_no: int
    table_no: int
    table_row: int
    sheet_name: str
    row_number: int
    cell_address: str
    cell_addresses: list[str]


class PreviewBlock(TypedDict):
    kind: str
    text: str
    locator: PreviewLocator


class PreviewRow(TypedDict):
    number: int
    values: list


@dataclass
class PreviewPage:
    file: dict
    items: list[PreviewBlock | PreviewRow]
    offset: int = 0
    limit: int = 100
    has_more: bool = False
    source: str = "database"
    columns: list[str] = field(default_factory=list)
    sheet_name: str = ""
    cell_styles: dict = field(default_factory=dict)
    sheet_layout: tuple = field(default_factory=lambda:([],{},[]))
    header_row: int | None = None
    page_no: int | None = None
    hit: PreviewLocator = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)

"""Read slides without running their embedded content."""
import os
from pathlib import Path
import subprocess
from tempfile import TemporaryDirectory
from threading import Lock

from pptx import Presentation


SLIDE_FORMATS = {"ppt", "pptx"}
conversion_lock = Lock()
CONVERTER = """
$ErrorActionPreference = 'Stop'
$app = New-Object -ComObject PowerPoint.Application
$security = $app.AutomationSecurity
$deck = $null
try {
    $app.AutomationSecurity = 3
    $deck = $app.Presentations.Open($env:DOCSEARCH_PPT_INPUT, -1, 0, 0)
    $app.AutomationSecurity = $security
    $deck.SaveAs($env:DOCSEARCH_PPT_OUTPUT, 24, 0)
} finally {
    $app.AutomationSecurity = $security
    if ($null -ne $deck) { $deck.Close() }
}
"""


def _convert_ppt(source, destination):
    powershell = Path(os.environ.get("SystemRoot", r"C:\Windows")) / (
        "System32/WindowsPowerShell/v1.0/powershell.exe"
    )
    env = dict(os.environ, DOCSEARCH_PPT_INPUT=str(source.resolve()),
               DOCSEARCH_PPT_OUTPUT=str(destination))
    try:
        with conversion_lock:
            subprocess.run([str(powershell), "-NoProfile", "-NonInteractive", "-Command", CONVERTER],
                           env=env, timeout=75, check=True, capture_output=True,
                           creationflags=subprocess.CREATE_NO_WINDOW)
    except (OSError, subprocess.SubprocessError) as exc:
        raise ValueError("无法读取旧版 PPT。请确认已安装 PowerPoint，或另存为 PPTX 后导入。") from exc


def _load(path, check_container):
    if path.suffix.lower() == ".ppt":
        with TemporaryDirectory(prefix="docsearch-ppt-") as folder:
            converted = Path(folder) / "slides.pptx"
            _convert_ppt(path, converted)
            check_container(converted)
            return Presentation(converted)
    check_container(path)
    return Presentation(path)


def _shape_text(shapes):
    for shape in shapes:
        if shape.has_text_frame:
            yield shape.text
        elif shape.has_table:
            for row in shape.table.rows:
                yield " │ ".join(cell.text for cell in row.cells if not cell.is_spanned)
        elif hasattr(shape, "shapes"):
            yield from _shape_text(shape.shapes)


def slide_blocks(path, check_container, page_no=None):
    deck = _load(path, check_container)
    if page_no is not None and not 1 <= page_no <= len(deck.slides):
        raise ValueError("幻灯片页码超出范围")
    indices = (page_no - 1,) if page_no else range(len(deck.slides))
    for index in indices:
        slide = deck.slides[index]
        title = slide.shapes.title
        text = "\n\n".join(part for part in _shape_text(slide.shapes) if part.strip())
        yield "slide", text, {"page_no": index+1, "title": title.text if title else "",
                              "total_pages": len(deck.slides)}

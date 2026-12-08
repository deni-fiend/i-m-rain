# DocSearch

Windows 桌面版可直接运行 `dist\DocSearch.exe`。EXE 和 PyCharm 启动方式共用默认索引库。重新打包时，在项目虚拟环境安装 PyInstaller 后执行 `python -m PyInstaller DocSearch.spec`。

Windows 本地 DOCX、PDF、XLSX、CSV、PPT 和 PPTX 搜索与只读预览。用 PyCharm 打开本目录，使用项目下的 `.venv\Scripts\python.exe` 运行 `main.py`。本机环境为 Python 3.13。重建环境时执行以下命令。

```powershell
py -3.13 -m venv .venv
.\.venv\Scripts\python -m pip install -r requirements.txt
.\.venv\Scripts\python main.py
.\.venv\Scripts\python -m pytest -q
```

点击「导入文件」，选择文件后等待索引完成。输入关键词并回车，选中结果查看命中位置。清空查询或点击「所有文件」可浏览文件。Word 目录跳转到标题，PDF 按原始页码翻页，表格每批显示 100 行。跳转框分别接受段落序号、页码或原始行号。网格最多展示前 64 列，选择行可查看完整字段。复杂排版可用「打开原文件」查看。

Word 表格按已索引的单元格显示边框和列。选中文档后按 Ctrl+F，可在整份已索引的正文、标题和表格中查找文字。Enter 跳到下一处，Shift+Enter 跳到上一处，到达文档边界后循环查找。右键可复制选中文本或当前预览的文本。表格上右键可复制单元格或整行。

演示文稿预览按幻灯片显示可提取的标题、正文和表格文字，全文检索可跳到命中的幻灯片。旧版 PPT 需要本机安装 Microsoft PowerPoint，后台将文件只读转换到临时目录。需要查看图片、动画和精确排版时，点击「打开原文件」。

XLSX 源文件可用且与索引一致时，预览显示静态字体、颜色、填充、边框、对齐、行高列宽、可见范围内的合并单元格及常用数字格式。条件格式、图表、复杂自定义数字格式和打印布局需要在 Excel 中查看。

索引默认保存在 `%LOCALAPPDATA%\DocSearch\database\docsearch.db`。运行参数 `--db 路径` 可指定其他索引库。文件变更后可查看历史索引并手动重新索引。重新定位会核对 SHA256。

数据库沿用设计文档第 6.3 节的版本 1 结构。PDF 空页保存占位块，DOCX 表格行保存表序、行序和按列排列的内容。行 JSON 使用按列顺序的数组，读取也兼容旧版对象。CSV 选项按文件保存在 app_settings，多行记录定位到第一条物理行。XLSX 默认首行为表头，CSV 默认探测；FileService.index 的 options 参数可指定 header、CSV encoding 和 delimiter。

检索入口提供中文分词全文搜索和文件列表。此项目实现 M5-A、M5-B 所需的导入与检索链路，后续里程碑中的分类、模糊查询和 OCR 尚未实施。

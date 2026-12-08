# DocSearch v1.2

DocSearch 是 Windows 上的轻量级本地文档检索工具，支持 DOCX、PDF、XLSX、CSV、PPT 和 PPTX 的全文搜索与只读预览。

## v1.2 更新

- **PPT 和 PPTX**支持按幻灯片预览标题、正文和表格文字，全文搜索可以跳到命中的幻灯片。PPTX 可直接导入，旧版 PPT 依赖本机的 Microsoft PowerPoint。
- **预览右键复制**支持复制选中文本或当前预览文本。Word、Excel 和 CSV 表格支持复制单元格或整行。
- **XLSX 样式预览**在源文件可用且与索引一致时显示字体、填充、边框、对齐、行高、列宽、预览范围内的合并单元格和常用数字格式。
- **Frutiger Aero 界面**使用浅蓝与草绿渐变、玻璃高光和气泡，并重新布局搜索栏和文件库。[Frutiger Aero 风格参考](https://cari.institute/aesthetics/frutiger-aero)

## 启动

打包后的 Windows 程序位于 `dist\DocSearch.exe`。如果从源码运行，在 PyCharm 中打开本目录，使用 Python 3.13 创建项目虚拟环境，再运行 `main.py`。

```powershell
py -3.13 -m venv .venv
.\.venv\Scripts\python -m pip install -r requirements.txt
.\.venv\Scripts\python main.py
```

## 使用

点击「导入文件」，等待索引完成。输入关键词并回车，选中结果即可跳到命中位置。点击「所有文件」回到文件库。右键单击文件可固定到顶部、取消固定或从文件库删除。删除会移除文件的索引，磁盘原文件保留。

Word 可用目录跳到标题，按 Ctrl+F 查找当前文档中的正文、标题和表格内容。Enter 和 Shift+Enter 分别跳到下一处和上一处。PDF 按原始页码翻页，演示文稿按幻灯片翻页。XLSX 和 CSV 默认每批显示 100 行，网格最多展示前 64 列，选中一行可查看完整字段。

演示文稿图片、动画和精确排版，以及 Excel 的条件格式、图表和复杂排版，可通过「打开原文件」查看。

## 本地索引

EXE 和源码启动共用 `%LOCALAPPDATA%\DocSearch\database\docsearch.db`，升级到 v1.2 可以继续使用原索引。运行参数 `--db 路径` 可指定其他索引库。源文件变更后可查看历史索引并手动重新索引。重新定位会核对 SHA256。

PDF 空页保存占位块，DOCX 表格行保存表序、行序和按列排列的内容。行 JSON 使用按列顺序的数组，读取也兼容旧版对象。CSV 导入选项按文件保存在 `app_settings`，多行记录定位到第一条物理行。XLSX 默认首行为表头，CSV 默认自动识别表头。`FileService.index` 的 `options` 参数可指定表头、CSV 编码和分隔符。

## 测试和打包

```powershell
.\.venv\Scripts\python -m pytest -q
.\.venv\Scripts\python -m pip install PyInstaller
.\.venv\Scripts\python -m PyInstaller --noconfirm DocSearch.spec
```

构建产物 `dist\DocSearch.exe` 由 Git 忽略，可作为 GitHub Release 的附件发布。

# Word (.docx) 工具

from __future__ import annotations

import re
from pathlib import Path

from docx import Document

from offibot.tools.base import resolve_existing, resolve_output, tool

# 行内格式:**加粗** / *斜体*
_INLINE_RE = re.compile(r"\*\*(.+?)\*\*|\*(.+?)\*")
_HEADING_RE = re.compile(r"^(#{1,6})\s+(.+)$")
_LIST_RE = re.compile(r"^(\s*)([-*+]|\d+[.)])\s+(.+)$")
_HR_RE = re.compile(r"^(?:-{3,}|\*{3,}|_{3,})$")
_CELL_SEP_RE = re.compile(r"^:?-{3,}:?$")


def _add_inline(para, text: str) -> None:
    # 写入带行内格式的文本,未匹配部分原样写入
    pos = 0
    for m in _INLINE_RE.finditer(text):
        if m.start() > pos:
            para.add_run(text[pos : m.start()])
        bold = m.group(1) is not None
        run = para.add_run(m.group(1) if bold else m.group(2))
        run.bold = bold
        run.italic = not bold
        pos = m.end()
    if pos < len(text):
        para.add_run(text[pos:])


def _plain(text: str) -> str:
    # 去掉行内标记(标题/表格单元格不需要局部加粗)
    return _INLINE_RE.sub(lambda m: m.group(1) or m.group(2), text)


def _split_row(line: str) -> list[str]:
    # 表格行按 | 切分成单元格
    return [c.strip() for c in line.strip().strip("|").split("|")]


def _add_markdown(doc: Document, text: str) -> int:
    # 把 markdown 文本按块写入文档,返回写入的块数
    blocks = 0
    lines = text.splitlines()
    i = 0
    while i < len(lines):
        stripped = lines[i].strip()
        if not stripped:
            i += 1
            continue
        m = _HEADING_RE.match(stripped)
        if m:
            doc.add_heading(_plain(m.group(2)), level=len(m.group(1)))
            blocks += 1
            i += 1
            continue
        if _HR_RE.match(stripped):
            i += 1
            continue
        if stripped.startswith("|"):
            start = i
            while i < len(lines) and lines[i].strip().startswith("|"):
                i += 1
            has_sep, rows = False, []
            for ln in lines[start:i]:
                cells = _split_row(ln)
                if cells and all(_CELL_SEP_RE.match(c) for c in cells):
                    has_sep = True
                    continue
                rows.append(cells)
            if rows:
                ncols = max(len(r) for r in rows)
                table = doc.add_table(rows=len(rows), cols=ncols)
                table.style = "Table Grid"
                for r, row in enumerate(rows):
                    for c in range(ncols):
                        table.cell(r, c).text = _plain(row[c]) if c < len(row) else ""
                        if has_sep and r == 0:
                            for run in table.cell(r, c).paragraphs[0].runs:
                                run.bold = True
                blocks += 1
            continue
        m = _LIST_RE.match(lines[i])
        if m:
            indent, marker, content = m.groups()
            level = min(len(indent) // 2 + 1, 3)
            style = "List Number" if marker[0].isdigit() else "List Bullet"
            p = doc.add_paragraph(style=style if level == 1 else f"{style} {level}")
            _add_inline(p, content)
            blocks += 1
            i += 1
            continue
        if stripped.startswith(">"):
            p = doc.add_paragraph(style="Quote")
            _add_inline(p, stripped.lstrip(">").lstrip())
            blocks += 1
            i += 1
            continue
        _add_inline(doc.add_paragraph(), stripped)
        blocks += 1
        i += 1
    return blocks


@tool
def docx_read(path: str, max_chars: int = 8000) -> str:
    """读取 Word 文档的全部文本内容(含段落和表格)。

    Args:
        path: 文档路径
        max_chars: 返回文本的最大字符数
    """
    path = resolve_existing(path)
    doc = Document(path)
    parts: list[str] = []
    for para in doc.paragraphs:
        if para.text.strip():
            style = f" [{para.style.name}]" if para.style.name != "Normal" else ""
            parts.append(f"{para.text}{style}")
    for table in doc.tables:
        for row in table.rows:
            parts.append(" | ".join(cell.text.strip() for cell in row.cells))
    text = "\n".join(parts) or "(空文档)"
    return text[:max_chars]


@tool
def docx_create(path: str, title: str = "", paragraphs: list[str] | None = None) -> str:
    """创建新的 Word 文档。段落支持 Markdown 语法:# ~ ###### 标题、- 或 1. 列表、**加粗**、*斜体*、| a | b | 表格、> 引用。

    Args:
        path: 输出文档路径(.docx)
        title: 文档主标题,可为空
        paragraphs: 正文段落列表,按顺序写入;每段可含上述 Markdown 语法
    """
    path = resolve_output(path)
    doc = Document()
    if title:
        doc.add_heading(title, level=0)
    # 拼成一个整体再解析:模型可能把表格各行拆成多个列表项传进来
    _add_markdown(doc, "\n".join(paragraphs or []))
    doc.save(path)
    return f"已创建 {Path(path).resolve()}"


@tool
def docx_append(path: str, text: str, style: str = "") -> str:
    """向已有 Word 文档追加内容。支持与 docx_create 相同的 Markdown 语法,多行文本会解析成多个块。

    Args:
        path: 文档路径
        text: 要追加的内容,可多行,可含 Markdown 语法
        style: 指定时整段用该样式写入(如 Heading 1、List Bullet),不再解析 Markdown
    """
    path = resolve_existing(path)
    doc = Document(path)
    if style:
        para = doc.add_paragraph(text)
        para.style = style
        n = 1
    else:
        n = _add_markdown(doc, text)
    doc.save(path)
    return f"已向 {path} 追加 {n} 个块"

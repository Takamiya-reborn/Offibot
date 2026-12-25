# Word (.docx) 工具

from __future__ import annotations

import re
from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from offibot.core.config import workspace_root
from offibot.tools.base import resolve_existing, resolve_output, tool

# 行内格式:**加粗** / *斜体*
_INLINE_RE = re.compile(r"\*\*(.+?)\*\*|\*(.+?)\*")
_HEADING_RE = re.compile(r"^(#{1,6})\s+(.+)$")
_LIST_RE = re.compile(r"^(\s*)([-*+]|\d+[.)])\s+(.+)$")
_HR_RE = re.compile(r"^(?:-{3,}|\*{3,}|_{3,})$")
_CELL_SEP_RE = re.compile(r"^:?-{3,}:?$")
# 表格属性行,紧跟表格之后: {: border=none widths=3,1,2 valign=center cell_margin=0.05}
_TABLE_ATTR_RE = re.compile(r"^\{:\s*(.+?)\s*\}$")
# mc:AlternateContent 的 fallback 分支标签(老版 VML 兼容副本),python-docx nsmap 不一定带 mc,直接用 URI
_MC_FALLBACK = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback"
_TWIPS_PER_CM = 567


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


def _strip_numpr(para) -> None:
    # 标题段落不允许带列表编号(双重属性会让"教育背景"这类标题既变蓝又出现方块序号)
    ppr = para._p.pPr
    if ppr is not None:
        numpr = ppr.find(qn("w:numPr"))
        if numpr is not None:
            ppr.remove(numpr)


def _table_attrs(table, attrs: dict[str, str], doc: Document) -> None:
    # 应用表格属性行: border / widths / valign / cell_margin
    if attrs.get("border", "").lower() == "none":
        try:
            table.style = doc.styles["Normal Table"]  # 无边框内置样式
        except KeyError:
            pass
    widths = attrs.get("widths")
    if widths:
        try:
            ratios = [float(w) for w in widths.split(",")]
        except ValueError:
            ratios = []
        if ratios and all(r > 0 for r in ratios):
            sec = doc.sections[-1]
            usable = (sec.page_width - sec.left_margin - sec.right_margin) / Cm(1)
            table.autofit = False
            total = sum(ratios)
            for c, r in enumerate(ratios):
                for row in table.rows:
                    if c < len(row.cells):
                        row.cells[c].width = Cm(usable * r / total)
    valign = attrs.get("valign", "").lower()
    if valign in ("center", "top", "bottom"):
        amap = {"center": WD_ALIGN_VERTICAL.CENTER, "top": WD_ALIGN_VERTICAL.TOP, "bottom": WD_ALIGN_VERTICAL.BOTTOM}
        for row in table.rows:
            for cell in row.cells:
                cell.vertical_alignment = amap[valign]
    margin = attrs.get("cell_margin")
    if margin:
        try:
            twips = str(int(float(margin) * _TWIPS_PER_CM))
        except ValueError:
            twips = ""
        if twips:
            mar = OxmlElement("w:tblCellMar")
            for side in ("top", "left", "bottom", "right"):
                el = OxmlElement(f"w:{side}")
                el.set(qn("w:w"), twips)
                el.set(qn("w:type"), "dxa")
                mar.append(el)
            table._tbl.tblPr.append(mar)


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
            para = doc.add_heading(_plain(m.group(2)), level=len(m.group(1)))
            _strip_numpr(para)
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
                # 紧随其后的 {: ...} 属性行也一并消费
                attrs = {}
                if i < len(lines):
                    am = _TABLE_ATTR_RE.match(lines[i].strip())
                    if am:
                        for kv in am.group(1).split():
                            k, _, v = kv.partition("=")
                            attrs[k] = v
                        i += 1
                if attrs:
                    _table_attrs(table, attrs, doc)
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


def _apply_style_spec(doc: Document, spec: dict) -> None:
    # style_spec 样式入口:在写入任何内容前调整内置样式,后续段落全部继承
    normal = spec.get("normal") or {}
    if normal:
        st = doc.styles["Normal"]
        f = st.font
        if "font" in normal:
            f.name = str(normal["font"])
        if "eastAsia" in normal:
            rfonts = st.element.get_or_add_rPr().get_or_add_rFonts()
            rfonts.set(qn("w:eastAsia"), str(normal["eastAsia"]))
        if "size" in normal:
            f.size = Pt(float(normal["size"]))
        if "color" in normal:
            f.color.rgb = RGBColor.from_string(str(normal["color"]).lstrip("#"))
        pf = st.paragraph_format
        if "line_spacing" in normal:
            pf.line_spacing = float(normal["line_spacing"])
        if "space_before" in normal:
            pf.space_before = Pt(float(normal["space_before"]))
        if "space_after" in normal:
            pf.space_after = Pt(float(normal["space_after"]))
        # eastAsia 字体同步到标题系样式,避免标题回退到默认字体
        if "eastAsia" in normal:
            for name in ("Title", "Heading 1", "Heading 2", "Heading 3", "Heading 4"):
                try:
                    rfonts = doc.styles[name].element.get_or_add_rPr().get_or_add_rFonts()
                    rfonts.set(qn("w:eastAsia"), str(normal["eastAsia"]))
                except KeyError:
                    pass
    title = spec.get("title") or {}
    if title:
        st = doc.styles["Title"]
        if "size" in title:
            st.font.size = Pt(float(title["size"]))
        if "color" in title:
            st.font.color.rgb = RGBColor.from_string(str(title["color"]).lstrip("#"))
        if title.get("border") is False:
            # 去掉 Title 自带的蓝色下框线
            ppr = st.element.find(qn("w:pPr"))
            if ppr is not None:
                pbdr = ppr.find(qn("w:pBdr"))
                if pbdr is not None:
                    ppr.remove(pbdr)
    page = spec.get("page") or {}
    margins = page.get("margins") or {}
    if margins:
        for sec in doc.sections:
            for key in ("top", "bottom", "left", "right"):
                if key in margins:
                    setattr(sec, f"{key}_margin", Cm(float(margins[key])))


@tool
def docx_read(path: str, max_chars: int = 8000, outline: bool = False) -> str:
    """读取 Word 文档的文本内容。普通段落原样返回,表格行加 [表格] 前缀,文本框加 [文本框] 前缀;老式兼容副本(mc:Fallback)自动跳过,重复段落会标注。

    Args:
        path: 文档路径
        max_chars: 返回文本的最大字符数
        outline: 为 true 时只返回标题树(标题样式段落,按层级缩进),适合先看文档结构
    """
    orig = path
    path = resolve_existing(path)
    if not Path(path).is_file():
        # 附件常见误区:客户端附件不会自动进入工作区,把找过的位置列出来帮模型纠正
        tried = "\n".join(f"- {Path(p)}" for p in _candidate_paths(orig))
        return (
            f"文件不存在: {path}\n已尝试以下位置:\n{tried}\n"
            "提示: 客户端发送/粘贴的附件不会自动进入工作区,请让用户提供文件的实际存放路径,"
            "先用 import_file 把原文件导入工作区再读取;"
            f"或用 get_workspace_path 查看工作区根目录(当前: {workspace_root()})"
        )
    doc = Document(path)
    if outline:
        lines: list[str] = []
        for para in doc.paragraphs:
            name = para.style.name
            if para.text.strip() and (name == "Title" or name.startswith("Heading")):
                level = 0 if name == "Title" else int(name.split()[-1])
                lines.append("  " * level + f"[{'Title' if level == 0 else 'H' + str(level)}] {para.text.strip()}")
        return "\n".join(lines) or "(文档没有标题样式段落)"
    parts: list[str] = []
    seen: set[str] = set()
    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue
        style = f" [{para.style.name}]" if para.style.name != "Normal" else ""
        dup = " (重复出现)" if text in seen else ""
        seen.add(text)
        parts.append(f"{text}{dup}{style}")
    for table in doc.tables:
        for row in table.rows:
            cells = " | ".join(cell.text.strip() for cell in row.cells)
            if cells.strip():
                parts.append(f"[表格] {cells}")
    # 正文直段看不到的文本框内容:逐个 txbxContent 收,跳过 mc:Fallback 兼容副本
    body = doc.element.body
    for txbx in body.iter(qn("w:txbxContent")):
        anc, in_fallback = txbx.getparent(), False
        while anc is not None:
            if anc.tag == _MC_FALLBACK:
                in_fallback = True
                break
            anc = anc.getparent()
        if in_fallback:
            continue
        for p in txbx.iter(qn("w:p")):
            text = "".join(t.text or "" for t in p.iter(qn("w:t"))).strip()
            if text:
                parts.append(f"[文本框] {text}")
    text = "\n".join(parts) or "(空文档)"
    return text[:max_chars]


def _candidate_paths(path: str) -> list[str]:
    # docx_read 找不到文件时,列出所有会去尝试的位置
    from offibot.core.config import app_output_dir, app_work_dir
    from offibot.tools.base import _OUTPUT_DIRS

    p = Path(path)
    found = [p]
    out_dir = _OUTPUT_DIRS.get(p.suffix.lower())
    if out_dir:
        found.append(app_output_dir() / out_dir / p)
    found.append(workspace_root() / p)
    found.append(app_work_dir() / "drafts" / p)
    found.append(app_work_dir() / "attachments" / p)
    seen, result = set(), []
    for f in found:
        s = str(f)
        if s not in seen:
            seen.add(s)
            result.append(s)
    return result


@tool
def docx_create(
    path: str, title: str = "", paragraphs: list[str] | None = None, style_spec: dict | None = None
) -> str:
    """创建新的 Word 文档。段落支持 Markdown 语法:# ~ ###### 标题、- 或 1. 列表、**加粗**、*斜体*、| a | b | 表格、> 引用;表格后可跟属性行 {: border=none widths=3,1,2 valign=center cell_margin=0.05}。简历等排版敏感的文档务必传 style_spec,否则 Word 默认样式的蓝色标题和段后距会让版面失控。

    Args:
        path: 输出文档路径(.docx)
        title: 文档主标题,可为空
        paragraphs: 正文段落列表,按顺序写入;每段可含上述 Markdown 语法
        style_spec: 样式设置对象,写入内容前生效。可选键:
            normal: {font, eastAsia, size(pt), color(十六进制), line_spacing(倍数), space_before(pt), space_after(pt)}
            title: {size(pt), color(十六进制), border(false 去掉标题下框线)}
            page: {margins: {top, bottom, left, right},单位 cm}
    """
    path = resolve_output(path)
    doc = Document()
    if style_spec:
        _apply_style_spec(doc, style_spec)
    if title:
        para = doc.add_heading(title, level=0)
        _strip_numpr(para)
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
        style: 指定时整段用该样式写入(如 Heading 1、List Bullet),不再解析 Markdown;内容中的 #、- 等标记前缀会被剥掉
    """
    path = resolve_existing(path)
    doc = Document(path)
    if style:
        # 指定样式时剥掉 markdown 标记前缀,避免"## 教育背景"原样写进标题
        stripped = text.strip()
        while True:
            m = _HEADING_RE.match(stripped)
            if m:
                stripped = m.group(2).strip()
                continue
            m = _LIST_RE.match(stripped)
            if m:
                stripped = m.group(3).strip()
                continue
            break
        para = doc.add_paragraph(stripped)
        para.style = style
        if style.startswith("Heading"):
            _strip_numpr(para)
        n = 1
    else:
        n = _add_markdown(doc, text)
    doc.save(path)
    return f"已向 {path} 追加 {n} 个块"

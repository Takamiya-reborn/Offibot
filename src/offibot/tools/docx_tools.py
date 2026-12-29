# Word (.docx) 工具

from __future__ import annotations

import copy
import re
import shutil
from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from docx.text.paragraph import Paragraph
from docx.text.run import Run

from offibot.core.config import workspace_root
from offibot.tools.base import (
    candidate_paths,
    pick_paths,
    resolve_existing,
    resolve_image,
    resolve_output,
    tool,
)

_ALIGN_MAP = {
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
}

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
# OLE2 复合文档魔数:老式 .doc(Word 97-2003 二进制)以此开头
_OLE2_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


def _load_doc(path) -> Document | str:
    # 打开文档;失败时返回可读诊断(而非 traceback),让模型一次找对路,不再反复试错
    try:
        return Document(path)
    except Exception as e:
        return _open_error(Path(path), e)


def _open_error(path: Path, e: Exception) -> str:
    # 按文件头识别真实格式,给出指向下一步工具的诊断
    try:
        with open(path, "rb") as f:
            head = f.read(8)
        if head.startswith(_OLE2_MAGIC):
            return (
                f"'{path.name}' 是老式 .doc 二进制格式(Word 97-2003),python-docx 读不了;"
                "请先调用 docx_convert 把它转成 .docx,再对转换后的文件操作"
            )
        if head.startswith(b"PK\x03\x04"):
            import zipfile

            names = zipfile.ZipFile(path).namelist()
            if not any(n.startswith("word/") for n in names):
                return (
                    f"'{path.name}' 是 zip 包但没有 word/ 文档部件,不是可用的 .docx,包含: {', '.join(names[:8])}。"
                    "它多半是主题/模板碎片而非文档,没有正文内容,请向用户确认正确的模板文件"
                )
        return f"无法作为 .docx 打开 '{path.name}': {e}"
    except Exception:
        return f"无法作为 .docx 打开 '{path.name}': {e}"


def _in_fallback(el) -> bool:
    # 元素是否位于 mc:Fallback 老版兼容副本内
    anc = el.getparent()
    while anc is not None:
        if anc.tag == _MC_FALLBACK:
            return True
        anc = anc.getparent()
    return False


def _template_hint(doc) -> str:
    # 文档含文本框时提示"复制+原位编辑"路径,把模型从 docx_create 重建引开
    n = sum(1 for t in doc.element.body.iter(qn("w:txbxContent")) if not _in_fallback(t))
    if n == 0:
        return ""
    return (
        f"\n---\n提示: 该文档含 {n} 个文本框,排版设计依赖文本框/图形。要基于它产出新文档,请先 docx_copy 复制,"
        "再用 docx_replace 逐段替换、docx_insert_after 加行、docx_delete 删行;不要用 docx_create 重建(会丢失全部设计)。"
    )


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


_FONT_KEYS = ("font", "eastAsia", "size", "color", "bold", "italic")
_SPACING_KEYS = ("line_spacing", "space_before", "space_after")
_SPEC_KEYS = ("normal", "title", "page", "heading1", "heading2", "heading3", "heading4")
_TITLE_KEYS = ("size", "color", "border")


def _style_font(st, cfg: dict) -> list[str]:
    # 把字体/颜色/间距配置应用到样式,返回未知键警告列表
    unknown = [k for k in cfg if k not in _FONT_KEYS + _SPACING_KEYS]
    f = st.font
    if "font" in cfg:
        f.name = str(cfg["font"])
    if "eastAsia" in cfg:
        rfonts = st.element.get_or_add_rPr().get_or_add_rFonts()
        rfonts.set(qn("w:eastAsia"), str(cfg["eastAsia"]))
    if "size" in cfg:
        f.size = Pt(float(cfg["size"]))
    if "color" in cfg:
        f.color.rgb = RGBColor.from_string(str(cfg["color"]).lstrip("#"))
    if "bold" in cfg:
        f.bold = bool(cfg["bold"])
    if "italic" in cfg:
        f.italic = bool(cfg["italic"])
    pf = st.paragraph_format
    if "line_spacing" in cfg:
        pf.line_spacing = float(cfg["line_spacing"])
    if "space_before" in cfg:
        pf.space_before = Pt(float(cfg["space_before"]))
    if "space_after" in cfg:
        pf.space_after = Pt(float(cfg["space_after"]))
    return [f"未知键 '{k}'(已忽略)" for k in unknown]


def _apply_style_spec(doc: Document, spec: dict) -> list[str]:
    # style_spec 样式入口:在写入任何内容前调整内置样式,后续段落全部继承;返回警告列表
    warns: list[str] = []
    for k in spec:
        if k not in _SPEC_KEYS:
            warns.append(f"style_spec 含未知键 '{k}'(已忽略),可用键: {', '.join(_SPEC_KEYS)}")
    normal = spec.get("normal") or {}
    if normal:
        st = doc.styles["Normal"]
        warns += [f"normal.{w}" for w in _style_font(st, normal)]
        # 西文字体同步到标题系样式,否则标题仍用自带的主题字体(Calibri Light)
        if "font" in normal:
            for name in ("Title", "Heading 1", "Heading 2", "Heading 3", "Heading 4"):
                try:
                    doc.styles[name].font.name = str(normal["font"])
                except KeyError:
                    pass
        # eastAsia 字体同步到标题系样式,避免标题回退到默认字体
        if "eastAsia" in normal:
            for name in ("Title", "Heading 1", "Heading 2", "Heading 3", "Heading 4"):
                try:
                    rfonts = doc.styles[name].element.get_or_add_rPr().get_or_add_rFonts()
                    rfonts.set(qn("w:eastAsia"), str(normal["eastAsia"]))
                except KeyError:
                    pass
    for i in range(1, 5):
        h = spec.get(f"heading{i}") or {}
        if h:
            try:
                st = doc.styles[f"Heading {i}"]
            except KeyError:
                continue
            warns += [f"heading{i}.{w}" for w in _style_font(st, h)]
    title = spec.get("title") or {}
    if title:
        for k in title:
            if k not in _TITLE_KEYS:
                warns.append(f"title 含未知键 '{k}'(已忽略),可用键: {', '.join(_TITLE_KEYS)}")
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
    return warns


@tool
def docx_read(path: str = "", max_chars: int = 8000, outline: bool = False, paths: list[str] | None = None) -> str:
    """读取 Word 文档的文本内容。普通段落原样返回,表格行加 [表格] 前缀,文本框加 [文本框] 前缀;老式兼容副本(mc:Fallback)自动跳过,重复段落会标注。

    Args:
        path: 文档路径
        max_chars: 每份文档返回文本的最大字符数
        outline: 为 true 时只返回标题树(标题样式段落,按层级缩进),适合先看文档结构
        paths: 多个文档路径,批量读取;与 path 二选一,批量结果按 ===== 文件名 ===== 分节
    """
    targets = pick_paths(path, paths)
    if not targets:
        return "path 与 paths 至少传一个"
    results = [_read_one(t, max_chars, outline) for t in targets]
    if len(results) == 1:
        return results[0]
    return "\n\n".join(f"===== {Path(t).name} =====\n{r}" for t, r in zip(targets, results))


def _read_one(orig: str, max_chars: int, outline: bool) -> str:
    path = resolve_existing(orig)
    if not Path(path).is_file():
        # 附件常见误区:客户端附件不会自动进入工作区,把找过的位置列出来帮模型纠正
        tried = "\n".join(f"- {p}" for p in candidate_paths(orig))
        return (
            f"文件不存在: {path}\n已尝试以下位置:\n{tried}\n"
            "提示: 已放入 .offibot/attachments/ 的附件用文件名即可直接读取;"
            "其他位置的附件不会自动进入工作区,请先用 import_file 导入,"
            f"或用 list_workspace 查看工作区根目录(当前: {workspace_root()})下已有哪些文件"
        )
    loaded = _load_doc(path)
    if isinstance(loaded, str):
        return loaded
    doc = loaded
    if outline:
        lines: list[str] = []
        for para in doc.paragraphs:
            name = para.style.name
            if para.text.strip() and (name == "Title" or name.startswith("Heading")):
                level = 0 if name == "Title" else int(name.split()[-1])
                lines.append("  " * level + f"[{'Title' if level == 0 else 'H' + str(level)}] {para.text.strip()}")
        return ("\n".join(lines) or "(文档没有标题样式段落)") + _template_hint(doc)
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
        if _in_fallback(txbx):
            continue
        for p in txbx.iter(qn("w:p")):
            text = "".join(t.text or "" for t in p.iter(qn("w:t"))).strip()
            if text:
                parts.append(f"[文本框] {text}")
    text = "\n".join(parts) or "(空文档)"
    return text[:max_chars] + _template_hint(doc)


@tool
def docx_copy(source: str, path: str) -> str:
    """原样复制一个 Word 文档到输出路径(不解析、不改内容),用于在模板副本上原位编辑。要基于模板文件(如简历模板)产出新文档时,务必先用本工具复制模板,再用 docx_replace 逐段替换、docx_insert_after 加行、docx_delete 删行;不要用 docx_create 重建,重建会丢掉模板的全部设计(文本框、图形、配色)。

    Args:
        source: 模板文件路径,已放入 .offibot/attachments/ 的附件用文件名即可
        path: 输出文档路径(.docx),相对路径锚定到工作区
    """
    src = resolve_existing(source)
    if not Path(src).is_file():
        return f"文件不存在: {src}\n提示: 已放入 .offibot/attachments/ 的附件用文件名即可,其他位置请先 import_file"
    if Path(src).suffix.lower() == ".doc":
        return (
            f"'{src.name}' 是老式 .doc 格式,复制了也无法解析。请先调用 docx_convert 转成 .docx,"
            "再对转换后的文件 docx_copy + 原位编辑"
        )
    dst = resolve_output(path)
    shutil.copyfile(src, dst)
    return f"已复制 {Path(src).resolve()} → {Path(dst).resolve()}\n接下来用 docx_read 看副本内容,再用 docx_replace/docx_insert_after/docx_delete 在副本上原位修改"


@tool
def docx_convert(source: str, path: str = "") -> str:
    """把老式 .doc(Word 97-2003 二进制格式)转换成 .docx,供其他 docx_* 工具读写。学校/单位下发的 .doc 模板先用本工具转换,再走 docx_copy 复制 + 原位编辑的流程。转换通过本机 Microsoft Word(COM)完成,转换前后内容与格式保持一致。

    Args:
        source: .doc 文件路径,已放入 .offibot/attachments/ 的附件用文件名即可
        path: 输出 .docx 路径;留空时转换件存在源文件旁边(同主名),相对路径锚定到工作区
    """
    src = resolve_existing(source)
    if not Path(src).is_file():
        return f"文件不存在: {src}\n提示: 已放入 .offibot/attachments/ 的附件用文件名即可,其他位置请先 import_file"
    if Path(src).suffix.lower() != ".doc":
        return f"'{src.name}' 的扩展名是 {src.suffix or '(无)'},不是 .doc;.docx 无需转换,直接用 docx_read 读取即可"
    dst = resolve_output(path) if path else src.with_suffix(".docx")
    try:
        import win32com.client
    except ImportError:
        return ".doc 转换需要 pywin32(当前环境缺失),请让用户在 Word 里手动另存为 .docx 后 import_file 导入"
    word = doc = None
    try:
        # DispatchEx 起独立 Word 进程,避免占用宿主已开的实例;前台不可见、不弹对话框
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(str(Path(src).resolve()), ReadOnly=True)
        doc.SaveAs2(str(Path(dst).resolve()), FileFormat=16)  # 16 = wdFormatXMLDocument
    except Exception as e:
        return f".doc 转换失败: {e}\n提示: 需要本机装有 Microsoft Word;也可让用户在 Word 里手动另存为 .docx 后 import_file 导入"
    finally:
        if doc is not None:
            doc.Close(False)
        if word is not None:
            word.Quit()
    if not Path(dst).is_file():
        return f".doc 转换异常: Word 未报错但输出文件不存在({dst}),请让用户手动另存为 .docx"
    return f"已转换 {Path(src).name} → {Path(dst).resolve()}\n接下来 docx_read 看内容;要基于它产出新文档,先 docx_copy 复制转换件,再在副本上原位编辑,不要用 docx_create 重建"


@tool
def docx_create(
    path: str, title: str = "", paragraphs: list[str] | None = None, style_spec: dict | None = None
) -> str:
    """创建新的 Word 文档。段落支持 Markdown 语法:# ~ ###### 标题、- 或 1. 列表、**加粗**、*斜体*、| a | b | 表格、> 引用;表格后可跟属性行 {: border=none widths=3,1,2 valign=center cell_margin=0.05}。简历等排版敏感的文档务必传 style_spec,否则 Word 默认样式的蓝色标题和段后距会让版面失控。若用户提供了模板文件(设计含文本框/图形的),不要用本工具重建:先 docx_copy 复制模板,再在副本上原位编辑,否则模板设计会全部丢失。

    Args:
        path: 输出文档路径(.docx)
        title: 文档主标题,可为空
        paragraphs: 正文段落列表,按顺序写入;每段可含上述 Markdown 语法
        style_spec: 样式设置对象,写入内容前生效。可选键:
            normal: {font, eastAsia, size(pt), color(十六进制), bold, italic, line_spacing(倍数), space_before(pt), space_after(pt)}
            title: {size(pt), color(十六进制), border(false 去掉标题下框线)}
            heading1~heading4: 各级标题的 {font, eastAsia, size(pt), color, bold, italic, space_before, space_after},简历类文档务必设置,否则标题是 Word 默认蓝色
            page: {margins: {top, bottom, left, right},单位 cm}
            未知键会被忽略并在返回值中给出警告
    """
    path = resolve_output(path)
    doc = Document()
    warns = _apply_style_spec(doc, style_spec) if style_spec else []
    if title:
        para = doc.add_heading(title, level=0)
        _strip_numpr(para)
    # 拼成一个整体再解析:模型可能把表格各行拆成多个列表项传进来
    _add_markdown(doc, "\n".join(paragraphs or []))
    doc.save(path)
    result = f"已创建 {Path(path).resolve()}"
    if warns:
        result += "\n注意: " + ";".join(warns)
    return result


@tool
def docx_append(path: str, text: str, style: str = "") -> str:
    """向已有 Word 文档追加内容。支持与 docx_create 相同的 Markdown 语法,多行文本会解析成多个块。

    Args:
        path: 文档路径
        text: 要追加的内容,可多行,可含 Markdown 语法
        style: 指定时整段用该样式写入(如 Heading 1、List Bullet),不再解析 Markdown;内容中的 #、- 等标记前缀会被剥掉
    """
    path = resolve_existing(path)
    loaded = _load_doc(path)
    if isinstance(loaded, str):
        return loaded
    doc = loaded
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
        para = doc.add_paragraph()
        para.style = style
        _add_inline(para, stripped)
        if style.startswith("Heading"):
            _strip_numpr(para)
        n = 1
    else:
        n = _add_markdown(doc, text)
    doc.save(path)
    return f"已向 {path} 追加 {n} 个块"


def _visible_runs(para) -> list[Run]:
    # 段落内按文档顺序的全部 run(含超链接内的,但不含嵌套文本框的)
    runs: list[Run] = []
    for child in para._p:
        if child.tag == qn("w:r"):
            runs.append(Run(child, para))
        elif child.tag == qn("w:hyperlink"):
            runs.extend(Run(r, para) for r in child.findall(qn("w:r")))
    return runs


def _replace_in_para(para, find: str, replace: str, cap: int = 0) -> int:
    # 跨 run 原位替换:拼接全文定位命中区间,再回写到各 run,替换文本落在首个命中的 run(沿用其格式)
    # cap 限制本段最多替换处数(0=不限);单遍完成,不做二次扫描,避免 replace 内含 find 时死循环
    runs = _visible_runs(para)
    total = "".join(r.text or "" for r in runs).count(find)
    if cap > 0:
        total = min(total, cap)
    done = 0
    while done < total:
        runs = _visible_runs(para)
        full = "".join(r.text or "" for r in runs)
        idx = full.find(find)
        if idx < 0:
            break
        end = idx + len(find)
        pos = 0
        first = True
        for r in runs:
            t = r.text or ""
            r_start, r_end = pos, pos + len(t)
            pos = r_end
            if r_end <= idx or r_start >= end:
                continue
            left = t[: max(0, idx - r_start)]
            right = t[max(0, min(len(t), end - r_start)) :]
            r.text = left + (replace if first else "") + right
            first = False
        done += 1
    return done


def _edit_paras(doc):
    # 可编辑段落:正文+表格+文本框内的全部段落,跳过 mc:Fallback 兼容副本(避免改到老版 VML 副本)
    body = doc.element.body
    for p_el in body.iter(qn("w:p")):
        if not _in_fallback(p_el):
            yield Paragraph(p_el, None)


def _enclosing(p_el, tags: tuple[str, ...]):
    # 向上找最近的指定标签祖先
    anc = p_el.getparent()
    while anc is not None:
        if anc.tag in tags:
            return anc
        anc = anc.getparent()
    return None


@tool
def docx_replace(path: str = "", find: str = "", replace: str = "", max_count: int = 0, paths: list[str] | None = None) -> str:
    """在 Word 文档中原位替换文本,完整保留原有样式、字体与文本框排版。跨 run 拆分的文本也能命中。更新简历等已有文档时,务必用本工具直接改,不要用 docx_create 重建(重建会丢掉全部版式);段落行数需要增减时配合 docx_insert_after 与 docx_delete,仍在原文档上改。

    Args:
        path: 文档路径
        find: 要查找的文本,精确匹配区分大小写
        replace: 替换为的文本,传空串表示删除该段文本
        max_count: 最多替换处数,0 表示全部替换
        paths: 多个文档路径,批量执行同一替换;与 path 二选一
    """
    targets = pick_paths(path, paths)
    if not targets:
        return "path 与 paths 至少传一个"
    if not find:
        return "find 不能为空"
    return "\n".join(_replace_one(t, find, replace, max_count) for t in targets)


def _replace_one(orig: str, find: str, replace: str, max_count: int) -> str:
    path = resolve_existing(orig)
    if not Path(path).is_file():
        return f"文件不存在: {path}"
    loaded = _load_doc(path)
    if isinstance(loaded, str):
        return loaded
    doc = loaded
    n = 0
    for para in _edit_paras(doc):
        if max_count > 0 and n >= max_count:
            break
        n += _replace_in_para(para, find, replace, max_count - n if max_count > 0 else 0)
    if n == 0:
        return f"未找到 '{find}',未做任何修改。可用 docx_read 确认文档实际文本(文本框内容带 [文本框] 前缀)"
    doc.save(path)
    return f"已在 {path} 中替换 {n} 处 '{find}' → '{replace or '(删除)'}',样式保持不变"


@tool
def docx_delete(path: str = "", match: str = "", style: str = "", max_count: int = 0, paths: list[str] | None = None) -> str:
    """按文本或样式删除 Word 文档中的段落(含文本框内),原位删除不影响其余内容与样式。match 与 style 至少传一个;删除后文本框若变空会补一个空段,框体装饰仍在,如需连框一起删请告知用户手动处理。

    Args:
        path: 文档路径
        match: 段落文本包含此子串即删除,精确匹配
        style: 只删样式名为该值的段落(如 Heading 2),可与 match 组合缩小范围
        max_count: 最多删除段落数,0 表示不限制
        paths: 多个文档路径,批量执行同一删除;与 path 二选一
    """
    targets = pick_paths(path, paths)
    if not targets:
        return "path 与 paths 至少传一个"
    if not match and not style:
        return "match 与 style 至少要传一个,否则会清空整个文档"
    return "\n".join(_delete_one(t, match, style, max_count) for t in targets)


def _delete_one(orig: str, match: str, style: str, max_count: int) -> str:
    path = resolve_existing(orig)
    if not Path(path).is_file():
        return f"文件不存在: {path}"
    loaded = _load_doc(path)
    if isinstance(loaded, str):
        return loaded
    doc = loaded
    targets = []
    for para in _edit_paras(doc):
        text = para.text.strip()
        if style and para.style.name != style:
            continue
        if match and match not in text:
            continue
        targets.append(para)
        if max_count > 0 and len(targets) >= max_count:
            break
    if not targets:
        return "未找到匹配段落,未做任何修改。可用 docx_read(outline=true) 先确认文档结构与样式名"
    removed: list[str] = []
    for para in targets:
        p_el = para._p
        txbx = _enclosing(p_el, (qn("w:txbxContent"),))
        p_el.getparent().remove(p_el)
        if txbx is not None and txbx.find(qn("w:p")) is None:
            # 文本框要求至少一个段落,删空后补一个空段保证 XML 合法
            txbx.append(OxmlElement("w:p"))
        removed.append(para.text.strip()[:30])
    doc.save(path)
    shown = ";".join(f"'{t}'" for t in removed[:5])
    more = f" 等 {len(removed)} 个" if len(removed) > 5 else ""
    return f"已从 {path} 删除 {len(removed)} 个段落: {shown}{more}"


@tool
def docx_insert_after(path: str = "", after: str = "", text: str = "", max_count: int = 1, paths: list[str] | None = None) -> str:
    """在定位段落之后插入新段落,新段落沿用该段落的样式、字体格式与所在容器(正文/表格/文本框)。用于模板文本框内行数不够时加行:典型流程是 docx_copy 复制模板 → docx_replace 替换各段内容 → 行数不足处 docx_insert_after 加行 → 多余行 docx_delete 删除。

    Args:
        path: 文档路径
        after: 定位文本,段落全文包含此子串即命中(取第一个匹配);新段落插在该段之后
        text: 新段落的文本内容
        max_count: 最多插入处数,默认 1
        paths: 多个文档路径,批量执行同一插入;与 path 二选一
    """
    targets = pick_paths(path, paths)
    if not targets:
        return "path 与 paths 至少传一个"
    return "\n".join(_insert_after_one(t, after, text, max_count) for t in targets)


def _insert_after_one(orig: str, after: str, text: str, max_count: int) -> str:
    path = resolve_existing(orig)
    if not Path(path).is_file():
        return f"文件不存在: {path}"
    loaded = _load_doc(path)
    if isinstance(loaded, str):
        return loaded
    doc = loaded
    n = 0
    for para in _edit_paras(doc):
        if n >= max_count:
            break
        if after not in para.text:
            continue
        src = para._p
        new_p = copy.deepcopy(src)
        # 克隆段只留 pPr(样式/对齐/缩进/编号),清掉 run 与书签等,避免书签 id 重复
        for child in list(new_p):
            if child.tag != qn("w:pPr"):
                new_p.remove(child)
        # 取首个有文本的 run 作为格式模板:复制其 rPr,文本换成新内容
        model_r = None
        for r in src.iter(qn("w:r")):
            if "".join(t.text or "" for t in r.iter(qn("w:t"))).strip():
                model_r = r
                break
        run = OxmlElement("w:r")
        if model_r is not None:
            rpr = model_r.find(qn("w:rPr"))
            if rpr is not None:
                run.append(copy.deepcopy(rpr))
        t = OxmlElement("w:t")
        t.set(qn("xml:space"), "preserve")
        t.text = text
        run.append(t)
        new_p.append(run)
        src.addnext(new_p)
        n += 1
    if n == 0:
        return f"未找到包含 '{after}' 的段落,未插入。可用 docx_read 确认文档实际文本(文本框内容带 [文本框] 前缀)"
    doc.save(path)
    shown = text[:20] + ("…" if len(text) > 20 else "")
    return f"已在 {path} 中插入 {n} 个段落: '{shown}'(沿用定位段落的格式)"


def _rewrite_para_text(para, text: str) -> None:
    # 原位改写段落文本:全部文字写进首个可见 run(沿用其格式),其余 run 清空
    runs = _visible_runs(para)
    if runs:
        runs[0].text = text
        for r in runs[1:]:
            r.text = ""
    else:
        para.add_run(text)


@tool
def docx_add_image(path: str, image: str, width_cm: float = 0, after: str = "", align: str = "") -> str:
    """在 Word 文档中插入图片。默认追加到文档末尾;传 after 可插到定位段落之后(新起一段)。

    Args:
        path: 文档路径
        image: 图片文件路径(支持 png/jpg/gif/bmp/tiff)
        width_cm: 图片宽度(cm),0 表示按图片原始尺寸(超宽图片可能溢出页面,建议指定)
        after: 定位文本,段落全文包含此子串即命中(取第一个匹配);图片插在该段之后,留空则追加到文末
        align: 图片所在段落对齐方式: center / left / right,留空不改
    """
    img, err = resolve_image(image)
    if err:
        return err
    path = resolve_existing(path)
    if not Path(path).is_file():
        return f"文件不存在: {path}"
    width = Cm(width_cm) if width_cm > 0 else None
    loaded = _load_doc(path)
    if isinstance(loaded, str):
        return loaded
    doc = loaded
    anchor = None
    if after:
        anchor = next((p for p in _edit_paras(doc) if after in p.text), None)
        if anchor is None:
            return f"未找到包含 '{after}' 的段落,未插入。可用 docx_read 确认文档实际文本"
    # 先在文末建好图片段(图片关系注册在文档 part 上),再整体移动到锚点后
    para = doc.add_paragraph()
    para.add_run().add_picture(str(img), width=width)
    if anchor is not None:
        anchor._p.addnext(para._p)
    note = ""
    if align:
        if align.lower() in _ALIGN_MAP:
            para.alignment = _ALIGN_MAP[align.lower()]
        else:
            note = f";未知对齐 '{align}'(已忽略),可用 center/left/right"
    doc.save(path)
    where = f"插入在 '{after}' 之后" if after else "追加到文档末尾"
    size = f"宽度 {width_cm}cm" if width_cm > 0 else "原始尺寸"
    return f"已把 {Path(img).name}({size}){where}写入 {path}{note}"


@tool
def docx_set_cell(path: str, table: int, row: int, col: int, text: str) -> str:
    """改写 Word 表格中指定单元格的文本,沿用单元格内原有文字格式。行/列/表格编号都从 1 开始;表格顺序即 docx_read 输出中 [表格] 行的出现顺序。单元格内容整体替换(原有文字被覆盖),text 支持 \\n 拆成多段。

    Args:
        path: 文档路径
        table: 表格编号,从 1 开始
        row: 行号,从 1 开始
        col: 列号,从 1 开始
        text: 新的单元格文本,\\n 会拆成单元格内的多段
    """
    path = resolve_existing(path)
    if not Path(path).is_file():
        return f"文件不存在: {path}"
    loaded = _load_doc(path)
    if isinstance(loaded, str):
        return loaded
    doc = loaded
    tables = doc.tables
    if not 1 <= table <= len(tables):
        return f"表格编号 {table} 超出范围: 该文档共 {len(tables)} 个表格。可用 docx_read 查看 [表格] 行确认顺序"
    tb = tables[table - 1]
    if not 1 <= row <= len(tb.rows):
        return f"行号 {row} 超出范围: 第 {table} 个表格共 {len(tb.rows)} 行"
    if not 1 <= col <= len(tb.columns):
        return f"列号 {col} 超出范围: 第 {table} 个表格共 {len(tb.columns)} 列"
    cell = tb.cell(row - 1, col - 1)
    lines = text.split("\n")
    paras = list(cell.paragraphs)
    # 段落数对齐行数:不足则克隆末段补(保样式),多余则删
    while len(paras) < len(lines):
        clone = copy.deepcopy(paras[-1]._p)
        paras[-1]._p.addnext(clone)
        paras.append(Paragraph(clone, None))
    for extra in paras[len(lines):]:
        extra._p.getparent().remove(extra._p)
    for para, line in zip(cell.paragraphs, lines):
        _rewrite_para_text(para, line)
    doc.save(path)
    return f"已写入 {path} 第 {table} 个表格 ({row},{col}): '{text[:30]}'"


def _fill_tr(tr_el, cells: list[str]) -> None:
    # 克隆出的新行:清空全部文本后,依次把 cells 写进各单元格(沿用原格式)
    for t_el in tr_el.iter(qn("w:t")):
        t_el.text = ""
    for c, tc in enumerate(tr_el.findall(qn("w:tc"))):
        if c >= len(cells):
            break
        p_el = tc.find(qn("w:p"))
        if p_el is not None:
            _rewrite_para_text(Paragraph(p_el, None), cells[c])


@tool
def docx_table_edit(path: str, table: int = 1, action: str = "add_row", index: int = 0, cells: list[str] | None = None) -> str:
    """编辑 Word 表格结构:末尾加行、指定位置插行、删行。新行克隆相邻行,沿用其格式。表格编号从 1 开始,同 docx_set_cell。

    Args:
        path: 文档路径
        table: 表格编号,从 1 开始
        action: 操作: add_row(末尾加行) / insert_row(插到第 index 行之前) / delete_row(删除第 index 行)
        index: insert_row / delete_row 用的行号,从 1 开始
        cells: add_row / insert_row 时新行各列的文本,缺的列留空;delete_row 时忽略
    """
    if action not in ("add_row", "insert_row", "delete_row"):
        return f"未知操作 '{action}',可用: add_row / insert_row / delete_row"
    path = resolve_existing(path)
    if not Path(path).is_file():
        return f"文件不存在: {path}"
    loaded = _load_doc(path)
    if isinstance(loaded, str):
        return loaded
    doc = loaded
    tables = doc.tables
    if not 1 <= table <= len(tables):
        return f"表格编号 {table} 超出范围: 该文档共 {len(tables)} 个表格"
    trs = tables[table - 1]._tbl.tr_lst
    if action in ("insert_row", "delete_row") and not 1 <= index <= len(trs):
        return f"行号 {index} 超出范围: 第 {table} 个表格共 {len(trs)} 行"
    if action == "add_row":
        new_tr = copy.deepcopy(trs[-1])
        _fill_tr(new_tr, cells or [])
        trs[-1].addnext(new_tr)
        doc.save(path)
        return f"已在 {path} 第 {table} 个表格末尾加行"
    if action == "insert_row":
        new_tr = copy.deepcopy(trs[index - 1])
        _fill_tr(new_tr, cells or [])
        trs[index - 1].addprevious(new_tr)
        doc.save(path)
        return f"已在 {path} 第 {table} 个表格第 {index} 行前插入一行"
    el = trs[index - 1]
    el.getparent().remove(el)
    doc.save(path)
    return f"已删除 {path} 第 {table} 个表格第 {index} 行"

# PowerPoint (.pptx) 工具

from __future__ import annotations

from pathlib import Path

from pptx import Presentation
from pptx.util import Cm

from offibot.tools.base import resolve_existing, resolve_image, resolve_output, tool


@tool
def pptx_read(path: str) -> str:
    """读取 PowerPoint 演示文稿的文本内容(逐页列出标题与正文)。

    Args:
        path: 演示文稿路径
    """
    prs = Presentation(resolve_existing(path))
    parts: list[str] = [f"共 {len(prs.slides)} 页"]
    for index, slide in enumerate(prs.slides, start=1):
        parts.append(f"--- 第 {index} 页 ---")
        for shape in slide.shapes:
            if shape.has_text_frame:
                text = shape.text_frame.text.strip()
                if text:
                    parts.append(text)
    return "\n".join(parts)


@tool
def pptx_create(path: str, title: str) -> str:
    """创建一个新的 PowerPoint 演示文稿,包含标题页。

    Args:
        path: 输出文件路径(.pptx)
        title: 演示文稿标题
    """
    path = resolve_output(path)
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = title
    prs.save(path)
    return f"已创建 {Path(path).resolve()}"


@tool
def pptx_add_slide(path: str, title: str, content: list[str]) -> str:
    """向演示文稿追加一页,包含标题和若干条要点。撰写标题与要点文字前,先调用 load_skill 加载 natural-writing 技能。

    Args:
        path: 演示文稿路径
        title: 本页标题
        content: 本页要点列表
    """
    path = resolve_existing(path)
    prs = Presentation(path)
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = title
    body = slide.placeholders[1].text_frame
    for index, line in enumerate(content):
        if index == 0:
            body.paragraphs[0].text = line
        else:
            body.add_paragraph().text = line
    prs.save(path)
    return f"已向 {path} 追加一页: {title}"


@tool
def pptx_set_slide(path: str, slide: int, title: str = "", content: list[str] | None = None) -> str:
    """修改演示文稿指定页的文字(页码从 1 开始,顺序同 pptx_read 输出)。title 改标题占位符,content 整页替换正文占位符的要点。只改其一时另一个留空。撰写成段的正文文字前,先调用 load_skill 加载 natural-writing 技能。

    Args:
        path: 演示文稿路径
        slide: 页码,从 1 开始
        title: 新标题,留空不改
        content: 新的正文要点列表,整页替换;留空不改
    """
    if not title and not content:
        return "title 与 content 至少传一个"
    p_path = resolve_existing(path)
    if not Path(p_path).is_file():
        return f"文件不存在: {p_path}"
    prs = Presentation(p_path)
    if not 1 <= slide <= len(prs.slides):
        return f"页码 {slide} 超出范围: 共 {len(prs.slides)} 页"
    sl = prs.slides[slide - 1]
    changed: list[str] = []
    if title:
        if sl.shapes.title is None:
            return f"第 {slide} 页没有标题占位符,无法改标题(版式页可用 pptx_add_slide 新建后再改)"
        sl.shapes.title.text_frame.text = title
        changed.append("标题")
    if content:
        body = next(
            (ph for ph in sl.placeholders if ph.placeholder_format.idx != 0 and ph.has_text_frame), None
        )
        if body is None:
            return f"第 {slide} 页没有正文占位符,无法改内容(可用 pptx_read 确认页面结构)"
        tf = body.text_frame
        tf.clear()
        tf.paragraphs[0].text = content[0]
        for line in content[1:]:
            tf.add_paragraph().text = line
        changed.append("正文")
    prs.save(p_path)
    return f"已更新 {p_path} 第 {slide} 页的 {'与'.join(changed)}"


@tool
def pptx_add_image(path: str, image: str, slide: int = 0, width_cm: float = 0, left_cm: float = -1, top_cm: float = -1) -> str:
    """向演示文稿插入图片。slide 传 0 时先追加一页新页再插图,否则插到指定页。不指定位置时图片在页面内自动居中。

    Args:
        path: 演示文稿路径
        image: 图片文件路径(支持 png/jpg/gif/bmp/tiff)
        slide: 页码,从 1 开始;0 表示追加一页新页再插图
        width_cm: 图片宽度(cm),0 表示按原始尺寸(超宽图片可能超出页面,建议指定)
        left_cm: 图片左上角横坐标(cm),-1 表示不指定(与 top_cm 一起省略时自动居中)
        top_cm: 图片左上角纵坐标(cm),-1 表示不指定
    """
    img, err = resolve_image(image)
    if err:
        return err
    p_path = resolve_existing(path)
    if not Path(p_path).is_file():
        return f"文件不存在: {p_path}"
    prs = Presentation(p_path)
    if slide == 0:
        sl = prs.slides.add_slide(prs.slide_layouts[6])  # 空白版式
        shown = f"新页(第 {len(prs.slides)} 页)"
    else:
        if not 1 <= slide <= len(prs.slides):
            return f"页码 {slide} 超出范围: 共 {len(prs.slides)} 页"
        sl = prs.slides[slide - 1]
        shown = f"第 {slide} 页"
    shape = sl.shapes.add_picture(str(img), 0, 0, width=Cm(width_cm) if width_cm > 0 else None)
    if left_cm >= 0 and top_cm >= 0:
        shape.left, shape.top = Cm(left_cm), Cm(top_cm)
    else:
        shape.left = (prs.slide_width - shape.width) // 2
        shape.top = (prs.slide_height - shape.height) // 2
    prs.save(p_path)
    return f"已把 {Path(img).name} 插入 {p_path} {shown}"

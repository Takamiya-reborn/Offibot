# 模型草稿区工具:中间文件统一存放在 .offibot/drafts/,不混进 .output/ 最终产出

from __future__ import annotations

import shutil
from pathlib import Path

from offibot.core.config import app_output_dir, app_work_dir, workspace_root
from offibot.tools.base import tool

_DRAFTS_SUBDIR = "drafts"
_ATTACHMENTS_SUBDIR = "attachments"


def _drafts_dir() -> Path:
    d = app_work_dir() / _DRAFTS_SUBDIR
    d.mkdir(parents=True, exist_ok=True)
    return d


def _attachments_dir() -> Path:
    # 用户从对话框粘贴/发送的文件导入后统一放这里,与模型草稿区分开
    d = app_work_dir() / _ATTACHMENTS_SUBDIR
    d.mkdir(parents=True, exist_ok=True)
    return d


def _clear_dir(d: Path) -> tuple[int, list[str]]:
    # 清空目录内容(保留目录本身),返回 (删除文件数, 相对路径清单);目录不存在视为空
    if not d.exists():
        return 0, []
    files = [p for p in d.rglob("*") if p.is_file() or p.is_symlink()]
    # 倒序遍历:子路径排在父路径之后,reverse 后先删内容再删空目录
    for p in sorted(d.rglob("*"), reverse=True):
        if p.is_file() or p.is_symlink():
            p.unlink()
        elif p.is_dir():
            p.rmdir()
    return len(files), [p.relative_to(d).as_posix() for p in files]


def _safe_path(name: str) -> Path:
    # 校验草稿文件名:必须是相对路径,不允许目录穿越
    return _safe_under(name, _drafts_dir())


def _safe_under(name: str, base: Path) -> Path:
    # 校验相对文件名并拼到 base 下:不允许绝对路径、盘符相对路径(C:x)和目录穿越
    p = Path(name)
    if p.is_absolute() or p.drive or p.root or ".." in p.parts or not p.name:
        raise ValueError(
            f"非法文件名 '{name}':只能使用工作区内的相对文件名(如 notes.txt 或 temp/data.md)"
        )
    return base / p


def _dir_tree(d: Path, label: str) -> str:
    # 列出目录下全部文件(含子目录),带大小
    if not d.exists():
        return f"({label}为空)"
    files = sorted(d.rglob("*"))
    if not files:
        return f"({label}为空)"
    lines = [f"{label}文件:"]
    for p in files:
        rel = p.relative_to(d).as_posix()
        if p.is_file():
            lines.append(f"- {rel}({p.stat().st_size} 字节)")
        else:
            lines.append(f"- {rel}/")
    return "\n".join(lines)


@tool
def save_intermediate(name: str, content: str) -> str:
    """把中间/草稿文件保存到模型工作区(不会出现在最终产出目录中)。

    Args:
        name: 文件名,相对于工作区,例如 notes.txt 或 temp/outline.md
        content: 要写入的文本内容
    """
    p = _safe_path(name)
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(content, encoding="utf-8")
    return f"已保存到工作区: {p.resolve()}"


@tool
def read_intermediate(name: str, max_chars: int = 20000) -> str:
    """读取之前保存在工作区的中间/草稿文件内容。

    Args:
        name: 文件名,相对于工作区
        max_chars: 返回文本的最大字符数
    """
    p = _safe_path(name)
    if not p.is_file():
        return f"文件不存在: {name}(可用 list_intermediate 查看已有文件)"
    text = p.read_text(encoding="utf-8")
    if len(text) > max_chars:
        text = text[:max_chars] + f"\n...[已截断,共 {len(text)} 字符]"
    return text


@tool
def import_file(source: str, name: str = "") -> str:
    """把用户从对话框粘贴/发送的文件(或本地任意路径的文件)复制一份到工作区 .offibot/attachments/ 下,之后 docx_read 等工具用文件名即可直接读取。客户端附件不会自动进入工作区,处理用户文件前先调用本工具。

    Args:
        source: 源文件的绝对路径(用户粘贴文件时客户端给出的临时路径,或用户磁盘上的任意位置)
        name: 存放文件名,默认沿用源文件名;同名文件会被覆盖
    """
    # 宿主模型转述路径时常带引号、尖括号或 file:// 前缀,统一剥掉
    src = Path(source.strip().strip("\"'<>").removeprefix("file://").strip())
    if not src.is_file():
        return f"源文件不存在: {source}\n请向用户确认粘贴文件的实际路径(客户端聊天里的附件不会自动进入工作区)"
    dest_name = name.strip() or src.name
    dest = _safe_under(dest_name, _attachments_dir())
    dest.parent.mkdir(parents=True, exist_ok=True)
    overwritten = dest.exists()
    shutil.copy2(src, dest)
    hint = ""
    if dest.suffix.lower() in (".docx", ".xlsx", ".pptx"):
        hint = f"\n之后可直接用文件名 '{dest.name}' 调用 docx_read / xlsx_read / pptx_read 读取"
    return (
        f"已导入: {dest.resolve()}" + ("(覆盖同名文件)" if overwritten else "")
        + f"\n源文件保留在原位置: {src.resolve()}{hint}"
    )


@tool
def list_intermediate() -> str:
    """列出工作区中已保存的全部中间/草稿文件。"""
    d = _drafts_dir()
    files = sorted(p.relative_to(d).as_posix() for p in d.rglob("*") if p.is_file())
    if not files:
        return "(工作区为空)"
    return "工作区文件:\n" + "\n".join(f"- {f}" for f in files)


@tool
def list_output() -> str:
    """列出最终产出目录 .output/ 下的全部文件(含 docx/xlsx/pptx 子目录),带文件大小。"""
    return _dir_tree(app_output_dir(), ".output/")


@tool
def list_workspace(subdir: str = "") -> str:
    """列出工作区根目录(用户放置模板、素材等文件的地方)下的文件与子目录,每次列一层;需要用户文件但不知道文件名时先用本工具查看,不要反问用户。

    Args:
        subdir: 要列出的子目录相对路径,默认列出工作区根目录
    """
    base = workspace_root()
    if subdir.strip():
        try:
            d = _safe_under(subdir.strip(), base)
        except ValueError as e:
            return str(e)
        at_root = False
    else:
        d, at_root = base, True
    if not d.is_dir():
        return f"目录不存在: {d}"
    # 内部目录有各自的查看工具,列出来只会干扰模型
    entries = sorted(p for p in d.iterdir() if p.name not in (".output", ".offibot"))
    if not entries:
        return f"(目录为空: {d})"
    lines = [f"目录 {d} 下:"]
    for p in entries:
        if p.is_dir():
            lines.append(f"- {p.name}/")
        else:
            lines.append(f"- {p.name}({p.stat().st_size} 字节)")
    if at_root:
        lines.append("(.output/ 与 .offibot/ 为内部目录,已略;分别用 list_output / list_intermediate 查看)")
    return "\n".join(lines)


@tool
def clear_cache(include_output: bool = False) -> str:
    """清空缓存:删除模型草稿区(.offibot/drafts/)的全部中间/草稿文件,返回值中列出被删文件清单。

    Args:
        include_output: 为 true 时同时清空最终产出目录(.output/)下所有已生成的文档,默认只清草稿区
    """
    drafts = _drafts_dir()
    n, names = _clear_dir(drafts)
    lines = [f"已清空草稿区 .offibot/drafts/:{n} 个文件"]
    lines += [f"- {x}" for x in names]
    if include_output:
        out = app_output_dir()
        n2, names2 = _clear_dir(out)
        lines.append(f"已清空产出目录 .output/:{n2} 个文件")
        lines += [f"- {x}" for x in names2]
    else:
        lines.append("产出目录 .output/ 未改动;其中文件是最终产出,如需一并删除请传 include_output=true")
    return "\n".join(lines)


@tool
def delete_file(name: str, area: str = "drafts", recursive: bool = False) -> str:
    """删除单个文件或子目录(草稿或产出),不影响其他内容。删除目录时必须传 recursive=true。

    Args:
        name: 相对文件名或子目录名,如 简历_v2.docx、temp/notes.md 或 _selftest
        area: drafts 删除 .offibot/drafts/ 下的草稿(默认);output 删除 .output/ 下的产出;workspace 删除工作区根下的散落文件(docx_create 等用子目录相对路径生成的文件落在这里,慎用,可能包含用户自己的文件)
        recursive: 目标是子目录时置 true 连同全部内容删除;默认 false,删到目录会拒绝
    """
    area = area.strip().lower()
    if area == "drafts":
        base, label = _drafts_dir(), ".offibot/drafts/"
    elif area == "output":
        base, label = app_output_dir(), ".output/"
    elif area == "workspace":
        base, label = workspace_root(), "工作区/"
    else:
        return f"未知区域 '{area}':只能为 drafts、output 或 workspace"
    p = _safe_under(name, base)
    if p.is_dir():
        if not recursive:
            return f"'{label}{name}' 是子目录,删除目录需传 recursive=true"
        n = sum(1 for q in p.rglob("*") if q.is_file())
        shutil.rmtree(p)
        return f"已删除目录 {label}{name}(含 {n} 个文件)"
    if not p.is_file():
        # 只传裸文件名时在区域内递归找同名文件(如 output 区的 docx/简历.docx)
        if len(Path(name).parts) > 1 or not base.exists():
            return f"文件不存在: {label}{name}"
        matches = [q for q in base.rglob(Path(name).name) if q.is_file()]
        if len(matches) == 1:
            p = matches[0]
        elif len(matches) > 1:
            found = "\n".join(f"- {q.relative_to(base)}" for q in matches)
            return f"找到多个同名文件,请指定完整相对路径:\n{found}"
        else:
            return f"文件不存在: {label}{name}"
    p.unlink()
    return f"已删除 {label}{name}"


@tool
def get_workspace_path() -> str:
    """获取当前工作区根目录的绝对路径。生成的文档在根目录的 .output/ 下,草稿在 .offibot/drafts/ 下;想看目录里有哪些文件用 list_workspace。

    Args:
        (无参数)
    """
    return str(workspace_root().resolve())

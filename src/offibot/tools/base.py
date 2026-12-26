# 工具基类与注册表
# 用法:from offibot.tools.base import tool;@tool 装饰的函数,其类型注解和
# docstring 会自动生成 OpenAI function calling 的 JSON Schema
# 注意:工具函数的 docstring(首行=工具描述,Args:=参数说明)是给模型的,
# 不能删;返回值非 str 会被自动转成 str

from __future__ import annotations

import inspect
import types
import typing
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable, get_args, get_origin, get_type_hints

from offibot.core.config import app_output_dir, app_work_dir, workspace_root

_TOOLS: dict[str, "Tool"] = {}

_MAX_OUTPUT_CHARS = 20_000

# 默认输出目录:模型只传文件名时,按扩展名归类到 .output/{docx,xlsx,pptx}
_OUTPUT_DIRS = {".docx": "docx", ".xlsx": "xlsx", ".pptx": "pptx"}


def resolve_output(path: str | Path) -> Path:
    # 输出路径:相对路径一律锚定到工作区根(README 约定"所有路径都相对工作目录");
    # 未指定目录的裸文件名按扩展名重定向到默认目录;父目录不存在则自动创建
    p = Path(path)
    if not p.is_absolute():
        out_dir = _OUTPUT_DIRS.get(p.suffix.lower())
        if p.parent == Path(".") and out_dir:
            p = app_output_dir() / out_dir / p
        else:
            p = workspace_root() / p
    p.parent.mkdir(parents=True, exist_ok=True)
    return p


def candidate_paths(path: str | Path) -> list[Path]:
    # 已有文件的全部候选位置:工作区锚定 → 当前目录 → 按扩展名的产出目录 → 草稿区 → 附件区
    # (后三处仅裸文件名;resolve_existing 与报错提示共用,保证提示列出的都是真试过的位置)
    p = Path(path)
    if p.is_absolute():
        return [p]
    candidates = [workspace_root() / p, p]
    if p.parent == Path("."):
        out_dir = _OUTPUT_DIRS.get(p.suffix.lower())
        if out_dir:
            candidates.append(app_output_dir() / out_dir / p)
        candidates.append(app_work_dir() / "drafts" / p)
        candidates.append(app_work_dir() / "attachments" / p)
    seen, result = set(), []
    for c in candidates:
        if c not in seen:
            seen.add(c)
            result.append(c)
    return result


def resolve_existing(path: str | Path) -> Path:
    # 已有文件路径:依次尝试候选位置;都不存在时返回第一个候选,让报错信息指向工作区
    candidates = candidate_paths(path)
    for candidate in candidates:
        if candidate.is_file():
            return candidate
    return candidates[0]


_IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tiff", ".tif"}


def pick_paths(path: str = "", paths: list[str] | None = None) -> list[str] | None:
    # path/paths 参数归一:paths 批量,path 单个;两者都缺返回 None(由调用方报错)
    if paths:
        return list(paths)
    if path:
        return [path]
    return None


def resolve_image(path: str | Path) -> tuple[Path, str]:
    # 解析图片路径并检查格式:返回(实际路径, 错误信息);成功时错误信息为空串
    p = resolve_existing(path)
    if not p.is_file():
        return p, f"图片不存在: {p}\n提示: 附件请先 import_file 导入工作区"
    if p.suffix.lower() not in _IMAGE_EXTS:
        return p, f"不支持的图片格式 '{p.suffix}',可用: png/jpg/jpeg/gif/bmp/tiff"
    return p, ""


_PY_TYPE_TO_JSON = {
    str: "string",
    int: "integer",
    float: "number",
    bool: "boolean",
    list: "array",
    dict: "object",
}


@dataclass
class Tool:
    name: str
    description: str
    func: Callable[..., Any]
    parameters: dict[str, Any] = field(default_factory=dict)
    category: str = "general"

    def run(self, **kwargs: Any) -> str:
        # 执行工具并统一输出:None→"OK",超长截断
        result = self.func(**kwargs)
        if result is None:
            return "OK"
        text = str(result)
        if len(text) > _MAX_OUTPUT_CHARS:
            text = (
                text[:_MAX_OUTPUT_CHARS] + f"\n...[输出过长,已截断,共 {len(text)} 字符]"
            )
        return text


def _json_type(annotation: Any) -> dict[str, Any]:
    # Python 类型注解 → JSON Schema 片段
    if annotation in (inspect.Signature.empty, Any):
        return {"type": "string"}

    origin = get_origin(annotation)
    if origin is typing.Union or (
        isinstance(origin, type) and issubclass(origin, types.UnionType)
    ):
        # Optional[X] 取 X;其他 Union 简化为 string
        non_none = [a for a in get_args(annotation) if a is not type(None)]
        if len(non_none) == 1:
            return _json_type(non_none[0])
        return {"type": "string"}

    if origin in (list, typing.List):
        args = get_args(annotation)
        items = _json_type(args[0]) if args else {"type": "string"}
        return {"type": "array", "items": items}
    if origin in (dict, typing.Dict):
        return {"type": "object"}

    if annotation in _PY_TYPE_TO_JSON:
        return {"type": _PY_TYPE_TO_JSON[annotation]}
    if annotation is Path:
        return {"type": "string"}
    if isinstance(annotation, type) and issubclass(annotation, (list, dict)):
        return {"type": _PY_TYPE_TO_JSON.get(annotation, "string")}
    return {"type": "string"}


def _parse_docstring(func: Callable[..., Any]) -> tuple[str, dict[str, str]]:
    # docstring 第一段 = 描述;Args: 段落 = 每个参数的说明
    doc = inspect.getdoc(func) or ""
    lines = doc.splitlines()
    param_docs: dict[str, str] = {}
    description_lines: list[str] = []
    in_args = False
    for line in lines:
        stripped = line.strip()
        if stripped.lower().rstrip(":") in ("args", "arguments", "parameters"):
            in_args = True
            continue
        if stripped.lower().startswith(("returns", "raises", "yields")):
            in_args = False
            continue
        if in_args:
            if ":" in stripped and stripped.split(":")[0].split()[0].isidentifier():
                name, _, desc = stripped.partition(":")
                param_docs[name.strip()] = desc.strip()
        elif stripped:
            description_lines.append(stripped)
    return "\n".join(description_lines).strip(), param_docs


def _build_schema(func: Callable[..., Any]) -> dict[str, Any]:
    # 类型注解 + docstring → 完整的 function calling schema
    hints = get_type_hints(func)
    signature = inspect.signature(func)
    description, param_docs = _parse_docstring(func)
    if not description:
        description = func.__name__

    properties: dict[str, Any] = {}
    required: list[str] = []
    for param_name, param in signature.parameters.items():
        if param.kind in (param.VAR_POSITIONAL, param.VAR_KEYWORD):
            continue
        annotation = hints.get(param_name, str)
        schema = _json_type(annotation)
        if param_name in param_docs:
            schema["description"] = param_docs[param_name]
        properties[param_name] = schema
        if param.default is inspect.Signature.empty:
            required.append(param_name)

    return {
        "type": "function",
        "function": {
            "name": func.__name__,
            "description": description,
            "parameters": {
                "type": "object",
                "properties": properties,
                "required": required,
            },
        },
    }


def tool(func: Callable[..., Any]) -> Callable[..., Any]:
    # 注册工具,函数本身原样返回
    schema = _build_schema(func)
    registered = Tool(
        name=schema["function"]["name"],
        description=schema["function"]["description"],
        func=func,
        parameters=schema,
        category=func.__module__.rsplit(".", 1)[-1],
    )
    if registered.name in _TOOLS:
        raise ValueError(f"工具重名: {registered.name}")
    _TOOLS[registered.name] = registered
    return func


def register_tool(func: Callable[..., Any], *, name: str | None = None) -> None:
    # 编程方式注册工具(用于闭包/带状态的内置工具)
    schema = _build_schema(func)
    if name:
        schema["function"]["name"] = name
        # name 也必须与函数名一致,运行时按 name 分发
    registered = Tool(
        name=schema["function"]["name"],
        description=schema["function"]["description"],
        func=func,
        parameters=schema,
        category="builtin",
    )
    if registered.name in _TOOLS:
        raise ValueError(f"工具重名: {registered.name}")
    _TOOLS[registered.name] = registered


def get_tools() -> dict[str, Tool]:
    return dict(_TOOLS)


def get_tool_schemas() -> list[dict[str, Any]]:
    return [t.parameters for t in _TOOLS.values()]


def get_tool(name: str) -> Tool | None:
    return _TOOLS.get(name)


def clear_tools() -> None:
    # 清空注册表,仅测试用
    _TOOLS.clear()

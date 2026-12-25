# MCP 服务器入口:把 @tool 注册表暴露为 MCP 工具(stdio 传输)
# 注意:stdio 模式下 stdout 是协议通道,任何日志只能写 stderr

from __future__ import annotations

import asyncio
import sys

import mcp.types as types
from mcp.server.lowlevel import Server
from mcp.server.stdio import stdio_server

import offibot.tools  # noqa: F401  导入即完成工具注册
from offibot.core.skill import SkillLoader, make_skill_tools
from offibot.tools import base as tool_registry


async def _list_tools(_: object, __: object) -> types.ListToolsResult:
    # OpenAI 格式 schema -> MCP 格式:inputSchema 取 parameters 部分
    return types.ListToolsResult(
        tools=[
            types.Tool(
                name=t.name,
                description=t.description,
                inputSchema=t.parameters["function"]["parameters"],
            )
            for t in tool_registry.get_tools().values()
        ]
    )


async def _call_tool(_: object, params: types.CallToolRequestParams) -> types.CallToolResult:
    # 工具报错时把错误文本作为结果返回,让宿主侧模型看到后自行修正,
    # 而不是直接抛 MCP 协议错误终止调用
    name = params.name
    tool = tool_registry.get_tool(name)
    if tool is None:
        result = f"错误: 未注册的工具 '{name}'"
    else:
        try:
            result = tool.run(**(params.arguments or {}))
        except TypeError as exc:
            result = f"工具参数不匹配({exc}),请核对工具的参数定义后重试。"
        except Exception as exc:
            result = f"工具执行出错: {type(exc).__name__}: {exc}"
    return types.CallToolResult(content=[types.TextContent(type="text", text=result)])


app = Server("offibot", on_list_tools=_list_tools, on_call_tool=_call_tool)


async def _serve() -> None:
    # 技能工具(list_skills / load_skill)在服务器启动时注册
    make_skill_tools(SkillLoader())
    async with stdio_server() as (reader, writer):
        await app.run(reader, writer, app.create_initialization_options())


def main() -> None:
    # Windows 控制台默认 GBK,强制 UTF-8 避免协议/中文乱码
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8")
        except (AttributeError, OSError):
            pass
    asyncio.run(_serve())

# Offibot 命令行入口
# 默认(不带子命令)或 mcp:启动 MCP 服务器;tools / skills 为只读调试子命令

from __future__ import annotations

import argparse
import sys
from pathlib import Path

# 导入 tools 包以触发工具注册
import offibot.tools  # noqa: F401
from offibot.core.skill import SkillLoader
from offibot.tools import base as tool_registry


def cmd_mcp(_: argparse.Namespace) -> int:
    from offibot.mcp_server import main as serve

    serve()
    return 0


def cmd_skills(args: argparse.Namespace) -> int:
    loader = SkillLoader(
        extra_dirs=[Path(args.skills_dir)] if args.skills_dir else None
    )
    print(loader.catalog())
    return 0


def cmd_tools(_: argparse.Namespace) -> int:
    for name, t in sorted(tool_registry.get_tools().items()):
        desc = t.description.splitlines()[0] if t.description else ""
        print(f"- {name} ({t.category}): {desc}")
    return 0


def main(argv: list[str] | None = None) -> int:
    # Windows 控制台默认 GBK,强制 UTF-8 避免中文乱码
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8")
        except (AttributeError, OSError):
            pass

    parser = argparse.ArgumentParser(
        prog="offibot",
        description="Offibot —— Office MCP 服务器",
    )
    parser.add_argument("--skills-dir", help="额外的技能目录(默认: 包内 skills/ 和工作目录 skills/)")
    sub = parser.add_subparsers(dest="command")

    sub.add_parser("mcp", help="启动 MCP 服务器(默认)").set_defaults(func=cmd_mcp)
    skills_parser = sub.add_parser("skills", help="查看可用技能")
    skills_parser.add_argument("--skills-dir", dest="skills_dir", help="额外的技能目录")
    skills_parser.set_defaults(func=cmd_skills)
    sub.add_parser("tools", help="查看已注册工具").set_defaults(func=cmd_tools)

    args = parser.parse_args(argv)
    if args.command is None:  # 不带子命令时默认启动 MCP 服务器
        args.func = cmd_mcp
    return args.func(args)

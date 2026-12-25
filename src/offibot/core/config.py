# 全局配置:工作目录约定(.output / .offibot)
# 纯工具,零配置:LLM 由宿主(如 CherryStudio)提供,Offibot 不需要任何 API Key

from __future__ import annotations

import os
import sys
from pathlib import Path


def app_root() -> Path:
    # 应用根目录:开发环境 = 项目根目录;PyInstaller 打包后 = exe 所在目录
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parents[3]


def workspace_root() -> Path:
    # 工作目录:OFFIBOT_WORKSPACE 优先;未设置时回退到 exe 所在目录(开发环境即项目根),
    # 产物自包含,删掉目录即完全卸载,不向系统其他位置残留文件
    env = os.environ.get("OFFIBOT_WORKSPACE", "").strip()
    if env:
        return Path(env).expanduser()
    return app_root()


def app_output_dir() -> Path:
    # 生成文件的默认输出根目录:.output
    return workspace_root() / ".output"


def app_work_dir() -> Path:
    # 内部数据目录(模型草稿区):.offibot
    return workspace_root() / ".offibot"

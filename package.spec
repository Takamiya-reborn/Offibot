# PyInstaller 打包配置（单 exe 发布）：`.\build.ps1` 或 `uv run python -m PyInstaller package.spec --noconfirm`
# onefile 模式：全部依赖打进 dist/offibot.exe，用户拿到单个文件即用；
# 代价是每次启动要解压到临时目录，冷启动比目录模式慢数秒。
import os

ROOT = os.path.abspath(SPECPATH)

datas = [
    # ↓↓↓ 项目专属资产：需要打进 exe 的数据文件/目录加在这里，没有可留空列表 ↓↓↓
    # 内置技能文档，运行时由 SkillLoader 按路径读取
    (os.path.join(ROOT, "src", "offibot", "assets"), "offibot/assets"),
    # ↑↑↑ 项目专属资产 ↑↑↑
]

hiddenimports = []

a = Analysis(
    [os.path.join(ROOT, "src", "offibot", "__main__.py")],
    pathex=[os.path.join(ROOT, "src")],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data)

# onefile：binaries/datas 全部并入 EXE，不产生 COLLECT 目录
exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="offibot",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=True,  # stdio MCP 服务器，需要保留控制台句柄
    icon=None,
)

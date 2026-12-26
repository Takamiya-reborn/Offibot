# Offibot

Office MCP 服务器:把 Word(.docx)/ Excel(.xlsx)/ PowerPoint(.pptx)文件操作以 MCP 工具的形式暴露出来,可轻量接入 CherryStudio、Claude Desktop 等任意支持 MCP 的客户端。LLM 由宿主客户端提供,Offibot 只负责文件操作。

## 接入 MCP 客户端

CherryStudio、Claude Desktop 等支持 stdio MCP 的客户端配置结构相同,以 CherryStudio 为例(设置 → MCP 服务器 → 从 JSON 导入,粘贴整段配置):

```json
{
  "mcpServers": {
    "@offibot/office": {
      "command": "<offibot.exe 的路径>"
    }
  }
}
```

- `command`:exe 的实际路径(见下方「打包为 exe」);JSON 中路径写 `/` 或转义的 `\\`
- 无需其他配置:生成的文件默认保存在 exe 所在目录;想换位置时可选设置 `env.OFFIBOT_WORKSPACE`
- 开发调试时可不打包,用 uv 直接启动源码:

```json
{
  "mcpServers": {
    "@offibot/office-dev": {
      "command": "uv",
      "args": ["--directory", "<项目路径>", "run", "offibot"]
    }
  }
}
```

- 接入后即可在对话中直接说"创建一个记录团队分工的 Excel 表",模型会自动调用对应工具

## 工作目录约定

所有路径都相对 **工作目录**(`OFFIBOT_WORKSPACE` 环境变量;未设置时为 exe 所在目录,开发环境为项目根目录):

| 路径                    | 用途                                                |
| ----------------------- | --------------------------------------------------- |
| `.output/docx`          | 生成的 Word 文件                                    |
| `.output/xlsx`          | 生成的 Excel 文件                                   |
| `.output/pptx`          | 生成的 PPT 文件                                     |
| `.offibot/drafts/`      | 模型草稿/中间文件(save_intermediate 等工具)         |
| `.offibot/attachments/` | 从对话框粘贴/发送的文件导入副本(import_file 工具)   |
| `skills/`               | 自定义技能目录,放入 `.md` 文件即被自动识别,无需重启 |

只传文件名时,生成文件按扩展名自动归档到对应 `.output` 子目录;工具返回值会包含实际保存路径。`.offibot` 不影响最终产出,可随时整体删除。

## 自定义技能(可选)

在工作目录新建 `skills` 文件夹,放入 `.md` 技能文件:

```markdown
---
name: my-skill
description: 技能用途一句话(模型靠它决定何时加载)
---

技能正文:具体的工作流程、格式要求、注意事项……
```

模型通过内置的 `list_skills` / `load_skill` 工具按需加载技能内容。

## 开发者指南

### 结构

```
src/offibot/
├── cli.py                # 命令行入口(默认/ mcp 启动服务器;tools / skills 调试用)
├── mcp_server.py         # MCP 服务器(stdio):注册表 -> MCP 工具
├── core/
│   ├── config.py         # 工作目录约定(.output / .offibot)与 .env 加载
│   └── skill.py          # 技能加载器(skills/*.md 的调用接口)
├── tools/
│   ├── base.py           # @tool 装饰器 + 注册表(自动生成 JSON Schema)+ 路径解析
│   ├── docx_tools.py     # Word 工具(read 含文本框/outline;copy 复制模板;create 支持 style_spec 与表格属性行;replace/insert/delete 原位编辑保样式)
│   ├── xlsx_tools.py     # Excel 工具
│   ├── pptx_tools.py     # PowerPoint 工具
│   └── workspace_tools.py # 草稿区/附件/产出区工具(import_file/save/read/list/delete/clear_cache)
└── assets/
    └── skills/           # 内置技能 markdown(随包打包)
```

技能搜索顺序:包内 `assets/skills/` → 工作目录 `skills/` → `--skills-dir` 指定的目录。

### 快速开始

```bash
uv sync
uv run offibot tools   # 查看已注册工具
uv run offibot skills  # 查看可用技能
```

### 用 MCP Inspector 调试

```bash
npx @modelcontextprotocol/inspector uv run offibot
```

打开终端里给出的地址,即可在浏览器中查看工具列表并实际调用工具。

### 添加工具

在 `src/offibot/tools/` 新建模块,用 `@tool` 装饰函数,然后在 `tools/__init__.py` 中 import 该模块即可,会被自动暴露为 MCP 工具。参数类型注解和 docstring 会自动生成 JSON Schema:

```python
from offibot.tools.base import tool

@tool
def my_tool(path: str, limit: int = 10) -> str:
    """工具描述(模型据此决定何时调用)。

    Args:
        path: 参数说明
        limit: 参数说明
    """
    ...
    return "结果文本"
```

### 添加技能

在 `src/offibot/assets/skills/`(随程序打包)或工作目录 `skills/` 下写 `.md` 文件,格式见上文「自定义技能」。

### 打包为 offibot.exe

```powershell
.\build.ps1
```

脚本内部执行 `uv run python -m PyInstaller package.spec --noconfirm`,产物为 `dist/offibot.exe`。打包配置在 [package.spec](package.spec) 中维护:通过 `collect_data_files("offibot")` 把 `assets/skills/` 下的技能一起打进 exe。CherryStudio 的 `command` 直接填 exe 路径即可。

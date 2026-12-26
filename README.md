# Offibot

Office MCP 服务器:把 Word / Excel / PowerPoint 文件操作以 MCP 工具暴露,接入 CherryStudio、Claude Desktop 等任意支持 MCP 的客户端。LLM 由宿主提供,Offibot 只负责文件操作。

## 接入

打包:`.\build.ps1` → `dist/offibot.exe`(打包配置在 [package.spec](package.spec),内置技能随包打入)。

```json
{
  "mcpServers": {
    "@offibot/office": {
      "command": "<offibot.exe 的路径>"
    }
  }
}
```

开发调试用源码启动,不打包:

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

JSON 中路径写 `/` 或转义的 `\\`。

## 工作目录

所有路径相对工作目录(`OFFIBOT_WORKSPACE` 环境变量;未设置时为 exe 所在目录,开发环境为项目根):

- `.output/{docx,xlsx,pptx}/` — 最终产出;只传文件名时按扩展名自动归档
- `.offibot/` — drafts 草稿区、attachments 导入的附件(import_file);中间产物,可整体删除
- `skills/*.md` — 自定义技能,热加载,同名覆盖内置技能,`_` 开头的文件跳过

## 开发

```bash
uv sync
uv run offibot tools    # 查看已注册工具
uv run offibot skills   # 查看可用技能
npx @modelcontextprotocol/inspector uv run offibot   # MCP Inspector 调试
```

- 新工具:在 `src/offibot/tools/` 用 `@tool` 装饰函数(类型注解 + docstring 自动生成 JSON Schema,docstring 首行 = 工具描述,`Args:` 段 = 参数说明),在 `tools/__init__.py` import 即注册
- 新技能:内置放 `src/offibot/assets/skills/`,或工作目录 `skills/`;`.md` 文件用 frontmatter 写 `name` / `description`,缺省取文件名和正文首行

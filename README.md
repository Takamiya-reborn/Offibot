# Offibot

[drpaper](https://github.com/Takamiya-reborn/DrPaper) 工具组的附属 Office 操作工具:把 Word / Excel / PowerPoint 文件操作以 MCP 工具暴露,注册名 `@drpaper/offibot`。与主服务 `@drpaper/master` 接入同一个 MCP 宿主,编排和 LLM 都由宿主提供——对话里完成检索、起草后,把 DrPaper 的交接物(全文 Markdown、文献列表、PPT 大纲)交给 Offibot 的工具排版成 docx / xlsx / pptx。同样兼容任意 MCP 客户端独立使用。

## 注册名

MCP 服务注册名统一为 `@drpaper/offibot`,沿用 DrPaper 工具组的 `@drpaper/*` 注册约定。

## 接入

打包:`.\build.ps1` → `dist/offibot.exe`(打包配置在 [package.spec](package.spec),内置技能随包打入)。

`dist/offibot.exe` 是一个 stdio MCP 服务器;`@drpaper/master` 的接入配置见 [DrPaper 仓库](https://github.com/Takamiya-reborn/DrPaper)。宿主客户端配置示例:

```json
{
  "mcpServers": {
    "@drpaper/offibot": {
      "command": "<offibot.exe 的路径>"
    }
  }
}
```

JSON 中路径写 `/` 或转义的 `\\`。统一用打包版:客户端只配上面这一个入口,改了 `src/` 代码后先重新打包再重启,exe 里才是最新工具。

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

## 脚手架维护

本仓由 [DrPaperSeed](https://github.com/Takamiya-reborn/DrPaperSeed) 模板生成（见根目录 `.copier-answers.yml`）。模板升级后在仓库根目录运行 `uvx copier update`；冲突取舍：打包层（pyproject / build.ps1 / package.spec / .gitignore）采纳模板，业务代码层保留现状。

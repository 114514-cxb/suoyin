# 缩印（suoyin）

一个跨平台的 Agent Skills 技能：把 Word `.docx` 文档压成高密度三栏小字版式，并自动清理代码之外的多余空格与装饰符号。

本仓库遵循 [Agent Skills](https://agentskills.io) 的文件夹规范：技能目录里有 `SKILL.md`，可选 `scripts/` 等资源。同一份技能可以用于 OpenAI Codex、WorkBuddy、豆包开放平台、DeepSeek Harness（DSH）以及其他兼容 Agent Skills 的智能体。

## 主要功能

- 全文中文、西文字体统一为 **宋体**，字号 **5 磅**（不是“五号字”）。
- 字符缩放 **100%**，固定行距 **9 磅**。
- 每个节 **3 栏**（等宽），段前段后 **0**，左对齐、无缩进。
- 关闭 Word 的中英文/数字自动间距，并取消网格行距影响。
- 覆盖正文、表格、文本框、页眉页脚、脚注尾注、批注、公式，以及图表/SmartArt/艺术字文本。
- 自动删除代码之外的多余空格、中英文间空格、装饰性特殊符号，并清理由删除符号留下的空段。
- 通过代码样式、等宽字体、反引号和围栏识别代码；代码中的空格、缩进和符号保留。

## 通用性设计

- **Agent Skills 开放格式**：`name`、`description` 是各平台通用的核心字段；`metadata.display_name` / `metadata.display_description` 供豆包开放平台展示使用，其他平台可忽略。
- **不依赖平台专有工具**：技能正文不调用 DSH、Codex、WorkBuddy 或豆包的任何专用工具名。
- **零第三方依赖**：运行脚本只需要 Python 3.10+ 标准库，不需要 `pip install`，也不依赖 `python-docx` 或 `lxml`。
- **单文件复制版**：`suoyin-single-file.md` 同时包含规则和完整脚本源码，方便复制到不同环境。
- **平台安装说明**：下节按宿主给出目录位置。

## 安装

技能目录是 `suoyin/`，它的根目录必须包含 `SKILL.md`。把整个 `suoyin/` 文件夹放到对应宿主的 skills 目录即可；如果宿主有“导入 Skill”/“上传 Skill”按钮，也可以选择这个文件夹或其压缩包。

| 宿主 | 放置位置 | 说明 |
|---|---|---|
| OpenAI Codex | 项目：`<repo>/.agents/skills/suoyin/`；用户：`~/.agents/skills/suoyin/` | 部分 Codex CLI/版本也读取 `.codex/skills/suoyin/` 或 `~/.codex/skills/suoyin/`；以本机 `/skills` 或官方文档为准。 |
| WorkBuddy | 项目：`.codebuddy/skills/suoyin/`；用户：`~/.codebuddy/skills/suoyin/` | 可在 Settings → Skills 中查看、导入和管理；旧版 WorkBuddy Code 的路径可能是 `.workbuddycode/Skills/`。 |
| 豆包开放平台 | 按平台规范上传/发布技能包 | 技能根目录包含 `SKILL.md`，目录名与 `name`（`suoyin`）一致；展示信息已写入 `metadata`。 |
| DeepSeek Harness（DSH） | 用户：`~/.dsh/skills/suoyin/`；项目：`<project>/.dsh/skills/suoyin/` | 重启或刷新会话后，技能目录会出现 `suoyin`。 |
| 其他 Agent Skills 宿主 | 放入宿主的 skills 目录 | 只要支持“文件夹 + SKILL.md”即可；名称使用 `suoyin`。 |

> 平台目录名和加载规则可能随版本变化，请以各宿主当前文档为准。技能本身不写死任何宿主的路径。

### 单文件复制版

如果只想复制一个文件，使用 [`suoyin-single-file.md`](suoyin-single-file.md)。它包含完整规则和脚本源码，适合粘贴到会话、保存为 `SKILL.md` 或作为可复制的提示词包。使用时按文件开头说明先把文末内嵌脚本保存为 `suoyin.py`。若某平台只接受文件夹式技能，则把本文件保存为 `suoyin/SKILL.md`，并把脚本放到 `suoyin/scripts/suoyin.py`。

## 依赖

- Python **3.10+**
- 全部使用标准库，**无需安装第三方包**

如果宿主有多个 Python，优先选择版本不低于 3.10 且能执行 `zipfile`、`xml.etree.ElementTree` 的解释器。

## 使用

安装后，在任意支持该技能的会话里说“用缩印技能处理 `文档.docx`”即可。

也可以直接运行脚本：

```bash
python3 scripts/suoyin.py "文档.docx" -o "文档_缩印.docx"
```

Windows 或只提供 `python` 的环境，把 `python3` 换成 `python`；也可以使用 `py -3`。

常用参数：

| 参数 | 作用 |
|---|---|
| `-o, --output` | 指定输出 `.docx`；默认 `<原名>_缩印.docx` |
| `--no-clean` | 只调整版式，不清理文字 |
| `--force-clean` | 忽略已清理标记，强制重新清理 |
| `--report` | 写出 JSON 清理报告 |
| `--overwrite` | 覆盖已有输出文件 |

脚本不会修改原文件。处理完成后会在 Word 设置中写入内部标记 `suoyinCleanVersion`，以后再次处理同一输出时会跳过文字清理，以免误删已经变成宋体 5 磅的内联代码中的空格。

## 注意事项

- 仅支持 `.docx`；`.doc` 请先另存为 `.docx`，PDF 需要先找到可编辑源文件。
- 完全没有任何代码样式、等宽字体或反引号标记的代码，可能被当作普通文本清理。运行前请先检查，必要时给代码区域套用代码样式或加上反引号。
- 纯 ASCII 装饰分隔行（如 `***`、`---`）脚本不自动判断，可人工确认后删除。
- 自动编号/项目符号的编号定义保持不动；只清理正文中手打的特殊符号。
- 未闭合的代码围栏不会被自动保护。
- 如果宿主不能执行 Python，智能体应使用自身提供的等价 Word/OOXML 编辑能力完成规则，并说明未运行脚本；不要把文档内容降级成纯文本。
- 详细规则与限制见 [`SKILL.md`](SKILL.md)。

## 文件结构

```text
suoyin/
  SKILL.md
  README.md
  suoyin-single-file.md
  scripts/
    suoyin.py
  .gitignore
```

## 参考

- [Agent Skills 开放规范](https://agentskills.io)
- [OpenAI Codex Agent Skills 文档](https://developers.openai.com/codex/skills)
- [WorkBuddy Skills 文档](https://www.workbuddy.ai/docs/zh/ide/Features/Skills)
- [WorkBuddy 用户级 skills 目录](https://www.tencentcloud.com/document/product/1316/84446)
- [豆包开放平台技能开发规范](https://open.feishu.cn/document/doubao-developer-guide/skill-development-specification)

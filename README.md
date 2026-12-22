# 缩印（suoyin）

DeepSeek Harness（DSH）的「缩印」排版技能。把 Word 文档压成高密度三栏小字版式，并自动清理代码之外的多余空格与装饰符号。

## 主要功能

- 全文中文、西文字体统一为 **宋体**，字号 **5 磅**（不是“五号字”）。
- 字符缩放 **100%**，固定行距 **9 磅**。
- 每个节 **3 栏**（等宽），段前段后 **0**，左对齐、无缩进。
- 关闭 Word 的中英文/数字自动间距，并取消网格行距影响。
- 覆盖正文、表格、文本框、页眉页脚、脚注尾注、批注、公式，以及图表/SmartArt/艺术字文本。
- 自动删除代码之外的多余空格、中英文间空格、装饰性特殊符号，并清理由删除符号留下的空段。
- 通过代码样式、等宽字体、反引号和围栏识别代码；代码中的空格、缩进和符号保留。

## 安装

### 方式一：目录技能（推荐）

将本仓库的 `SKILL.md` 和 `scripts/` 一起复制到 DSH 的用户技能目录：

```text
~/.dsh/skills/suoyin/
  SKILL.md
  scripts/
    suoyin.py
```

Windows 下通常是 `C:\Users\<用户名>\.dsh\skills\suoyin\`。重启或刷新会话后，技能目录会出现 `suoyin`。

### 方式二：单文件复制版

复制 [`suoyin-single-file.md`](suoyin-single-file.md) 即可；其中包含完整规则和脚本源码。若用于 DSH，将它保存为：

```text
~/.dsh/skills/suoyin.md
```

并按照文件开头的说明执行。不要同时安装目录版和单文件版，避免同名冲突。

## 依赖

- Python 3.10+
- `lxml`

DSH 环境下建议使用 `load_workspace_dependencies` 返回的 Python（已带 `lxml`）。独立使用时：

```bash
python -m pip install -r requirements.txt
```

## 使用

安装后，在 DSH 会话里说“用缩印技能处理 `文档.docx`”即可。

也可以直接运行脚本：

```bash
python -X utf8 scripts/suoyin.py "文档.docx" -o "文档_缩印.docx"
```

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
- 详细规则与限制见 [`SKILL.md`](SKILL.md)。

## 文件结构

```text
suoyin/
  README.md
  SKILL.md
  requirements.txt
  suoyin-single-file.md
  scripts/
    suoyin.py
```

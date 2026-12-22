---
name: suoyin
description: 缩印排版：把 Word 文档全文设为宋体 5 磅、字符缩放 100%、固定 9 磅行距、3 栏、段前段后 0、左对齐、无缩进，并清理代码之外的多余空格和装饰性特殊符号。用于用户要求“缩印”“缩印排版”、三栏小字压缩版面时。
metadata:
  display_name: 缩印
  display_description: 将 Word 文档排成宋体 5 磅、100% 缩放、固定 9 磅行距、3 栏、左对齐无缩进的缩印版式，并清理代码之外的多余空格与装饰符号。
---

# 缩印（suoyin）

> **单文件复制版**：本文件包含完整规则和内嵌脚本源码，适合直接复制、粘贴，或放入任意 Agent Skills 宿主的技能目录。
> 使用前先把文末“内嵌脚本”整段保存为 `suoyin.py`，再按“执行”章节运行。若宿主只接受文件夹式技能，请把本文件保存为 `suoyin/SKILL.md`，并将脚本放到 `suoyin/scripts/suoyin.py`。


把 Word 文档排成高密度缩印版式，并清理代码之外的多余空白和装饰符号。本技能遵循 Agent Skills 文件夹规范，不依赖任何特定智能体平台；只要宿主能读写文件并执行 Python，就可以使用。

## 固定版式（必须全部满足）

- **字体**：中文“宋体”，西文字体也必须是“宋体”。
  - OOXML：`w:rFonts` 的 `ascii`、`hAnsi`、`eastAsia`、`cs` 全设为 `宋体`；清除主题字体属性；`w:hint="eastAsia"`。
- **字号**：数值 **5 磅**，不是中文“五号”（10.5 磅）。
  - OOXML：`w:sz w:val="10"`、`w:szCs w:val="10"`（半磅值 10）。
- **字体缩放**：**100%**。
  - OOXML：`w:rPr/w:w w:val="100"`；删除 `w:fitText`。
- **行距**：**固定值 9 磅**。
  - OOXML：`w:spacing w:line="180" w:lineRule="exact"`。
- **段前/段后**：均为 **0 磅**，并关闭自动段前/段后间距。
- **栏数**：**3 栏**，等宽。
  - OOXML：每个 `w:sectPr` 的 `w:cols` 设 `w:num="3"`、`w:equalWidth="1"`，删除自定义的 `w:col` 宽度子项。
  - 不改变纸张大小和页边距，除非用户另行要求。
- **对齐**：**左对齐**。`w:jc w:val="left"`。
- **缩进**：**无缩进**。`w:ind` 的悬挂、首行、左、右及字符缩进全部清零。
- **中英文自动间距**：关闭 Word 的“自动调整中文与西文的间距”和“自动调整中文与数字的间距”，即 `w:autoSpaceDE="0"`、`w:autoSpaceDN="0"`。同时设置 `w:snapToGrid="0"`，避免文档网格影响固定行距。

版式（字体、字号、缩放、行距、对齐、缩进）覆盖全文：正文、表格、文本框、页眉、页脚、脚注/尾注、批注、词汇表文档，以及图表/SmartArt/艺术字中的文本。正文公式（OMML）按代码类内容保护，只统一字体字号，不清洗其中字符。图表、SmartArt、艺术字中的 DrawingML 文本只统一字体字号，不做空格和符号清理。

## 文本清理（除代码外）

先识别代码，再清理普通文本：

- **代码类保护对象**：带代码/源码/程序/preformatted/verbatim/macro 等样式的段落或字符；使用 Consolas、Courier New、Menlo、Monaco、Cascadia、等宽字体等的 run；Markdown 反引号包裹的 `inline code`；成对的 ``` 或 ~~~ 围栏代码块；公式。
- 代码内容中的空格、缩进、特殊符号全部保留。代码只改字体和字号，不改内容。
- 普通文本删除：
  - 段首、段尾空格，连续多个空格，NBSP、全角空格、零宽字符等（制表符保留）。
  - 中文与英文/数字之间的空格，以及中文标点两侧的空格。
  - 表情符号、星号类装饰、箭头、几何图形、带圈数字/字母、装饰符号（Dingbats）、私有区字符等纯装饰符号，以及手打的 `w:sym` 符号。
  - 因删除符号产生的孤立空格；整段只含被删符号时删除该空段。
- 普通文本保留：
  - 基本的中英文标点、货币符号、百分号、常见数学运算符、单位等有语义的字符。
  - 英文单词之间的单个必要空格（例如 `Hello world`），以及英文标点后的必要空格。
- 若特殊符号与空格混排，按上下文删除符号及其附带空格；纯 ASCII 装饰分隔行（如 `***`、`---`）脚本不自动判断，人工确认后删除即可。

**代码保护的边界**：脚本用样式、等宽字体、反引号和成对围栏来识别代码。若文档中的代码没有任何上述特征，先给代码区域套用代码样式或加上反引号，再执行清理；否则它可能被当作普通文本清理。未闭合的围栏不会被自动保护。自动编号/项目符号的编号定义不动，只清理正文中手打的符号。

## 执行

脚本源码在本文件末尾的“内嵌脚本”中。运行前先把它保存为临时文件 `suoyin.py`；只需要 **Python 3.10+ 标准库**，不需要安装第三方包。

```text
python3 "<已保存的 suoyin.py 路径>" "<input.docx>" -o "<output.docx>" [--overwrite] [--report "<report.json>"]
```

- Windows 或只提供 `python` 的环境，把 `python3` 换成 `python`；也可使用 `py -3`。
- 先确认输入文件存在，再运行脚本；不要修改或覆盖原文件，除非用户明确同意。
- 如果宿主禁止执行命令或没有 Python，使用该宿主自带的等价 `.docx`/OOXML 编辑能力按本文件规则处理，并在交付时说明未能运行脚本；不要用纯文本改写冒充 Word 排版。
- 默认输出为 `<原名>_缩印.docx`，不覆盖原文件；只有明确允许覆盖时才加 `--overwrite`。
- 默认会做版式 + 文本清理；`--no-clean` 只改版式。
- 脚本会在 Word 设置里写入 `suoyinCleanVersion` 标记，防止对已经清理过的文件重复清理而误伤已变为宋体 5 磅的内联代码。确需重新清理时使用 `--force-clean`，并先确认代码有样式/反引号等持久标记。
- 命令会对已经带标记的输入跳过清理并打印 `cleanup_skipped_already_cleaned`；这只跳过清理，版式仍会重新应用。
- 输入必须是 `.docx`。`.doc` 先另存为 `.docx`；PDF 不能这样编辑，只能处理其源 Word 文件。

## 检查交付

1. 打开输出命令摘要与 JSON 报告，确认 `cleanup_applied`、删除的空格/符号数量，并检查 `removed_symbols` 中是否有不应删除的语义符号。
2. 抽查代码块和内联代码：空格、缩进、符号是否还在。
3. 确认版式：5 磅（`w:sz=10`）、宋体、`w:w=100`、固定 9 磅行距（`w:line=180`、`exact`）、3 栏、段前段后 0、左对齐、无缩进、`autoSpaceDE/DN=0`。
4. 若人工补删了脚本不判断的 ASCII 装饰行或调整了代码，使用 `--no-clean` 再运行一次以重新套用排版，然后复核。
5. 最终只交付输出文件，保留原文件不变；向用户报告输出路径、清理统计和仍需人工确认的边界情况。

## 内嵌脚本（完整源码）

运行前将下面代码块原样保存为 `suoyin.py`，然后按上面的“执行”章节运行。

````python
#!/usr/bin/env python3
"""Apply the 缩印 (microprint) layout to a Word .docx.

Default output format:
  * Chinese and Western text: 宋体, 5 pt, character scale 100%
  * exact 9 pt line spacing, 0 pt before/after
  * 3 equal-width columns in every section
  * left aligned, no indentation
  * redundant spaces and decorative symbols outside code removed

The original file is never modified unless the caller explicitly points the
output at a different path and then replaces it.  Word text lives in several
parts of a .docx package, so this tool edits the relevant XML parts directly
instead of using python-docx's body-only API.

Requires Python 3.10+ and uses only the standard library, so the same script
works in Codex, WorkBuddy, 豆包, DSH, and other Agent Skills hosts that can run
Python.  Original XML namespace prefixes are preserved because Word's
mc:Ignorable attribute refers to them by name.
"""

from __future__ import annotations

import argparse
import io
import json
import os
import re
import sys
import tempfile
import unicodedata
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path
from typing import Iterator
from xml.sax.saxutils import quoteattr

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
XML_NS = "http://www.w3.org/XML/1998/namespace"

FONT_NAME = "宋体"
FONT_SIZE_HALF_POINTS = "10"  # 5 pt
LINE_HEIGHT_TWIPS = "180"  # 9 pt
LINE_RULE = "exact"
COLUMN_COUNT = "3"
CHARACTER_SCALE = "100"  # percent


def wtag(name: str) -> str:
    return f"{{{W_NS}}}{name}"


def atag(name: str) -> str:
    return f"{{{A_NS}}}{name}"


def mtag(name: str) -> str:
    return f"{{{M_NS}}}{name}"


def local_name(element: ET.Element) -> str:
    tag = element.tag
    if not isinstance(tag, str):
        return ""
    return tag.rsplit("}", 1)[-1]


def parse_xml(data: bytes) -> tuple[ET.Element, dict[str, str]]:
    """Parse an XML part and remember its original namespace prefixes."""
    ns_map: dict[str, str] = {}
    root: ET.Element | None = None
    try:
        for event, elem in ET.iterparse(
            io.BytesIO(data), events=("start-ns", "start")
        ):
            if event == "start-ns":
                prefix, uri = elem
                ns_map.setdefault(prefix, uri)
            elif event == "start" and root is None:
                root = elem
    except ET.ParseError as exc:
        raise ValueError(f"invalid XML part: {exc}") from exc
    if root is None:
        raise ValueError("empty XML part")
    return root, ns_map


def serialize_xml(root: ET.Element, ns_map: dict[str, str]) -> bytes:
    """Serialize while keeping the original prefix declarations on the root.

    Word's mc:Ignorable attribute references namespace prefixes by name.  The
    standard library drops declarations that are not used by an element or
    attribute name, so those declarations are injected back explicitly.
    """
    for prefix, uri in ns_map.items():
        if prefix.lower() in ("xml", "xmlns"):
            continue
        try:
            ET.register_namespace(prefix, uri)
        except ValueError:
            pass

    body = ET.tostring(root, encoding="utf-8", xml_declaration=False)
    match = re.search(br"<[^>]+>", body)
    if match:
        root_tag = match.group(0)
        declared = {
            (item.group(1) or b"").decode("ascii", "ignore")
            for item in re.finditer(
                br"xmlns(?::([A-Za-z_][A-Za-z0-9_.-]*))?=", root_tag
            )
        }
        additions: list[str] = []
        for prefix, uri in ns_map.items():
            if prefix.lower() in ("xml", "xmlns") or prefix in declared:
                continue
            if prefix:
                additions.append(f" xmlns:{prefix}={quoteattr(uri)}")
            else:
                additions.append(f" xmlns={quoteattr(uri)}")
        if additions:
            insert_at = match.end() - (2 if root_tag.endswith(b"/>") else 1)
            rebuilt = (
                root_tag[:insert_at]
                + "".join(additions).encode("utf-8")
                + root_tag[insert_at:]
            )
            body = body[: match.start()] + rebuilt + body[match.end() :]

    return (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        + body
    )


# OOXML child order.  Word can be strict about this order, so newly created
# property elements are inserted at the schema-correct position.
RPR_ORDER = [
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike",
    "dstrike", "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid",
    "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz",
    "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign",
    "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath",
    "rPrChange",
]
PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
    "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs",
    "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
    "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
    "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents",
    "suppressOverlap", "jc", "textDirection", "textAlignment",
    "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr",
    "pPrChange",
]
SECTPR_ORDER = [
    "footnotePr", "endnotePr", "type", "pgSz", "pgMar", "paperSrc", "pgBorders",
    "lnNumType", "pgNumType", "cols", "formProt", "vAlign", "noEndnote",
    "titlePg", "textDirection", "bidi", "rtlGutter", "docGrid",
    "printerSettings", "sectPrChange",
]
STYLE_ORDER = [
    "name", "aliases", "basedOn", "next", "link", "autoRedefine", "hidden",
    "uiPriority", "semiHidden", "unhideWhenUsed", "qFormat", "locked",
    "personal", "personalCompose", "personalReply", "rsid", "pPr", "rPr",
    "tblPr", "trPr", "tcPr", "tblStylePr", "styleChange",
]
DOCDEFAULTS_ORDER = ["rPrDefault", "pPrDefault"]
A_RPR_ORDER = [
    "ln", "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill",
    "effectLst", "effectDag", "highlight", "uLnTx", "uLn", "uFillTx", "uFill",
    "latin", "ea", "cs", "sym", "hlinkClick", "hlinkMouseOver", "rtl", "extLst",
]

# In word/settings.xml, w:docVars appears after these elements and before the
# remaining settings children.  Keeping the insertion point schema-correct
# avoids asking Word to repair the file.
SETTINGS_AFTER_DOCVARS = {
    "rsids", "mathPr", "themeFontLang", "clrSchemeMapping",
    "doNotIncludeSubdocsInStats", "doNotAutoCompressPictures", "forceUpgrade",
    "captions", "readModeInkLockDown", "smartTagType", "schemaLibrary",
    "shapeDefaults", "doNotEmbedSmartTags", "decimalSymbol", "listSeparator",
}

CLEAN_MARKER_NAME = "suoyinCleanVersion"
CLEAN_MARKER_VALUE = "1"

# Paragraph indentation attributes defined by WordprocessingML.  All of them
# are cleared before writing explicit zero left/right/first-line values.
INDENT_ATTRIBUTES = (
    "left", "right", "firstLine", "hanging", "start", "end", "leftChars",
    "rightChars", "firstLineChars", "hangingChars", "startChars", "endChars",
)

CODE_STYLE_HINTS = (
    "code", "代码", "源码", "程序", "preformat", "verbatim", "macro", "宏",
    "program", "monospace", "等宽",
)

MONO_FONT_RE = re.compile(
    r"consolas|courier|menlo|monaco|cascadia|inconsolata|iosevka|fixedsys|"
    r"lucida console|lucida sans typewriter|typewriter|ocr a|terminal|hack|"
    r"source code pro|fira code|andale mono|jetbrains mono|ubuntu mono|"
    r"ibm plex mono|sf mono|roboto mono|droid sans mono|liberation mono|"
    r"noto sans mono|sarasa mono|victor mono|anonymous pro|pragmata|"
    r"dejavu sans mono|monospace|mono\b",
    re.IGNORECASE,
)

FENCE_OPEN_RE = re.compile(r"^\s*(`{3,}|~{3,})")
FENCE_CLOSE_RE = re.compile(r"^\s*(`{3,}|~{3,})\s*$")

# Wrappers and embedded objects that must not be discarded when an otherwise
# empty paragraph is removed after symbol cleanup.
RESIDUAL_LOCAL_NAMES = {
    "drawing", "pict", "object", "fldChar", "instrText", "footnoteReference",
    "endnoteReference", "commentReference", "footnoteRef", "endnoteRef", "br",
    "cr", "tab", "sym", "ruby", "oMath", "oMathPara", "txbxContent",
    "noBreakHyphen", "softHyphen", "hyperlink", "fldSimple", "sdt", "ins", "del",
    "smartTag", "customXml", "bookmarkStart", "bookmarkEnd", "commentRangeStart",
    "commentRangeEnd",
}

CLOSE_PUNCT = set(".,;:!?%)]}")
OPEN_PUNCT = set("([{")

STORY_PART_RE = re.compile(
    r"^word/(?:document|header\d*|footer\d*|footnotes|endnotes|comments|"
    r"glossary/document)\.xml$"
)
CHART_PART_RE = re.compile(r"^word/charts/chart[^/]*\.xml$")
DIAGRAM_PART_RE = re.compile(r"^word/diagrams/data[^/]*\.xml$")
STYLE_PART_RE = re.compile(r"^word/styles(?:WithEffects)?\.xml$")


@dataclass
class Stats:
    code_paragraphs: int = 0
    code_runs: int = 0
    spaces_removed: int = 0
    symbols_removed: int = 0
    symbol_counter: Counter = field(default_factory=Counter)
    paragraphs_removed: int = 0
    runs_formatted: int = 0
    paragraphs_formatted: int = 0
    sections_formatted: int = 0
    cleanup_skipped_already_cleaned: bool = False

    def as_dict(self) -> dict:
        return {
            "code_paragraphs_detected": self.code_paragraphs,
            "code_runs_detected": self.code_runs,
            "spaces_removed": self.spaces_removed,
            "symbols_removed": self.symbols_removed,
            "removed_symbols": dict(sorted(self.symbol_counter.items())),
            "empty_symbol_paragraphs_removed": self.paragraphs_removed,
            "runs_formatted": self.runs_formatted,
            "paragraphs_formatted": self.paragraphs_formatted,
            "sections_formatted": self.sections_formatted,
            "cleanup_skipped_already_cleaned": self.cleanup_skipped_already_cleaned,
        }


@dataclass(frozen=True)
class StyleRecord:
    style_id: str
    style_type: str
    name: str
    based_on: str | None
    fonts: tuple[str, ...]


def insert_ordered(parent: ET.Element, child: ET.Element, order: list[str]) -> ET.Element:
    """Insert ``child`` before the first known child that should follow it."""
    rank = {name: index for index, name in enumerate(order)}
    child_rank = rank.get(local_name(child), len(order))
    for index, existing in enumerate(parent):
        if rank.get(local_name(existing), len(order)) > child_rank:
            parent.insert(index, child)
            return child
    parent.append(child)
    return child


def ensure_child(parent: ET.Element, tag: str, order: list[str]) -> ET.Element:
    child = parent.find(tag)
    if child is None:
        child = ET.Element(tag)
        insert_ordered(parent, child, order)
    return child


def extract_fonts(rpr: ET.Element | None) -> tuple[str, ...]:
    if rpr is None:
        return ()
    fonts_el = rpr.find(wtag("rFonts"))
    if fonts_el is None:
        return ()
    values: list[str] = []
    for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
        value = fonts_el.get(wtag(attr))
        if value:
            values.append(value)
    return tuple(dict.fromkeys(values))


def style_name_marks_code(name: str) -> bool:
    lowered = (name or "").lower().replace("_", " ").replace("-", " ")
    return any(hint in lowered for hint in CODE_STYLE_HINTS)


def is_monospace_font(name: str) -> bool:
    return bool(name and MONO_FONT_RE.search(name.strip().strip("\"'")))


class StyleBook:
    """The subset of word/styles.xml needed for code detection."""

    def __init__(self, root: ET.Element | None = None):
        self._styles: dict[str, StyleRecord] = {}
        self.default_fonts: tuple[str, ...] = ()
        self.default_paragraph_style: str | None = None
        self.default_character_style: str | None = None
        if root is not None:
            self._load(root)

    def _load(self, root: ET.Element) -> None:
        doc_defaults = root.find(wtag("docDefaults"))
        if doc_defaults is not None:
            rpr_default = doc_defaults.find(wtag("rPrDefault"))
            if rpr_default is not None:
                self.default_fonts = extract_fonts(rpr_default.find(wtag("rPr")))

        for style in root.findall(wtag("style")):
            style_id = style.get(wtag("styleId"))
            if not style_id:
                continue
            name_el = style.find(wtag("name"))
            name = name_el.get(wtag("val")) if name_el is not None else style_id
            based_el = style.find(wtag("basedOn"))
            based = based_el.get(wtag("val")) if based_el is not None else None
            style_type = style.get(wtag("type")) or ""
            record = StyleRecord(
                style_id=style_id,
                style_type=style_type,
                name=name or style_id,
                based_on=based,
                fonts=extract_fonts(style.find(wtag("rPr"))),
            )
            self._styles[style_id] = record
            if style.get(wtag("default")) in ("1", "true", "on"):
                if style_type == "paragraph":
                    self.default_paragraph_style = style_id
                elif style_type == "character":
                    self.default_character_style = style_id

    def chain(self, style_id: str | None) -> Iterator[StyleRecord]:
        seen: set[str] = set()
        current = style_id
        while current and current not in seen:
            seen.add(current)
            record = self._styles.get(current)
            if record is None:
                break
            yield record
            current = record.based_on

    def style_is_code(self, style_id: str | None) -> bool:
        for record in self.chain(style_id):
            if style_name_marks_code(record.style_id) or style_name_marks_code(record.name):
                return True
        return False

    def chain_fonts(self, style_id: str | None) -> tuple[str, ...]:
        fonts: list[str] = []
        for record in self.chain(style_id):
            fonts.extend(record.fonts)
        return tuple(dict.fromkeys(fonts))


# ---------------------------------------------------------------------------
# Optical cleanup helpers


def is_cjk_char(ch: str) -> bool:
    cp = ord(ch)
    return (
        0x3400 <= cp <= 0x4DBF
        or 0x4E00 <= cp <= 0x9FFF
        or 0xF900 <= cp <= 0xFAFF
        or 0x20000 <= cp <= 0x2FA1F
        or 0x3040 <= cp <= 0x30FF
        or 0x31F0 <= cp <= 0x31FF
        or 0xAC00 <= cp <= 0xD7AF
        or 0x1100 <= cp <= 0x11FF
        or 0x3130 <= cp <= 0x318F
    )


def is_cjk_punctuation(ch: str) -> bool:
    cp = ord(ch)
    return (
        0x3001 <= cp <= 0x303F
        or 0xFF01 <= cp <= 0xFF0F
        or 0xFF1A <= cp <= 0xFF20
        or 0xFF3B <= cp <= 0xFF40
        or 0xFF5B <= cp <= 0xFF65
        or 0x2018 <= cp <= 0x201F
        or ch in "\u2026\u2014\u2013\u00b7"
    )


def is_special_symbol(ch: str) -> bool:
    """Return True for decorative/pictographic symbols outside code.

    Standard punctuation, currency signs, units and mathematical operators that
    carry meaning are kept.  Stars, arrows, emoji, dingbats, enclosed numbers,
    geometric bullets, invisible format characters and private-use glyphs are
    removed.
    """
    cp = ord(ch)
    if cp < 32:
        return False

    # Invisible controls and formatting characters.
    if ch in (
        "\u00ad", "\u180e", "\u200b", "\u200c", "\u200d", "\u200e", "\u200f",
        "\u202a", "\u202b", "\u202c", "\u202d", "\u202e", "\u2060", "\u2061",
        "\u2062", "\u2063", "\u2064", "\ufeff", "\u20e3",
    ):
        return True
    if 0xFE00 <= cp <= 0xFE0F or 0xE0100 <= cp <= 0xE01EF:
        return True

    # Emoji and pictographs, dingbats, decorative symbols and arrows.
    if 0x1F000 <= cp <= 0x1FAFF:
        return True
    if 0x2600 <= cp <= 0x27BF:
        return True
    if 0x2300 <= cp <= 0x23FF:
        return True
    if 0x2B00 <= cp <= 0x2BFF:
        return True
    if 0x2190 <= cp <= 0x21FF:
        return True
    if 0x27F0 <= cp <= 0x27FF or 0x2900 <= cp <= 0x297F:
        return True
    if 0x25A0 <= cp <= 0x25FF:
        return True

    # Enclosed numbers/letters such as ①, ⑴, ㈠ and circled digits.  CJK
    # compatibility units such as ㎡ are deliberately left alone.
    if 0x2460 <= cp <= 0x24FF:
        return True
    if 0x3200 <= cp <= 0x32FF:
        return True
    if 0x2776 <= cp <= 0x2793:  # dingbat circled digits (also covered above)
        return True

    # Musical notation and private-use glyphs.
    if 0x1D100 <= cp <= 0x1D1FF:
        return True
    if 0xE000 <= cp <= 0xF8FF or 0xF0000 <= cp <= 0xFFFFD or 0x100000 <= cp <= 0x10FFFD:
        return True

    if ch in "•‣◦⁃∙※〓":
        return True
    if ch == "\ufffd":
        return True

    category = unicodedata.category(ch)
    return category in {"Cf", "Co", "Cs", "Cn"}


@dataclass
class Atom:
    kind: str  # char | break | object
    ch: str = ""
    text_el: ET.Element | None = None
    protected: bool = False
    deleted: bool = False


def own_runs(paragraph: ET.Element) -> list[ET.Element]:
    """Runs belonging directly to this paragraph, excluding nested text boxes."""
    runs: list[ET.Element] = []

    def walk(element: ET.Element) -> None:
        for child in element:
            if child.tag == wtag("p"):
                continue
            if child.tag == wtag("r"):
                runs.append(child)
                continue
            walk(child)

    walk(paragraph)
    return runs


def direct_texts(run: ET.Element) -> list[ET.Element]:
    return [child for child in run if child.tag == wtag("t")]


def paragraph_text(paragraph: ET.Element) -> str:
    chunks: list[str] = []
    for run in own_runs(paragraph):
        for text_el in direct_texts(run):
            if text_el.text:
                chunks.append(text_el.text)
    return "".join(chunks)


def paragraph_style_id(paragraph: ET.Element, book: StyleBook) -> str | None:
    ppr = paragraph.find(wtag("pPr"))
    if ppr is not None:
        style_el = ppr.find(wtag("pStyle"))
        if style_el is not None:
            value = style_el.get(wtag("val"))
            if value:
                return value
    return book.default_paragraph_style


def run_style_id(run: ET.Element) -> str | None:
    rpr = run.find(wtag("rPr"))
    if rpr is not None:
        style_el = rpr.find(wtag("rStyle"))
        if style_el is not None:
            return style_el.get(wtag("val"))
    return None


def run_is_code(run: ET.Element, paragraph_style: str | None, book: StyleBook) -> bool:
    rpr = run.find(wtag("rPr"))
    char_style: str | None = None
    if rpr is not None:
        char_style = run_style_id(run)
        if char_style is not None and book.style_is_code(char_style):
            return True
        direct_fonts = extract_fonts(rpr)
        if direct_fonts:
            return any(is_monospace_font(font) for font in direct_fonts)
        if char_style is not None:
            char_fonts = book.chain_fonts(char_style)
            if char_fonts:
                return any(is_monospace_font(font) for font in char_fonts)

    paragraph_fonts = book.chain_fonts(paragraph_style)
    if paragraph_fonts:
        return any(is_monospace_font(font) for font in paragraph_fonts)
    return any(is_monospace_font(font) for font in book.default_fonts)


def detect_forced_code_paragraphs(
    root: ET.Element, book: StyleBook
) -> set[ET.Element]:
    """Paragraph ids treated as code as a whole."""
    paragraphs = list(root.iter(wtag("p")))
    forced: set[ET.Element] = set()
    texts: list[str] = []

    for paragraph in paragraphs:
        pstyle = paragraph_style_id(paragraph, book)
        if book.style_is_code(pstyle):
            forced.add(paragraph)
        texts.append(paragraph_text(paragraph))

    # Markdown-style fenced blocks.  Only complete pairs are protected; an
    # unmatched fence is left alone rather than swallowing the rest of the file.
    index = 0
    while index < len(paragraphs):
        text = texts[index]
        match = FENCE_OPEN_RE.match(text)
        if not match:
            index += 1
            continue

        marker = match.group(1)
        if text.find(marker, match.end()) != -1:
            forced.add(paragraphs[index])
            index += 1
            continue

        closing = None
        probe = index + 1
        while probe < len(paragraphs):
            close_match = FENCE_CLOSE_RE.match(texts[probe])
            if (
                close_match
                and close_match.group(1)[0] == marker[0]
                and len(close_match.group(1)) >= len(marker)
            ):
                closing = probe
                break
            probe += 1

        if closing is None:
            index += 1
            continue

        for position in range(index, closing + 1):
            forced.add(paragraphs[position])
        index = closing + 1

    return forced


def protect_inline_backticks(atoms: list[Atom]) -> None:
    start = 0
    for index in range(len(atoms) + 1):
        is_end = index == len(atoms)
        if not is_end and atoms[index].kind != "break":
            continue

        segment = atoms[start:index]
        backticks = [
            offset
            for offset, atom in enumerate(segment)
            if atom.kind == "char" and not atom.protected and atom.ch == "`"
        ]
        for pair in range(0, len(backticks) - 1, 2):
            left = backticks[pair]
            right = backticks[pair + 1]
            for offset in range(left, right + 1):
                atom = segment[offset]
                if atom.kind == "char":
                    atom.protected = True
        start = index + 1


def should_keep_space(previous: Atom | None, following: Atom | None) -> bool:
    if previous is None or following is None:
        return False
    if previous.kind == "break" or following.kind == "break":
        return False

    prev_state = previous.kind == "object"
    next_state = following.kind == "object"
    prev_ch = previous.ch if previous.kind == "char" else None
    next_ch = following.ch if following.kind == "char" else None

    if prev_ch is not None and (prev_ch.isspace() or is_cjk_char(prev_ch) or is_cjk_punctuation(prev_ch)):
        return False
    if next_ch is not None and (next_ch.isspace() or is_cjk_char(next_ch) or is_cjk_punctuation(next_ch)):
        return False
    if not prev_state and not next_state:
        if prev_ch in OPEN_PUNCT:
            return False
        if next_ch in CLOSE_PUNCT:
            return False
    return True


def normalize_whitespace(atoms: list[Atom], stats: Stats) -> None:
    live = [atom for atom in atoms if not atom.deleted]
    start = 0
    for index in range(len(live) + 1):
        is_end = index == len(live)
        if not is_end and live[index].kind != "break":
            continue

        segment = live[start:index]
        cursor = 0
        while cursor < len(segment):
            atom = segment[cursor]
            if atom.kind != "char" or atom.protected or not atom.ch.isspace():
                cursor += 1
                continue

            end = cursor
            while (
                end < len(segment)
                and segment[end].kind == "char"
                and not segment[end].protected
                and segment[end].ch.isspace()
            ):
                end += 1

            previous = segment[cursor - 1] if cursor > 0 else None
            following = segment[end] if end < len(segment) else None
            keep = should_keep_space(previous, following)
            if keep:
                segment[cursor].ch = " "
                for position in range(cursor + 1, end):
                    segment[position].deleted = True
                stats.spaces_removed += end - cursor - 1
            else:
                for position in range(cursor, end):
                    segment[position].deleted = True
                stats.spaces_removed += end - cursor
            cursor = end
        start = index + 1


def paragraph_has_residual(paragraph: ET.Element) -> bool:
    ppr = paragraph.find(wtag("pPr"))
    if ppr is not None and ppr.find(wtag("sectPr")) is not None:
        return True
    for element in paragraph.iter():
        if element is paragraph:
            continue
        if local_name(element) in RESIDUAL_LOCAL_NAMES:
            return True
    return False


def build_parent_map(root: ET.Element) -> dict[ET.Element, ET.Element]:
    return {child: parent for parent in root.iter() for child in parent}


def can_remove_paragraph(
    paragraph: ET.Element,
    parent_map: dict[ET.Element, ET.Element],
) -> bool:
    parent = parent_map.get(paragraph)
    if parent is None:
        return False
    return any(
        child is not paragraph and child.tag == wtag("p")
        for child in parent
    )


def mark_removed_symbol(atoms: list[Atom], stats: Stats) -> bool:
    removed = False
    for atom in atoms:
        if atom.kind != "char" or atom.protected or atom.deleted:
            continue
        if is_special_symbol(atom.ch):
            atom.deleted = True
            stats.symbols_removed += 1
            stats.symbol_counter[atom.ch] += 1
            removed = True
    return removed


def clean_normal_paragraph(
    paragraph: ET.Element,
    book: StyleBook,
    stats: Stats,
    parent_map: dict[ET.Element, ET.Element],
) -> bool:
    """Clean a non-code paragraph.  Return True when the paragraph is removed."""
    pstyle = paragraph_style_id(paragraph, book)
    atoms: list[Atom] = []
    removed_symbol_element = False

    for run in own_runs(paragraph):
        run_is_code_run = run_is_code(run, pstyle, book)
        if run_is_code_run:
            stats.code_runs += 1

        for child in run:
            if child.tag == wtag("t"):
                text = child.text or ""
                for char in text:
                    if not run_is_code_run and char.isspace():
                        char = " "
                    atoms.append(
                        Atom(
                            kind="char",
                            ch=char,
                            text_el=child,
                            protected=run_is_code_run,
                        )
                    )
            elif child.tag in (wtag("tab"), wtag("br"), wtag("cr")):
                atoms.append(Atom(kind="break"))
            elif child.tag == wtag("sym"):
                if run_is_code_run:
                    atoms.append(Atom(kind="object"))
                else:
                    font = child.get(wtag("font")) or "?"
                    char = child.get(wtag("char")) or "?"
                    run.remove(child)
                    stats.symbols_removed += 1
                    stats.symbol_counter[f"w:sym {font} {char}"] += 1
                    removed_symbol_element = True
            elif child.tag == wtag("rPr"):
                continue
            elif child.tag in (wtag("noBreakHyphen"), wtag("softHyphen")):
                atoms.append(Atom(kind="object", protected=True))
            else:
                atoms.append(Atom(kind="object", protected=True))

    protect_inline_backticks(atoms)
    removed_symbol_char = mark_removed_symbol(atoms, stats)
    had_symbol_removal = removed_symbol_element or removed_symbol_char
    normalize_whitespace(atoms, stats)

    # Rebuild each w:t from the characters that survived.  This lets cleanup
    # work across runs while retaining all original run/style containers.
    all_texts: list[ET.Element] = []
    for run in own_runs(paragraph):
        all_texts.extend(direct_texts(run))

    rebuilt: dict[int, list[str]] = {}
    for atom in atoms:
        if atom.deleted or atom.kind != "char" or atom.text_el is None:
            continue
        rebuilt.setdefault(id(atom.text_el), []).append(atom.ch)

    for text_el in all_texts:
        chars = rebuilt.get(id(text_el))
        if chars is None:
            new_text = ""
        else:
            new_text = "".join(chars)
        if new_text:
            text_el.text = new_text
            space_attr = f"{{{XML_NS}}}space"
            if new_text[0].isspace() or new_text[-1].isspace():
                text_el.set(space_attr, "preserve")
            else:
                text_el.attrib.pop(space_attr, None)
        else:
            parent = parent_map.get(text_el)
            if parent is not None:
                parent.remove(text_el)

    if not had_symbol_removal:
        return False

    remaining = "".join(
        (text_el.text or "")
        for run in own_runs(paragraph)
        for text_el in direct_texts(run)
    )
    if remaining:
        return False
    if paragraph_has_residual(paragraph):
        return False
    if not can_remove_paragraph(paragraph, parent_map):
        return False

    parent = parent_map.get(paragraph)
    if parent is not None:
        parent.remove(paragraph)
        stats.paragraphs_removed += 1
        return True
    return False


# ---------------------------------------------------------------------------
# Formatting helpers


def apply_run_properties(rpr: ET.Element) -> None:
    fonts = ensure_child(rpr, wtag("rFonts"), RPR_ORDER)
    for attr in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
        fonts.attrib.pop(wtag(attr), None)
    for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
        fonts.set(wtag(attr), FONT_NAME)
    fonts.set(wtag("hint"), "eastAsia")

    scale = ensure_child(rpr, wtag("w"), RPR_ORDER)
    scale.set(wtag("val"), CHARACTER_SCALE)

    for tag in ("sz", "szCs"):
        size = ensure_child(rpr, wtag(tag), RPR_ORDER)
        size.set(wtag("val"), FONT_SIZE_HALF_POINTS)

    for fit_text in rpr.findall(wtag("fitText")):
        rpr.remove(fit_text)


def apply_paragraph_properties(ppr: ET.Element, with_mark_rpr: bool) -> None:
    for tag in ("autoSpaceDE", "autoSpaceDN", "snapToGrid"):
        element = ensure_child(ppr, wtag(tag), PPR_ORDER)
        element.set(wtag("val"), "0")

    spacing = ensure_child(ppr, wtag("spacing"), PPR_ORDER)
    spacing.set(wtag("before"), "0")
    spacing.set(wtag("after"), "0")
    spacing.set(wtag("beforeLines"), "0")
    spacing.set(wtag("afterLines"), "0")
    spacing.set(wtag("beforeAutospacing"), "0")
    spacing.set(wtag("afterAutospacing"), "0")
    spacing.set(wtag("line"), LINE_HEIGHT_TWIPS)
    spacing.set(wtag("lineRule"), LINE_RULE)

    indentation = ensure_child(ppr, wtag("ind"), PPR_ORDER)
    for attr in INDENT_ATTRIBUTES:
        indentation.attrib.pop(wtag(attr), None)
    indentation.set(wtag("left"), "0")
    indentation.set(wtag("right"), "0")
    indentation.set(wtag("firstLine"), "0")

    alignment = ensure_child(ppr, wtag("jc"), PPR_ORDER)
    alignment.set(wtag("val"), "left")

    if with_mark_rpr:
        mark_rpr = ensure_child(ppr, wtag("rPr"), PPR_ORDER)
        apply_run_properties(mark_rpr)


def apply_section_columns(section: ET.Element) -> None:
    columns = ensure_child(section, wtag("cols"), SECTPR_ORDER)
    for col in columns.findall(wtag("col")):
        columns.remove(col)
    columns.set(wtag("num"), COLUMN_COUNT)
    columns.set(wtag("equalWidth"), "1")


def apply_drawing_run_properties(rpr: ET.Element) -> None:
    rpr.set("sz", "500")  # DrawingML uses 1/100 pt: 500 = 5 pt
    for tag in ("latin", "ea", "cs"):
        face = ensure_child(rpr, atag(tag), A_RPR_ORDER)
        face.set("typeface", FONT_NAME)


def format_story_root(root: ET.Element, is_document: bool, stats: Stats) -> None:
    for run in root.iter(wtag("r")):
        rpr = run.find(wtag("rPr"))
        if rpr is None:
            rpr = ET.Element(wtag("rPr"))
            run.insert(0, rpr)
        apply_run_properties(rpr)
        stats.runs_formatted += 1

    for paragraph in root.iter(wtag("p")):
        ppr = paragraph.find(wtag("pPr"))
        if ppr is None:
            ppr = ET.Element(wtag("pPr"))
            paragraph.insert(0, ppr)
        apply_paragraph_properties(ppr, with_mark_rpr=True)
        stats.paragraphs_formatted += 1

    if is_document:
        for section in root.iter(wtag("sectPr")):
            apply_section_columns(section)
            stats.sections_formatted += 1

    # Office Math text is protected from content cleanup, but still receives the
    # requested font and size.
    for math_run in root.iter(mtag("r")):
        rpr = math_run.find(wtag("rPr"))
        if rpr is None:
            rpr = ET.Element(wtag("rPr"))
            math_rpr = math_run.find(mtag("rPr"))
            math_run.insert(1 if math_rpr is not None else 0, rpr)
        apply_run_properties(rpr)

    # Chart, diagram and WordArt text is DrawingML, not WordprocessingML.
    for tag in ("rPr", "defRPr", "endParaRPr"):
        for rpr in root.iter(atag(tag)):
            apply_drawing_run_properties(rpr)


def apply_styles_root(root: ET.Element) -> None:
    doc_defaults = root.find(wtag("docDefaults"))
    if doc_defaults is None:
        doc_defaults = ET.Element(wtag("docDefaults"))
        root.insert(0, doc_defaults)

    rpr_default = ensure_child(doc_defaults, wtag("rPrDefault"), DOCDEFAULTS_ORDER)
    default_rpr = rpr_default.find(wtag("rPr"))
    if default_rpr is None:
        default_rpr = ET.SubElement(rpr_default, wtag("rPr"))
    apply_run_properties(default_rpr)

    ppr_default = ensure_child(doc_defaults, wtag("pPrDefault"), DOCDEFAULTS_ORDER)
    default_ppr = ppr_default.find(wtag("pPr"))
    if default_ppr is None:
        default_ppr = ET.SubElement(ppr_default, wtag("pPr"))
    apply_paragraph_properties(default_ppr, with_mark_rpr=False)

    for style in root.findall(wtag("style")):
        style_type = style.get(wtag("type"))
        if style_type == "numbering":
            # Keep list labels and bullet glyph fonts intact.
            continue

        rpr = ensure_child(style, wtag("rPr"), STYLE_ORDER)
        apply_run_properties(rpr)

        if style_type == "paragraph":
            ppr = ensure_child(style, wtag("pPr"), STYLE_ORDER)
            apply_paragraph_properties(ppr, with_mark_rpr=False)


# ---------------------------------------------------------------------------
# Package processing


def process_story(
    data: bytes,
    *,
    is_document: bool,
    do_clean: bool,
    book: StyleBook,
    stats: Stats,
) -> bytes:
    root, ns_map = parse_xml(data)

    if do_clean:
        parent_map = build_parent_map(root)
        forced_code = detect_forced_code_paragraphs(root, book)
        for paragraph in list(root.iter(wtag("p"))):
            if paragraph in forced_code:
                stats.code_paragraphs += 1
                stats.code_runs += len(own_runs(paragraph))
            else:
                clean_normal_paragraph(paragraph, book, stats, parent_map)

    format_story_root(root, is_document, stats)
    return serialize_xml(root, ns_map)


def process_styles(data: bytes) -> bytes:
    root, ns_map = parse_xml(data)
    apply_styles_root(root)
    return serialize_xml(root, ns_map)


def process_drawing_part(data: bytes, stats: Stats) -> bytes:
    root, ns_map = parse_xml(data)
    for tag in ("rPr", "defRPr", "endParaRPr"):
        for rpr in root.iter(atag(tag)):
            apply_drawing_run_properties(rpr)
    return serialize_xml(root, ns_map)


def has_clean_marker(settings_root: ET.Element) -> bool:
    for variable in settings_root.iter(wtag("docVar")):
        if (
            variable.get(wtag("name")) == CLEAN_MARKER_NAME
            and variable.get(wtag("val")) == CLEAN_MARKER_VALUE
        ):
            return True
    return False


def mark_settings_cleaned(settings_root: ET.Element) -> None:
    doc_vars = settings_root.find(wtag("docVars"))
    if doc_vars is None:
        doc_vars = ET.Element(wtag("docVars"))
        for index, child in enumerate(settings_root):
            if local_name(child) in SETTINGS_AFTER_DOCVARS:
                settings_root.insert(index, doc_vars)
                break
        else:
            settings_root.append(doc_vars)

    for variable in list(doc_vars.findall(wtag("docVar"))):
        if variable.get(wtag("name")) == CLEAN_MARKER_NAME:
            doc_vars.remove(variable)

    variable = ET.SubElement(doc_vars, wtag("docVar"))
    variable.set(wtag("name"), CLEAN_MARKER_NAME)
    variable.set(wtag("val"), CLEAN_MARKER_VALUE)


def iter_parts(zin: zipfile.ZipFile) -> Iterator[zipfile.ZipInfo]:
    for info in zin.infolist():
        yield info


def process_docx(
    input_path: Path,
    output_path: Path,
    *,
    do_clean: bool,
    overwrite: bool,
    force_clean: bool = False,
) -> Stats:
    if input_path.resolve() == output_path.resolve():
        raise ValueError("output must differ from input")
    if output_path.exists() and not overwrite:
        raise FileExistsError(
            f"output already exists: {output_path} (use --overwrite to replace it)"
        )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    stats = Stats()

    fd, temporary_name = tempfile.mkstemp(
        prefix=f".{output_path.stem}.",
        suffix=".tmp.docx",
        dir=str(output_path.parent),
    )
    os.close(fd)
    temporary_path = Path(temporary_name)

    try:
        with zipfile.ZipFile(input_path, "r") as zin:
            names = set(zin.namelist())
            if "word/document.xml" not in names:
                raise ValueError("not a Word .docx package: word/document.xml is missing")

            settings_root = None
            settings_ns: dict[str, str] = {}
            if "word/settings.xml" in names:
                settings_root, settings_ns = parse_xml(
                    zin.read("word/settings.xml")
                )

            already_cleaned = (
                settings_root is not None and has_clean_marker(settings_root)
            )
            effective_clean = do_clean
            if do_clean and already_cleaned and not force_clean:
                stats.cleanup_skipped_already_cleaned = True
                effective_clean = False

            styles_data = zin.read("word/styles.xml") if "word/styles.xml" in names else None
            style_root = None
            if styles_data is not None:
                style_root, _ = parse_xml(styles_data)
            book = StyleBook(style_root)

            with zipfile.ZipFile(temporary_path, "w") as zout:
                for info in iter_parts(zin):
                    name = info.filename
                    data = zin.read(name)

                    if name == "word/settings.xml" and effective_clean and settings_root is not None:
                        mark_settings_cleaned(settings_root)
                        data = serialize_xml(settings_root, settings_ns)
                    elif STYLE_PART_RE.match(name):
                        data = process_styles(data)
                    elif STORY_PART_RE.match(name):
                        data = process_story(
                            data,
                            is_document=(name == "word/document.xml"),
                            do_clean=effective_clean,
                            book=book,
                            stats=stats,
                        )
                    elif CHART_PART_RE.match(name) or DIAGRAM_PART_RE.match(name):
                        data = process_drawing_part(data, stats)

                    zout.writestr(info, data)

        os.replace(temporary_path, output_path)
    except BaseException:
        try:
            temporary_path.unlink(missing_ok=True)
        except OSError:
            pass
        raise

    return stats


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description=(
            "Apply the 缩印 layout to a Word .docx: 宋体 5 pt, 100% character "
            "scale, exact 9 pt line spacing, 3 columns, 0 pt before/after, left "
            "aligned, no indentation, and cleanup of redundant spaces and "
            "decorative symbols outside code."
        )
    )
    parser.add_argument("input", type=Path, help="source .docx file")
    parser.add_argument(
        "-o", "--output", type=Path,
        help="destination .docx (default: <name>_缩印.docx)",
    )
    parser.add_argument(
        "--no-clean", action="store_true",
        help="only apply layout; keep every space and symbol",
    )
    parser.add_argument(
        "--overwrite", action="store_true",
        help="replace an existing output file",
    )
    parser.add_argument(
        "--force-clean", action="store_true",
        help=(
            "clean even when the input carries the suoyin cleanup marker; "
            "use only when code is marked by style/backticks or you accept "
            "that previously formatted inline code may no longer be recognized"
        ),
    )
    parser.add_argument(
        "--report", type=Path,
        help="write a JSON report with cleanup statistics",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    source = args.input
    if not source.is_file():
        parser.error(f"input file not found: {source}")
    if source.suffix.lower() != ".docx":
        parser.error("input must be a .docx file; convert .doc first")

    destination = args.output
    if destination is None:
        destination = source.with_name(f"{source.stem}_缩印.docx")
    if args.report and args.report.resolve() in (
        source.resolve(),
        destination.resolve(),
    ):
        parser.error("--report must not point at the input or output .docx")

    try:
        stats = process_docx(
            source,
            destination,
            do_clean=not args.no_clean,
            overwrite=args.overwrite,
            force_clean=args.force_clean,
        )
    except FileExistsError as exc:
        sys.stderr.write(f"error: {exc}\n")
        return 3
    except (OSError, ValueError, zipfile.BadZipFile) as exc:
        sys.stderr.write(f"error: {exc}\n")
        return 2

    cleanup_applied = (not args.no_clean) and not stats.cleanup_skipped_already_cleaned
    report = {
        "input": str(source.resolve()),
        "output": str(destination.resolve()),
        "settings": {
            "font": FONT_NAME,
            "font_size_pt": 5,
            "character_scale_percent": 100,
            "line_spacing_pt": 9,
            "line_spacing_rule": "exact",
            "columns": 3,
            "space_before_pt": 0,
            "space_after_pt": 0,
            "alignment": "left",
            "indent": 0,
        },
        "cleanup_applied": cleanup_applied,
        **stats.as_dict(),
    }

    if args.report:
        try:
            args.report.parent.mkdir(parents=True, exist_ok=True)
            args.report.write_text(
                json.dumps(report, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )
        except OSError as exc:
            sys.stderr.write(f"error: could not write report: {exc}\n")
            return 4

    print(f"output: {destination}")
    print(f"cleanup_applied: {cleanup_applied}")
    if stats.cleanup_skipped_already_cleaned:
        print("cleanup_skipped_already_cleaned: true (use --force-clean to override)")
    print(f"code_paragraphs_detected: {stats.code_paragraphs}")
    print(f"code_runs_detected: {stats.code_runs}")
    print(f"spaces_removed: {stats.spaces_removed}")
    print(f"symbols_removed: {stats.symbols_removed}")
    print(f"empty_symbol_paragraphs_removed: {stats.paragraphs_removed}")
    if stats.symbol_counter:
        print("removed_symbols: " + json.dumps(dict(stats.symbol_counter), ensure_ascii=True))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
````

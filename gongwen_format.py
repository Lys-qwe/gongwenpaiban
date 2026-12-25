# -*- coding: utf-8 -*-
"""公文排版核心引擎。

依据《党政机关公文格式》(GB/T 9704-2012) 及用户提供的排版规范，
对 .docx 文档进行一键自动排版。

排版规范:
    标题:       方正小标宋简体, 二号(22pt), 居中
    职务姓名:   楷体-GB2312, 三号(16pt), 加粗, 居中
    时间:       Times New Roman, 三号(16pt), 加粗(视情况), 居中
    一级标题:   黑体, 三号(16pt)
    二级标题:   楷体-GB2312, 三号(16pt), 加粗
    三级标题:   仿宋-GB2312, 三号(16pt), 加粗
    正文:       仿宋-GB2312, 三号(16pt), 两端对齐, 首行缩进 2 字符
    行距:       固定值 28 磅
    页边距:     上 3cm, 下 2.8cm, 左 2.8cm, 右 2.8cm
    页码:       页脚外侧, 宋体, 四号(14pt), 形如 "- 1 -"
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

# ---------------------------------------------------------------------------
# 字号对照（中文字号 -> 磅值）
# ---------------------------------------------------------------------------
SIZE_ER_HAO = Pt(22)      # 二号
SIZE_SAN_HAO = Pt(16)     # 三号
SIZE_SI_HAO = Pt(14)      # 四号

FONT_TITLE = "方正小标宋简体"
FONT_KAI = "楷体-GB2312"
FONT_HEI = "黑体"
FONT_FANGSONG = "仿宋-GB2312"
FONT_SONG = "宋体"
FONT_TNR = "Times New Roman"

LINE_SPACING_PT = 28.0

MARGIN_TOP_CM = 3.0
MARGIN_BOTTOM_CM = 2.8
MARGIN_LEFT_CM = 2.8
MARGIN_RIGHT_CM = 2.8

# 段落类型常量
TITLE = "title"
AUTHOR = "author"        # 职务姓名
DATE = "date"            # 时间
H1 = "h1"
H2 = "h2"
H3 = "h3"
BODY = "body"
BLANK = "blank"

TYPE_LABELS = {
    TITLE: "标题",
    AUTHOR: "职务姓名",
    DATE: "时间",
    H1: "一级标题",
    H2: "二级标题",
    H3: "三级标题",
    BODY: "正文",
    BLANK: "空行",
}

# 各类型的格式定义: (中文字体, 西文字体, 字号, 是否加粗, 对齐, 首行缩进字符数)
# 对齐/缩进为 None 表示规范未作要求，保持原文段落设置不变。
FORMATS = {
    TITLE:   (FONT_TITLE,    FONT_TITLE, SIZE_ER_HAO,  False, WD_ALIGN_PARAGRAPH.CENTER,   0),
    AUTHOR:  (FONT_KAI,      FONT_KAI,   SIZE_SAN_HAO, True,  WD_ALIGN_PARAGRAPH.CENTER,   0),
    DATE:    (FONT_TNR,      FONT_TNR,   SIZE_SAN_HAO, True,  WD_ALIGN_PARAGRAPH.CENTER,   0),
    H1:      (FONT_HEI,      FONT_HEI,   SIZE_SAN_HAO, False, None,                         None),
    H2:      (FONT_KAI,      FONT_KAI,   SIZE_SAN_HAO, True,  None,                         None),
    H3:      (FONT_FANGSONG, FONT_FANGSONG, SIZE_SAN_HAO, True, None,                       None),
    BODY:    (FONT_FANGSONG, FONT_FANGSONG, SIZE_SAN_HAO, False, WD_ALIGN_PARAGRAPH.JUSTIFY, 2),
    BLANK:   (FONT_FANGSONG, FONT_FANGSONG, SIZE_SAN_HAO, False, None,                       None),
}

# 显式标记，允许在原文中用 【标题】/【一级】 等强制指定段落类型
EXPLICIT_MARKS = {
    "【标题】": TITLE,
    "【职务】": AUTHOR,
    "【姓名】": AUTHOR,
    "【时间】": DATE,
    "【日期】": DATE,
    "【一级】": H1,
    "【二级】": H2,
    "【三级】": H3,
    "【正文】": BODY,
}

_RE_H1 = re.compile(r"^[一二三四五六七八九十百]+[、．.]")
_RE_H2 = re.compile(r"^[（(][一二三四五六七八九十百]+[）)]")
_RE_H2_NUM = re.compile(r"^\d+\.\d+(?![\d.])")
_RE_H3 = re.compile(r"^\d+[.．、]")
_RE_H3_NUM = re.compile(r"^\d+\.\d+\.\d+")
_RE_DATE = re.compile(r"^\s*\d{4}\s*年(\s*\d{1,2}\s*月)?(\s*\d{1,2}\s*日)?\s*$")
_RE_DATE_CN = re.compile(r"^[〇零一二三四五六七八九十]{2,4}年")
_RE_SENTENCE_END = re.compile(r"[。！？；;!?]$")


@dataclass
class FormatResult:
    """排版结果统计。"""
    input_path: str
    output_path: str
    total: int = 0
    counts: dict = None

    def __post_init__(self):
        if self.counts is None:
            self.counts = {k: 0 for k in TYPE_LABELS}

    def summary(self) -> str:
        parts = [f"{TYPE_LABELS[k]} {v}" for k, v in self.counts.items() if v]
        return f"共处理 {self.total} 个段落：" + "、".join(parts)


# ---------------------------------------------------------------------------
# 底层 XML 工具
# ---------------------------------------------------------------------------
def _get_or_add(parent, tag):
    el = parent.find(qn(tag))
    if el is None:
        el = OxmlElement(tag)
        parent.append(el)
    return el


def set_run_font(run, east_asia: str, ascii_font: str = None,
                 size: Pt = SIZE_SAN_HAO, bold: bool = False) -> None:
    """设置 run 的中西文字体、字号、加粗。

    python-docx 的 font.name 只写 ascii/hAnsi，中文字体必须写 w:eastAsia。
    """
    ascii_font = ascii_font or east_asia
    rPr = run._element.get_or_add_rPr()

    rFonts = _get_or_add(rPr, "w:rFonts")
    for attr, value in (("w:ascii", ascii_font), ("w:hAnsi", ascii_font),
                        ("w:eastAsia", east_asia), ("w:cs", ascii_font)):
        rFonts.set(qn(attr), value)

    # 字号（半磅单位）
    sz_val = str(int(round(size.pt * 2)))
    for tag in ("w:sz", "w:szCs"):
        _get_or_add(rPr, tag).set(qn("w:val"), sz_val)

    # 加粗
    for tag in ("w:b", "w:bCs"):
        el = _get_or_add(rPr, tag)
        if bold:
            el.set(qn("w:val"), "1")
        else:
            el.set(qn("w:val"), "0")


def set_first_line_indent_chars(paragraph, chars: int) -> None:
    """按"字符"设置首行缩进（w:firstLineChars，单位 1/100 字符）。"""
    pPr = paragraph._p.get_or_add_pPr()
    ind = _get_or_add(pPr, "w:ind")
    # 清除磅值缩进，避免与字符缩进冲突
    for attr in ("w:firstLine", "w:hanging", "w:left", "w:right", "w:leftChars", "w:rightChars"):
        if ind.get(qn(attr)) is not None:
            del ind.attrib[qn(attr)]
    if chars:
        ind.set(qn("w:firstLineChars"), str(int(chars * 100)))
    elif ind.get(qn("w:firstLineChars")) is not None:
        del ind.attrib[qn("w:firstLineChars")]


def set_paragraph_format(paragraph, ptype: str) -> None:
    """按段落类型应用段落级格式（规范未要求的对齐/缩进保持原文不变）。"""
    _, _, _, _, alignment, indent_chars = FORMATS[ptype]
    pf = paragraph.paragraph_format
    if alignment is not None:
        pf.alignment = alignment
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(LINE_SPACING_PT)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    if indent_chars is not None:
        set_first_line_indent_chars(paragraph, indent_chars)


def set_page_margins(document) -> None:
    for section in document.sections:
        section.top_margin = Cm(MARGIN_TOP_CM)
        section.bottom_margin = Cm(MARGIN_BOTTOM_CM)
        section.left_margin = Cm(MARGIN_LEFT_CM)
        section.right_margin = Cm(MARGIN_RIGHT_CM)
        # 页脚距边界，保证页码位于版心下沿之外
        section.footer_distance = Cm(1.5)
        section.header_distance = Cm(1.5)


def _add_page_field(paragraph) -> None:
    """插入 "- PAGE -" 页码域。"""
    run = paragraph.add_run("- ")
    set_run_font(run, FONT_SONG, FONT_SONG, SIZE_SI_HAO, False)

    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rFonts.set(qn(attr), FONT_SONG)
    rPr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(SIZE_SI_HAO.pt * 2)))
    rPr.append(sz)
    r.append(rPr)
    t = OxmlElement("w:t")
    t.text = "1"
    r.append(t)
    fld.append(r)
    paragraph._p.append(fld)

    run = paragraph.add_run(" -")
    set_run_font(run, FONT_SONG, FONT_SONG, SIZE_SI_HAO, False)


def setup_page_numbers(document) -> None:
    """设置奇偶页不同的"外侧"页码：奇数页靠右、偶数页靠左。"""
    settings = document.settings.element
    if settings.find(qn("w:evenAndOddHeaders")) is None:
        settings.append(OxmlElement("w:evenAndOddHeaders"))

    for section in document.sections:
        section.different_first_page_header_footer = False
        for footer, align in ((section.footer, WD_ALIGN_PARAGRAPH.RIGHT),
                              (section.even_page_footer, WD_ALIGN_PARAGRAPH.LEFT)):
            footer.is_linked_to_previous = False
            # 清空页脚已有内容
            for p in list(footer.paragraphs):
                p._element.getparent().remove(p._element)
            p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
            p.alignment = align
            pf = p.paragraph_format
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            set_first_line_indent_chars(p, 0)
            _add_page_field(p)


# ---------------------------------------------------------------------------
# 段落识别
# ---------------------------------------------------------------------------
def classify(text: str, index: int, non_empty_index: int,
             mark: str | None = None) -> str:
    """识别段落类型。

    mark 为显式标记（若存在则优先采用）。
    index 为在全文中的序号，non_empty_index 为在非空段落中的序号。
    """
    if mark:
        return EXPLICIT_MARKS[mark]

    s = text.strip()
    if not s:
        return BLANK

    # 首个非空段落：短、无句末标点 -> 标题
    if non_empty_index == 0 and len(s) <= 60 and not _RE_SENTENCE_END.search(s):
        return TITLE

    if _RE_H1.match(s) and len(s) <= 60:
        return H1
    if _RE_H2.match(s) and len(s) <= 60:
        return H2
    if _RE_H2_NUM.match(s) and len(s) <= 60:
        return H2
    if _RE_H3_NUM.match(s) and len(s) <= 60:
        return H3
    if _RE_H3.match(s) and len(s) <= 60:
        return H3

    # 文首区域的日期 / 职务姓名
    if non_empty_index <= 3 and len(s) <= 40:
        if _RE_DATE.match(s) or _RE_DATE_CN.match(s):
            return DATE
        if not _RE_SENTENCE_END.search(s) and not re.search(r"[，,、：:]", s):
            return AUTHOR

    return BODY


def _strip_mark(text: str):
    for mark in EXPLICIT_MARKS:
        if text.startswith(mark):
            return text[len(mark):], mark
    return text, None


def format_document(input_path: str | Path, output_path: str | Path,
                    bold_date: bool = True) -> FormatResult:
    """对 docx 执行排版，返回统计结果。"""
    input_path = Path(input_path)
    output_path = Path(output_path)
    if not input_path.exists():
        raise FileNotFoundError(f"找不到输入文件: {input_path}")
    if input_path.suffix.lower() not in (".docx",):
        raise ValueError("仅支持 .docx 格式，请先将 .doc 另存为 .docx")
    output_path.parent.mkdir(parents=True, exist_ok=True)

    doc = Document(str(input_path))
    set_page_margins(doc)
    setup_page_numbers(doc)

    result = FormatResult(str(input_path), str(output_path))
    non_empty_index = 0

    for index, paragraph in enumerate(doc.paragraphs):
        raw = paragraph.text
        text, mark = _strip_mark(raw)
        ptype = classify(text, index, non_empty_index, mark)
        if ptype != BLANK:
            non_empty_index += 1

        # 移除显式标记文本
        if mark:
            for run in list(paragraph.runs):
                if mark in run.text:
                    run.text = run.text.replace(mark, "", 1)
                    break
            else:
                if paragraph.runs:
                    paragraph.runs[0].text = paragraph.runs[0].text.lstrip()

        east, ascii_font, size, bold, _, _ = FORMATS[ptype]
        if ptype == DATE:
            bold = bold_date

        set_paragraph_format(paragraph, ptype)
        if not paragraph.runs and paragraph.text:
            paragraph.add_run(paragraph.text)
        for run in paragraph.runs:
            set_run_font(run, east, ascii_font, size, bold)

        result.total += 1
        result.counts[ptype] += 1

    # 表格内的文字统一按正文处理
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    east, ascii_font, size, bold, _, _ = FORMATS[BODY]
                    for run in paragraph.runs:
                        set_run_font(run, east, ascii_font, size, bold)

    doc.save(str(output_path))
    return result


if __name__ == "__main__":
    import sys
    if len(sys.argv) >= 3:
        r = format_document(sys.argv[1], sys.argv[2])
        print(r.summary())
        print("输出:", r.output_path)
    else:
        print("用法: python gongwen_format.py <输入.docx> <输出.docx>")

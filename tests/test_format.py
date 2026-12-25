# -*- coding: utf-8 -*-
"""生成样例公文并验证排版结果。"""

from pathlib import Path
import sys

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Pt

from gongwen_format import (format_document, TYPE_LABELS, FORMATS,
                            LINE_SPACING_PT)

ROOT = Path(__file__).resolve().parent.parent
SAMPLE = ROOT / "tests" / "样例公文.docx"
OUTPUT = ROOT / "tests" / "样例公文_排版结果.docx"

SAMPLE_LINES = [
    "关于加强机关公文格式规范化管理的通知",
    "办公室主任  张三",
    "2026年12月25日",
    "一、总体要求",
    "为统一机关公文格式，提升公文办理质量，现就有关事项通知如下。",
    "（一）适用范围",
    "本通知适用于各处室起草、印发的各类正式公文。",
    "1. 字体与字号",
    "正文统一使用仿宋-GB2312 三号字，标题层级按规范区分。",
    "（二）页面设置",
    "上边距 3 厘米，下边距 2.8 厘米，左右边距各 2.8 厘米。",
    "二、工作要求",
    "各处室应当严格执行本规范，不得自行变更字体和行距。",
]


def make_sample():
    SAMPLE.parent.mkdir(parents=True, exist_ok=True)
    doc = Document()
    for line in SAMPLE_LINES:
        doc.add_paragraph(line)
    doc.save(str(SAMPLE))
    print("已生成样例:", SAMPLE)


def _font_of(run):
    rPr = run._element.find(qn("w:rPr"))
    if rPr is None:
        return None
    rFonts = rPr.find(qn("w:rFonts"))
    sz = rPr.find(qn("w:sz"))
    b = rPr.find(qn("w:b"))
    return {
        "eastAsia": rFonts.get(qn("w:eastAsia")) if rFonts is not None else None,
        "ascii": rFonts.get(qn("w:ascii")) if rFonts is not None else None,
        "size_pt": int(sz.get(qn("w:val"))) / 2 if sz is not None else None,
        "bold": b is not None and b.get(qn("w:val")) == "1",
    }


def verify():
    result = format_document(SAMPLE, OUTPUT)
    print(result.summary())

    doc = Document(str(OUTPUT))
    sec = doc.sections[0]
    cm = lambda v: round(v.cm, 2)
    assert cm(sec.top_margin) == 3.0, "上边距错误"
    assert cm(sec.bottom_margin) == 2.8, "下边距错误"
    assert cm(sec.left_margin) == 2.8, "左边距错误"
    assert cm(sec.right_margin) == 2.8, "右边距错误"
    print("OK 页边距:", cm(sec.top_margin), cm(sec.bottom_margin),
          cm(sec.left_margin), cm(sec.right_margin))

    assert doc.settings.element.find(qn("w:evenAndOddHeaders")) is not None, "未启用奇偶页页脚"
    assert sec.footer.paragraphs[0].alignment == 2, "奇数页页码未右对齐"
    assert sec.even_page_footer.paragraphs[0].alignment == 0, "偶数页页码未左对齐"
    flds = sec.footer._element.findall(".//" + qn("w:fldSimple"))
    assert flds and "PAGE" in flds[0].get(qn("w:instr")), "页脚缺少 PAGE 域"
    print("OK 页码: 奇偶页外侧, 含 PAGE 域")

    expected_types = ["title", "author", "date", "h1", "body", "h2",
                      "body", "h3", "body", "h2", "body", "h1", "body"]
    assert len(doc.paragraphs) == len(expected_types), "段落数变化"

    for p, ptype in zip(doc.paragraphs, expected_types):
        east, ascii_font, size, bold, align, indent = FORMATS[ptype]
        pf = p.paragraph_format
        assert abs(pf.line_spacing.pt - LINE_SPACING_PT) < 0.01, f"行距错误: {p.text}"
        if align is not None:
            assert pf.alignment == align, f"对齐错误: {p.text}"
        else:
            assert pf.alignment is None, f"规范未要求对齐，不应强加: {p.text}"
        pPr = p._p.find(qn("w:pPr"))
        ind = pPr.find(qn("w:ind")) if pPr is not None else None
        chars = int(ind.get(qn("w:firstLineChars"))) / 100 if ind is not None and ind.get(qn("w:firstLineChars")) else 0
        if indent is not None:
            assert chars == indent, f"缩进错误 {p.text}: {chars} != {indent}"
        else:
            assert chars == 0, f"规范未要求缩进，不应强加: {p.text}"
        for run in p.runs:
            f = _font_of(run)
            assert f and f["eastAsia"] == east, f"中文字体错误 {p.text}: {f}"
            assert f["ascii"] == ascii_font, f"西文字体错误 {p.text}: {f}"
            assert f["size_pt"] == size.pt, f"字号错误 {p.text}: {f}"
            assert f["bold"] == (bold or (ptype == "date")), f"加粗错误 {p.text}: {f}"
    print("OK 逐段校验: 字体/字号/加粗/对齐/缩进/行距 全部符合规范")
    print("OK 标题类未强加对齐/缩进, 正文为两端对齐+首行缩进2字符")
    print("OK 输出:", OUTPUT)
    return result


if __name__ == "__main__":
    make_sample()
    verify()

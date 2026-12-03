# -*- coding: utf-8 -*-
"""
3180 · S4-TRAIN-026 运营主管速查卡 生成脚本

确定性生成：内容只来自 content/card.yaml，不使用随机数、不使用时间戳，
同样的数据源多次运行得到逐字节相同的 PDF 与 PPTX。

产物：
  output/card.pdf   A4 双面速查卡（正反面各一页）
  output/card.pptx  A4 竖版可编辑源文件（两页）
"""
from __future__ import annotations

import argparse
import os
import sys
from pathlib import Path

import yaml

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfbase.pdfmetrics import registerFontFamily
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, PageBreak, HRFlowable,
)

BASE = Path(__file__).resolve().parent.parent
DEFAULT_DATA = BASE / "content" / "card.yaml"
DEFAULT_OUT = BASE / "output"

FONT_PATH = "C:/Windows/Fonts/msyh.ttc"
FONT_BOLD_PATH = "C:/Windows/Fonts/msyhbd.ttc"
FONT_NAME = "CJK"
FONT_BOLD_NAME = "CJK-Bold"


def register_fonts() -> None:
    """注册并嵌入中文字体，确保 PDF 文本可被提取。"""
    if os.path.exists(FONT_PATH):
        pdfmetrics.registerFont(TTFont(FONT_NAME, FONT_PATH, subfontIndex=0))
    else:
        from reportlab.pdfbase.cidfonts import UnicodeCIDFont
        pdfmetrics.registerFont(UnicodeCIDFont("STSong-Light"))
    if os.path.exists(FONT_BOLD_PATH):
        pdfmetrics.registerFont(TTFont(FONT_BOLD_NAME, FONT_BOLD_PATH, subfontIndex=0))
    else:
        from reportlab.pdfbase.cidfonts import UnicodeCIDFont
        pdfmetrics.registerFont(UnicodeCIDFont("STSong-Light"))
    registerFontFamily(FONT_NAME, normal=FONT_NAME, bold=FONT_BOLD_NAME,
                      italic=FONT_NAME, boldItalic=FONT_BOLD_NAME)


def load_data(path: Path) -> dict:
    with open(path, "r", encoding="utf-8") as fh:
        return yaml.safe_load(fh)


def _styles() -> dict:
    def s(name, size, leading, font=FONT_NAME, space_before=0, space_after=0,
          text=colors.black, bold=False, **kw):
        return ParagraphStyle(name, fontName=(FONT_BOLD_NAME if bold else font),
                              fontSize=size, leading=leading,
                              spaceBefore=space_before, spaceAfter=space_after,
                              textColor=text, **kw)
    return {
        "title": s("title", 17, 21, bold=True, space_after=2),
        "subtitle": s("subtitle", 9.5, 13, space_after=4),
        "heading": s("heading", 12, 16, bold=True, space_before=2, space_after=3),
        "sec": s("sec", 10.5, 14, bold=True, space_before=5, space_after=2),
        "body": s("body", 9.5, 13),
        "bullet": s("bullet", 9.5, 13, leftIndent=10, firstLineIndent=0),
        "note": s("note", 9.5, 13, text=colors.HexColor("#7a3b00"), bold=True),
    }


def _front_flowables(data: dict, st: dict):
    m = data["meta"]
    fr = data["front"]
    out = []
    out.append(Paragraph(m["title"], st["title"]))
    out.append(Paragraph(m["subtitle"], st["subtitle"]))
    out.append(HRFlowable(width="100%", thickness=0.8, color=colors.HexColor("#1a1a1a"),
                          spaceBefore=1, spaceAfter=4))
    out.append(Paragraph(m["front_heading"], st["heading"]))
    out.append(Paragraph(fr["rejection_note"], st["note"]))

    out.append(Paragraph("五类审批要点与时限", st["sec"]))
    for ap in fr["approvals"]:
        block = [Paragraph(ap["name"], st["sec"])]
        for p in ap["points"]:
            block.append(Paragraph("· " + p, st["bullet"]))
        block.append(Paragraph("时限：" + ap["sla"], st["body"]))
        out.extend(block)
        out.append(Spacer(1, 2))

    out.append(Paragraph("L1 新人对外发送 · 四项检查", st["sec"]))
    for c in fr["l1_checks"]:
        out.append(Paragraph("· " + c, st["bullet"]))

    out.append(Paragraph("AI 边界三条", st["sec"]))
    for c in fr["ai_boundary"]:
        out.append(Paragraph("· " + c, st["bullet"]))
    return out


def _back_flowables(data: dict, st: dict):
    m = data["meta"]
    bk = data["back"]
    out = []
    out.append(Paragraph(m["title"], st["title"]))
    out.append(Paragraph(m["subtitle"], st["subtitle"]))
    out.append(HRFlowable(width="100%", thickness=0.8, color=colors.HexColor("#1a1a1a"),
                          spaceBefore=1, spaceAfter=4))
    out.append(Paragraph(m["back_heading"], st["heading"]))

    out.append(Paragraph("风险预警 · 处置与升级", st["sec"]))
    for rk in bk["risks"]:
        block = [Paragraph(rk["name"], st["sec"])]
        block.append(Paragraph("处置动作", st["body"]))
        for a in rk["actions"]:
            block.append(Paragraph("· " + a, st["bullet"]))
        block.append(Paragraph("升级条件：" + rk["escalation"], st["body"]))
        out.extend(block)
        out.append(Spacer(1, 2))

    out.append(Paragraph("认证评估检查表", st["sec"]))
    for level, items in bk["certification"].items():
        block = [Paragraph(level + " 级", st["body"])]
        for it in items:
            block.append(Paragraph("· " + it["name"] + "：判定标准为" + it["criterion"], st["bullet"]))
        out.extend(block)
        out.append(Spacer(1, 1))

    out.append(Paragraph("新人进度落后 · 三级干预", st["sec"]))
    for iv in bk["interventions"]:
        out.append(Paragraph("· " + iv["level"] + "｜触发条件：" + iv["trigger"] + "｜责任人：" + iv["owner"], st["bullet"]))
    return out


def build_pdf(data: dict, out_path: Path) -> None:
    register_fonts()
    st = _styles()
    doc = SimpleDocTemplate(str(out_path), pagesize=A4,
                            leftMargin=15 * mm, rightMargin=15 * mm,
                            topMargin=14 * mm, bottomMargin=14 * mm,
                            title=data["meta"]["title"], author="Halcyon")
    story = _front_flowables(data, st)
    story.append(PageBreak())
    story.extend(_back_flowables(data, st))
    doc.build(story)


def _add_run(tf, text, size, bold=False, first=False):
    from pptx.util import Pt
    p = tf.paragraphs[0] if first else tf.add_paragraph()
    p.space_before = Pt(0)
    p.space_after = Pt(1)
    r = p.add_run()
    r.text = text
    r.font.size = Pt(size)
    r.font.name = "Microsoft YaHei"
    r.font.bold = bold
    rPr = r._r.get_or_add_rPr()
    from pptx.oxml.ns import qn
    ea = rPr.makeelement(qn("a:ea"), {"typeface": "Microsoft YaHei"})
    rPr.append(ea)
    return p


def build_pptx(data: dict, out_path: Path) -> None:
    from pptx import Presentation
    from pptx.util import Cm, Pt
    prs = Presentation()
    prs.slide_width = Cm(21.0)
    prs.slide_height = Cm(29.7)
    blank = prs.slide_layouts[6]

    def new_slide():
        return prs.slides.add_slide(blank)

    def textbox(slide, left, top, width, height):
        tb = slide.shapes.add_textbox(Cm(left), Cm(top), Cm(width), Cm(height))
        tf = tb.text_frame
        tf.word_wrap = True
        return tf

    m = data["meta"]
    fr = data["front"]
    bk = data["back"]

    s1 = new_slide()
    tf = textbox(s1, 1.2, 1.0, 18.6, 27.5)
    _add_run(tf, m["title"], 17, True, first=True)
    _add_run(tf, m["subtitle"], 9.5)
    _add_run(tf, m["front_heading"], 12, True)
    _add_run(tf, fr["rejection_note"], 9.5, True)
    _add_run(tf, "五类审批要点与时限", 10.5, True)
    for ap in fr["approvals"]:
        _add_run(tf, ap["name"], 10.5, True)
        for p in ap["points"]:
            _add_run(tf, "· " + p, 9.5)
        _add_run(tf, "时限：" + ap["sla"], 9.5)
    _add_run(tf, "L1 新人对外发送 · 四项检查", 10.5, True)
    for c in fr["l1_checks"]:
        _add_run(tf, "· " + c, 9.5)
    _add_run(tf, "AI 边界三条", 10.5, True)
    for c in fr["ai_boundary"]:
        _add_run(tf, "· " + c, 9.5)

    s2 = new_slide()
    tf = textbox(s2, 1.2, 1.0, 18.6, 27.5)
    _add_run(tf, m["title"], 17, True, first=True)
    _add_run(tf, m["subtitle"], 9.5)
    _add_run(tf, m["back_heading"], 12, True)
    _add_run(tf, "风险预警 · 处置与升级", 10.5, True)
    for rk in bk["risks"]:
        _add_run(tf, rk["name"], 10.5, True)
        _add_run(tf, "处置动作", 9.5)
        for a in rk["actions"]:
            _add_run(tf, "· " + a, 9.5)
        _add_run(tf, "升级条件：" + rk["escalation"], 9.5)
    _add_run(tf, "认证评估检查表", 10.5, True)
    for level, items in bk["certification"].items():
        _add_run(tf, level + " 级", 9.5, True)
        for it in items:
            _add_run(tf, "· " + it["name"] + "：判定标准为" + it["criterion"], 9.5)
    _add_run(tf, "新人进度落后 · 三级干预", 10.5, True)
    for iv in bk["interventions"]:
        _add_run(tf, "· " + iv["level"] + "｜触发条件：" + iv["trigger"] + "｜责任人：" + iv["owner"], 9.5)

    prs.save(str(out_path))


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="生成运营主管速查卡 PDF 与 PPTX")
    ap.add_argument("--data", default=str(DEFAULT_DATA))
    ap.add_argument("--out-dir", default=str(DEFAULT_OUT))
    args = ap.parse_args(argv)
    data = load_data(Path(args.data))
    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    pdf_path = out_dir / "card.pdf"
    pptx_path = out_dir / "card.pptx"
    build_pdf(data, pdf_path)
    build_pptx(data, pptx_path)
    print("PDF  :", pdf_path)
    print("PPTX :", pptx_path)
    return 0


if __name__ == "__main__":
    sys.exit(main())

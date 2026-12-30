# -*- coding: utf-8 -*-
"""诊断交付：婚姻诊断书 PPT 生成器（保留模板的局部更新版）。

用法：
    python build_diagnosis_ppt.py --content case.json --out "诊断书.pptx"
    python build_diagnosis_ppt.py --content case.json --out "诊断书.pptx" --donor07 "可选的07素材.pptx"

本生成器使用仓库内两套脱敏模板（离婚常规 28 页 / 先和后离 29 页）：
1. 只替换身份占位符：封面客户称谓、律师自我介绍中的代理律师姓名；
2. 只重写 03 案件基本情况（案情、子女、财产六项）与 05 案件分析第16页情感层面；
   05 财产/子女层面、第17页综合总结（字体、内容、格式）固定沿用模板，不按个案改写；
3. 字体/格式严格按《婚姻诊断书字体标注版》（typography.py）：标题/标签/强调=微软雅黑、
   长段正文=宋体，主题字体 Arial + 微软雅黑；写入后整份归一化并做溢出自检；
4. 01/02/04/06/07/08 等其余页面及模板固定文字一律不动；07 仅在明确提供 --donor07 时整体替换。
"""
from __future__ import annotations

import argparse
import copy
import io
import json
import re
import shutil
import sys
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.opc.packuri import PackURI
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

sys.path.insert(0, str(Path(__file__).resolve().parent))
from diagnosis_content import (  # noqa: E402
    FIXED_CLAIM, FIXED_CLAIM_NO_CHILD, PLAN_TEMPLATES, TEMPLATE_DIR,
    clean_profile_value, load_json, load_profile, validate,
)
import typography as _typo  # noqa: E402

TEMPLATE = TEMPLATE_DIR / "diagnosis-deck.template.pptx"


def template_for(plan: str) -> Path:
    """按 case.json 的 PPT模板 字段返回对应的脱敏模板。"""
    return TEMPLATE_DIR / PLAN_TEMPLATES[plan]["pptx"]

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
R_ID = "{%s}id" % NS["r"]

NAVY = RGBColor(0x22, 0x25, 0x58)
GOLD = RGBColor(0xC8, 0x99, 0x6E)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

# 字体/格式唯一标准：律所《婚姻诊断书字体标注版》——标题/小标题/标签/强调=微软雅黑，
# 长段正文=宋体（主题字体 major/minor = Arial + 微软雅黑）。规格与归一化逻辑全部在 typography.py，
# 生成时按同一规格写入，收尾再由 typography.normalize_deck 统一复核，确保输出与模板一致。
BODY_FONT = _typo.BODY_FONT      # 宋体
HEAD_FONT = _typo.TITLE_FONT     # 微软雅黑

# 两套模板共用的字体/字号/行距基准（用户口径：严格按字体标注版；两套模板统一后规格相同）。
_STD_STYLE = {
    "summary_font": _typo.BODY_FONT, "summary_size": 12, "summary_spacing": 1.5, "summary_indent": 24,
    "children_font": _typo.TITLE_FONT, "children_size": 13, "children_spacing": 1.5, "children_indent": 0,
    "property_font": _typo.TITLE_FONT, "property_size": 12, "property_spacing": 1.5, "property_indent": 0,
    "claim_font": _typo.TITLE_FONT, "claim_size": 16, "claim_spacing": 1.5, "claim_indent": 0,
    "analysis_font": _typo.BODY_FONT, "analysis_size": 12, "analysis_spacing": 1.5, "analysis_indent": 24,
}
PLAN_STYLES = {"离婚常规": dict(_STD_STYLE), "先和后离": dict(_STD_STYLE)}
PLAN_PAGES = {"离婚常规": 28, "先和后离": 29}

SECTION_NAMES = {
    "01": "首席律师寄语",
    "02": "律师自我介绍",
    "03": "案件基本情况",
    "04": "您的核心诉求",
    "05": "案件分析",
    "06": "办案思路",
    "07": "成功案例",
    "08": "律师声明",
}
CASE_TYPES = {"离婚纠纷", "抚养权纠纷", "抚养费纠纷", "婚姻家事纠纷", "离婚后财产纠纷"}

PROPERTY_LABELS = ["房产", "车辆", "存款、公积金", "基金、股票", "公司股权、经营性资产", "债权债务"]

BANNED = ["否则", "不然", "只会", "必将", "注定", "净身出户", "身败名裂", "一无所有", "彻底毁掉", "报复", "惩罚"]

HONOR_POSTER = Path(__file__).resolve().parent.parent / "assets" / "honor-poster.png"


# ---------------------------------------------------------------------------
# 基础工具
# ---------------------------------------------------------------------------
def slide_texts(slide) -> list[str]:
    return [sh.text_frame.text.strip() for sh in slide.shapes if sh.has_text_frame]


def char_count(text: str) -> int:
    return len(re.sub(r"\s", "", text.replace("**", "")))


def has_marks(text: str) -> bool:
    return "**" in text


def parse_marks(text: str) -> list[tuple[str, bool]]:
    """把 **高亮** 拆成 (文本, 是否高亮) 片段。"""
    parts = re.split(r"(\*\*.+?\*\*)", text)
    out: list[tuple[str, bool]] = []
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            out.append((part[2:-2], True))
        else:
            out.append((part, False))
    return out


def plain(text: str) -> str:
    return text.replace("**", "")


def _is_section_marker(slide, num: str) -> bool:
    """节分隔页：独立编号文本优先；PDF 转换版分隔页只有中文名时按中文名识别。"""
    texts = slide_texts(slide)
    if len(texts) > 4:
        return False
    if num in texts:
        return True
    name = SECTION_NAMES.get(num, "")
    return bool(name) and name in texts and all(len(t) <= 12 for t in texts)


def find_section(prs: Presentation, num: str) -> tuple[int, int]:
    """返回节分隔页与其后内容的区间 [start, end)。"""
    slides = list(prs.slides)
    start = None
    for i, s in enumerate(slides):
        if _is_section_marker(s, num):
            start = i
    if start is None:
        raise ValueError(f"找不到第 {num} 节分隔页（页面上应有独立的“{num}”或节名文本）")
    end = len(slides)
    for nxt in SECTION_NAMES:
        if int(nxt) <= int(num):
            continue
        for i in range(start + 1, len(slides)):
            if _is_section_marker(slides[i], nxt):
                end = min(end, i)
                break
    return start, end


def section_content(prs: Presentation, num: str):
    s, e = find_section(prs, num)
    return list(prs.slides)[s + 1:e]


def body_shapes(slide, min_len: int = 30):
    return [
        sh for sh in slide.shapes
        if sh.has_text_frame and char_count(sh.text_frame.text) >= min_len
    ]


def pick_longest_body(slide, min_len: int = 30):
    shapes = body_shapes(slide, min_len)
    if not shapes:
        raise ValueError(f"第 {slide.slide_id} 页找不到正文文本框")
    # 优先普通文本框：占位符可能被背景图盖住
    textboxes = [sh for sh in shapes if sh.shape_type == MSO_SHAPE_TYPE.TEXT_BOX]
    pool = textboxes or shapes
    return max(pool, key=lambda sh: char_count(sh.text_frame.text))


def bring_to_front(shape):
    el = shape._element
    parent = el.getparent()
    parent.remove(el)
    parent.append(el)


def remove_shape(shape):
    shape._element.getparent().remove(shape._element)


# ---------------------------------------------------------------------------
# 文本写入
# ---------------------------------------------------------------------------
def _set_east_asian_font(run, font_name: str):
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        el = rPr.find(f"{{{NS['a']}}}{tag.split(':')[1]}")
        if el is None:
            el = etree.SubElement(rPr, f"{{{NS['a']}}}{tag.split(':')[1]}")
        el.set("typeface", font_name)


def _add_run(paragraph, text: str, *, font: str, size: float, color: RGBColor, bold: bool):
    run = paragraph.add_run()
    run.text = text
    run.font.name = font
    _set_east_asian_font(run, font)
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    return run


def _reset_paragraphs(tf, count: int):
    txBody = tf._txBody
    ps = txBody.findall(f"{{{NS['a']}}}p")
    for p in ps[count:]:
        txBody.remove(p)
    for p in ps[:count]:
        for child in list(p):
            if child.tag != f"{{{NS['a']}}}pPr":
                p.remove(child)
    while len(txBody.findall(f"{{{NS['a']}}}p")) < count:
        tf.add_paragraph()


def write_paragraphs(
    tf,
    paragraphs: list[dict],
    *,
    font: str = BODY_FONT,
    size: float = 12,
    color: RGBColor = NAVY,
    line_spacing: float = 1.5,
    space_before: float = 0,
    align=PP_ALIGN.JUSTIFY,
    highlight_color: RGBColor = GOLD,
    label_color: RGBColor | None = None,
    label_font: str | None = None,
    indent_pt: float | None = None,
    bold: bool = False,
):
    """paragraphs: [{"label": "情感层面", "text": "...", "size": 16}, ...]

    indent_pt：首行缩进（磅，2 字符=24pt）；label_font：标签字体（默认同正文）；
    bold：正文是否加粗（标签一律加粗）。
    """
    _reset_paragraphs(tf, len(paragraphs))
    label_color = label_color or highlight_color
    label_font = label_font or font
    for i, spec in enumerate(paragraphs):
        p = tf.paragraphs[i]
        p.alignment = align
        p.line_spacing = spec.get("line_spacing", line_spacing)
        p.space_before = Pt(spec.get("space_before", space_before if i else 0))
        p.space_after = Pt(0)
        # 去掉旧文本框继承的项目符号
        pPr = p._p.get_or_add_pPr()
        for tag in ("buChar", "buAutoNum", "buBlip", "buFont"):
            for el in pPr.findall(f"{{{NS['a']}}}{tag}"):
                pPr.remove(el)
        ind = spec.get("indent_pt", indent_pt)
        if ind is not None:
            pPr.set("indent", str(int(round(ind * 12700))))
        if spec.get("label"):
            _add_run(p, spec["label"], font=label_font, size=size, color=label_color, bold=True)
        for text, highlight in parse_marks(spec.get("text", "")):
            _add_run(
                p,
                text,
                font=font,
                size=spec.get("size", size),
                color=highlight_color if highlight else spec.get("color", color),
                bold=spec.get("bold", bold),
            )


def set_single_run(shape, text: str, *, size=None, bold=None, color=None, font=None):
    p = shape.text_frame.paragraphs[0]
    runs = list(p.runs)
    if not runs:
        r = p.add_run()
        runs = [r]
    first = runs[0]
    first.text = text
    for r in runs[1:]:
        r._r.getparent().remove(r._r)
    if size is not None:
        first.font.size = Pt(size)
    if bold is not None:
        first.font.bold = bold
    if color is not None:
        first.font.color.rgb = color
    if font is not None:
        first.font.name = font
        _set_east_asian_font(first, font)


# ---------------------------------------------------------------------------
# 01 / 03 / 04 / 05
# ---------------------------------------------------------------------------
def replace_cover(prs: Presentation, data: dict):
    slide = prs.slides[0]
    name_shape = None
    type_shape = None
    for sh in slide.shapes:
        if not sh.has_text_frame:
            continue
        text = sh.text_frame.text.strip()
        if re.fullmatch(r"[\u4e00-\u9fa5]{1,4}(女士|先生)", text):
            name_shape = sh
        elif "一案" in text:
            type_shape = sh
    if name_shape is None:
        raise ValueError("封面找不到“X女士/X先生”姓名文本框")
    if type_shape is None:
        raise ValueError("封面找不到“××纠纷一案”文本框")
    set_single_run(name_shape, data["client_name"])
    set_single_run(type_shape, f'{data["case_type"]}一案')


def replace_honor_page(prs: Presentation):
    """第 6 页统一替换为最新荣誉海报（1293 面锦旗版）。"""
    if not HONOR_POSTER.exists() or len(prs.slides) < 6:
        return False
    slide = prs.slides[5]
    for sh in list(slide.shapes):
        remove_shape(sh)
    slide.shapes.add_picture(
        str(HONOR_POSTER), 0, 0,
        width=prs.slide_width, height=prs.slide_height,
    )
    return True


def replace_03(prs: Presentation, data: dict):
    contents = section_content(prs, "03")
    if len(contents) < 2:
        raise ValueError("底稿的 03 只有一页；请换用 03 为两页的 26/28 页版底稿")
    if len(contents) > 2:
        raise ValueError("底稿的 03 超过两页；请换用 03 为两页的 26/28 页版底稿")

    narrative_slide = None
    facts_slide = None
    for s in contents:
        texts = slide_texts(s)
        has_property = any(
            ("子女情况" in t or "财产情况" in t or re.match(r"^\s*[1-6]\s*[.．、]", t))
            for t in texts
        )
        if has_property:
            facts_slide = s
        elif narrative_slide is None:
            narrative_slide = s
    if narrative_slide is None or facts_slide is None:
        raise ValueError("无法区分 03 的案情页与子女/财产页，请检查底稿版式")

    # 案情页：保留标题，正文重建（字体/字号/行距严格按所选模板）
    st = PLAN_STYLES[data["plan"]]
    body = pick_longest_body(narrative_slide, 100)
    for sh in body_shapes(narrative_slide, 100):
        if sh.shape_id != body.shape_id:
            remove_shape(sh)
    tf = body.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    paragraphs = [{"text": plain(p)} for p in data["case_summary"]]
    write_paragraphs(
        tf, paragraphs,
        font=st["summary_font"], size=st["summary_size"], color=NAVY,
        line_spacing=st["summary_spacing"], indent_pt=st["summary_indent"],
    )
    bring_to_front(body)

    # 子女/财产页
    children_shape = None
    property_shape = None
    for sh in facts_slide.shapes:
        if not sh.has_text_frame:
            continue
        text = sh.text_frame.text.strip()
        top = (sh.top or 0) / 914400
        if (
            ("子女" in text or "婚内育" in text or "婚后育" in text or "未生育" in text)
            and text != "子女情况"
            and 2 < char_count(text) < 120
            and top < 2.3
        ):
            if children_shape is None or char_count(text) > char_count(children_shape.text_frame.text):
                children_shape = sh
        elif top > 2.4 and char_count(text) > 20 and "财产情况" not in text:
            if property_shape is None or char_count(text) > char_count(property_shape.text_frame.text):
                property_shape = sh
    if children_shape is None:
        raise ValueError("03 子女页找不到子女情况文本框")
    if property_shape is None:
        raise ValueError("03 子女页找不到财产情况文本框")

    # 子女：按模板字号/加粗/行距（不覆盖模板坐标与尺寸，保持模板格式）
    tf = children_shape.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    write_paragraphs(
        tf, [{"text": plain(data["children"]), "bold": True}],
        font=st["children_font"], size=st["children_size"], color=NAVY,
        line_spacing=st["children_spacing"], indent_pt=st["children_indent"],
    )
    bring_to_front(children_shape)

    # 财产：六项，小标题（标签）微软雅黑加粗 NAVY，正文微软雅黑 12
    items = data["property"]
    if len(items) != 6:
        raise ValueError("property 必须正好 6 项，依次为：" + "、".join(PROPERTY_LABELS))
    paragraphs = []
    for i, item in enumerate(items, 1):
        paragraphs.append({
            "label": f"{i}.{item['label']}：",
            "text": item["value"],
        })
    tf = property_shape.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    # 字体/字号/行距严格按字体标注版；坐标尺寸保持模板原样
    write_paragraphs(
        tf, paragraphs,
        font=st["property_font"], size=st["property_size"], color=NAVY,
        line_spacing=st["property_spacing"], label_color=NAVY,
        label_font=st["property_font"], indent_pt=st["property_indent"],
    )
    bring_to_front(property_shape)


def claim_text(data: dict) -> str:
    """04 核心诉求所有模板统一；无子女时不写「子女」。"""
    children = str(data.get("children") or "")
    if "未生育" in children or "无子女" in children:
        return FIXED_CLAIM_NO_CHILD
    return FIXED_CLAIM


def _find_claim_shape(slide):
    """定位 04 页「经过沟通，您的核心诉求如下：」下方的诉求文本框。"""
    for sh in slide.shapes:
        if not sh.has_text_frame:
            continue
        t = sh.text_frame.text.strip()
        if "经过沟通" in t or not t:
            continue
        if (sh.left or 0) > 2800000 and 1200000 < (sh.top or 0) < 2600000:
            return sh
    return None


def normalize_04(prs: Presentation, data: dict):
    """把 04 页诉求统一写为固定文案，保证两套模板及所有交付物一致。"""
    contents = section_content(prs, "04")
    if not contents:
        raise ValueError("找不到 04 内容页")
    target = _find_claim_shape(contents[0])
    if target is None:
        raise ValueError("04 页找不到核心诉求文本框")
    # 模板已是统一文案时不做任何改动，避免改变形状顺序/版式
    if claim_text(data) == target.text_frame.text.strip():
        return
    st = PLAN_STYLES[data["plan"]]
    write_paragraphs(
        target.text_frame, [{"text": claim_text(data), "bold": True}],
        font=st["claim_font"], size=st["claim_size"], color=NAVY,
        line_spacing=st["claim_spacing"], bold=True, indent_pt=st["claim_indent"],
    )


def replace_04(prs: Presentation, data: dict):
    claims = data.get("claims") or []
    contents = section_content(prs, "04")
    if not contents:
        raise ValueError("找不到 04 内容页")
    target = _find_claim_shape(contents[0])
    if target is None:
        raise ValueError("04 页找不到核心诉求文本框")
    if not claims:
        normalize_04(prs, data)
        return
    paragraphs = [{"text": f"{i}、{c}", "bold": True} for i, c in enumerate(claims, 1)]
    write_paragraphs(
        target.text_frame, paragraphs,
        font=HEAD_FONT, size=16, color=NAVY, line_spacing=1.5, bold=True, indent_pt=0,
    )
    bring_to_front(target)


def _rewrite_paragraph_text(para, text: str, *, body_font: str, body_size: float,
                            highlight_font: str, body_color: RGBColor = NAVY,
                            highlight_color: RGBColor = GOLD, indent_pt: float = 24,
                            line_spacing: float = 1.5):
    """只替换一个段落的文字（支持 **高亮**），字体/字号/缩进/行距严格按字体标注版：

    正文=宋体 12；强调（**高亮**）=微软雅黑 12 加粗金色；首行缩进 2 字符；行距 1.50。
    """
    runs = list(para.runs)
    for r in runs:
        r._r.getparent().remove(r._r)
    for chunk, hl in parse_marks(text):
        _add_run(
            para, chunk,
            font=highlight_font if hl else body_font,
            size=body_size,
            color=highlight_color if hl else body_color,
            bold=bool(hl),
        )
    para.alignment = PP_ALIGN.JUSTIFY
    para.line_spacing = line_spacing
    pPr = para._p.get_or_add_pPr()
    pPr.set("indent", str(int(round(indent_pt * 12700))))


def replace_05(prs: Presentation, data: dict):
    contents = section_content(prs, "05")
    if len(contents) < 2:
        raise ValueError("底稿的 05 只有一页；请换用 05 为两页的 26/28 页版底稿")
    if len(contents) > 2:
        # 部分底稿在情感分析与总结之间还有一页法律分析；统一收为两页。
        for s in contents[1:-1]:
            delete_slide(prs, list(prs.slides).index(s))
        contents = [contents[0], contents[-1]]

    analysis_slide = None
    summary_slide = None
    for s in contents:
        joined = "\n".join(slide_texts(s))
        if "经过以上分析" in joined or "综上" in joined:
            summary_slide = s
        elif "情感层面" in joined or "感情层面" in joined or "财产" in joined:
            analysis_slide = s
    if analysis_slide is None:
        # 退而求其次：第一页为分析页
        analysis_slide = contents[0]
    if summary_slide is None:
        summary_slide = contents[-1]
    if analysis_slide is summary_slide:
        raise ValueError("05 的分析页与总结页无法区分，请检查底稿")

    # 分析页：只重写「情感层面」正文（按本案，婚姻咨询师视角梳理深层原因）；
    # 财产层面、子女层面固定沿用模板原文，不重建整页、不改坐标尺寸，保持模板字体/格式/高亮。
    body = pick_longest_body(analysis_slide, 120)
    tf = body.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    st = PLAN_STYLES[data["plan"]]
    paras = list(tf.paragraphs)
    emo_idx = next((i for i, p in enumerate(paras) if p.text.strip() == "情感层面"), None)
    if emo_idx is None or emo_idx + 1 >= len(paras):
        raise ValueError("05 第16页找不到“情感层面”段落，请检查模板结构")
    _rewrite_paragraph_text(
        paras[emo_idx + 1], data["analysis"]["emotion"],
        body_font=st["analysis_font"], body_size=st["analysis_size"],
        body_color=NAVY, highlight_font=HEAD_FONT, highlight_color=GOLD,
        indent_pt=st["analysis_indent"], line_spacing=st["analysis_spacing"],
    )
    bring_to_front(body)

    # 第17页综合总结（用户口径，严格执行）：字体、内容、格式全部固定沿用模板，
    # 不做任何改写（不删除形状、不改位置尺寸、不重写段落与 run 样式）。
    # summary_slide 仅用于上面区分分析页/总结页，确保改写只落在第16页。
    _ = summary_slide


def replace_06(prs: Presentation, spec: dict):
    """按 content06 JSON 重写 06 的三页内容（标题 + 正文），保留底稿版式。"""
    contents = section_content(prs, "06")
    if len(contents) != 3:
        raise ValueError("content06 需要底稿的 06 正好三页；当前为 %d 页" % len(contents))
    pages = spec.get("pages") or []
    if len(pages) != 3:
        raise ValueError("content06.pages 必须正好三页")
    for slide, page in zip(contents, pages):
        title = None
        for sh in slide.shapes:
            if not sh.has_text_frame:
                continue
            text = sh.text_frame.text.strip()
            if not (4 <= len(text) <= 40):
                continue
            sizes = [
                r.font.size.pt
                for p in sh.text_frame.paragraphs
                for r in p.runs
                if r.font.size is not None
            ]
            if sizes and max(sizes) >= 24:
                title = sh
                break
        if title is None:
            raise ValueError("06 页找不到标题文本框")
        set_single_run(title, page["title"], size=34)
        title.left = Inches(0.6)
        title.top = Inches(0.95)
        title.width = Inches(9.0)
        title.height = Inches(0.8)
        bring_to_front(title)

        body = pick_longest_body(slide, 50)
        for sh in body_shapes(slide, 50):
            if sh.shape_id != body.shape_id:
                remove_shape(sh)
        body.left = Inches(0.45)
        body.top = Inches(1.8)
        body.width = Inches(9.1)
        body.height = Inches(4.3)
        tf = body.text_frame
        tf.word_wrap = True
        tf.auto_size = None
        tf.vertical_anchor = MSO_ANCHOR.TOP
        write_paragraphs(
            tf, page["paragraphs"],
            font=BODY_FONT, size=12, color=NAVY,
            line_spacing=1.35, space_before=3,
        )
        bring_to_front(body)


# ---------------------------------------------------------------------------
# 06 / 07 整节搬入
# ---------------------------------------------------------------------------
def _unique_slide_partname(dst_prs: Presentation, slide):
    """避免整节搬入时与已有 slideN.xml 撞名（删除页后序号会被复用）。"""
    nums = []
    for part in dst_prs.part.package.iter_parts():
        m = re.search(r"/ppt/slides/slide(\d+)\.xml$", str(part.partname))
        if m:
            nums.append(int(m.group(1)))
    slide.part.partname = PackURI(f"/ppt/slides/slide{max(nums, default=0) + 1}.xml")


def copy_slide(src_slide, dst_prs: Presentation):
    layout = None
    for l in dst_prs.slide_layouts:
        if l.name == src_slide.slide_layout.name:
            layout = l
            break
    if layout is None:
        layout = dst_prs.slide_layouts[6]
    new_slide = dst_prs.slides.add_slide(layout)
    _unique_slide_partname(dst_prs, new_slide)
    for shp in list(new_slide.shapes):
        remove_shape(shp)

    src_bg = src_slide._element.find(f"{{{NS['p']}}}bg")
    if src_bg is not None:
        new_slide._element.insert(0, copy.deepcopy(src_bg))

    rel_map = {}
    for rId, rel in src_slide.part.rels.items():
        if rel.is_external:
            if rel.reltype.endswith("/hyperlink"):
                rel_map[rId] = new_slide.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
            continue
        if rel.reltype.endswith("/image"):
            try:
                _, new_rId = new_slide.part.get_or_add_image_part(io.BytesIO(rel.target_part.blob))
            except Exception:
                new_rId = new_slide.part.relate_to(rel.target_part, rel.reltype)
            rel_map[rId] = new_rId

    src_tree = src_slide.shapes._spTree
    dst_tree = new_slide.shapes._spTree
    for child in src_tree:
        tag = etree.QName(child).localname
        if tag in ("nvGrpSpPr", "grpSpPr"):
            continue
        clone = copy.deepcopy(child)
        for el in clone.iter():
            for attr in list(el.attrib):
                q = etree.QName(attr)
                if q.namespace == NS["r"]:
                    if el.attrib[attr] in rel_map:
                        el.attrib[attr] = rel_map[el.attrib[attr]]
                    else:
                        del el.attrib[attr]
        dst_tree.append(clone)
    return new_slide


def delete_slide(prs: Presentation, index: int):
    lst = prs.slides._sldIdLst
    el = list(lst)[index]
    rId = el.get(R_ID)
    prs.part.drop_rel(rId)
    lst.remove(el)


def copy_section(dst: Presentation, src: Presentation, num: str):
    if dst.slide_width != src.slide_width or dst.slide_height != src.slide_height:
        raise ValueError("底稿与素材页尺寸不一致，无法整页搬入")
    s0, e0 = find_section(src, num)
    d0, de0 = find_section(dst, num)
    new = [copy_slide(src.slides[i], dst) for i in range(s0 + 1, e0)]
    if not new:
        raise ValueError(f"素材 {num} 节没有内容页")

    lst = dst.slides._sldIdLst
    ids = list(lst)[-len(new):]
    for el in ids:
        lst.remove(el)
    for k, el in enumerate(ids):
        lst.insert(d0 + 1 + k, el)

    old_count = de0 - d0 - 1
    for _ in range(old_count):
        delete_slide(dst, d0 + 1 + len(new))


def detect_strategy(prs: Presentation) -> str:
    contents = section_content(prs, "06")
    if not contents:
        raise ValueError("06 节没有内容页")
    first = contents[0]
    candidates = []
    for sh in first.shapes:
        if not sh.has_text_frame:
            continue
        text = sh.text_frame.text.strip()
        if not (6 <= len(text) <= 40):
            continue
        sizes = [
            r.font.size.pt
            for p in sh.text_frame.paragraphs
            for r in p.runs
            if r.font.size is not None
        ]
        if sizes and max(sizes) >= 24:
            candidates.append(((sh.top or 0), text))
    if candidates:
        return min(candidates)[1]
    # 退而求其次：取出现次数最多的短标题
    counts: dict[str, int] = {}
    for s in contents:
        for sh in s.shapes:
            if not sh.has_text_frame:
                continue
            t = sh.text_frame.text.strip()
            if 6 <= len(t) <= 30 and not t.startswith(("第一阶段", "第二阶段", "第三阶段")):
                counts[t] = counts.get(t, 0) + 1
    if not counts:
        raise ValueError("无法从 06 页识别方案名称")
    return max(counts, key=counts.get)


def count_case_slides(prs: Presentation) -> int:
    n = 0
    for s in section_content(prs, "07"):
        if any(
            sh.has_text_frame and sh.text_frame.text.strip().startswith("案例")
            for sh in s.shapes
        ):
            n += 1
    return n


def strategy_titles(prs: Presentation) -> list[str]:
    """列出 06 各页的标题，供人工检查是否统一。"""
    titles = []
    for s in section_content(prs, "06"):
        best = None
        for sh in s.shapes:
            if not sh.has_text_frame:
                continue
            text = sh.text_frame.text.strip()
            if not (4 <= len(text) <= 40):
                continue
            sizes = [
                r.font.size.pt
                for p in sh.text_frame.paragraphs
                for r in p.runs
                if r.font.size is not None
            ]
            if sizes and max(sizes) >= 24:
                candidate = ((sh.top or 0), text)
                if best is None or candidate < best:
                    best = candidate
        if best:
            titles.append(best[1])
    return titles


def normalize_case_titles(prs: Presentation):
    """修正“案例1签订……”这类标题缺少空格/编号换行的问题。"""
    for s in section_content(prs, "07"):
        for sh in s.shapes:
            if not sh.has_text_frame:
                continue
            text = sh.text_frame.text.strip()
            if re.fullmatch(r"案例\s*\d+", text):
                if (sh.width or 0) < Inches(1.6):
                    sh.left = Inches(0.45)
                    sh.width = Inches(1.8)
                continue
            if text.startswith("律师居中"):
                sh.left = Inches(1.9)
                continue
            m = re.match(r"^(案例\s*\d+)([^\s\d])", text)
            if m:
                set_single_run(sh, m.group(1) + " " + text[len(m.group(1)):])


# ---------------------------------------------------------------------------
# 校验
# ---------------------------------------------------------------------------
def validate_content(data: dict) -> list[str]:
    errors: list[str] = []
    warns: list[str] = []

    name = data.get("client_name", "")
    if not re.fullmatch(r"[\u4e00-\u9fa5]{1,4}(女士|先生)", name):
        errors.append("client_name 必须是“X女士/X先生”，2-5 个汉字")
    if data.get("case_type") not in CASE_TYPES:
        errors.append("case_type 必须是：" + "、".join(sorted(CASE_TYPES)))

    summary = data.get("case_summary") or []
    if isinstance(summary, str):
        summary = [p for p in summary.split("\n\n") if p.strip()]
    if not summary:
        errors.append("case_summary 不能为空")
    else:
        n = sum(char_count(p) for p in summary)
        if n > 200:
            errors.append(f"03 案情 {n} 字，超过 200 字")
        elif n < 80:
            warns.append(f"03 案情 {n} 字，偏短（1-200字为宜）")

    if not data.get("children"):
        errors.append("children 不能为空；无子女写“婚后未生育子女。”")
    prop = data.get("property") or []
    if len(prop) != 6:
        errors.append("property 必须 6 项")
    else:
        for i, item in enumerate(prop):
            if item.get("label") != PROPERTY_LABELS[i]:
                errors.append(f"property 第 {i+1} 项标签应为“{PROPERTY_LABELS[i]}”")
            if not str(item.get("value", "")).strip():
                errors.append(f"property 第 {i+1} 项 value 不能为空")

    analysis = data.get("analysis") or {}
    for key, label in (("emotion", "情感"), ("property", "财产"), ("children", "子女")):
        text = analysis.get(key, "")
        n = char_count(text)
        if not text:
            errors.append(f"analysis.{key} 不能为空")
        elif not 200 <= n <= 300:
            errors.append(f"05 {label}层面 {n} 字，必须在 200-300 字之间")

    # 第17页综合总结固定沿用模板，不由数据驱动；此处不再校验 conclusion/strategy。

    # 用词与残留
    joined = "\n".join(summary) + "\n" + "\n".join(str(v) for v in analysis.values())
    for word in BANNED:
        if word in joined:
            warns.append(f"出现可能构成负面衬托的词：“{word}”，请改为正面表述")
    if "____" in joined or "XX" in joined or "××" in joined:
        errors.append("正文仍有占位符（____ / XX / ××）")
    if "她" in joined or "他" in joined:
        warns.append("正文出现“她/他”，请确认不是指代客户；客户统一用“您”")
    if summary and "您" not in "".join(summary):
        warns.append("03 案情应为面对客户的“您”视角叙述")
    if any(w in p for p in summary for w in ("万元", "存款", "股权", "产权", "贷款", "彩礼")):
        warns.append("03 第11页不写财产详细情况，财产明细统一放第12页六项")

    claims = data.get("claims") or []
    if not 2 <= len(claims) <= 3:
        errors.append("claims 必须 2-3 项")
    return errors, warns


# ---------------------------------------------------------------------------
# 主流程
# ---------------------------------------------------------------------------
def build(args):
    content_path = Path(args.content)
    data = json.loads(content_path.read_text(encoding="utf-8-sig"))
    if isinstance(data.get("case_summary"), str):
        data["case_summary"] = [p for p in data["case_summary"].split("\n\n") if p.strip()]
    if isinstance(data.get("conclusion"), str):
        data["conclusion"] = [p for p in data["conclusion"].split("\n\n") if p.strip()]
    errors, warns = validate_content(data)
    if errors:
        print("内容校验未通过：", file=sys.stderr)
        for e in errors:
            print("  ✗ " + e, file=sys.stderr)
        for w in warns:
            print("  ! " + w, file=sys.stderr)
        return 2
    if args.validate_only:
        print("内容校验通过")
        for w in warns:
            print("  ! " + w)
        return 0

    base = Path(args.base or data.get("base_deck") or "")
    if not base.exists():
        # 允许传相对 base 目录的文件名
        candidate = Path(args.base_dir) / base
        if candidate.exists():
            base = candidate
        else:
            desktop_candidate = Path.home() / "Desktop" / base
            if desktop_candidate.exists():
                base = desktop_candidate
            else:
                raise FileNotFoundError(f"底稿不存在：{base}")
    out = Path(args.out)
    if out.exists() and not args.force:
        raise FileExistsError(f"输出已存在：{out}（加 --force 覆盖）")
    shutil.copy2(base, out)

    prs = Presentation(str(out))
    replace_cover(prs, data)
    replace_honor_page(prs)
    replace_04(prs, data)
    replace_03(prs, data)
    replace_05(prs, data)
    if args.content06:
        spec06 = json.loads(Path(args.content06).read_text(encoding="utf-8-sig"))
        replace_06(prs, spec06)

    if args.donor06 and args.content06:
        raise ValueError("--donor06 与 --content06 只能二选一")

    if args.donor06:
        donor = Presentation(str(Path(args.donor06)))
        copy_section(prs, donor, "06")
    strategy = detect_strategy(prs)
    same_strategy = plain(data["strategy"]) == plain(strategy)
    # 倪雅思版 06 是“办案策略：谈判/诉讼/条件落实”三页定制，不要求与第一页完全相同
    if strategy.startswith("办案策略") and data["strategy"].startswith("办案策略"):
        same_strategy = True
    if not same_strategy:
        raise ValueError(
            f"06 方案名称为“{strategy}”，与内容中的 strategy“{data['strategy']}”不一致；"
            "请同步修改 05 结尾后再生成"
        )
    if args.donor07:
        donor = Presentation(str(Path(args.donor07)))
        copy_section(prs, donor, "07")
    normalize_case_titles(prs)

    prs.save(str(out))

    # 重新打开校验
    check = Presentation(str(out))
    secs = {n: find_section(check, n) for n in SECTION_NAMES}
    counts = {n: secs[n][1] - secs[n][0] - 1 for n in SECTION_NAMES}
    print(f"已生成：{out}")
    print("总页数：%d" % len(check.slides))
    if HONOR_POSTER.exists():
        print("第 6 页荣誉海报：已统一替换为最新版（1293 面锦旗）")
    print("各节内容页：" + "，".join(f"{n} {counts[n]}页" for n in SECTION_NAMES))
    print(
        "字数：案情 %d｜情感 %d｜财产 %d｜子女 %d｜第17页总结固定沿用模板"
        % (
            sum(char_count(p) for p in data["case_summary"]),
            char_count(data["analysis"]["emotion"]),
            char_count(data["analysis"]["property"]),
            char_count(data["analysis"]["children"]),
        )
    )
    titles = strategy_titles(check)
    main_titles = [t for t in titles if not t.startswith("诉讼阶段")]
    if len(set(main_titles)) > 1:
        print("  ! 06 各页标题不一致：" + " / ".join(dict.fromkeys(main_titles)))
        print("    请统一 06 各页标题；第17页综合总结固定沿用模板，不随方案改写。")
    cases = count_case_slides(check)
    print(f"07 案例：{cases} 个")
    if cases < 3:
        print("  ! 07 少于 3 个案例；请用 scripts/add_case_slide.py 从其他诊断 PPT 追加，")
        print("    优先同性别、相似案情/诉求，案例截图不打码。")
    for w in warns:
        print("  ! " + w)
    return 0


def main(argv=None):
    ap = argparse.ArgumentParser(description="生成婚姻诊断书 PPT")
    ap.add_argument("--content", required=True, help="内容 JSON 路径")
    ap.add_argument("--out", help="输出 pptx 路径")
    ap.add_argument("--base", help="底稿 pptx（默认取 content.base_deck）")
    ap.add_argument("--base-dir", default=".", help="底稿所在目录")
    ap.add_argument("--donor06", help="从该 pptx 搬入 06 办案思路整节")
    ap.add_argument("--content06", help="用该 JSON 重写 06 三页（标题+正文）")
    ap.add_argument("--donor07", help="从该 pptx 搬入 07 成功案例整节")
    ap.add_argument("--validate-only", action="store_true", help="只校验内容 JSON")
    ap.add_argument("--force", action="store_true", help="覆盖输出")
    args = ap.parse_args(argv)

    if not args.validate_only and not args.out:
        ap.error("生成时必须提供 --out")
    try:
        return build(args)
    except Exception as exc:
        print("生成失败：" + str(exc), file=sys.stderr)
        return 1


# ---------------------------------------------------------------------------
# 诊断交付：严格保留模板其余页面的新入口
# ---------------------------------------------------------------------------
def _iter_text_shapes(shapes):
    for sh in shapes:
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _iter_text_shapes(sh.shapes)
        elif getattr(sh, "has_text_frame", False):
            yield sh


def _fill_identity_placeholders(prs: Presentation, values: dict[str, str]) -> None:
    for slide in prs.slides:
        for sh in _iter_text_shapes(slide.shapes):
            for p in sh.text_frame.paragraphs:
                for run in p.runs:
                    for token, value in values.items():
                        if token in run.text:
                            run.text = run.text.replace(token, value)
    leftovers = []
    for i, slide in enumerate(prs.slides, 1):
        for sh in _iter_text_shapes(slide.shapes):
            if "{{" in sh.text_frame.text or "}}" in sh.text_frame.text:
                leftovers.append(i)
    if leftovers:
        raise ValueError("身份占位符未能替换，幻灯片：" + "、".join(map(str, sorted(set(leftovers)))))


def _semantic_snapshot(prs: Presentation, skip: set[int]) -> dict[int, list]:
    """用于验证指定页面未被改写：文本、位置、尺寸、图片。"""
    from hashlib import sha256

    def shape_sig(sh):
        text = sh.text_frame.text if getattr(sh, "has_text_frame", False) else ""
        image = sha256(sh.image.blob).hexdigest() if sh.shape_type == MSO_SHAPE_TYPE.PICTURE else ""
        return (
            sh.shape_id, str(sh.shape_type), sh.name,
            int(sh.left or 0), int(sh.top or 0), int(sh.width or 0), int(sh.height or 0),
            text, image,
        )

    snap = {}
    for i, slide in enumerate(prs.slides, 1):
        if i not in skip:
            snap[i] = [shape_sig(sh) for sh in slide.shapes]
    return snap


def _a(tag: str) -> str:
    return "{%s}%s" % (NS["a"], tag)


def _xml_style(el, child: str) -> tuple:
    """取出 a:lnSpc / a:spcBef 之类的字号或间距值。"""
    node = el.find(_a(child))
    if node is None:
        return ()
    out = []
    for sub in node:
        out.append((sub.tag.rsplit("}", 1)[-1], tuple(sorted(sub.attrib.items()))))
    return tuple(out)


def slide_style_signature(slide) -> list:
    """固定页的样式级签名：形状位置尺寸 + 文本 + 字体（含东亚字体）+ 字号/加粗/颜色 + 段落属性。

    用于保证第17页综合总结连字体、内容、格式都与模板逐字一致，而不只是文本一致。
    """
    sig = []
    for sh in slide.shapes:
        el = sh._element
        runs = []
        for r in el.findall(".//" + _a("r")):
            t = r.find(_a("t"))
            rPr = r.find(_a("rPr"))
            sz = b = latin = ea = color = ""
            if rPr is not None:
                sz, b = rPr.get("sz", ""), rPr.get("b", "")
                n = rPr.find(_a("latin"))
                latin = n.get("typeface", "") if n is not None else ""
                n = rPr.find(_a("ea"))
                ea = n.get("typeface", "") if n is not None else ""
                sf = rPr.find(_a("solidFill"))
                if sf is not None:
                    for c in sf:
                        color = c.tag.rsplit("}", 1)[-1] + ":" + c.get("val", "")
                        break
            runs.append((t.text if t is not None else "", sz, b, latin, ea, color))
        paragraphs = []
        for p in el.findall(".//" + _a("p")):
            pPr = p.find(_a("pPr"))
            if pPr is None:
                paragraphs.append(((), (), ()))
                continue
            paragraphs.append((
                tuple(sorted((k.rsplit("}", 1)[-1], v) for k, v in pPr.attrib.items())),
                _xml_style(pPr, "lnSpc"),
                _xml_style(pPr, "spcBef"),
            ))
        sig.append((
            sh.shape_id, str(sh.shape_type), sh.name,
            int(sh.left or 0), int(sh.top or 0), int(sh.width or 0), int(sh.height or 0),
            tuple(runs), tuple(paragraphs),
        ))
    return sig


def build_delivery_ppt(content_path: str | Path, out_path: str | Path, *,
                       force: bool = False, donor07: str | Path | None = None) -> Path:
    raw = load_json(content_path)
    errors, warnings, data = validate(raw)
    if errors:
        raise ValueError("内容校验未通过：\n" + "\n".join("  - " + x for x in errors))
    for w in warnings:
        if any(k in w for k in ("PPT", "总结", "案情", "财产", "情绪")):
            print("  ! " + w)

    profile = load_profile()
    lawyer = clean_profile_value(profile.get("代理律师姓名"))
    if not lawyer or any(x in lawyer for x in ("待填写", "待核实", "【", "】")):
        raise ValueError("config/profile.json 的代理律师姓名尚未填写完整")
    if not re.fullmatch(r"[\u4e00-\u9fa5A-Za-z0-9]{1,6}(女士|先生)", data["client_name"]):
        raise ValueError("客户称谓须为脱敏称谓，如“李女士”")

    out = Path(out_path)
    if out.exists() and not force:
        raise FileExistsError(f"输出已存在：{out}（加 --force 覆盖）")
    out.parent.mkdir(parents=True, exist_ok=True)

    deck_template = template_for(data["plan"])
    prs = Presentation(str(deck_template))
    expected_pages = PLAN_PAGES.get(data["plan"])
    if expected_pages and len(prs.slides) != expected_pages:
        raise ValueError(
            f"模板 {deck_template.name} 页数应为{expected_pages}页，实际为{len(prs.slides)}页，请核对模板"
        )
    _fill_identity_placeholders(prs, {"{{客户称谓}}": data["client_name"], "{{代理律师姓名}}": lawyer})
    normalize_04(prs, data)

    # 允许变化的只有：第11-12页（03案件基本情况）、第14页（04固定诉求）、第16页（05情感层面）。
    # 第17页综合总结固定沿用模板（字体、内容、格式全部一致），纳入基线强制比对。
    # 另可按用户明确指示，用 --donor07 整体替换07节成功案例。
    changeable = {11, 12, 16}
    if donor07:
        # 07 案例页数可能不同，替换后其后的页序号会顺延；只比较 07 之前的固定页。
        s07, _ = find_section(prs, "07")
        changeable.update(range(s07 + 2, len(prs.slides) + 1))
    baseline = _semantic_snapshot(prs, changeable)

    replace_03(prs, data)
    replace_05(prs, data)
    if donor07:
        donor = Presentation(str(donor07))
        copy_section(prs, donor, "07")
        normalize_case_titles(prs)

    # 收尾：整份 PPT 按《字体标注版》归一化（幂等，已归一化的固定页不变），
    # 密集页文字若超出文本框，自动按 0.05 步长微调行距；仍有溢出则拒绝输出。
    typo_report = _typo.normalize_deck(prs)
    if typo_report["overflow_after_fit"]:
        raise RuntimeError(
            "字体/排版自检未通过（文字可能溢出或压叠）：" + "；".join(typo_report["overflow_after_fit"])
        )
    prs.save(str(out))

    # ---- 重新打开做版式/完整性校验 ----
    check = Presentation(str(out))
    # 直接逐页比较基线中存在的非目标页。
    after = _semantic_snapshot(check, set(range(1, len(check.slides) + 1)) - set(baseline))
    if baseline != after:
        changed = [i for i in baseline if baseline.get(i) != after.get(i)]
        raise RuntimeError("内部校验失败：不允许改动的模板页发生变化：" + "、".join(map(str, changed)))
    # 第17页连字体、字号、颜色、段落间距等格式都须与模板一致
    template_prs = Presentation(str(deck_template))
    if slide_style_signature(check.slides[16]) != slide_style_signature(template_prs.slides[16]):
        raise RuntimeError("内部校验失败：第17页综合总结与模板不一致（字体/内容/格式须全部保持模板原貌）")

    target_text = "\n".join(
        sh.text_frame.text for i in (11, 12, 16, 17) for sh in _iter_text_shapes(check.slides[i - 1].shapes)
    )
    if "{{" in target_text or "}}" in target_text:
        raise RuntimeError("内部校验失败：历史模板占位符残留")
    if data["client_name"] not in "\n".join(
        sh.text_frame.text for sh in _iter_text_shapes(check.slides[0].shapes)
    ):
        raise RuntimeError("内部校验失败：封面客户称谓未替换")
    # 字体/格式合规复核：仅 微软雅黑/宋体 + 主题 Arial/微软雅黑，关键页字号/缩进/行距达标，无溢出压叠
    typo_issues = _typo.audit_deck(check)
    if typo_issues:
        raise RuntimeError("字体/格式合规校验未通过：\n" + "\n".join("  - " + x for x in typo_issues))
    return out


def delivery_main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="生成保留模板固定页面的《婚姻诊断书》PPTX")
    parser.add_argument("--content", required=True, help="案件 case.json")
    parser.add_argument("--out", required=True, help="输出 pptx 路径")
    parser.add_argument("--force", action="store_true", help="覆盖已有输出")
    parser.add_argument("--donor07", help="可选：仅当本地找到更合适的成功案例时，从该 PPTX 整体替换07节")
    args = parser.parse_args(argv)
    try:
        out = build_delivery_ppt(args.content, args.out, force=args.force, donor07=args.donor07)
    except Exception as exc:  # noqa: BLE001
        print("生成失败：" + str(exc), file=sys.stderr)
        return 1
    print("已生成：" + str(out))
    return 0


if __name__ == "__main__":
    raise SystemExit(delivery_main())

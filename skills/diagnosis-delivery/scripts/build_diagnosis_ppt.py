# -*- coding: utf-8 -*-
"""诊断交付：婚姻诊断书 PPT 生成器（保留模板的局部更新版）。

用法：
    python build_diagnosis_ppt.py --content case.json --out "诊断书.pptx"
    python build_diagnosis_ppt.py --content case.json --out "诊断书.pptx" --donor07 "可选的07素材.pptx"

本生成器使用仓库内固定的 28 页模板：
1. 只替换身份占位符：封面客户称谓、律师自我介绍中的代理律师姓名；
2. 只重写 03 案件基本情况（案情、子女、财产六项）与 05 案件分析（三层分析、总结）；
3. 02 板块含新增的第 9 页「锦旗照片合集」（素材见 assets/flags/，背景与版式同模板）；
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
    PLAN_TEMPLATES, TEMPLATE_DIR, clean_profile_value, load_json, load_profile, validate,
)

TEMPLATE = TEMPLATE_DIR / "diagnosis-deck.template.pptx"


def template_for(plan: str) -> Path:
    """按 case.json 的 PPT模板 字段返回对应的 28 页脱敏模板。"""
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


def find_section(prs: Presentation, num: str) -> tuple[int, int]:
    """返回节分隔页与其后内容的区间 [start, end)。"""
    slides = list(prs.slides)
    start = None
    for i, s in enumerate(slides):
        texts = slide_texts(s)
        if num in texts and len(texts) <= 4:
            start = i
    if start is None:
        raise ValueError(f"找不到第 {num} 节分隔页（页面上应有独立的“{num}”文本）")
    end = len(slides)
    for nxt in SECTION_NAMES:
        if int(nxt) <= int(num):
            continue
        for i in range(start + 1, len(slides)):
            texts = slide_texts(slides[i])
            if nxt in texts and len(texts) <= 4:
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
    font: str = "微软雅黑",
    size: float = 12,
    color: RGBColor = NAVY,
    line_spacing: float = 1.5,
    space_before: float = 0,
    align=PP_ALIGN.JUSTIFY,
    highlight_color: RGBColor = GOLD,
    label_color: RGBColor | None = None,
):
    """paragraphs: [{"label": "情感层面", "text": "...", "size": 16}, ...]"""
    _reset_paragraphs(tf, len(paragraphs))
    label_color = label_color or highlight_color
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
        if spec.get("label"):
            _add_run(p, spec["label"], font=font, size=size, color=label_color, bold=True)
        for text, highlight in parse_marks(spec.get("text", "")):
            _add_run(
                p,
                text,
                font=font,
                size=spec.get("size", size),
                color=highlight_color if highlight else spec.get("color", color),
                bold=spec.get("bold", False),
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
            ("房产" in t or re.match(r"^\s*\d+\s*[.．、]", t) or "子女情况" in t or "财产情况" in t)
            for t in texts
        )
        if has_property:
            facts_slide = s
        elif narrative_slide is None:
            narrative_slide = s
    if narrative_slide is None or facts_slide is None:
        raise ValueError("无法区分 03 的案情页与子女/财产页，请检查底稿版式")

    # 案情页：保留标题，正文重建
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
        font="宋体", size=12, color=NAVY, line_spacing=1.5,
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

    # 子女：15pt 加粗
    children_shape.left = Inches(3.99)
    children_shape.top = Inches(1.55)
    children_shape.width = Inches(5.15)
    children_shape.height = Inches(0.9)
    tf = children_shape.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    write_paragraphs(
        tf, [{"text": plain(data["children"]), "bold": True}],
        font="微软雅黑", size=15, color=NAVY, line_spacing=1.1,
    )
    bring_to_front(children_shape)

    # 财产：六项，标签加粗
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
    # 略向下扩展，避免长文本溢出卡片
    property_shape.top = Inches(3.55)
    property_shape.height = Inches(2.45)
    prop_chars = sum(char_count(item["label"] + item["value"]) for item in items)
    prop_size = 12 if prop_chars <= 250 else 11.5
    prop_spacing = 1.35 if prop_chars <= 250 else 1.3
    write_paragraphs(
        tf, paragraphs,
        font="微软雅黑", size=prop_size, color=NAVY, line_spacing=prop_spacing,
        label_color=NAVY,
    )
    bring_to_front(property_shape)


def replace_04(prs: Presentation, data: dict):
    claims = data.get("claims") or []
    if not claims:
        return
    contents = section_content(prs, "04")
    if not contents:
        raise ValueError("找不到 04 内容页")
    slide = contents[0]
    target = None
    for sh in slide.shapes:
        if sh.has_text_frame and re.match(r"^\s*1\s*[、.．]", sh.text_frame.text.strip()):
            target = sh
            break
    if target is None:
        raise ValueError("04 页找不到“1、……”诉求文本框")
    paragraphs = [{"text": f"{i}、{c}", "bold": True} for i, c in enumerate(claims, 1)]
    write_paragraphs(
        target.text_frame, paragraphs,
        font="微软雅黑", size=16, color=NAVY, line_spacing=1.4,
    )
    bring_to_front(target)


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

    # 分析页：三段
    body = pick_longest_body(analysis_slide, 120)
    for sh in body_shapes(analysis_slide, 120):
        if sh.shape_id != body.shape_id:
            remove_shape(sh)
    body.left = Inches(0.45)
    body.width = Inches(9.1)
    body.height = Inches(5.05)
    a = data["analysis"]
    texts = [a["emotion"], a["property"], a["children"]]
    paragraphs = []
    for i, (label, text) in enumerate(zip(["情感层面", "财产层面", "子女层面"], texts)):
        paragraphs.append({"label": label, "text": "", "space_before": 8 if i else 0})
        paragraphs.append({"text": text})
    total = sum(char_count(t) for t in texts)
    size = 12
    spacing = 1.5
    if total > 630:
        size = 11.5
        spacing = 1.45
    if total > 720:
        size = 11
        spacing = 1.4
    tf = body.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    write_paragraphs(
        tf, paragraphs,
        font="微软雅黑", size=size, color=NAVY, line_spacing=spacing,
    )
    bring_to_front(body)

    # 总结页
    body = pick_longest_body(summary_slide, 120)
    for sh in body_shapes(summary_slide, 120):
        if sh.shape_id != body.shape_id:
            remove_shape(sh)
    body.left = Inches(0.45)
    body.width = Inches(9.1)
    body.height = Inches(5.05)
    conclusion = data["conclusion"]
    paragraphs = []
    for i, text in enumerate(conclusion):
        spec = {"text": text, "line_spacing": 1.5, "space_before": 10 if i else 0}
        if i == 0:
            spec.update({"bold": True, "color": GOLD})
        if i == len(conclusion) - 1:
            spec.update({"size": 16, "bold": True, "color": GOLD, "space_before": 10})
        paragraphs.append(spec)
    total_summary = sum(char_count(p) for p in conclusion)
    summary_size = 12 if total_summary <= 560 else 11.5
    summary_spacing = 1.5 if total_summary <= 560 else 1.45
    tf = body.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    write_paragraphs(
        tf, paragraphs,
        font="微软雅黑", size=summary_size, color=NAVY, line_spacing=summary_spacing,
    )
    bring_to_front(body)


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
            font="微软雅黑", size=12, color=NAVY,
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
        if n > 400:
            errors.append(f"03 案情 {n} 字，超过 400 字")
        elif n < 300:
            warns.append(f"03 案情 {n} 字，偏短（目标 330-400）")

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

    conclusion = data.get("conclusion") or []
    if isinstance(conclusion, str):
        conclusion = [p for p in conclusion.split("\n\n") if p.strip()]
    n = sum(char_count(p) for p in conclusion)
    if not 450 <= n <= 700:
        errors.append(f"05 总结 {n} 字，必须在 450-700 字之间")
    if data.get("strategy") and conclusion:
        if plain(data["strategy"]) not in plain(conclusion[-1]):
            errors.append("05 最后一段必须包含与 06 一致的方案名称 strategy")

    # 用词与残留
    joined = "\n".join(summary) + "\n" + "\n".join(str(v) for v in analysis.values()) + "\n" + "\n".join(conclusion)
    for word in BANNED:
        if word in joined:
            warns.append(f"出现可能构成负面衬托的词：“{word}”，请改为正面表述")
    if "____" in joined or "XX" in joined or "××" in joined:
        errors.append("正文仍有占位符（____ / XX / ××）")
    if "她" in joined or "他" in joined:
        warns.append("正文出现“她/他”，请确认不是指代客户；客户统一用“您”")
    if not any("您" in p for p in summary):
        warns.append("03 案情建议使用“您”称呼客户")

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
        "字数：案情 %d｜情感 %d｜财产 %d｜子女 %d｜总结 %d"
        % (
            sum(char_count(p) for p in data["case_summary"]),
            char_count(data["analysis"]["emotion"]),
            char_count(data["analysis"]["property"]),
            char_count(data["analysis"]["children"]),
            sum(char_count(p) for p in data["conclusion"]),
        )
    )
    titles = strategy_titles(check)
    main_titles = [t for t in titles if not t.startswith("诉讼阶段")]
    if len(set(main_titles)) > 1:
        print("  ! 06 各页标题不一致：" + " / ".join(dict.fromkeys(main_titles)))
        print("    请统一各页标题，或在 05 结尾使用与第一页一致的方案名称。")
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
    if len(prs.slides) != 28:
        raise ValueError(f"模板 {deck_template.name} 页数应为28页，实际为{len(prs.slides)}页，请核对模板")
    _fill_identity_placeholders(prs, {"{{客户称谓}}": data["client_name"], "{{代理律师姓名}}": lawyer})

    # 允许变化的只有：第11-12页（03案件基本情况）、第16-17页（05案件分析）。
    # 另可按用户明确指示，用 --donor07 整体替换第23-25页成功案例。
    changeable = {11, 12, 16, 17}
    if donor07:
        # 07 案例页数可能不同，替换后其后的页序号会顺延；只比较07之前的固定页。
        changeable.update(range(23, 29))
    baseline = _semantic_snapshot(prs, changeable)

    replace_03(prs, data)
    replace_05(prs, data)
    if donor07:
        donor = Presentation(str(donor07))
        copy_section(prs, donor, "07")
        normalize_case_titles(prs)
    prs.save(str(out))

    # ---- 重新打开做版式/完整性校验 ----
    check = Presentation(str(out))
    # 直接逐页比较基线中存在的非目标页。
    after = _semantic_snapshot(check, set(range(1, len(check.slides) + 1)) - set(baseline))
    if baseline != after:
        changed = [i for i in baseline if baseline.get(i) != after.get(i)]
        raise RuntimeError("内部校验失败：不允许改动的模板页发生变化：" + "、".join(map(str, changed)))

    target_text = "\n".join(
        sh.text_frame.text for i in (11, 12, 16, 17) for sh in _iter_text_shapes(check.slides[i - 1].shapes)
    )
    if "{{" in target_text or "}}" in target_text:
        raise RuntimeError("内部校验失败：历史模板占位符残留")
    if data["client_name"] not in "\n".join(
        sh.text_frame.text for sh in _iter_text_shapes(check.slides[0].shapes)
    ):
        raise RuntimeError("内部校验失败：封面客户称谓未替换")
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

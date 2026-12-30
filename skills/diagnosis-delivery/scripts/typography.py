#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""诊断交付 PPT 字体 / 排版标准（唯一基准：律所《婚姻诊断书字体标注版》）。

标准要点：
- 标题、小标题、标签、强调：微软雅黑；长段正文：宋体；主题字体 major/minor = Arial + 微软雅黑。
- 封面：客户称谓 25、案件类型 30、主标题 66、英文 27（加粗）。
- 目录：条目 23/21，目录二字 70；节分隔页：数字 180、节名 55。
- 01 首席律师寄语：微软雅黑 12，多倍行距 1.60，首行缩进 2 字符；强调加粗。
- 02 律师自我介绍：微软雅黑 13（强调加粗），标题 30。
- 03 案件基本情况：标题 30；案情正文宋体 12，首行缩进 2 字符，行距 1.50；
  子女/财产小标题 20；子女正文微软雅黑 13；财产正文微软雅黑 12（小标题加粗蓝色 222558），行距 1.50；表格宋体 10。
- 04 核心诉求：标题 30；导语微软雅黑 18 加粗（渐变）；诉求条目微软雅黑 16 加粗（222558），行距 1.50；
  服务说明微软雅黑 14（强调加粗 C8996E），行距 1.70。
- 05 案件分析：分析页与总结页正文宋体 12，段落标签/强调微软雅黑 12 加粗（C8996E），
  首行缩进 2 字符，行距 1.50；总结末段“综上……”微软雅黑 16 加粗（C8996E）。
- 06 办案思路：大标题 30（渐变）；首段微软雅黑 16 加粗、首行缩进 2 字符；阶段标题微软雅黑 19 加粗（222558）；
  小标题微软雅黑 14；正文宋体 14，强调微软雅黑 14（C8996E），行距 1.50（密集页允许上下微调）。
- 07 成功案例：案例序号 30；大标题微软雅黑 24 加粗（1F2256），行距 1.20；
  正文宋体 14，小标题/加粗微软雅黑 14 加粗，强调微软雅黑 14（C8996E），行距 1.50（密集卡片允许上下微调）。
- 08 律师声明：微软雅黑 15 加粗（1F2256），首行缩进 2 字符，行距 1.80。

本模块同时提供：
- normalize_deck(prs)  —— 把整份 PPT 的字体/字号/加粗/颜色/缩进/行距归一化到上述标准（幂等）；
- find_overflows(prs)  —— 按文本框几何估算文字溢出/压叠，供生成后自检。
"""
from __future__ import annotations

import math
import re
from typing import Iterable

from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.text import PP_ALIGN
from pptx.util import Pt
from lxml import etree

TITLE_FONT = "微软雅黑"
BODY_FONT = "宋体"
NAVY = "222558"
GOLD = "C8996E"
DEEP = "1F2256"
BLACK = "000000"

ALLOWED_FONTS = {
    "微软雅黑", "宋体", "Arial",
    "+mj-ea", "+mn-ea", "+mj-lt", "+mn-lt", "+mj-cs", "+mn-cs",
}
FORBIDDEN_FONTS = (
    "ShuS-SC", "NotoSansCJKsc-Regular", "NotoSansCJKsc", "HarmonyOS_Sans",
    "PingFang SC", "PingFang", "Aptos", "Aptos Display",
)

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

_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
_P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"

STAGE_RE = re.compile(r"^\s*[•·]?\s*(?:第[一二三四五六七八九十]阶段|诉讼阶段)\s*[：:]")
GOLD_HEXES = {"C8996E", "DAA97A"}
LABELS_05 = {"情感层面", "感情层面", "财产层面", "子女层面", "孩子层面"}


# ---------------------------------------------------------------------------
# 基础读写
# ---------------------------------------------------------------------------
def iter_text_shapes(shapes) -> Iterable:
    for sh in shapes:
        if getattr(sh, "shape_type", None) == 6:  # GROUP
            yield from iter_text_shapes(sh.shapes)
        elif getattr(sh, "has_text_frame", False):
            yield sh


def _text(sh) -> str:
    return sh.text_frame.text.strip() if getattr(sh, "has_text_frame", False) else ""


def _has_grad(run) -> bool:
    rPr = run._r.find(_A + "rPr")
    return rPr is not None and rPr.find(_A + "gradFill") is not None


def _color(run) -> str | None:
    try:
        c = run.font.color
        if c.type == 1:  # RGB
            return str(c.rgb).upper()
    except Exception:
        pass
    return None


def _is_gold(run) -> bool:
    return _color(run) in GOLD_HEXES


def _set_font(run, name: str) -> None:
    run.font.name = name
    rPr = run._r.get_or_add_rPr()
    for tag in ("ea", "cs"):
        el = rPr.find(_A + tag)
        if el is None:
            el = etree.SubElement(rPr, _A + tag)
        el.set("typeface", name)


def _set_run(run, *, font: str | None = None, size: float | None = None,
             bold: bool | None = None, color: str | None = None) -> None:
    if font:
        _set_font(run, font)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if color is not None and not _has_grad(run):
        run.font.color.rgb = RGBColor.from_string(color)


def _set_para(para, *, ls: float | None = None, indent_pt: float | None = None,
              justify: bool | None = None) -> None:
    if justify is True:
        para.alignment = PP_ALIGN.JUSTIFY
    if ls is not None:
        para.line_spacing = ls
    if indent_pt is not None:
        pPr = para._p.get_or_add_pPr()
        pPr.set("indent", str(int(round(indent_pt * 12700))))


def _all_runs(sh):
    for p in sh.text_frame.paragraphs:
        for r in p.runs:
            if r.text:
                yield r


def _para_size(para, default: float = 12.0) -> float:
    sizes = [r.font.size.pt for r in para.runs if r.font.size is not None]
    return max(sizes) if sizes else default


def _max_shape_size(sh) -> float:
    sizes = [r.font.size.pt for r in _all_runs(sh) if r.font.size is not None]
    return max(sizes) if sizes else 0.0


# ---------------------------------------------------------------------------
# 章节识别
# ---------------------------------------------------------------------------
def split_sections(prs) -> dict[str, list]:
    slides = list(prs.slides)
    dividers: list[tuple[int, str]] = []
    for i, s in enumerate(slides):
        texts = [_text(sh) for sh in s.shapes if getattr(sh, "has_text_frame", False)]
        texts = [t for t in texts if t]
        if len(texts) > 4:
            continue
        for num, name in SECTION_NAMES.items():
            if name in texts and i > 1:
                dividers.append((i, num))
                break
    dividers.sort()
    out: dict[str, list] = {}
    for k, (idx, num) in enumerate(dividers):
        end = dividers[k + 1][0] if k + 1 < len(dividers) else len(slides)
        out[num] = slides[idx + 1:end]
    return out


# ---------------------------------------------------------------------------
# 主题字体
# ---------------------------------------------------------------------------
def _patch_theme_xml(xml: str, latin: str = "Arial", ea: str = TITLE_FONT) -> str:
    def patch_block(m):
        block = m.group(0)
        b = re.sub(r'(<a:latin[^>]*typeface=")[^"]*(")', rf"\g<1>{latin}\g<2>", block, count=1)
        if re.search(r"<a:ea[^>]*>", b):
            b = re.sub(r'(<a:ea[^>]*typeface=")[^"]*(")', rf"\g<1>{ea}\g<2>", b, count=1)
            b = re.sub(r"<a:ea\s*/>", f'<a:ea typeface="{ea}"/>', b, count=1)
        else:
            b = b.replace("</a:latin>", f'</a:latin><a:ea typeface="{ea}"/>', 1)
            if f'<a:ea typeface="{ea}"/>' not in b:
                # 自闭合 <a:latin .../> 的情况
                b = re.sub(r"(<a:latin[^>]*/>)", rf"\1<a:ea typeface=\"{ea}\"/>", b, count=1)
        b = re.sub(r'(<a:cs[^>]*typeface=")[^"]*(")', rf"\g<1>{latin}\g<2>", b, count=1)
        return b

    for tag in ("majorFont", "minorFont"):
        xml = re.sub(rf"<a:{tag}>.*?</a:{tag}>", patch_block, xml, flags=re.S)
    return xml


def set_theme_fonts(prs, latin: str = "Arial", ea: str = TITLE_FONT) -> None:
    for part in prs.part.package.iter_parts():
        if "/ppt/theme/theme" in str(part.partname):
            xml = part.blob.decode("utf-8")
            new = _patch_theme_xml(xml, latin, ea)
            if new != xml:
                part._blob = new.encode("utf-8")


def theme_fonts(prs) -> dict:
    out = {}
    for part in prs.part.package.iter_parts():
        if "/ppt/theme/theme" in str(part.partname):
            xml = part.blob.decode("utf-8")
            for tag in ("majorFont", "minorFont"):
                m = re.search(rf"<a:{tag}>(.*?)</a:{tag}>", xml, re.S)
                if not m:
                    continue
                block = m.group(1)
                latin = re.search(r'<a:latin[^>]*typeface="([^"]*)"', block)
                ea = re.search(r'<a:ea[^>]*typeface="([^"]*)"', block)
                out[tag] = (latin.group(1) if latin else "", ea.group(1) if ea else "")
            break
    return out


# ---------------------------------------------------------------------------
# 各节归一化
# ---------------------------------------------------------------------------
def _norm_cover(slide) -> None:
    for sh in iter_text_shapes(slide.shapes):
        t = _text(sh)
        if not t:
            continue
        if "{{客户称谓}}" in t or re.fullmatch(r"[\u4e00-\u9fa5]{1,4}(女士|先生)", t):
            for r in _all_runs(sh):
                _set_run(r, font=TITLE_FONT, size=25, bold=True)
        elif "一案" in t:
            for r in _all_runs(sh):
                _set_run(r, font=TITLE_FONT, size=30, bold=True)
        elif t == "婚姻诊断书":
            for r in _all_runs(sh):
                _set_run(r, font=TITLE_FONT, size=66, bold=True)
        elif "Marriage" in t:
            for r in _all_runs(sh):
                _set_run(r, font=TITLE_FONT, size=27, bold=True)


def _norm_toc(slide) -> None:
    for sh in iter_text_shapes(slide.shapes):
        t = _text(sh)
        if not t:
            continue
        if t == "目录":
            for r in _all_runs(sh):
                _set_run(r, font=TITLE_FONT, size=70, bold=True)
        elif re.match(r"^0\d", t):
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    if not r.text:
                        continue
                    sz = r.font.size.pt if r.font.size else 21
                    _set_run(r, font=TITLE_FONT, size=23 if sz >= 22 else 21, bold=True)


def _norm_divider(slide, num: str) -> None:
    for sh in iter_text_shapes(slide.shapes):
        t = _text(sh)
        if not t:
            continue
        if t == SECTION_NAMES[num]:
            for r in _all_runs(sh):
                _set_run(r, font=TITLE_FONT, size=55, bold=True)
                if _color(r) is None and not _has_grad(r):
                    _set_run(r, color=NAVY)
        elif t == num or re.fullmatch(r"0\d", t):
            for r in _all_runs(sh):
                _set_run(r, font=TITLE_FONT, size=180, bold=True)


def _norm_01(slide) -> None:
    for sh in iter_text_shapes(slide.shapes):
        t = _text(sh)
        if not t:
            continue
        if len(t) <= 12 and _max_shape_size(sh) >= 24:
            for r in _all_runs(sh):
                _set_run(r, font=TITLE_FONT, size=30, bold=True)
            continue
        for p in sh.text_frame.paragraphs:
            for r in p.runs:
                if not r.text:
                    continue
                _set_run(r, font=TITLE_FONT, size=12, bold=bool(r.font.bold))
            _set_para(p, ls=1.6, indent_pt=24, justify=True)


def _norm_02(slide) -> None:
    for sh in iter_text_shapes(slide.shapes):
        t = _text(sh)
        if not t:
            continue
        if len(t) <= 12 and _max_shape_size(sh) >= 24:
            for r in _all_runs(sh):
                _set_run(r, font=TITLE_FONT, size=30, bold=True)
            continue
        for p in sh.text_frame.paragraphs:
            for r in p.runs:
                if not r.text:
                    continue
                _set_run(r, font=TITLE_FONT, size=13, bold=bool(r.font.bold))


def _norm_03(contents: list) -> None:
    for slide in contents:
        texts = [_text(sh) for sh in slide.shapes if getattr(sh, "has_text_frame", False)]
        is_facts = any("子女情况" in t or "财产情况" in t for t in texts)
        for sh in iter_text_shapes(slide.shapes):
            t = _text(sh)
            if not t:
                continue
            top = (sh.top or 0) / 914400
            if t == "案件基本情况" or (len(t) <= 10 and _max_shape_size(sh) >= 24):
                for r in _all_runs(sh):
                    _set_run(r, font=TITLE_FONT, size=30, bold=True)
                continue
            if is_facts:
                if t == "子女情况" or t.startswith("财产情况"):
                    for r in _all_runs(sh):
                        _set_run(r, font=TITLE_FONT, size=20, bold=True)
                    continue
                if (
                    ("育有" in t or "婚内育" in t or "婚后育" in t or "未生育" in t)
                    and top < 2.3 and len(t) < 120
                ):
                    for p in sh.text_frame.paragraphs:
                        for r in p.runs:
                            if not r.text:
                                continue
                            _set_run(r, font=TITLE_FONT, size=13, bold=True, color=NAVY)
                        _set_para(p, ls=1.5, indent_pt=0, justify=True)
                    continue
                if top > 2.4 and len(t) > 20:
                    for p in sh.text_frame.paragraphs:
                        for r in p.runs:
                            if not r.text:
                                continue
                            _set_run(r, font=TITLE_FONT, size=12, bold=bool(r.font.bold), color=NAVY)
                        _set_para(p, ls=1.5, indent_pt=0, justify=True)
                    continue
            else:
                if len(t) > 50:
                    for p in sh.text_frame.paragraphs:
                        for r in p.runs:
                            if not r.text:
                                continue
                            _set_run(r, font=BODY_FONT, size=12, bold=False, color=NAVY)
                        _set_para(p, ls=1.5, indent_pt=24, justify=True)


def _norm_04(slide) -> None:
    for sh in iter_text_shapes(slide.shapes):
        t = _text(sh)
        if not t:
            continue
        if t == "您的核心诉求":
            for r in _all_runs(sh):
                _set_run(r, font=TITLE_FONT, size=30, bold=True, color=NAVY)
            continue
        if "经过沟通" in t:
            for r in _all_runs(sh):
                _set_run(r, font=TITLE_FONT, size=18, bold=True)
            continue
        top = (sh.top or 0) / 914400
        if (sh.left or 0) > 2800000 and 1.2 < top < 2.6:
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    if not r.text:
                        continue
                    _set_run(r, font=TITLE_FONT, size=16, bold=True, color=NAVY)
                _set_para(p, ls=1.5, indent_pt=0, justify=True)
            continue
        if len(t) > 40:
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    if not r.text:
                        continue
                    if _is_gold(r):
                        _set_run(r, font=TITLE_FONT, size=14, bold=True, color=GOLD)
                    else:
                        _set_run(r, font=TITLE_FONT, size=14, bold=False, color=NAVY)
                _set_para(p, ls=1.7, indent_pt=0, justify=True)


def _is_label_para(t: str) -> bool:
    return t.strip().rstrip("：:") in LABELS_05


def _norm_05(contents: list) -> None:
    for idx, slide in enumerate(contents):
        # 总结页（含“经过以上分析/综上”）走总结规则，其余为分析页
        joined = "\n".join(_text(sh) for sh in slide.shapes if getattr(sh, "has_text_frame", False))
        is_summary = ("经过以上分析" in joined or "综上" in joined) and idx > 0
        longest = None
        for sh in iter_text_shapes(slide.shapes):
            if longest is None or len(_text(sh)) > len(_text(longest)):
                longest = sh
        if longest is None:
            continue
        paras = list(longest.text_frame.paragraphs)
        for pi, p in enumerate(paras):
            t = p.text.strip()
            if not t:
                continue
            last = pi == len(paras) - 1
            if is_summary and (last or "综上" in t):
                for r in p.runs:
                    if r.text:
                        _set_run(r, font=TITLE_FONT, size=16, bold=True, color=GOLD)
                _set_para(p, ls=1.5, indent_pt=24, justify=True)
                continue
            if (not is_summary) and _is_label_para(t):
                for r in p.runs:
                    if r.text:
                        _set_run(r, font=TITLE_FONT, size=12, bold=True, color=GOLD)
                _set_para(p, ls=1.5, indent_pt=24, justify=True)
                continue
            for r in p.runs:
                if not r.text:
                    continue
                if _is_gold(r):
                    _set_run(r, font=TITLE_FONT, size=12, bold=True, color=GOLD)
                else:
                    _set_run(r, font=BODY_FONT, size=12, bold=False, color=NAVY)
            _set_para(p, ls=1.5, indent_pt=24, justify=True)


def _norm_06(contents: list) -> list:
    """返回 06 正文段落列表，供密集页微调行距。"""
    body_paras = []
    for si, slide in enumerate(contents):
        intro_shape = None
        top_min = 1e9
        for sh in iter_text_shapes(slide.shapes):
            n = len(_text(sh))
            if n > 30 and (sh.top or 0) / 914400 < top_min:
                intro_shape, top_min = sh, (sh.top or 0) / 914400
        intro_id = intro_shape.shape_id if intro_shape is not None else None
        for sh in iter_text_shapes(slide.shapes):
            t = _text(sh)
            if not t:
                continue
            if len(t) <= 40 and _max_shape_size(sh) >= 24:
                for r in _all_runs(sh):
                    _set_run(r, font=TITLE_FONT, size=30, bold=True)
                continue
            for pi, p in enumerate(sh.text_frame.paragraphs):
                pt = p.text.strip()
                if not pt:
                    continue
                if STAGE_RE.match(pt):
                    for r in p.runs:
                        if r.text:
                            _set_run(r, font=TITLE_FONT, size=19, bold=True, color=NAVY)
                    continue
                is_intro = (
                    si == 0 and sh.shape_id == intro_id and pi == 0
                ) or pt.startswith("鉴于")
                if is_intro:
                    for r in p.runs:
                        if not r.text:
                            continue
                        if _is_gold(r):
                            _set_run(r, font=TITLE_FONT, size=16, bold=True, color=GOLD)
                        else:
                            _set_run(r, font=TITLE_FONT, size=16, bold=True, color=BLACK)
                    _set_para(p, ls=1.5, indent_pt=32, justify=True)
                    continue
                for r in p.runs:
                    if not r.text:
                        continue
                    if r.font.bold:
                        _set_run(r, font=TITLE_FONT, size=14, bold=True,
                                 color=GOLD if _is_gold(r) else BLACK)
                    elif _is_gold(r):
                        _set_run(r, font=TITLE_FONT, size=14, bold=False, color=GOLD)
                    else:
                        _set_run(r, font=BODY_FONT, size=14, bold=False, color=BLACK)
                _set_para(p, ls=1.5, indent_pt=28, justify=True)
                body_paras.append(p)
    return body_paras


def _merge_split_headline(slide) -> None:
    """常规底稿第 24 页把一行大标题拆成两个文本框，合并为一个避免 24 号字换行错位。"""
    heads = []
    for sh in iter_text_shapes(slide.shapes):
        t = _text(sh)
        if not t or "\x0b" in t or "\n" in t:
            continue
        top = (sh.top or 0) / 914400
        if top < 2.0 and len(t) > 12 and _max_shape_size(sh) >= 18:
            heads.append(sh)
    if len(heads) != 2:
        return
    heads.sort(key=lambda x: ((x.top or 0), (x.left or 0)))
    a, b = heads
    if abs((a.top or 0) - (b.top or 0)) / 914400 > 0.6:
        return
    joined = _text(a) + _text(b)
    p = a.text_frame.paragraphs[0]
    runs = list(p.runs)
    if not runs:
        return
    runs[0].text = joined
    for r in runs[1:]:
        r._r.getparent().remove(r._r)
    b._element.getparent().remove(b._element)
    a.width = int(8.7 * 914400)
    a.height = int(1.15 * 914400)


def _shift_body_below_headline(slide, slide_h: float) -> None:
    """标题按 24 号重排后若压到下方正文，整体下移正文（不超出页面为限）。"""
    heads = []
    for sh in iter_text_shapes(slide.shapes):
        t = _text(sh)
        if not t:
            continue
        top = (sh.top or 0) / 914400
        if top < 2.0 and len(t) > 12 and _max_shape_size(sh) >= 20:
            heads.append(sh)
    if not heads:
        return
    head = min(heads, key=lambda x: ((x.top or 0), (x.left or 0)))
    head_top = (head.top or 0) / 914400
    est, _ = _shape_metrics(head)
    head_bottom = head_top + est
    bodies = [
        sh for sh in iter_text_shapes(slide.shapes)
        if _text(sh) and (sh.top or 0) / 914400 >= head_top + 0.3
        and len(_text(sh)) > 12
    ]
    if not bodies:
        return
    min_top = min((sh.top or 0) for sh in bodies) / 914400
    if head_bottom + 0.04 <= min_top:
        return
    delta = head_bottom + 0.05 - min_top
    max_bottom = max((sh.top or 0) + (sh.height or 0) for sh in bodies) / 914400
    if max_bottom + delta > slide_h - 0.05:
        return
    for sh in bodies:
        sh.top = int((sh.top or 0) + delta * 914400)


def _norm_07(contents: list, slide_h: float) -> list:
    body_paras = []
    for slide in contents:
        _merge_split_headline(slide)
        for sh in iter_text_shapes(slide.shapes):
            t = _text(sh)
            if not t:
                continue
            top = (sh.top or 0) / 914400
            if re.fullmatch(r"案例\s*\d+", t):
                for r in _all_runs(sh):
                    _set_run(r, font=TITLE_FONT, size=30, bold=True)
                continue
            if top < 2.0 and len(t) > 12 and _max_shape_size(sh) >= 18:
                for p in sh.text_frame.paragraphs:
                    for r in p.runs:
                        if r.text:
                            _set_run(r, font=TITLE_FONT, size=24, bold=True, color=DEEP)
                    _set_para(p, ls=1.2, indent_pt=0, justify=False)
                continue
            if len(t) > 12:
                for p in sh.text_frame.paragraphs:
                    for r in p.runs:
                        if not r.text:
                            continue
                        if r.font.bold:
                            _set_run(r, font=TITLE_FONT, size=14, bold=True,
                                     color=GOLD if _is_gold(r) else BLACK)
                        elif _is_gold(r):
                            _set_run(r, font=TITLE_FONT, size=14, bold=False, color=GOLD)
                        else:
                            _set_run(r, font=BODY_FONT, size=14, bold=False, color=BLACK)
                    _set_para(p, ls=1.5, indent_pt=0, justify=True)
                    body_paras.append(p)
        _shift_body_below_headline(slide, slide_h)
    return body_paras


def _norm_08(contents: list) -> None:
    for slide in contents:
        for sh in iter_text_shapes(slide.shapes):
            t = _text(sh)
            if not t:
                continue
            if len(t) <= 12 and _max_shape_size(sh) >= 24:
                for r in _all_runs(sh):
                    _set_run(r, font=TITLE_FONT, size=30, bold=True)
                continue
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    if r.text:
                        _set_run(r, font=TITLE_FONT, size=15, bold=True, color=DEEP)
                _set_para(p, ls=1.8, indent_pt=30, justify=True)


# ---------------------------------------------------------------------------
# 溢出/压叠估算
# ---------------------------------------------------------------------------
def _para_lines(p, usable_w_pt: float) -> tuple[int, float]:
    size = _para_size(p, 12.0)
    text = p.text.replace("\x0b", "\n")
    lines = 0
    for seg in text.split("\n"):
        w = sum(size if ord(c) > 0x2E80 else size * 0.55 for c in seg)
        lines += max(1, math.ceil(max(0.0, w - 0.6) / max(1.0, usable_w_pt)))
    ls = p.line_spacing if p.line_spacing is not None else 1.0
    if hasattr(ls, "pt"):
        lh = float(ls.pt)
    else:
        lh = size * 1.2 * float(ls or 1.0)
    return lines, lines * lh


def _insets_pt(sh) -> tuple[float, float]:
    """返回 (左右内边距合计 pt, 上下内边距合计 pt)。未标注时按 PowerPoint 默认 0.1in / 0.05in。"""
    bp = sh.text_frame._txBody.find(_A + "bodyPr")
    vals = {}
    for k, default in (("lIns", 91440), ("rIns", 91440), ("tIns", 45720), ("bIns", 45720)):
        v = bp.get(k) if bp is not None else None
        vals[k] = int(v) if v is not None else default
    return (vals["lIns"] + vals["rIns"]) / 12700.0, (vals["tIns"] + vals["bIns"]) / 12700.0


def _shape_height_pt(sh) -> float:
    w_pt = (sh.width or 0) / 914400 * 72
    ir, _ = _insets_pt(sh)
    usable = max(10.0, w_pt - ir)
    total = 0.0
    for p in sh.text_frame.paragraphs:
        _, h = _para_lines(p, usable)
        total += h
    return total


def _shape_metrics(sh) -> tuple[float, float]:
    """返回 (估算文字高度 in, 估算文字最大行宽 in)。"""
    w_pt = (sh.width or 0) / 914400 * 72
    ir, _ = _insets_pt(sh)
    usable = max(10.0, w_pt - ir)
    total_h = 0.0
    max_w = 0.0
    wrapped = False
    for p in sh.text_frame.paragraphs:
        size = _para_size(p, 12.0)
        lines, h = _para_lines(p, usable)
        total_h += h
        if lines > 1:
            wrapped = True
        for seg in p.text.replace("\x0b", "\n").split("\n"):
            w = sum(size if ord(c) > 0x2E80 else size * 0.55 for c in seg)
            max_w = max(max_w, w)
    width = min(w_pt, usable) if wrapped else min(w_pt, max_w + 2.0)
    return total_h / 72.0, width / 72.0


def find_overflows(prs, tol_in: float = 0.04) -> list[str]:
    """估算文字明显超出自身文本框、出界或压到下方文字的情形。"""
    problems: list[str] = []
    slide_h = prs.slide_height / 914400
    for i, slide in enumerate(prs.slides, 1):
        rects = []
        for sh in iter_text_shapes(slide.shapes):
            if not _text(sh):
                continue
            if (sh.width or 0) / 914400 < 0.3:
                continue
            est, tw = _shape_metrics(sh)
            top = (sh.top or 0) / 914400
            left = (sh.left or 0) / 914400
            box_h = (sh.height or 0) / 914400
            rects.append((sh, top, left, tw, box_h, est))
        for sh, top, left, tw, box_h, est in rects:
            if est <= box_h + 0.10:
                continue
            bottom = top + est
            if bottom > slide_h - 0.02:
                problems.append(
                    f"第{i}页 [{sh.shape_id}] 文字估算到 {bottom:.2f}in，超出页面 {slide_h:.2f}in"
                    f"（框高 {box_h:.2f}，估算 {est:.2f}）"
                )
            for sh2, t2, l2, tw2, h2, e2 in rects:
                if sh2 is sh:
                    continue
                band_top = max(top, t2)
                band_bot = min(bottom, t2 + max(e2, h2))
                if band_bot - band_top < 0.06:
                    continue
                if min(left + tw, l2 + tw2) - max(left, l2) > 0.06 and t2 > top + 0.05:
                    problems.append(
                        f"第{i}页 [{sh.shape_id}] 文字估算到 {bottom:.2f}in，压到 [{sh2.shape_id}]（top {t2:.2f}in）"
                    )
                    break
    return problems


# ---------------------------------------------------------------------------
# 主入口
# ---------------------------------------------------------------------------
def _widen_single_line_shapes(prs) -> None:
    """单行短文本（标题、小标题、姓名等）若因字号变大将换行，向右（或居中向两侧）放宽文本框。"""
    slide_w = prs.slide_width / 914400
    for slide in prs.slides:
        for sh in iter_text_shapes(slide.shapes):
            t = _text(sh)
            if not t or len(t) > 40 or "\x0b" in t or "\n" in t:
                continue
            if len(sh.text_frame.paragraphs) != 1:
                continue
            p = sh.text_frame.paragraphs[0]
            size = _para_size(p, 12.0)
            need = sum(size if ord(c) > 0x2E80 else size * 0.55 for c in p.text)
            ir, _ = _insets_pt(sh)
            need_pt = need + ir + 3.0
            cur_pt = (sh.width or 0) / 914400 * 72
            if need_pt <= cur_pt + 1.0:
                continue
            left = (sh.left or 0) / 914400
            new_w = min(need_pt / 72.0, slide_w - left - 0.06)
            if new_w <= cur_pt / 72.0:
                continue
            if p.alignment == PP_ALIGN.CENTER:
                grow = new_w - cur_pt / 72.0
                if left - grow / 2 >= 0.05:
                    sh.left = int((left - grow / 2) * 914400)
            sh.width = int(new_w * 914400)


def _norm_orphan_rPr(prs) -> None:
    """换行符 a:br / 段落结束 a:endParaRPr / 域 a:fld 上残留的旧字体，改为同段落正文字体。"""
    for slide in prs.slides:
        for p in slide._element.iter(_A + "p"):
            name = None
            for r in p.findall(_A + "r"):
                rPr = r.find(_A + "rPr")
                if rPr is None:
                    continue
                lat = rPr.find(_A + "latin")
                tf = lat.get("typeface") if lat is not None else None
                if tf in ALLOWED_FONTS:
                    name = tf
                    break
            name = name or TITLE_FONT
            targets = list(p.findall(_A + "endParaRPr"))
            for tag in ("br", "fld"):
                for node in p.findall(_A + tag):
                    rPr = node.find(_A + "rPr")
                    if rPr is not None:
                        targets.append(rPr)
            for rPr in targets:
                for tag in ("latin", "ea", "cs"):
                    el = rPr.find(_A + tag)
                    if el is not None:
                        cur = el.get("typeface")
                        if cur and cur not in ALLOWED_FONTS:
                            el.set("typeface", name)


def normalize_deck(prs, *, fit_06_07: bool = True) -> dict:
    """把整份 PPT 归一化到标注版字体/排版标准（幂等）。返回处理报告。"""
    set_theme_fonts(prs)
    slides = list(prs.slides)
    if slides:
        _norm_cover(slides[0])
    if len(slides) > 1:
        _norm_toc(slides[1])
    secs = split_sections(prs)
    for num, contents in secs.items():
        # 找该节分隔页
        idx = None
        for i, s in enumerate(slides):
            texts = [_text(sh) for sh in s.shapes if getattr(sh, "has_text_frame", False)]
            if SECTION_NAMES[num] in [t.strip() for t in texts if t.strip()] and len([t for t in texts if t.strip()]) <= 4 and i > 1:
                idx = i
                break
        if idx is not None:
            _norm_divider(slides[idx], num)
        if num == "01":
            for s in contents:
                _norm_01(s)
        elif num == "02":
            for s in contents:
                _norm_02(s)
        elif num == "03":
            _norm_03(contents)
        elif num == "04":
            for s in contents:
                _norm_04(s)
        elif num == "05":
            _norm_05(contents)
        elif num == "06":
            _norm_06(contents)
        elif num == "07":
            _norm_07(contents, prs.slide_height / 914400)
        elif num == "08":
            _norm_08(contents)

    _widen_single_line_shapes(prs)

    # 收尾：清掉换行符/段落结束标记上残留的旧字体，再把任何残留的非标准显式字体统一为微软雅黑
    _norm_orphan_rPr(prs)
    for slide in slides:
        for sh in iter_text_shapes(slide.shapes):
            for r in _all_runs(sh):
                name = r.font.name
                if name and name not in ALLOWED_FONTS:
                    _set_font(r, TITLE_FONT)

    report = {"overflow_before_fit": [], "ls_adjusted": []}
    if fit_06_07:
        # 06/07 备注允许行距“1.50 上下调整”：若估算压叠/出界，按 0.05 步长下调正文行距
        for _round in range(9):
            probs = find_overflows(prs)
            hit_slides = {}
            for msg in probs:
                m = re.match(r"第(\d+)页", msg)
                if m:
                    hit_slides.setdefault(int(m.group(1)), []).append(msg)
            if not hit_slides:
                break
            changed = False
            for page, msgs in hit_slides.items():
                slide = slides[page - 1]
                # 只调整 06/07 页里正文段落的行距
                in_sec = None
                for num, contents in secs.items():
                    if num in ("03", "05", "06", "07") and slide in contents:
                        in_sec = num
                if not in_sec:
                    continue
                paras = []
                for sh in iter_text_shapes(slide.shapes):
                    if in_sec == "07" and ((sh.top or 0) / 914400) < 1.7:
                        continue
                    for p in sh.text_frame.paragraphs:
                        if not p.text.strip() or p.line_spacing is None or STAGE_RE.match(p.text.strip()):
                            continue
                        if _para_size(p, 12.0) > 14.5:
                            continue
                        paras.append(p)
                dec = False
                for p in paras:
                    ls = p.line_spacing
                    if isinstance(ls, (int, float)) and ls > 0.95:
                        p.line_spacing = round(ls - 0.05, 2)
                        dec = True
                if dec:
                    changed = True
                    report["ls_adjusted"].append(f"第{page}页 行距下调")
            if not changed:
                break
        report["overflow_after_fit"] = find_overflows(prs)
    else:
        report["overflow_after_fit"] = find_overflows(prs)
    return report


# ---------------------------------------------------------------------------
# 合规审计（只读，供 verify_delivery 使用）
# ---------------------------------------------------------------------------
def _indent_pt(p) -> float:
    pPr = p._p.find(_A + "pPr")
    if pPr is None or pPr.get("indent") is None:
        return 0.0
    return int(pPr.get("indent")) / 12700.0


def _ls(p) -> float:
    ls = p.line_spacing
    if ls is None:
        return 1.0
    if hasattr(ls, "pt"):
        return 999.0
    return float(ls)


def _size(r) -> float:
    return r.font.size.pt if r.font.size is not None else 0.0


def audit_fonts(prs) -> list[str]:
    """字体清单审计：只允许 微软雅黑/宋体（及主题 Arial），主题 major/minor = Arial + 微软雅黑。"""
    issues: list[str] = []
    bad: dict[str, set] = {}
    for i, s in enumerate(prs.slides, 1):
        # 扫描该页所有 typeface（含 run、换行符、段落结束标记、域等）
        for el in s._element.iter():
            tf = el.get("typeface")
            if tf and tf not in ALLOWED_FONTS:
                bad.setdefault(tf, set()).add(i)
    for name, pages in sorted(bad.items()):
        pages_txt = "、".join(map(str, sorted(pages)))
        issues.append(f"出现标准外字体“{name}”（第{pages_txt}页）")
    tf = theme_fonts(prs)
    for tag, label in (("majorFont", "标题"), ("minorFont", "正文")):
        lat, ea = tf.get(tag, ("", ""))
        if lat != "Arial" or ea != TITLE_FONT:
            issues.append(f"主题{label}字体应为 Arial + {TITLE_FONT}，实际为 {lat or '空'} + {ea or '空'}")
    return issues


def audit_rules(prs) -> list[str]:
    """字体/字号/缩进/行距规则审计（按标注版逐节核对关键正文）。"""
    issues: list[str] = []
    secs = split_sections(prs)

    def add(msg: str) -> None:
        if msg not in issues:
            issues.append(msg)

    # 03：案情宋体12 缩进24pt 行距≤1.5；子女微软雅黑13；财产微软雅黑12
    for slide in secs.get("03", []):
        texts = [_text(sh) for sh in slide.shapes if getattr(sh, "has_text_frame", False)]
        is_facts = any("子女情况" in t or "财产情况" in t for t in texts)
        for sh in iter_text_shapes(slide.shapes):
            t = _text(sh)
            if not t:
                continue
            top = (sh.top or 0) / 914400
            if is_facts:
                if ("育有" in t or "婚内育" in t or "婚后育" in t or "未生育" in t) and top < 2.3 and len(t) < 120:
                    for r in _all_runs(sh):
                        if r.font.name != TITLE_FONT or _size(r) != 13 or not r.font.bold:
                            add("03 子女情况应为 微软雅黑 13 加粗")
                            break
                elif top > 2.4 and len(t) > 20:
                    for r in _all_runs(sh):
                        if r.font.name != TITLE_FONT or _size(r) != 12:
                            add("03 财产情况应为 微软雅黑 12（小标题加粗）")
                            break
            elif len(t) > 50:
                for p in sh.text_frame.paragraphs:
                    if not p.text.strip():
                        continue
                    for r in p.runs:
                        if r.text and (r.font.name != BODY_FONT or _size(r) != 12):
                            add("03 案情正文应为 宋体 12")
                            break
                    if abs(_indent_pt(p) - 24.0) > 0.5:
                        add("03 案情正文应首行缩进 2 字符（24pt）")
                    if not 0.94 <= _ls(p) <= 1.51:
                        add("03 案情正文行距应为 1.50（密集页可微调至 ≥0.95）")

    # 04：诉求微软雅黑16加粗 NAVY，行距≤1.5
    for slide in secs.get("04", []):
        for sh in iter_text_shapes(slide.shapes):
            t = _text(sh)
            if not t or "经过沟通" in t:
                continue
            if (sh.left or 0) > 2800000 and 1.2 < (sh.top or 0) / 914400 < 2.6:
                for p in sh.text_frame.paragraphs:
                    for r in p.runs:
                        if r.text and (r.font.name != TITLE_FONT or _size(r) != 16 or not r.font.bold
                                       or _color(r) != NAVY):
                            add("04 核心诉求应为 微软雅黑 16 加粗（222558）")
                            break
                    if not 0.94 <= _ls(p) <= 1.51:
                        add("04 核心诉求行距应为 1.50")

    # 05：分析页正文宋体12，标签/强调微软雅黑12加粗金；总结末段微软雅黑16加粗金
    for idx, slide in enumerate(secs.get("05", [])):
        joined = "\n".join(_text(sh) for sh in slide.shapes if getattr(sh, "has_text_frame", False))
        is_summary = ("经过以上分析" in joined or "综上" in joined) and idx > 0
        longest = None
        for sh in iter_text_shapes(slide.shapes):
            if longest is None or len(_text(sh)) > len(_text(longest)):
                longest = sh
        if longest is None:
            continue
        paras = [p for p in longest.text_frame.paragraphs if p.text.strip()]
        for p in paras:
            t = p.text.strip()
            is_end = is_summary and ("综上" in t or p is paras[-1])
            is_label = (not is_summary) and _is_label_para(t)
            for r in p.runs:
                if not r.text:
                    continue
                if is_end:
                    if r.font.name != TITLE_FONT or _size(r) != 16 or not r.font.bold:
                        add("05 总结末段“综上……”应为 微软雅黑 16 加粗金色")
                elif is_label:
                    if r.font.name != TITLE_FONT or _size(r) != 12 or not r.font.bold:
                        add("05 分析页层面标签应为 微软雅黑 12 加粗金色")
                elif _is_gold(r):
                    if r.font.name != TITLE_FONT or _size(r) != 12 or not r.font.bold:
                        add("05 强调文字应为 微软雅黑 12 加粗金色")
                elif r.font.name != BODY_FONT or _size(r) != 12:
                    add("05 正文应为 宋体 12")
            if not is_end and not is_label and abs(_indent_pt(p) - 24.0) > 0.5:
                add("05 正文应首行缩进 2 字符（24pt）")
            if not 0.94 <= _ls(p) <= 1.51:
                add("05 正文行距应为 1.50")

    # 06：首段微软雅黑16加粗；阶段标题微软雅黑19加粗；正文宋体14/强调微软雅黑14
    for slide in secs.get("06", []):
        for sh in iter_text_shapes(slide.shapes):
            t = _text(sh)
            if not t or (len(t) <= 40 and _max_shape_size(sh) >= 24):
                continue
            for p in sh.text_frame.paragraphs:
                pt = p.text.strip()
                if not pt:
                    continue
                for r in p.runs:
                    if not r.text:
                        continue
                    if STAGE_RE.match(pt):
                        if r.font.name != TITLE_FONT or _size(r) != 19 or not r.font.bold:
                            add("06 阶段标题应为 微软雅黑 19 加粗（222558）")
                    elif pt.startswith("鉴于") or _size(r) == 16:
                        if r.font.name != TITLE_FONT or _size(r) != 16 or not r.font.bold:
                            add("06 首段应为 微软雅黑 16 加粗")
                    elif r.font.name not in (BODY_FONT, TITLE_FONT) or _size(r) != 14:
                        add("06 正文应为 宋体 14（强调/加粗为 微软雅黑 14）")

    # 07：大标题微软雅黑24加粗 1F2256；正文宋体14/加粗微软雅黑14
    for slide in secs.get("07", []):
        for sh in iter_text_shapes(slide.shapes):
            t = _text(sh)
            if not t or re.fullmatch(r"案例\s*\d+", t):
                continue
            top = (sh.top or 0) / 914400
            if top < 2.0 and len(t) > 12 and _max_shape_size(sh) >= 18:
                for r in _all_runs(sh):
                    if r.font.name != TITLE_FONT or _size(r) != 24 or not r.font.bold or _color(r) != DEEP:
                        add("07 大标题应为 微软雅黑 24 加粗（1F2256）")
                        break
            elif len(t) > 12:
                for r in _all_runs(sh):
                    if not r.text:
                        continue
                    if r.font.name not in (BODY_FONT, TITLE_FONT) or _size(r) != 14:
                        add("07 正文应为 宋体 14（小标题/加粗为 微软雅黑 14）")

    return issues


def audit_deck(prs, *, check_overflow: bool = True) -> list[str]:
    """整份 PPT 的字体/格式合规审计，返回问题清单（空列表=合规）。"""
    issues = audit_fonts(prs) + audit_rules(prs)
    if check_overflow:
        for msg in find_overflows(prs):
            issues.append("排版溢出/压叠：" + msg)
    return issues

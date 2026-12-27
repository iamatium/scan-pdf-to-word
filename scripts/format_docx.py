# -*- coding: utf-8 -*-
"""扫描版PDF转WORD v1.0.1（20261227）：整理 MinerU 输出的 docx 为可编辑排版稿。

- 只改版式不改内容；一切格式走样式
- 去自动编号 / 多余空段 / 强制换行；按 Markdown 补回文字题号
- 题号与选项全角点、宋体、点后无空格；按标记实际宽度做悬挂缩进
- 栏目题头五号微软雅黑不加粗；正文宋体 10.5pt、行距 1.3、全卷两端对齐
- 公式优先字符化；三角函数正体；速度 v 用 Book Antiqua 斜体；全部 run 加 noProof
- 选择题括号统一 4 空格；插图按 layout JSON 还原位置、灰度、不越版心
- 页眉页脚照原版：页眉书名，页码居中，起始页可指定

用法:
  python format_docx.py input.docx output.docx --header "页眉书名" --start-page 148 --img-scale 0.38 --md input.md --layout-json layout.json
"""
import argparse
import copy
import io
import json
import os
import re
import shutil
import tempfile
import zipfile

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

OBJ = "\uFFFC"
OPT_RE = re.compile(r"(?<![A-Za-z0-9])([A-E])[.．]\s*")
HEAD2_RE = re.compile(r"^[一二三四五六七八九十]+\s*[、.．]")
STEM_RE = re.compile(r"^\d+\s*[.．、]")
OPT_LINE_RE = re.compile(r"^[A-E][.．]")
SUBQ_RE = re.compile(r"^[（(]\s*\d+\s*[）)]")


# --------------------------------------------------------------------------
# 段落拆分（同前，已验证文字零丢失）
# --------------------------------------------------------------------------
def explode_paragraph(p_el):
    atoms = []
    for child in list(p_el):
        tag = child.tag
        if tag == qn("w:pPr"):
            continue
        if tag == qn("w:r"):
            rPr = child.find(qn("w:rPr"))
            buf = []

            def flush():
                if not buf:
                    return
                new_r = OxmlElement("w:r")
                if rPr is not None:
                    new_r.append(copy.deepcopy(rPr))
                t = OxmlElement("w:t")
                t.set(qn("xml:space"), "preserve")
                t.text = "".join(buf)
                new_r.append(t)
                atoms.append({"kind": "text", "el": new_r, "text": t.text})
                buf.clear()

            for node in list(child):
                if node.tag == qn("w:rPr"):
                    continue
                if node.tag == qn("w:t"):
                    buf.append(node.text or "")
                elif node.tag == qn("w:tab"):
                    buf.append("\t")
                elif node.tag == qn("w:br"):
                    flush()
                    atoms.append({"kind": "br", "el": None, "text": "\n"})
                elif node.tag in (qn("w:drawing"), qn("w:pict")):
                    flush()
                    new_r = OxmlElement("w:r")
                    if rPr is not None:
                        new_r.append(copy.deepcopy(rPr))
                    new_r.append(copy.deepcopy(node))
                    atoms.append({"kind": "obj", "el": new_r, "text": OBJ})
                else:
                    flush()
                    atoms.append({"kind": "raw", "el": copy.deepcopy(node), "text": ""})
            flush()
        elif tag in (qn("m:oMath"), qn("m:oMathPara")):
            atoms.append({"kind": "obj", "el": child, "text": OBJ})
        else:
            atoms.append({"kind": "raw", "el": child, "text": ""})
    return atoms


def atoms_text(atoms):
    return "".join(a["text"] for a in atoms)


def find_option_cuts(text):
    marks = []
    letters = "ABCDE"
    lead = re.match(r"\s*([A-E])[.．]", text)
    expected = letters.index(lead.group(1)) + 1 if lead else 0
    for m in OPT_RE.finditer(text):
        idx = letters.index(m.group(1))
        if idx == expected:
            marks.append(m.start())
            expected += 1
        elif idx == expected - 1:
            continue
    if not marks:
        return []
    if not lead and len(marks) < 2:
        return []
    return marks


def rebuild_paragraph(p_el, cuts, breaks_only=False):
    atoms = explode_paragraph(p_el)
    total = sum(len(a["text"]) for a in atoms)
    if breaks_only:
        pos = 0
        cuts = []
        for a in atoms:
            pos += len(a["text"])
            if a["text"] == "\n":
                cuts.append(pos)
        cuts = [c for c in cuts if 0 < c < total]
    else:
        cuts = sorted(set(c for c in cuts if 0 < c < total))
    if not cuts:
        return 0

    # 把落在文本原子内部的切点展开
    refined = []
    pos = 0
    for a in atoms:
        L = len(a["text"])
        if a["kind"] == "text" and L > 1:
            inner = [c - pos for c in cuts if pos < c < pos + L]
            if inner:
                bounds = [0] + inner + [L]
                rPr = a["el"].find(qn("w:rPr"))
                for s, e in zip(bounds[:-1], bounds[1:]):
                    nr = OxmlElement("w:r")
                    if rPr is not None:
                        nr.append(copy.deepcopy(rPr))
                    t = OxmlElement("w:t")
                    t.set(qn("xml:space"), "preserve")
                    t.text = a["text"][s:e]
                    nr.append(t)
                    refined.append({"kind": "text", "el": nr, "text": t.text})
            else:
                refined.append(a)
        else:
            refined.append(a)
        pos += L
    atoms = refined

    pPr = p_el.find(qn("w:pPr"))
    cuts_set = set(cuts)
    groups, current = [], []
    pos = 0
    for a in atoms:
        if breaks_only and a["text"] == "\n":
            groups.append(current)
            current = []
            pos += 1
            continue
        if pos in cuts_set and current:
            groups.append(current)
            current = []
        current.append(a)
        pos += len(a["text"])
    if current:
        groups.append(current)
    if len(groups) <= 1:
        return 0

    anchor = p_el
    for g in groups:
        new_p = OxmlElement("w:p")
        if pPr is not None:
            new_p.append(copy.deepcopy(pPr))
        for a in g:
            if a["kind"] == "br":
                continue
            if a["el"] is not None and a["el"].getparent() is not None:
                a["el"].getparent().remove(a["el"])
            if a["el"] is not None:
                new_p.append(a["el"])
        anchor.addnext(new_p)
        anchor = new_p
    p_el.getparent().remove(p_el)
    return len(groups) - 1


def split_all(doc):
    body = doc.element.body
    n_breaks = n_opts = 0
    for p in list(body.iterchildren(qn("w:p"))):
        if any(a["text"] == "\n" for a in explode_paragraph(p)):
            n_breaks += rebuild_paragraph(p, [], breaks_only=True)
    for p in list(body.iterchildren(qn("w:p"))):
        text = atoms_text(explode_paragraph(p))
        cuts = [c for c in find_option_cuts(text) if c > 0]
        if cuts:
            n_opts += rebuild_paragraph(p, cuts)
    for i, p in enumerate(list(body.iterchildren(qn("w:p")))):
        if i == 0:
            continue
        text = "".join(t.text or "" for t in p.iter(qn("w:t"))).strip()
        has_obj = p.find(".//" + qn("w:drawing")) is not None or p.find(".//" + qn("m:oMath")) is not None
        if not text and not has_obj:
            body.remove(p)
    return n_breaks, n_opts


# --------------------------------------------------------------------------
# 样式
# --------------------------------------------------------------------------
def _set_style_fonts(style, east, ascii_font, size=None, bold=None):
    style.font.name = ascii_font
    rPr = style.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    # 去掉主题字体引用，否则会覆盖显式字体设置
    for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        if rFonts.get(qn(attr)) is not None:
            del rFonts.attrib[qn(attr)]
    rFonts.set(qn("w:eastAsia"), east)
    rFonts.set(qn("w:ascii"), ascii_font)
    rFonts.set(qn("w:hAnsi"), ascii_font)
    rFonts.set(qn("w:cs"), ascii_font)
    if size is not None:
        style.font.size = Pt(size)
        rPr = style.element.get_or_add_rPr()
        sz = rPr.find(qn("w:sz"))
        szCs = rPr.find(qn("w:szCs"))
        if szCs is None:
            szCs = OxmlElement("w:szCs")
            if sz is not None:
                sz.addnext(szCs)
            else:
                rPr.append(szCs)
        szCs.set(qn("w:val"), str(int(round(size * 2))))
    if bold is not None:
        style.font.bold = bold
    style.font.color.rgb = RGBColor(0, 0, 0)


def _set_first_line_chars(style_or_par, chars=200):
    """Word 的“首行缩进 N 字符”（东亚版式）。"""
    pPr = style_or_par.element.get_or_add_pPr() if hasattr(style_or_par, "element") else style_or_par.get_or_add_pPr()
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        pPr.append(ind)
    ind.set(qn("w:firstLineChars"), str(chars))
    ind.set(qn("w:firstLine"), str(int(chars * 2.1)))  # 备用磅值


def _clear_numpr(pPr):
    for tag in ("w:numPr",):
        for el in pPr.findall(qn(tag)):
            pPr.remove(el)


def _clear_inherited_indent_chars(style):
    """切断从 Normal 继承的“首行缩进 N 字符”，否则会压过厘米/磅值缩进与悬挂。"""
    # 不再继承 Normal，避免 Normal 的 firstLineChars=200 覆盖显式悬挂缩进
    style.base_style = None
    pPr = style.element.get_or_add_pPr()
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        pPr.append(ind)
    for attr in ("w:firstLineChars", "w:hangingChars", "w:leftChars",
                 "w:rightChars", "w:startChars", "w:endChars"):
        if ind.get(qn(attr)) is not None:
            del ind.attrib[qn(attr)]


def _get_or_add_style(doc, name):
    for s in doc.styles:
        if s.name == name:
            return s
    return doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)


def _set_outline_level(style, level):
    pPr = style.element.get_or_add_pPr()
    old = pPr.find(qn("w:outlineLvl"))
    if old is not None:
        pPr.remove(old)
    el = OxmlElement("w:outlineLvl")
    el.set(qn("w:val"), str(level))
    pPr.append(el)


def _set_par_border(par, sz=8, color="000000", only_bottom=False):
    pPr = par._p.get_or_add_pPr()
    for old in pPr.findall(qn("w:pBdr")):
        pPr.remove(old)
    pbdr = OxmlElement("w:pBdr")
    sides = ["bottom"] if only_bottom else ["top", "left", "bottom", "right"]
    for side in sides:
        el = OxmlElement("w:" + side)
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(sz))
        el.set(qn("w:space"), "4")
        el.set(qn("w:color"), color)
        pbdr.append(el)
    pPr.append(pbdr)


def build_styles(doc):
    styles = doc.styles
    # 正文
    body = styles["Normal"]
    _set_style_fonts(body, "宋体", "Times New Roman", 10.5)
    pf = body.paragraph_format
    pf.line_spacing = 1.3
    pf.space_before, pf.space_after = Pt(0), Pt(0)
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    _set_first_line_chars(body, 200)

    # 标题 1（章）：20pt 居中 微软雅黑
    h1 = _get_or_add_style(doc, "Heading 1")
    _set_style_fonts(h1, "微软雅黑", "微软雅黑", 20, bold=True)
    h1.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    h1.paragraph_format.space_before, h1.paragraph_format.space_after = Pt(6), Pt(12)
    h1.paragraph_format.line_spacing = 1.2
    h1.paragraph_format.keep_with_next = True
    h1.paragraph_format.first_line_indent = Pt(0)
    _clear_inherited_indent_chars(h1)
    _set_outline_level(h1, 0)

    # 标题 2（栏目/题头，如“一、单项选择题”）：五号微软雅黑，不加粗
    h2 = _get_or_add_style(doc, "Heading 2")
    _set_style_fonts(h2, "微软雅黑", "微软雅黑", 10.5, bold=False)
    h2.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    h2.paragraph_format.space_before, h2.paragraph_format.space_after = Pt(12), Pt(6)
    h2.paragraph_format.line_spacing = 1.2
    h2.paragraph_format.keep_with_next = True
    h2.paragraph_format.first_line_indent = Pt(0)
    _clear_inherited_indent_chars(h2)
    _set_outline_level(h2, 1)

    # 题干：题号左定格，悬挂缩进（题号后用全角「．」+ 制表位，
    # 折行与题号后正文严格对齐，两位数题号也不跑位）
    stem = _get_or_add_style(doc, "题干")
    stem.base_style = body
    _set_style_fonts(stem, "宋体", "Times New Roman", 10.5)
    spf = stem.paragraph_format
    spf.left_indent, spf.first_line_indent = Cm(0.9), Cm(-0.9)
    spf.space_before, spf.space_after = Pt(3), Pt(0)
    spf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    spf.line_spacing = 1.3
    _clear_inherited_indent_chars(stem)
    # 显式制表位：与悬挂缩进位置一致
    pPr = stem.element.get_or_add_pPr()
    tabs = pPr.find(qn("w:tabs"))
    if tabs is not None:
        pPr.remove(tabs)
    tabs = OxmlElement("w:tabs")
    tab = OxmlElement("w:tab")
    tab.set(qn("w:val"), "left")
    tab.set(qn("w:pos"), str(int(Cm(0.9).twips)))
    tabs.append(tab)
    pPr.append(tabs)

    # 选项：悬挂缩进
    opt = _get_or_add_style(doc, "选项")
    opt.base_style = body
    _set_style_fonts(opt, "宋体", "Times New Roman", 10.5)
    opf = opt.paragraph_format
    opf.left_indent, opf.first_line_indent = Cm(1.1), Cm(-0.45)
    opf.space_before, opf.space_after = Pt(0), Pt(0)
    opf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    opf.line_spacing = 1.3
    _clear_inherited_indent_chars(opt)

    # 插图
    pic = _get_or_add_style(doc, "插图")
    pic.base_style = body
    pic.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic.paragraph_format.first_line_indent = Pt(0)
    pic.paragraph_format.space_before, pic.paragraph_format.space_after = Pt(4), Pt(4)
    pic.paragraph_format.keep_together = True
    _clear_inherited_indent_chars(pic)

    # 图注
    cap = _get_or_add_style(doc, "图注")
    cap.base_style = body
    _set_style_fonts(cap, "宋体", "Times New Roman", 9)
    cap.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.first_line_indent = Pt(0)
    cap.paragraph_format.space_before, cap.paragraph_format.space_after = Pt(0), Pt(4)
    _clear_inherited_indent_chars(cap)


def add_field(paragraph, instr):
    run = paragraph.add_run()
    b = OxmlElement("w:fldChar")
    b.set(qn("w:fldCharType"), "begin")
    it = OxmlElement("w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = instr
    sep = OxmlElement("w:fldChar")
    sep.set(qn("w:fldCharType"), "separate")
    e = OxmlElement("w:fldChar")
    e.set(qn("w:fldCharType"), "end")
    run._r.append(b)
    run._r.append(it)
    run._r.append(sep)
    run._r.append(e)
    return run


def page_setup(doc, header_text, start_page):
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
    # 对称页边距：内 2.5，外 2.0，上下 2.5（skill 版面）
    sec.top_margin = sec.bottom_margin = Cm(2.5)
    sec.left_margin = Cm(2.5)
    sec.right_margin = Cm(2.0)
    sec.header_distance, sec.footer_distance = Cm(1.5), Cm(1.5)
    # mirrorMargins：奇偶对称（内侧＝left，外侧＝right）
    settings = doc.settings.element
    if settings.find(qn("w:mirrorMargins")) is None:
        settings.append(OxmlElement("w:mirrorMargins"))

    # 页眉：照原版，右对齐书名 + 下边线
    if header_text:
        hp = sec.header.paragraphs[0]
        hp.text = ""
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hp.paragraph_format.first_line_indent = Pt(0)
        run = hp.add_run(header_text)
        run.font.size = Pt(9)
        rPr = run._element.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.insert(0, rFonts)
        rFonts.set(qn("w:eastAsia"), "宋体")
        rFonts.set(qn("w:ascii"), "Times New Roman")
        rFonts.set(qn("w:hAnsi"), "Times New Roman")
        _set_par_border(hp, sz=4, color="808080", only_bottom=True)

    # 页脚：居中页码
    fp = sec.footer.paragraphs[0]
    fp.text = ""
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fp.paragraph_format.first_line_indent = Pt(0)
    r = add_field(fp, "PAGE")
    r.font.size = Pt(9)
    r.font.name = "Times New Roman"

    if start_page is not None:
        sectPr = sec._sectPr
        pg = sectPr.find(qn("w:pgNumType"))
        if pg is None:
            pg = OxmlElement("w:pgNumType")
            sectPr.append(pg)
        pg.set(qn("w:start"), str(start_page))


def _norm(s):
    return re.sub(r"\s+", "", s)


def load_stems(md_path):
    """从 MinerU 的 markdown 里取题号顺序，用于给 docx 的题干补回字面题号。"""
    stems = []
    with open(md_path, encoding="utf-8") as f:
        for line in f:
            m = re.match(r"^(\d+)\.\s+(.*)$", line.strip())
            if m:
                prefix = m.group(2).split("$")[0]
                key = _norm(prefix)[:10]
                if len(key) >= 4:
                    stems.append((int(m.group(1)), key))
    return stems


def _marker_run(text, ascii_font, east_font, hint=None):
    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rf = OxmlElement("w:rFonts")
    rf.set(qn("w:ascii"), ascii_font)
    rf.set(qn("w:hAnsi"), ascii_font)
    rf.set(qn("w:eastAsia"), east_font)
    if hint:
        rf.set(qn("w:hint"), hint)
    rPr.append(rf)
    r.append(rPr)
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text
    r.append(t)
    return r


def _insert_marker(p, prefix_runs):
    pos = 1 if p._p.find(qn("w:pPr")) is not None else 0
    for r in prefix_runs:
        p._p.insert(pos, r)
        pos += 1


def _strip_leading_chars(p, n):
    """从段首 w:t 中精确删掉 n 个字符（跨 run），其余文字与 run 不动。"""
    rem = n
    for t in p._p.findall(".//" + qn("w:t")):
        if rem <= 0:
            break
        s = t.text or ""
        if not s:
            continue
        cut = min(rem, len(s))
        t.text = s[cut:]
        t.set(qn("xml:space"), "preserve")
        rem -= cut


TNR_W = {"A": 0.722, "B": 0.667, "C": 0.722, "D": 0.722, "E": 0.611}
OPT_PREFIX_RE = re.compile(r"^([A-E])[.．、]\s*")


def prepend_number(p, num):
    """段首插入「题号+全角．（宋体）」，后直接接文字；按标记实际宽度设置悬挂缩进。"""
    digits = len(str(num))
    width = Pt(10.5 * (0.5 * digits + 1.0))  # TNR 数字 0.5em + 宋体全角点 1em
    _insert_marker(p, [
        _marker_run(f"{num}", "Times New Roman", "宋体"),
        _marker_run("．", "宋体", "宋体", hint="eastAsia"),
    ])
    p.paragraph_format.left_indent = width
    p.paragraph_format.first_line_indent = -width


def format_option_marker(p):
    """选项改为「A+全角．（宋体）」直接接文字；整篇 ABCD 统一左起 0.74cm（21pt），
    折行文字与该选项标记后的正文严格对齐。"""
    text = p.text
    m = OPT_PREFIX_RE.match(text)
    if not m:
        return
    letter = m.group(1)
    _strip_leading_chars(p, m.end())
    _insert_marker(p, [
        _marker_run(letter, "Times New Roman", "宋体"),
        _marker_run("．", "宋体", "宋体", hint="eastAsia"),
    ])
    mw = Pt(10.5 * (TNR_W.get(letter, 0.7) + 1.0))
    base = Pt(21.0)  # 0.74cm：两位数题号「10．」后正文起点
    p.paragraph_format.left_indent = base + mw
    p.paragraph_format.first_line_indent = -mw


def classify_and_format(doc, img_scale, stems):
    paras = doc.paragraphs
    k = 0
    for i, p in enumerate(paras):
        text = p.text.strip()
        pPr = p._p.get_or_add_pPr()
        _clear_numpr(pPr)
        has_draw = p._p.find(".//" + qn("w:drawing")) is not None
        if i == 0:
            p.style = doc.styles["Heading 1"]
            _set_par_border(p, sz=8, color="000000")
        elif HEAD2_RE.match(text):
            p.style = doc.styles["Heading 2"]
        elif OPT_LINE_RE.match(text):
            p.style = doc.styles["选项"]
            format_option_marker(p)
        elif k < len(stems) and _norm(text).startswith(stems[k][1]):
            p.style = doc.styles["题干"]
            prepend_number(p, stems[k][0])
            k += 1
        elif re.match(r"^图\s*\d+$", text):
            p.style = doc.styles["图注"]
        elif has_draw and not text:
            p.style = doc.styles["插图"]
        else:
            p.style = doc.styles["Normal"]
            if SUBQ_RE.match(text):
                p.paragraph_format.left_indent = Cm(0.75)
    if k != len(stems):
        print(f"WARN: 题号匹配 {k}/{len(stems)}，未匹配的题干请检查")

    # 图片缩放：恢复原稿比例
    for i in range(len(doc.inline_shapes)):
        sh = doc.inline_shapes[i]
        sh.width = int(sh.width * img_scale)
        sh.height = int(sh.height * img_scale)
        max_w = Cm(16.5)
        if sh.width > max_w:
            r = max_w / sh.width
            sh.width, sh.height = int(sh.width * r), int(sh.height * r)


# --------------------------------------------------------------------------
# 按原稿版式摆放插图：单图右浮动文字环绕；多图成排居中
# --------------------------------------------------------------------------
def _set_drawing_width(run_el, width_cm):
    """按目标宽度等比缩放 run 中的图片（同时更新 wp:extent 与 pic a:ext）。"""
    drawing = run_el.find(".//" + qn("w:drawing"))
    if drawing is None:
        return
    ext = drawing.find(".//" + qn("wp:extent"))
    if ext is None:
        return
    old_cx, old_cy = int(ext.get("cx")), int(ext.get("cy"))
    new_cx = int(Cm(width_cm))
    new_cy = int(round(old_cy * new_cx / old_cx))
    ext.set("cx", str(new_cx))
    ext.set("cy", str(new_cy))
    for xfrm in drawing.iter(qn("a:xfrm")):
        ae = xfrm.find(qn("a:ext"))
        if ae is not None:
            ae.set("cx", str(new_cx))
            ae.set("cy", str(new_cy))


def _to_anchor(run_el, width_cm, rel_height, offset_cm=0.0):
    """把 run 内的 wp:inline 图片改为右浮动、左侧文字环绕的 wp:anchor。"""
    drawing = run_el.find(".//" + qn("w:drawing"))
    if drawing is None:
        return False
    inline = drawing.find(qn("wp:inline"))
    if inline is None:
        return False
    # 先调尺寸
    _set_drawing_width(run_el, width_cm)
    anchor = OxmlElement("wp:anchor")
    for k, v in (
        ("distT", "0"), ("distB", "0"), ("distL", "114300"), ("distR", "114300"),
        ("simplePos", "0"), ("relativeHeight", str(rel_height)), ("behindDoc", "0"),
        ("locked", "0"), ("layoutInCell", "1"), ("allowOverlap", "0"),
    ):
        anchor.set(k, v)

    simple = OxmlElement("wp:simplePos")
    simple.set("x", "0")
    simple.set("y", "0")
    anchor.append(simple)

    pos_h = OxmlElement("wp:positionH")
    pos_h.set("relativeFrom", "margin")
    align = OxmlElement("wp:align")
    align.text = "right"
    pos_h.append(align)
    anchor.append(pos_h)

    pos_v = OxmlElement("wp:positionV")
    pos_v.set("relativeFrom", "paragraph")
    off = OxmlElement("wp:posOffset")
    off.text = str(int(Cm(offset_cm)))
    pos_v.append(off)
    anchor.append(pos_v)

    ext = inline.find(qn("wp:extent"))
    anchor.append(ext)
    eff = inline.find(qn("wp:effectExtent"))
    if eff is not None:
        anchor.append(eff)

    wrap = OxmlElement("wp:wrapSquare")
    wrap.set("wrapText", "left")
    for k in ("distT", "distB", "distL", "distR"):
        wrap.set(k, "114300" if k == "distL" else "0")
    anchor.append(wrap)

    for tag in ("wp:docPr", "wp:cNvGraphicFramePr"):
        el = inline.find(qn(tag))
        if el is not None:
            anchor.append(el)
    graphic = inline.find(qn("a:graphic"))
    anchor.append(graphic)
    inline.getparent().replace(inline, anchor)
    return True


def _composite_caption(img_bytes, caption, font_path=None):
    """把图注烧进图片下方（用于右浮动小图，避免图注脱离图片/被正文绕排挤开）。"""
    from PIL import Image, ImageDraw, ImageFont

    im = Image.open(io.BytesIO(img_bytes)).convert("RGB")
    fs = max(18, int(im.width * 0.085))
    font = None
    for fp in ([font_path] if font_path else []) + [
        r"C:\Windows\Fonts\simsun.ttc", r"C:\Windows\Fonts\simsun.ttf",
        r"C:\Windows\Fonts\simhei.ttf", r"C:\Windows\Fonts\msyh.ttc",
    ]:
        if fp and os.path.exists(fp):
            try:
                font = ImageFont.truetype(fp, fs)
                break
            except Exception:
                continue
    if font is None:
        font = ImageFont.load_default()
    probe = ImageDraw.Draw(im)
    bbox = probe.textbbox((0, 0), caption, font=font)
    tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
    pad_top, pad_bottom = max(4, fs // 3), max(3, fs // 4)
    W = max(im.width, tw + 16)
    H = im.height + pad_top + th + pad_bottom
    canvas = Image.new("RGB", (W, H), "white")
    canvas.paste(im, ((W - im.width) // 2, 0))
    d = ImageDraw.Draw(canvas)
    d.text(((W - tw) // 2 - bbox[0], im.height + pad_top - bbox[1]), caption, font=font, fill="black")
    out = io.BytesIO()
    canvas.save(out, format="PNG")
    out.seek(0)
    return out


CAPTION_RE = re.compile(r"^(图\s*[0-9A-Za-z]+|[甲乙丙丁])$")


def _collect_images(doc):
    infos = []
    paras = doc.paragraphs
    for i, p in enumerate(paras):
        if p.style.name != "插图":
            continue
        run = None
        for r in p._p.findall(qn("w:r")):
            if r.find(qn("w:drawing")) is not None:
                run = r
                break
        if run is None:
            continue
        cap_p = paras[i + 1] if i + 1 < len(paras) else None
        cap_text = cap_p.text.strip() if cap_p is not None else ""
        if cap_p is not None and not CAPTION_RE.match(cap_text):
            cap_p, cap_text = None, ""
        infos.append({"p": p, "run": run, "cap_p": cap_p, "cap": cap_text})
    return infos


def _find_stem_par(doc, q):
    pat = re.compile(rf"^{q}．")
    for p in doc.paragraphs:
        if p.style.name == "题干" and pat.match(p.text.strip()):
            return p
    return None


def _resolve_anchor(doc, spec):
    stem_i = None
    paras = doc.paragraphs
    pat = re.compile(rf"^{spec['q']}．")
    for i, p in enumerate(paras):
        if p.style.name == "题干" and pat.match(p.text.strip()):
            stem_i = i
            break
    if stem_i is None:
        return None
    mode = spec.get("anchor", "options")
    if mode == "stem":
        return paras[stem_i]
    if mode == "options":
        for p in paras[stem_i + 1:]:
            if p.style.name in ("题干", "Heading 2"):
                break
            if p.style.name == "选项":
                return p
        return None
    m = re.match(r"subq(\d*)", mode)
    want = m.group(1) or "1"
    sub_re = re.compile(rf"^[（(]\s*{want}\s*[）)]")
    for p in paras[stem_i + 1:]:
        if p.style.name in ("题干", "Heading 2"):
            break
        if sub_re.match(p.text.strip()):
            return p
    return None


def _iso_grayscale_png_bytes(png_bytes):
    return png_bytes


def _set_table_borderless(table):
    tbl = table._tbl
    tblPr = tbl.tblPr
    for old in tblPr.findall(qn("w:tblBorders")):
        tblPr.remove(old)
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement("w:" + side)
        el.set(qn("w:val"), "nil")
        borders.append(el)
    tblPr.append(borders)
    # 单元格边距清零
    for old in tblPr.findall(qn("w:tblCellMar")):
        tblPr.remove(old)
    mar = OxmlElement("w:tblCellMar")
    for side in ("top", "left", "bottom", "right"):
        el = OxmlElement("w:" + side)
        el.set(qn("w:w"), "0")
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tblPr.append(mar)
    # 固定布局
    for old in tblPr.findall(qn("w:tblLayout")):
        tblPr.remove(old)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)


def apply_layout(doc, layout):
    """layout: {"float_right":[{image,q,anchor,width}], "rows":[{images,widths,cols,captions?}]}"""
    if not layout:
        return
    infos = _collect_images(doc)
    rel = 251658240

    # ---- 1) 右浮动单图 ----
    for spec in layout.get("float_right", []):
        idx = spec["image"]
        if idx >= len(infos):
            continue
        info = infos[idx]
        anchor_p = _resolve_anchor(doc, spec)
        if anchor_p is None:
            print(f"WARN: 未找到浮动图 {idx} 的锚点 {spec}")
            continue
        width = spec["width"]
        rel += 1
        cap_text = info["cap"] if spec.get("bake_caption", True) else None
        if cap_text:
            # 取出图片原始数据，合成图注后作为新图插入
            blip = info["run"].find(".//" + qn("a:blip"))
            rid = blip.get(qn("r:embed"))
            blob = doc.part.related_parts[rid].blob
            buf = _composite_caption(blob, cap_text)
            nr = anchor_p.add_run()
            nr.add_picture(buf, width=Cm(width))
            _to_anchor(nr._r, width, rel, spec.get("v_offset", 0))
            # 删除原图片段与图注段
            for p in (info["p"], info["cap_p"]):
                if p is not None and p._p.getparent() is not None:
                    p._p.getparent().remove(p._p)
            info["removed"] = True
            if info["cap_p"] is not None:
                info["cap_p"]._removed = True
        else:
            run = info["run"]
            old_p = info["p"]
            run.getparent().remove(run)
            anchor_p._p.append(run)
            _to_anchor(run, width, rel, spec.get("v_offset", 0))
            if not list(old_p._p.findall(qn("w:r"))) and old_p._p.getparent() is not None:
                old_p._p.getparent().remove(old_p._p)
            info["removed"] = True

    # ---- 2) 多图成排（无边框居中表格） ----
    for spec in layout.get("rows", []):
        idxs = spec["images"]
        if any(i >= len(infos) for i in idxs):
            continue
        items = [infos[i] for i in idxs]
        if any(it.get("removed") for it in items):
            continue
        first_p = items[0]["p"]
        if first_p._p.getparent() is None:
            continue
        captions = spec.get("captions")
        n = len(idxs)
        table = doc.add_table(rows=1, cols=n)
        tblPr = table._tbl.tblPr
        jc = tblPr.find(qn("w:jc"))
        if jc is None:
            jc = OxmlElement("w:jc")
            tblPr.append(jc)
        jc.set(qn("w:val"), "center")
        table.autofit = False
        _set_table_borderless(table)

        cols = spec["cols"]
        widths = spec["widths"]
        # 表宽与列宽
        grid = table._tbl.find(qn("w:tblGrid"))
        if grid is not None:
            for gc, cw in zip(grid.findall(qn("w:gridCol")), cols):
                gc.set(qn("w:w"), str(int(Cm(cw).twips)))
        tblW = tblPr.find(qn("w:tblW"))
        if tblW is None:
            tblW = OxmlElement("w:tblW")
            tblPr.append(tblW)
        tblW.set(qn("w:type"), "dxa")
        tblW.set(qn("w:w"), str(int(Cm(sum(cols)).twips)))

        # 行不跨页
        tr = table.rows[0]._tr
        trPr = tr.find(qn("w:trPr"))
        if trPr is None:
            trPr = OxmlElement("w:trPr")
            tr.insert(0, trPr)
        trPr.append(OxmlElement("w:cantSplit"))

        for j, (it, cw, iw) in enumerate(zip(items, cols, widths)):
            cell = table.cell(0, j)
            cell.width = Cm(cw)
            # 第一段放图
            cp0 = cell.paragraphs[0]
            cp0.style = doc.styles["插图"]
            cp0.alignment = WD_ALIGN_PARAGRAPH.CENTER
            cp0.paragraph_format.first_line_indent = Pt(0)
            cp0.paragraph_format.space_before = Pt(0)
            cp0.paragraph_format.space_after = Pt(0)
            run = it["run"]
            run.getparent().remove(run)
            cp0._p.append(run)
            _set_drawing_width(run, iw)
            # 图注/标签
            cap_text = ""
            if captions is not None and j < len(captions):
                cap_text = captions[j] or ""
            elif it["cap_p"] is not None:
                cap_text = it["cap"]
            if cap_text:
                cap = cell.add_paragraph(style=doc.styles["图注"])
                cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                cap.paragraph_format.first_line_indent = Pt(0)
                cap.paragraph_format.space_before = Pt(0)
                cap.paragraph_format.space_after = Pt(0)
                r = cap.add_run(cap_text)
                r.font.size = Pt(9)

        # 表格放到第一张图原位置
        first_p._p.addprevious(table._tbl)
        # 删除原来的图片/图注段
        for it in items:
            for p in (it["p"], it["cap_p"]):
                if p is not None and p._p.getparent() is not None:
                    p._p.getparent().remove(p._p)
            it["removed"] = True


def _strip_trailing_chars(p, n):
    rem = n
    ts = p._p.findall(".//" + qn("w:t"))
    for t in reversed(ts):
        if rem <= 0:
            break
        s = t.text or ""
        if not s:
            continue
        cut = min(rem, len(s))
        t.text = s[:-cut]
        rem -= cut


def normalize_choice_brackets(doc, q_list):
    """选择题题干末尾统一为「（    ）」（括号内 4 个空格）。"""
    if not q_list:
        return 0
    qset = set(int(x) for x in q_list)
    pat = re.compile(r"^(\d+)．")
    trail = re.compile(r"\s*[（(][\s\u3000]*[）)]\s*$")
    n = 0
    for p in doc.paragraphs:
        if p.style.name != "题干":
            continue
        m = pat.match(p.text.strip())
        if not m or int(m.group(1)) not in qset:
            continue
        txt = p.text
        tm = trail.search(txt)
        if tm:
            _strip_trailing_chars(p, len(txt) - tm.start())
        r = OxmlElement("w:r")
        t = OxmlElement("w:t")
        t.set(qn("xml:space"), "preserve")
        t.text = "（    ）"
        r.append(t)
        p._p.append(r)
        n += 1
    return n


M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def _m(tag):
    return "{%s}%s" % (M_NS, tag)


def _text_run(text, italic=False, bold=False, vert=None):
    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rf = OxmlElement("w:rFonts")
    rf.set(qn("w:ascii"), "Times New Roman")
    rf.set(qn("w:hAnsi"), "Times New Roman")
    rf.set(qn("w:eastAsia"), "宋体")
    rPr.append(rf)
    if bold:
        rPr.append(OxmlElement("w:b"))
    if italic:
        rPr.append(OxmlElement("w:i"))
    if vert:
        va = OxmlElement("w:vertAlign")
        va.set(qn("w:val"), vert)
        rPr.append(va)
    r.append(rPr)
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text
    r.append(t)
    return r


def _add_vert(runs, vert):
    out = []
    for r in runs:
        rPr = r.find(qn("w:rPr"))
        if rPr is not None:
            # 去掉旧 vertAlign
            for old in rPr.findall(qn("w:vertAlign")):
                rPr.remove(old)
            va = OxmlElement("w:vertAlign")
            va.set(qn("w:val"), vert)
            # vertAlign 在 rPr 末尾附近，追加即可（无 sz/color 等后续节点）
            rPr.append(va)
        out.append(r)
    return out


def _omml_runs(el):
    """把 OMML 子树转为普通文字 run（上下标用字符格式，不开公式对象）。"""
    out = []
    for ch in el:
        tag = ch.tag
        if tag == _m("r"):
            txt = "".join((t.text or "") for t in ch.findall(_m("t")))
            txt = (txt.replace("\u2005", " ").replace("\u2009", " ")
                      .replace("\u2002", " ").replace("\u2003", " ")
                      .replace("\u00a0", " ").replace("\u200b", ""))
            if not txt:
                continue
            rPr = ch.find(_m("rPr"))
            sty = None
            nor = False
            if rPr is not None:
                st = rPr.find(_m("sty"))
                if st is not None:
                    sty = st.get(_m("val"))
                nor = rPr.find(_m("nor")) is not None
            italic = (not nor) and (sty not in ("p", "b", "bi")) and any(c.isalpha() for c in txt)
            bold = sty in ("b", "bi")
            out.append(_text_run(txt, italic=italic, bold=bold))
        elif tag == _m("sSub"):
            base = _omml_runs(ch.find(_m("e")))
            sub = _add_vert(_omml_runs(ch.find(_m("sub"))), "subscript")
            out.extend(base); out.extend(sub)
        elif tag == _m("sSup"):
            base = _omml_runs(ch.find(_m("e")))
            sup = _add_vert(_omml_runs(ch.find(_m("sup"))), "superscript")
            out.extend(base); out.extend(sup)
        elif tag == _m("sSubSup"):
            base = _omml_runs(ch.find(_m("e")))
            sub = _add_vert(_omml_runs(ch.find(_m("sub"))), "subscript")
            sup = _add_vert(_omml_runs(ch.find(_m("sup"))), "superscript")
            out.extend(base); out.extend(sub); out.extend(sup)
        elif tag == _m("rad"):
            e = ch.find(_m("e"))
            body = _omml_runs(e)
            plain = "".join((t.text or "") for t in e.iter(_m("t"))) if e is not None else ""
            out.append(_text_run("√"))
            out.extend(body)
            if plain.startswith("[") and plain.count("[") > plain.count("]"):
                out.append(_text_run("]"))
        elif tag == _m("d"):
            dPr = ch.find(_m("dPr"))
            beg = dPr.find(_m("begChr")) if dPr is not None else None
            end = dPr.find(_m("endChr")) if dPr is not None else None
            sep = dPr.find(_m("sepChr")) if dPr is not None else None
            beg_ch = beg.get(_m("val")) if beg is not None else "("
            end_ch = end.get(_m("val")) if end is not None else ")"
            sep_ch = sep.get(_m("val")) if sep is not None else "|"
            if beg_ch:
                out.append(_text_run(beg_ch))
            els = ch.findall(_m("e"))
            for j, e in enumerate(els):
                if j and sep_ch:
                    out.append(_text_run(sep_ch))
                out.extend(_omml_runs(e))
            if end_ch:
                out.append(_text_run(end_ch))
        else:
            # 其他容器：递归其子节点
            out.extend(_omml_runs(ch))
    return out


def convert_math_to_text(doc):
    body = doc.element.body
    maths = list(body.iter(qn("m:oMath")))
    for om in maths:
        parent = om.getparent()
        runs = _omml_runs(om)
        idx = list(parent).index(om)
        parent.remove(om)
        for k, r in enumerate(runs):
            parent.insert(idx + k, r)
    # 清理空的 oMathPara
    for op in list(body.iter(qn("m:oMathPara"))):
        if len(op) == 0:
            op.getparent().remove(op)
    return len(maths)


# --------------------------------------------------------------------------
# 物理符号规范：三角函数正体；速度字母 v 用 Book Antiqua 斜体
# --------------------------------------------------------------------------
TRIG_RE = re.compile(r"tan|sin|cos")  # 允许紧贴变量，如 mgtanθ
V_FONT = "Book Antiqua"


def _is_simple_text_run(r):
    """只含 rPr 与 w:t 的普通文本 run（可安全拆分/合并）。"""
    if r.tag != qn("w:r"):
        return False
    has_t = False
    for c in r:
        if c.tag == qn("w:rPr"):
            continue
        if c.tag == qn("w:t"):
            has_t = True
            continue
        return False
    return has_t


def _set_rpr_italic(rPr, italic):
    for tag in ("w:i", "w:iCs"):
        for el in rPr.findall(qn(tag)):
            rPr.remove(el)
    if italic:
        idx = 0
        for j, ch in enumerate(rPr):
            if ch.tag in (qn("w:rFonts"), qn("w:b"), qn("w:bCs")):
                idx = j + 1
        rPr.insert(idx, OxmlElement("w:i"))


def _set_rpr_font(rPr, ascii_font):
    rf = rPr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rPr.insert(0, rf)
    rf.set(qn("w:ascii"), ascii_font)
    rf.set(qn("w:hAnsi"), ascii_font)


def _reformat_text_group(runs):
    """对一段连续普通文本 run 按字符重建：tan/sin/cos 去斜体；v 换 Book Antiqua 斜体。"""
    chars = []
    for r in runs:
        rPr = r.find(qn("w:rPr"))
        base = copy.deepcopy(rPr) if rPr is not None else OxmlElement("w:rPr")
        txt = "".join(t.text or "" for t in r.findall(qn("w:t")))
        for ch in txt:
            chars.append([ch, copy.deepcopy(base)])
    if not chars:
        return False
    text = "".join(c[0] for c in chars)
    changed = False
    for m in TRIG_RE.finditer(text):
        for k in range(m.start(), m.end()):
            rPr = chars[k][1]
            if rPr.find(qn("w:i")) is not None or rPr.find(qn("w:iCs")) is not None:
                _set_rpr_italic(rPr, False)
                changed = True
    for k, ch in enumerate(text):
        if ch == "v":
            rPr = chars[k][1]
            _set_rpr_font(rPr, V_FONT)
            _set_rpr_italic(rPr, True)
            changed = True
    if not changed:
        return False

    new_runs = []
    cur_text, cur_key = "", None
    for ch, rPr in chars:
        key = rPr.xml
        if key == cur_key:
            cur_text += ch
        else:
            if cur_key is not None:
                nr = OxmlElement("w:r")
                if cur_key:
                    nr.append(copy.deepcopy(cur_rPr))
                t = OxmlElement("w:t")
                t.set(qn("xml:space"), "preserve")
                t.text = cur_text
                nr.append(t)
                new_runs.append(nr)
            cur_text, cur_rPr, cur_key = ch, rPr, key
    nr = OxmlElement("w:r")
    if cur_key:
        nr.append(copy.deepcopy(cur_rPr))
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = cur_text
    nr.append(t)
    new_runs.append(nr)

    parent = runs[0].getparent()
    idx = list(parent).index(runs[0])
    for r in runs:
        parent.remove(r)
    for j, e in enumerate(new_runs):
        parent.insert(idx + j, e)
    return True


_AFTER_NOPROOF = {
    "w:color", "w:spacing", "w:w", "w:kern", "w:position", "w:sz", "w:szCs",
    "w:highlight", "w:u", "w:effect", "w:bdr", "w:shd", "w:fitText",
    "w:vertAlign", "w:rtl", "w:cs", "w:em", "w:lang", "w:eastAsianLayout",
    "w:specVanish", "w:oMath",
}


def _set_no_proof(r_el):
    """关闭拼写检查：字符化公式中的 sinθ≈tanθ、xOy、b′y 等不应标红波浪线。"""
    rPr = r_el.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        r_el.insert(0, rPr)
    if rPr.find(qn("w:noProof")) is not None:
        return
    el = OxmlElement("w:noProof")
    idx = len(rPr)
    for j, ch in enumerate(rPr):
        if ch.tag in (qn(t) for t in _AFTER_NOPROOF):
            idx = j
            break
    rPr.insert(idx, el)


def fix_physics_typography(doc):
    containers = [p._p for p in doc.paragraphs]
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                containers.extend(p._p for p in cell.paragraphs)
    n = 0
    for p_el in containers:
        children = list(p_el)
        i = 0
        while i < len(children):
            if _is_simple_text_run(children[i]):
                j = i
                while j < len(children) and _is_simple_text_run(children[j]):
                    j += 1
                if _reformat_text_group(children[i:j]):
                    n += 1
                i = j
            else:
                i += 1
        for r in p_el.iter(qn("w:r")):
            if r.find(qn("w:t")) is not None:
                _set_no_proof(r)
    return n


def apply_page_breaks(doc, layout):
    """按原 PDF 的分页位置在指定题号/选项前分页。"""
    if not layout:
        return
    paras = doc.paragraphs
    for q in layout.get("page_break_before_q", []):
        for p in paras:
            if p.style.name == "题干" and p.text.strip().startswith(f"{q}．"):
                p.paragraph_format.page_break_before = True
                break
    for q in layout.get("keep_with_next_q", []):
        for p in paras:
            if p.style.name == "题干" and p.text.strip().startswith(f"{q}．"):
                p.paragraph_format.keep_with_next = True
                break
    for q in layout.get("page_break_before_option_q", []):
        stem_i = None
        for i, p in enumerate(paras):
            if p.style.name == "题干" and p.text.strip().startswith(f"{q}．"):
                stem_i = i
                break
        if stem_i is None:
            continue
        for p in paras[stem_i + 1:]:
            if p.style.name == "题干":
                break
            if p.style.name == "选项":
                p.paragraph_format.page_break_before = True
                break


def apply_keep_together(doc):
    """每个题块（题干→选项/小问/图注）内部除末段外全部 keepNext，避免一题被拆到两页。"""
    paras = doc.paragraphs
    blocks, cur = [], []
    for p in paras:
        name = p.style.name
        if name in ("Heading 1", "Heading 2"):
            if cur:
                blocks.append(cur)
                cur = []
            continue
        if name == "题干":
            if cur:
                blocks.append(cur)
            cur = [p]
        elif cur:
            cur.append(p)
    if cur:
        blocks.append(cur)
    n = 0
    for block in blocks:
        for p in block:
            p.paragraph_format.keep_together = True  # 段内不跨页
        for p in block[:-1]:
            p.paragraph_format.keep_with_next = True
            n += 1
    return n


def make_grayscale(docx_path, tmp_dir):
    from PIL import Image

    out = os.path.join(tmp_dir, "gray.docx")
    with zipfile.ZipFile(docx_path) as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            low = item.filename.lower()
            if low.startswith("word/media/") and low.endswith((".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff")):
                im = Image.open(io.BytesIO(data))
                if im.mode not in ("L", "LA"):
                    im = im.convert("L")
                buf = io.BytesIO()
                fmt = "JPEG" if low.endswith((".jpg", ".jpeg")) else ("PNG" if low.endswith(".png") else None)
                if fmt:
                    im.save(buf, format=fmt, quality=92)
                    data = buf.getvalue()
            zout.writestr(item, data)
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("output")
    ap.add_argument("--header", default=None)
    ap.add_argument("--start-page", type=int, default=None)
    ap.add_argument("--img-scale", type=float, default=0.4)
    ap.add_argument("--no-gray", action="store_true")
    ap.add_argument("--md", default=None, help="MinerU 输出的 markdown（用于取题号）")
    ap.add_argument("--layout-json", default=None, help="按原稿还原插图位置的布局配置")
    args = ap.parse_args()

    md_path = args.md or os.path.splitext(args.input)[0] + ".md"
    stems = load_stems(md_path) if os.path.exists(md_path) else []

    doc = Document(args.input)
    body = doc.element.body
    before = (len(body.findall(".//" + qn("m:oMath"))), len(body.findall(".//" + qn("w:drawing"))))

    n_breaks, n_opts = split_all(doc)
    build_styles(doc)
    page_setup(doc, args.header, args.start_page)
    classify_and_format(doc, args.img_scale, stems)
    if args.layout_json:
        with open(args.layout_json, encoding="utf-8") as f:
            layout = json.load(f)
        apply_layout(doc, layout)
        apply_page_breaks(doc, layout)
        nb = normalize_choice_brackets(doc, layout.get("choice_questions", []))
        nm = convert_math_to_text(doc)
        nt = fix_physics_typography(doc)
        print(f"choice_brackets={nb} math_to_text={nm} typo={nt}")

    after = (len(body.findall(".//" + qn("m:oMath"))), len(body.findall(".//" + qn("w:drawing"))))
    tmp = tempfile.mkdtemp()
    raw = os.path.join(tmp, "raw.docx")
    doc.save(raw)
    if args.no_gray:
        shutil.copyfile(raw, args.output)
    else:
        gray = make_grayscale(raw, tmp)
        shutil.copyfile(gray, args.output)
    shutil.rmtree(tmp, ignore_errors=True)

    print(f"split_breaks={n_breaks} split_options={n_opts}")
    print(f"oMath {before[0]}->{after[0]}  drawings {before[1]}->{after[1]}  paras={len(doc.paragraphs)}")


if __name__ == "__main__":
    main()

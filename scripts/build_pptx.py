# -*- coding: utf-8 -*-
"""
build_pptx.py — 高中化学「讲义 → 课件」生成引擎（针对 高二高三化学.pptx 模板）

化学版三大特性（区别于语文/英语版）：
  1. 富文本行排版引擎 flow_line()：上下标（~sub~ / ^sup^ → baseline run）+
     行内结构式图片（{img:xxx} 与文字同行流式排版、垂直居中）+ \t 双栏选项
  2. 表格嵌图 r_table()：官能团表/六式两模型表的单元格含结构式图 → overlay 排版
  3. 知识页自动分页 / 例题页自动缩字号（防出框第一道防线）

模板页角色（高二高三化学.pptx，21 样本页，10×7.5in）：
  T1 封面 | T2 目录(蓝序号块×4槽位，N<4删多余槽位) | T5 Part分隔(黄底01+大标题) |
  T7 内容框(白卡片+图标+虚线标题区；删 Text 0/1 + Image 1..14 示例残留) | T18 结束页

颜色/字体（对标杆 第6讲有机化学总论.pptx 实测）：
  知识正文黑 / 例题蓝 0000FA / 中文微软雅黑 / 西文 Times New Roman（化学式惯例）

用法:
  python3 build_pptx.py --content content.json --template 高二高三化学.pptx -o 课件.pptx
"""
import argparse, copy, json, math, re
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from lxml import etree

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
SHAPE_TAGS = ("sp", "pic", "grpSp", "graphicFrame", "cxnSp")
REF_ATTRS = [qn('r:embed'), qn('r:link'), qn('r:id'), qn('r:pict')]

# ── 设计 token ──
INK = "000000"
BLUE = "0000FA"        # 例题文字（对标杆）
ACCENT = "1E9FFF"      # 模板主题蓝（表头/序号）
LIGHT = "EAF6FF"       # 表格隔行底色
YELLOW = "FFD234"      # 模板黄（例题角标底）
BORDER = "8FCBF2"      # 表格边框
YH, TNR = "微软雅黑", "Times New Roman"

# ── 模板页索引（1-based）──
T = dict(cover=1, toc=2, divider=5, frame=7, end=18)

# ── T7 内容框版心 ──
CX0, CX1, CY0, CY1 = 0.62, 9.38, 1.62, 7.02
CW = CX1 - CX0

ZWS = "​‌‍﻿"


# ════════════════════════════════════════════════════════════
# 克隆 / 模板文字替换（复用语文·英语版已验证实现）
# ════════════════════════════════════════════════════════════
def clone_slide(prs, src):
    new = prs.slides.add_slide(src.slide_layout)
    spTree = new.shapes._spTree
    for ch in list(spTree):
        if etree.QName(ch).localname in SHAPE_TAGS:
            spTree.remove(ch)
    for el in src.shapes._spTree:
        if etree.QName(el).localname in SHAPE_TAGS:
            spTree.append(copy.deepcopy(el))
    relmap = {}
    for rId, rel in src.part.rels.items():
        if rel.reltype.endswith('slideLayout'):
            continue
        new_r = (new.part.rels.get_or_add_ext_rel(rel.reltype, rel._target)
                 if rel.is_external else new.part.relate_to(rel.target_part, rel.reltype))
        relmap[rId] = new_r
    for el in spTree.iter():
        for a in REF_ATTRS:
            if el.get(a) in relmap:
                el.set(a, relmap[el.get(a)])
    return new


def find(slide, name):
    for sh in slide.shapes:
        if sh.name == name:
            return sh


def setname(slide, name, text, size=None, bold=None):
    """换文字，样式以原 shape 显式属性为准（继承模板观感）。"""
    sh = find(slide, name)
    if sh is None or not sh.has_text_frame:
        return
    r0 = next((r for p in sh.text_frame.paragraphs for r in p.runs), None)
    o_sz = r0.font.size if (r0 and r0.font.size) else None
    o_bd = r0.font.bold if r0 else None
    o_ea = None
    if r0 is not None:
        rpr = r0._r.find(f"{{{A_NS}}}rPr")
        if rpr is not None:
            e = rpr.find(f"{{{A_NS}}}ea")
            o_ea = e.get("typeface") if e is not None else None
    align0 = sh.text_frame.paragraphs[0].alignment
    tf = sh.text_frame
    tf.clear()
    first = True
    for ln in str(text).split("\n"):
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        if align0 is not None:
            p.alignment = align0
        r = p.add_run()
        r.text = ln
        r.font.size = Pt(size) if size else o_sz
        r.font.bold = bold if bold is not None else o_bd
        if o_ea:
            rpr = r._r.get_or_add_rPr()
            e = etree.SubElement(rpr, f"{{{A_NS}}}ea")
            e.set("typeface", o_ea)


def delname(slide, *names):
    for sh in list(slide.shapes):
        if sh.name in names:
            sh._element.getparent().remove(sh._element)


# ════════════════════════════════════════════════════════════
# 富文本：标记解析 / 宽度估算
# ════════════════════════════════════════════════════════════
def parse_marks(text):
    """'CH~3~COO^-^' → [(txt, mode)]，mode ∈ n/sub/sup；剥零宽字符"""
    out = []
    for tk in re.split(r'(~[^~]+~|\^[^^]+\^)', text):
        if not tk:
            continue
        if len(tk) >= 3 and tk[0] == '~' == tk[-1]:
            t, m = tk[1:-1], "sub"
        elif len(tk) >= 3 and tk[0] == '^' == tk[-1]:
            t, m = tk[1:-1], "sup"
        else:
            t, m = tk, "n"
        t = "".join(c for c in t if c not in ZWS)
        if t:
            out.append((t, m))
    return out


def split_segments(line):
    """行 → [('t', text) | ('img', name)]"""
    segs = []
    for tk in re.split(r'(\{img:[^}]+\})', line):
        if not tk:
            continue
        m = re.match(r'^\{img:([^}]+)\}$', tk)
        if m:
            segs.append(("img", m.group(1)))
        elif "".join(c for c in tk if c not in ZWS) != "":
            segs.append(("t", tk))
    return segs


def _char_w(ch):
    o = ord(ch)
    if o >= 0x2E80 or ch in "①②③④⑤⑥⑦⑧⑨⑩⭐★—…《》":
        return 1.02
    if ch in " .,:;'`|!()[]-_":
        return 0.42
    if ch.isdigit() or ch in "+=<>≥≤≡":
        return 0.56
    return 0.58


def runs_w(runs, size):
    w = 0.0
    for t, m in runs:
        s = size * (0.66 if m != "n" else 1.0)
        w += sum(_char_w(c) for c in t) * s / 72.0
    return w


def text_w(text, size):
    return runs_w(parse_marks(text), size)


# ════════════════════════════════════════════════════════════
# 富文本：渲染
# ════════════════════════════════════════════════════════════
def _style_run(run, size, bold, color, mode="n"):
    f = run.font
    f.size = Pt(round(size * (0.66 if mode != "n" else 1.0), 1))
    f.bold = bold
    f.color.rgb = RGBColor.from_string(color)
    rpr = run._r.get_or_add_rPr()
    rpr.set("lang", "zh-CN")
    # 用 PowerPoint UI 默认偏移（下标-25% 上标+30%）：线上系统转换器对
    # 非标准 baseline 值会错位（飞书已知问题 2.1），标准值兼容性最大
    if mode == "sub":
        rpr.set("baseline", "-25000")
    elif mode == "sup":
        rpr.set("baseline", "30000")
    for tag, face in (("latin", TNR), ("ea", YH)):
        el = rpr.find(f"{{{A_NS}}}{tag}")
        if el is None:
            el = etree.SubElement(rpr, f"{{{A_NS}}}{tag}")
        el.set("typeface", face)


def _mk_tb(slide, x, y, w, h, wrap):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = wrap
    for attr in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, attr, 0)
    return box


def put_runs(p, runs, size, bold, color):
    for t, m in runs:
        r = p.add_run()
        r.text = t
        _style_run(r, size, bold, color, m)


class Ctx:
    """渲染上下文：资产目录 + 图片尺寸表（extract_handout.py 输出）"""
    def __init__(self, C, base):
        self.dir = Path(base) / C.get("assets_dir", "assets")
        self.meta = C["images"]

    def img(self, name):
        info = self.meta.get(name, {"w": 0.6, "h": 0.4})
        return str(self.dir / name), info["w"], info["h"]


def flow_w(ctx, line, size):
    """单行不换行宽度（双栏判定用）"""
    w = 0.0
    for k, v in split_segments(line):
        w += (ctx.img(v)[1] + 0.06) if k == "img" else text_w(v, size)
    return w


def flow_line(slide, ctx, line, x0, y0, maxw, size, bold, color,
              ls=1.32, center=False, render=True):
    """单行（可含图片/上下标/\t双栏）排版；返回占用高度（英寸）。
       render=False 时只测量。这是防出框第一道防线：估算与渲染同一套代码。"""
    line = line.rstrip()
    lh = size * ls / 72.0

    if "\t" in line:                       # 双栏选项 A...\tB...
        cells = [c for c in line.split("\t") if c.strip()]
        if len(cells) == 2 and all(flow_w(ctx, c, size) <= maxw / 2 - 0.12
                                   for c in cells):
            h1 = flow_line(slide, ctx, cells[0], x0, y0, maxw / 2 - 0.12,
                           size, bold, color, ls, render=render)
            h2 = flow_line(slide, ctx, cells[1], x0 + maxw / 2 + 0.06, y0,
                           maxw / 2 - 0.12, size, bold, color, ls, render=render)
            return max(h1, h2)
        h = 0.0                            # 放不下双栏 → 逐项成行
        for c in cells:
            h += flow_line(slide, ctx, c, x0, y0 + h, maxw, size, bold, color,
                           ls, render=render)
        return h

    segs = split_segments(line)
    if not segs:
        return lh * 0.55

    if not any(k == "img" for k, _ in segs):     # 纯文本：单框自动换行
        runs = parse_marks(line)
        if not runs:
            return lh * 0.55
        nlines = max(1, math.ceil(runs_w(runs, size) / maxw * 1.03))
        h = nlines * lh
        if render:
            box = _mk_tb(slide, x0, y0, maxw, h, wrap=True)
            p = box.text_frame.paragraphs[0]
            p.line_spacing = ls
            if center:
                p.alignment = PP_ALIGN.CENTER
            put_runs(p, runs, size, bold, color)
        return h + 0.02

    # 含图：原子流（run片段+图片）逐行排，图文垂直居中。
    # 行首是图片时，换行的续行做「悬挂缩进」（缩到图末尾之后），
    # 避免长说明文字回到 x0 与下一行的图视觉串行（标杆排版习惯）
    atoms = []
    for k, v in segs:
        if k == "img":
            path, w, h = ctx.img(v)
            atoms.append(("img", path, w, h))
        else:
            atoms += [("run", t, m) for t, m in parse_marks(v)]
    hang = (atoms[0][2] + 0.06
            if atoms and atoms[0][0] == "img"
            and any(a[0] == "run" for a in atoms[1:]) else 0.0)
    if hang > maxw * 0.6:
        hang = 0.0
    rows, cur, curw = [], [], 0.0
    cap = maxw
    for a in atoms:
        if a[0] == "img":
            if cur and curw + a[2] > cap:
                rows.append((cur, curw)); cur, curw = [], 0.0
                cap = maxw - hang
            cur.append(a); curw += a[2] + 0.06
        else:
            _, t, m = a
            while t:
                s = size * (0.66 if m != "n" else 1.0)
                rest, fit, acc = cap - curw, 0, 0.0
                for c in t:
                    cw_ = _char_w(c) * s / 72.0
                    if acc + cw_ > rest:
                        break
                    acc += cw_; fit += 1
                if fit == 0:
                    if cur:
                        rows.append((cur, curw)); cur, curw = [], 0.0
                        cap = maxw - hang
                        continue
                    fit, acc = 1, _char_w(t[0]) * s / 72.0
                cur.append(("run", t[:fit], m)); curw += acc
                t = t[fit:]
    if cur:
        rows.append((cur, curw))

    total_h = 0.0
    for ri, (row, roww) in enumerate(rows):
        imgs_h = [a[3] for a in row if a[0] == "img"]
        rh = max(lh, (max(imgs_h) + 0.06) if imgs_h else 0)
        if render:
            x = x0 + (hang if ri else 0.0) + \
                ((maxw - (hang if ri else 0.0) - roww) / 2 if center else 0)
            group = []

            def _flush(x_):
                if not group:
                    return x_
                grs = [(t, m) for _, t, m in group]
                gw = runs_w(grs, size)
                box = _mk_tb(slide, x_, y0 + total_h + (rh - lh) / 2,
                             gw + 0.3, lh, wrap=False)
                p = box.text_frame.paragraphs[0]
                p.line_spacing = ls
                put_runs(p, grs, size, bold, color)
                group.clear()
                return x_ + gw
            for a in row:
                if a[0] == "img":
                    x = _flush(x)
                    _, path, w, h = a
                    slide.shapes.add_picture(path, Inches(x),
                                             Inches(y0 + total_h + (rh - h) / 2),
                                             Inches(w), Inches(h))
                    x += w + 0.06
                else:
                    group.append(a)
            _flush(x)
        total_h += rh + 0.03
    return total_h


def measure(ctx, lines, maxw, size, gap, ls=1.32):
    return sum(flow_line(None, ctx, ln, 0, 0, maxw, size, False, INK, ls,
                         render=False) + gap for ln in lines)


# ════════════════════════════════════════════════════════════
# 页面框架与行样式
# ════════════════════════════════════════════════════════════
def frame_page(prs, title):
    """T7 内容框：删示例残留（Text 0/1 + Image 1..14），换宽标题框"""
    s = clone_slide(prs, prs.slides[T["frame"] - 1])
    delname(s, "Text 0", "Text 1", "Text 2", *[f"Image {i}" for i in range(1, 15)])
    box = _mk_tb(s, 1.51, 0.46, 7.8, 0.62, wrap=False)
    box.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = box.text_frame.paragraphs[0]
    put_runs(p, parse_marks(title), 26 if len(title) <= 18 else 21, True, INK)
    return s


def style_for(line, kind):
    t = line.lstrip()
    if kind == "example":
        if t.startswith("Tips"):
            return dict(bold=True, color=INK)
        return dict(bold=True, color=BLUE)
    if re.match(r'^[一二三四五六七八九十]+、', t):
        return dict(bold=True, color=INK, dsize=1)
    if re.match(r'^(\d+、|（\d+）)', t) or t.startswith(("Tips", "【典例】", "i．", "ii．")):
        return dict(bold=True, color=INK)
    return dict(bold=False, color=INK)


# ════════════════════════════════════════════════════════════
# 各角色渲染
# ════════════════════════════════════════════════════════════
def r_cover(prs, C):
    s = clone_slide(prs, prs.slides[T["cover"] - 1])
    M = C["meta"]
    setname(s, "Text 0", M["lecture_no"])
    setname(s, "Text 1", M["title"])
    setname(s, "Text 4", M["grade"])
    setname(s, "Text 5", M["teacher"])
    return s


def r_toc(prs, C):
    """模板 4 个序号槽位：前 N 个换名，多余删除"""
    s = clone_slide(prs, prs.slides[T["toc"] - 1])
    slots = [("Text 2", "Shape 3", "Text 4"), ("Text 5", "Shape 6", "Text 7"),
             ("Text 8", "Shape 9", "Text 10"), ("Text 11", "Shape 12", "Text 13")]
    items = C["toc"]
    for i, (txt_n, shp_n, num_n) in enumerate(slots):
        if i < len(items):
            setname(s, txt_n, items[i])
        else:
            delname(s, txt_n, shp_n, num_n)
    return s


def r_divider(prs, no, name):
    s = clone_slide(prs, prs.slides[T["divider"] - 1])
    setname(s, "Text 1", no + " ")
    setname(s, "Text 0", name,
            size=min(60, int(4.3 * 72 / max(len(name), 1))), bold=True)
    return s


def r_rich(prs, ctx, page, specs):
    """knowledge：自动分页 / example：自动缩字号"""
    kind, title, lines = page["kind"], page["title"], page["lines"]
    label = page.get("label")

    if kind == "example":
        y0 = CY0 + (0.64 if label else 0.06)
        avail = CY1 - y0
        size = next((sz for sz in (20, 19, 18, 17, 16, 15, 14)
                     if measure(ctx, lines, CW, sz, 0.10) <= avail), 14)
        s = frame_page(prs, title)
        if label:
            w = max(1.4, text_w(label, 18) + 0.5)
            bg = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(CX0),
                                    Inches(CY0), Inches(w), Inches(0.46))
            bg.fill.solid()
            bg.fill.fore_color.rgb = RGBColor.from_string(YELLOW)
            bg.line.fill.background()
            bg.shadow.inherit = False
            bg.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = bg.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            put_runs(p, [(label, "n")], 16, True, INK)
        y = y0
        for ln in lines:
            st = style_for(ln, "example")
            y += flow_line(s, ctx, ln, CX0, y, CW, size, st["bold"],
                           st["color"]) + 0.10
        specs.append((f"{title}·{label}" if label else title, "example"))
        return

    # knowledge：固定 18 号、超高自动分页
    size = 18
    hs = [flow_line(None, ctx, ln, 0, 0, CW, size, False, INK, render=False) + 0.09
          for ln in lines]
    chunks, cur, acc = [], [], 0.0
    for ln, h in zip(lines, hs):
        if cur and acc + h > (CY1 - CY0 - 0.08):
            chunks.append(cur); cur, acc = [], 0.0
        cur.append(ln); acc += h
    if cur:
        chunks.append(cur)
    for ci, chunk in enumerate(chunks):
        t = title if ci == 0 else title + "（续）"
        s = frame_page(prs, t)
        y = CY0 + 0.06
        for ln in chunk:
            st = style_for(ln, "knowledge")
            only_img = bool(re.fullmatch(r'\s*(\{img:[^}]+\}\s*)+', ln))
            y += flow_line(s, ctx, ln, CX0, y, CW, size + st.get("dsize", 0),
                           st["bold"], st["color"], center=only_img) + 0.09
        specs.append((t, "knowledge"))


# ── 表格（单元格嵌图）────────────────────────────────────
def _cell_rows(ctx, cell_text):
    """单元格 → [行原子列表]；原子 = ('run',t,m) | ('img',path,w,h)"""
    rows = []
    for ln in cell_text.split("\n"):
        atoms = []
        for k, v in split_segments(ln):
            if k == "img":
                path, w, h = ctx.img(v)
                atoms.append(("img", path, w, h))
            else:
                atoms += [("run", t, m) for t, m in parse_marks(v)]
        if atoms:
            rows.append(atoms)
    return rows


def _atoms_wh(atoms, size):
    w, h = 0.0, size * 1.25 / 72.0
    for a in atoms:
        if a[0] == "img":
            w += a[2] + 0.05
            h = max(h, a[3])
        else:
            w += runs_w([(a[1], a[2])], size)
    return w, h


def _set_borders(tbl_el):
    for tc in tbl_el.iter(qn('a:tc')):
        tcPr = tc.find(qn('a:tcPr'))
        if tcPr is None:
            tcPr = etree.SubElement(tc, qn('a:tcPr'))
        for tag in ('a:lnL', 'a:lnR', 'a:lnT', 'a:lnB'):
            ln = tcPr.find(qn(tag))
            if ln is None:
                ln = tcPr.makeelement(qn(tag), {})
                tcPr.insert(0, ln)
            ln.set('w', '9525')
            for old in list(ln):
                ln.remove(old)
            fill = etree.SubElement(ln, qn('a:solidFill'))
            etree.SubElement(fill, qn('a:srgbClr')).set('val', BORDER)


def r_table(prs, ctx, page, specs):
    title = page["title"]
    s = frame_page(prs, title)
    y = CY0 + 0.02
    for cap in page.get("caption", []):
        st = style_for(cap, "knowledge")
        y += flow_line(s, ctx, cap, CX0, y, CW, 16, st["bold"], st["color"]) + 0.05

    header, data = page.get("header"), page["rows"]   # header=None → 无表头表
    off = 1 if header else 0
    bold_cols = set(page.get("bold_cols", []))        # 无表头表的标签列加粗
    size = page.get("body_size", 14)
    ncols = len(header or data[0])
    colw = page.get("col_widths") or [CW / ncols] * ncols
    k = (CW - 0.06) / sum(colw)
    colw = [w * k for w in colw]

    # 行高 = 格内内容（文本换行×图高）最大者
    row_hs = [0.4] if header else []
    for r in data:
        h = 0.34
        for ci, cell in enumerate(r):
            ch = 0.0
            for atoms in _cell_rows(ctx, cell):
                aw, ah = _atoms_wh(atoms, size)
                nwrap = max(1, math.ceil(aw / max(colw[ci] - 0.14, 0.3)))
                ch += (ah if nwrap == 1 else size * 1.25 / 72.0 * nwrap
                       if not any(a[0] == "img" for a in atoms) else ah) + 0.05
            h = max(h, ch + 0.1)
        row_hs.append(h)
    total_h = sum(row_hs)
    avail = CY1 - y - 0.04
    if total_h > avail:                  # 兜底等比压缩（正常应在映射层拆页）
        kk = avail / total_h
        row_hs = [h * kk for h in row_hs]
        total_h = avail

    tx, ty = CX0 + 0.03, y
    gf = s.shapes.add_table(len(data) + off, ncols, Inches(tx), Inches(ty),
                            Inches(sum(colw)), Inches(total_h))
    tbl = gf.table
    tbl.first_row = False
    tbl.horz_banding = False
    for ci, w in enumerate(colw):
        tbl.columns[ci].width = Inches(w)
    for ri, h in enumerate(row_hs):
        tbl.rows[ri].height = Inches(h)

    overlay = []
    for ri in range(len(data) + off):
        is_head = bool(header) and ri == 0
        for ci in range(ncols):
            cell = tbl.cell(ri, ci)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = cell.margin_right = Inches(0.05)
            cell.margin_top = cell.margin_bottom = Inches(0.02)
            row = header if is_head else data[ri - off]
            txt = row[ci] if ci < len(row) else ""
            bold = is_head or ci in bold_cols
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor.from_string(
                ACCENT if is_head else
                ("FFFFFF" if (ri - off) % 2 == 0 else LIGHT))
            if "{img:" in txt:
                overlay.append((ri, ci, txt))
                continue
            tf = cell.text_frame
            tf.word_wrap = True
            first = True
            for ln in txt.split("\n"):
                p = tf.paragraphs[0] if first else tf.add_paragraph()
                first = False
                p.alignment = PP_ALIGN.CENTER
                p.line_spacing = 1.12
                put_runs(p, parse_marks(ln) or [(" ", "n")],
                         size + (1 if is_head else 0), bold,
                         "FFFFFF" if is_head else INK)
    _set_borders(gf.table._tbl)

    # 嵌图单元格 overlay：图文同行、整体居中
    for ri, ci, txt in overlay:
        cx = tx + sum(colw[:ci])
        cy = ty + sum(row_hs[:ri])
        cw_, chh = colw[ci], row_hs[ri]
        arows = _cell_rows(ctx, txt)
        whs = [_atoms_wh(a, size) for a in arows]
        content_h = sum(h for _, h in whs) + 0.04 * (len(arows) - 1)
        yy = cy + max(0.02, (chh - content_h) / 2)
        lh = size * 1.25 / 72.0
        for atoms, (aw, ah) in zip(arows, whs):
            xx = cx + max(0.04, (cw_ - aw) / 2)
            for a in atoms:
                if a[0] == "img":
                    _, path, w, h = a
                    s.shapes.add_picture(path, Inches(xx),
                                         Inches(yy + (ah - h) / 2),
                                         Inches(w), Inches(h))
                    xx += w + 0.05
                else:
                    rw = runs_w([(a[1], a[2])], size)
                    box = _mk_tb(s, xx, yy + (ah - lh) / 2, rw + 0.06, lh,
                                 wrap=False)
                    put_runs(box.text_frame.paragraphs[0], [(a[1], a[2])],
                             size, False, INK)
                    xx += rw
            yy += ah + 0.04
    specs.append((title, "table"))


def r_image(prs, ctx, page, specs):
    s = frame_page(prs, page["title"])
    path, w, h = ctx.img(page["image"])
    avail_h = CY1 - CY0 - 0.08
    k = min(avail_h / h, CW / w, 1.25)
    w, h = w * k, h * k
    s.shapes.add_picture(path, Inches(CX0 + (CW - w) / 2),
                         Inches(CY0 + (avail_h - h) / 2), Inches(w), Inches(h))
    specs.append((page["title"], "image"))


def strip_embedded_fonts(prs):
    """模板嵌入的 Alibaba PuHuiTi 为受限授权字体：WPS 打开必弹"只读嵌入式字体"
    警告且拒绝加载（删除对显示零影响），还白占 ~5MB → 移除嵌入字体表及数据。"""
    el = prs.part._element
    efl = el.find(qn('p:embeddedFontLst'))
    if efl is None:
        return
    rids = [e.get(qn('r:id')) for e in efl.iter() if e.get(qn('r:id'))]
    el.remove(efl)
    for attr in ('embedTrueTypeFonts', 'saveSubsetFonts'):
        el.attrib.pop(attr, None)
    for rid in rids:
        try:
            prs.part.drop_rel(rid)
        except KeyError:
            pass


# ════════════════════════════════════════════════════════════
def render(content_path, template_path, out_path):
    C = json.loads(Path(content_path).read_text(encoding="utf-8"))
    ctx = Ctx(C, Path(content_path).parent)
    prs = Presentation(str(template_path))
    orig = len(prs.slides)
    specs = []

    for page in C["pages"]:
        k = page["kind"]
        if k == "cover":
            r_cover(prs, C); specs.append(("封面", k))
        elif k == "toc":
            r_toc(prs, C); specs.append(("目录", k))
        elif k == "divider":
            r_divider(prs, page["no"], page["name"])
            specs.append((f'{page["no"]} {page["name"]}', k))
        elif k in ("knowledge", "example"):
            r_rich(prs, ctx, page, specs)
        elif k == "table":
            r_table(prs, ctx, page, specs)
        elif k == "image":
            r_image(prs, ctx, page, specs)
        elif k == "end":
            clone_slide(prs, prs.slides[T["end"] - 1])
            specs.append(("结束页", k))

    for i in range(orig, 0, -1):
        el = list(prs.slides._sldIdLst)[i - 1]
        prs.part.drop_rel(el.get(qn("r:id")))
        prs.slides._sldIdLst.remove(el)

    strip_embedded_fonts(prs)   # 模板受限嵌入字体 → WPS 弹窗，移除
    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))
    Path(out_path).with_name("slide_structure.json").write_text(
        json.dumps([{"slide": i + 1, "summary": t, "kind": kd}
                    for i, (t, kd) in enumerate(specs)],
                   ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"✅ 课件已生成：{out_path}（{len(prs.slides)} 页）")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--content", required=True)
    ap.add_argument("--template", required=True)
    ap.add_argument("-o", "--output", required=True)
    a = ap.parse_args()
    render(a.content, a.template, a.output)


if __name__ == "__main__":
    main()

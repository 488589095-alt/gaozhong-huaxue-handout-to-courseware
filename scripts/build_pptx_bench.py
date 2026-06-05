# -*- coding: utf-8 -*-
"""
build_pptx_bench.py — 化学课件·参考PPT（标杆）风格版生成引擎

与 build_pptx.py（高途模板版）共用同一 content.json 与富文本排版引擎，
区别在「舞台」：克隆源 = 老师真实授课的参考PPT（如 第7讲 脂肪烃——烷烃.pptx），
并按标杆的结构语法重排：

  课前测 → 封面 → 课程目标/考频/引入 → [Part分隔(总裁撩化学黄字)
  → 知识页(黑字)/例题页(蓝字)/表格页]×N（Part间插 Did you get it）
  → Did you get it → 思维导图 → 课后测试分隔 → 课后测 → SEE YOU

标杆页样式（实测）：正文 20 号加粗，知识黑/例题蓝 0000FA，西文 Times New Roman；
版心 x 0.38~9.62 / y 0.47~7.05；无目录页。

用法:
  python3 build_pptx_bench.py --content content.json \
      --bench "参考PPT/第7讲 脂肪烃——烷烃.pptx" -o 课件_标杆风.pptx
"""
import argparse, json, math, re, sys
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from lxml import etree

sys.path.insert(0, str(Path(__file__).parent))
from build_pptx import (clone_slide, strip_embedded_fonts, Ctx, flow_line,
                        parse_marks, runs_w, put_runs, _mk_tb,
                        _cell_rows, _atoms_wh, style_for, INK, BLUE)

# ── 标杆版心 / 配色（对标杆版式 XML 实测）──
# 版式装饰精确坐标：左上角标徽标 矩形(0.12,0.12,2.34,0.63)+文本框到 y=0.76，
# 白卡背景图 (0.28,0.28,9.45,6.94)，四边花纹在卡图内侧。
# 版心必须从徽标底(0.76)以下起笔——标杆自己首行就排在 ~0.76+
BX0, BX1, BY0, BY1 = 0.45, 9.30, 0.80, 6.85
BW = BX1 - BX0
HEAD_FILL = "F2F2F2"      # 表头浅灰（标杆表格为素色）
TBL_BORDER = "7F7F7F"

# ── 标杆克隆源页（1-based，第7讲 脂肪烃——烷烃.pptx；换讲次需重测）──
BT = dict(example=1, cover=2, divider=5, knowledge=6, getit=27,
          mindmap=62, posttest_div=63, end=67)


def blank_clone(prs, idx):
    """克隆标杆第 idx 页并清掉全部内容形状（背景由版式提供）"""
    s = clone_slide(prs, prs.slides[idx - 1])
    for sh in list(s.shapes):
        sh._element.getparent().remove(sh._element)
    return s


def r_divider_bench(prs, name):
    """克隆标杆 Part 分隔页，替换黄色标题（FFC000 文本框，保字体）"""
    s = clone_slide(prs, prs.slides[BT["divider"] - 1])
    for sh in s.shapes:
        if not sh.has_text_frame:
            continue
        runs = [r for p in sh.text_frame.paragraphs for r in p.runs]
        try:
            is_yellow = any(r.font.color and r.font.color.type is not None
                            and str(r.font.color.rgb) == "FFC000" for r in runs)
        except Exception:
            is_yellow = False
        if not is_yellow:
            continue
        ea = None
        rpr0 = runs[0]._r.find(qn('a:rPr'))
        if rpr0 is not None:
            e = rpr0.find(qn('a:ea'))
            ea = e.get("typeface") if e is not None else None
        lines = name.split("\n")
        size = min(48, int(4.6 * 72 / max(len(l) for l in lines)))
        tf = sh.text_frame
        tf.clear()
        first = True
        for ln in lines:
            p = tf.paragraphs[0] if first else tf.add_paragraph()
            first = False
            r = p.add_run()
            r.text = ln
            r.font.size = Pt(size)
            r.font.bold = True
            r.font.color.rgb = RGBColor.from_string("FFC000")
            if ea:
                rr = r._r.get_or_add_rPr()
                el = etree.SubElement(rr, qn('a:ea'))
                el.set("typeface", ea)
        break
    return s


def _expand_tabs(lines):
    """标杆排版：选项/并排项逐行竖排，不用讲义的 \t 双栏"""
    out = []
    for ln in lines:
        out += [c.strip() for c in ln.split("\t") if c.strip()] if "\t" in ln \
            else [ln]
    return out


def _indent_for(line):
    """标杆层级缩进：一级标题顶格，数字小节小缩进，①/正文再缩进"""
    t = line.lstrip()
    if re.match(r'^[一二三四五六七八九十]+、', t):
        return 0.0
    if re.match(r'^(\d+、|（\d+）|\(\d+\)|Tips|【)', t):
        return 0.22
    if re.match(r'^[①②③④⑤⑥⑦⑧⑨⑩<]', t):
        return 0.44
    return 0.44


def r_rich_bench(prs, ctx, page, specs):
    """knowledge（黑）/ example（蓝）：标杆素页 + 富文本流（自动分页/缩号）"""
    kind, title = page["kind"], page["title"]
    lines = _expand_tabs(page["lines"])
    label = page.get("label")

    if kind == "example":
        GAP = 0.16                          # 标杆例题行距宽松
        body = [(label + "　" if label else "例．") + lines[0]] + lines[1:]
        inds = [0.0] + [0.15] * (len(body) - 1)
        size = next((sz for sz in (20, 19, 18, 17, 16, 15, 14)
                     if sum(flow_line(None, ctx, ln, 0, 0, BW - ind, sz, True,
                                      BLUE, render=False) + GAP
                            for ln, ind in zip(body, inds))
                     <= BY1 - BY0), 14)
        s = blank_clone(prs, BT["example"])
        y = BY0
        for ln, ind in zip(body, inds):
            st = style_for(ln, "example")
            y += flow_line(s, ctx, ln, BX0 + ind, y, BW - ind, size,
                           st["bold"], st["color"]) + GAP
        specs.append((f"{title}·{label}" if label else title, "example"))
        return

    # knowledge：标杆把节标题做正文首行（20号粗黑）+ 层级缩进，超高自动分页
    size, GAP = 20, 0.13
    hs = [flow_line(None, ctx, ln, 0, 0, BW - _indent_for(ln), size, True,
                    INK, render=False) + GAP for ln in lines]
    chunks, cur, acc = [], [], 0.0
    for ln, h in zip(lines, hs):
        if cur and acc + h > (BY1 - BY0 - 0.5):   # 留首行标题位
            chunks.append(cur); cur, acc = [], 0.0
        cur.append(ln); acc += h
    if cur:
        chunks.append(cur)
    for ci, chunk in enumerate(chunks):
        s = blank_clone(prs, BT["knowledge"])
        t = title if ci == 0 else title + "（续）"
        body = chunk if chunk[0].lstrip().startswith(title[:2]) else [t] + chunk
        y = BY0
        for ln in body:
            st = style_for(ln, "knowledge")
            only_img = bool(re.fullmatch(r'\s*(\{img:[^}]+\}\s*)+', ln))
            ind = 0.0 if ln is body[0] and ln == t else _indent_for(ln)
            y += flow_line(s, ctx, ln, BX0 + ind, y, BW - ind, size,
                           True, st["color"], center=only_img) + GAP
        specs.append((t, "knowledge"))


def _set_borders_gray(tbl_el):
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
            etree.SubElement(fill, qn('a:srgbClr')).set('val', TBL_BORDER)


def r_table_bench(prs, ctx, page, specs):
    """标杆素色表格页：白底黑字、浅灰表头、深灰边框；格内嵌图 overlay"""
    title = page["title"]
    s = blank_clone(prs, BT["knowledge"])
    y = BY0
    y += flow_line(s, ctx, title, BX0, y, BW, 20, True, INK) + 0.12
    for cap in page.get("caption", []):
        st = style_for(cap, "knowledge")
        y += flow_line(s, ctx, cap, BX0, y, BW, 17, st["bold"], st["color"]) + 0.06

    header, data = page.get("header"), page["rows"]
    off = 1 if header else 0
    bold_cols = set(page.get("bold_cols", []))
    size = page.get("body_size", 14)
    ncols = len(header or data[0])
    colw = page.get("col_widths") or [BW / ncols] * ncols
    k = (BW - 0.2) / sum(colw)
    colw = [w * k for w in colw]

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
    avail = BY1 - y - 0.04
    if total_h > avail:
        kk = avail / total_h
        row_hs = [h * kk for h in row_hs]
        total_h = avail

    tx, ty = BX0 + 0.1, y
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
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor.from_string(
                HEAD_FILL if is_head else "FFFFFF")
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
                put_runs(p, parse_marks(ln) or [(" ", "n")], size,
                         is_head or ci in bold_cols, INK)
    _set_borders_gray(gf.table._tbl)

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
                    box = _mk_tb(s, xx, yy + (ah - lh) / 2, rw + 0.3, lh,
                                 wrap=False)
                    put_runs(box.text_frame.paragraphs[0], [(a[1], a[2])],
                             size, False, INK)
                    xx += rw
            yy += ah + 0.04
    specs.append((title, "table"))


def r_image_bench(prs, ctx, page, specs):
    """整图页（思维导图）：放进版心（徽标下方），不整页铺放"""
    s = blank_clone(prs, BT["mindmap"])
    path, w, h = ctx.img(page["image"])
    avail_w, avail_h = BW, BY1 - BY0
    k = min(avail_h / h, avail_w / w)
    w, h = w * k, h * k
    s.shapes.add_picture(path, Inches(BX0 + (avail_w - w) / 2),
                         Inches(BY0 + (avail_h - h) / 2), Inches(w), Inches(h))
    specs.append((page["title"], "image"))


# ════════════════════════════════════════════════════════════
def render(content_path, bench_path, out_path):
    C = json.loads(Path(content_path).read_text(encoding="utf-8"))
    ctx = Ctx(C, Path(content_path).parent)
    prs = Presentation(str(bench_path))
    orig = len(prs.slides)
    specs = []
    pages = C["pages"]

    def emit(page):
        k = page["kind"]
        if k in ("knowledge", "example"):
            r_rich_bench(prs, ctx, page, specs)
        elif k == "table":
            r_table_bench(prs, ctx, page, specs)

    def getit():
        clone_slide(prs, prs.slides[BT["getit"] - 1])
        specs.append(("Did you get it", "getit"))

    # ── 标杆结构语法重排：课前测 → 封面 → 前置页 → Part们 → 尾部 ──
    FRONT = ("课程目标", "考频分析", "学习内容·引入")
    pre = [p for p in pages if p.get("title") == "课前测"]
    front = [p for p in pages if p.get("title") in FRONT]
    for p in pre:
        emit(p)
    clone_slide(prs, prs.slides[BT["cover"] - 1])
    specs.append(("封面（标杆原页）", "cover"))
    for p in front:
        emit(p)

    seen_div = False
    for p in pages:
        if p in pre or p in front or p["kind"] in ("cover", "toc"):
            continue
        k = p["kind"]
        if k == "divider":
            if p["name"] == "课后测":     # 标杆：getit→思维导图 已在 image 分支处理
                clone_slide(prs, prs.slides[BT["posttest_div"] - 1])
                specs.append(("课后测试（标杆分隔）", "divider"))
            else:
                if seen_div:               # Part 收尾过渡页
                    getit()
                r_divider_bench(prs, p["name"])
                specs.append((p["name"].replace("\n", ""), "divider"))
                seen_div = True
        elif k == "image":                 # 末 Part 收尾 → 思维导图
            getit()
            r_image_bench(prs, ctx, p, specs)
        elif k == "end":
            clone_slide(prs, prs.slides[BT["end"] - 1])
            specs.append(("SEE YOU（标杆结束页）", "end"))
        else:
            emit(p)

    for i in range(orig, 0, -1):
        el = list(prs.slides._sldIdLst)[i - 1]
        prs.part.drop_rel(el.get(qn("r:id")))
        prs.slides._sldIdLst.remove(el)

    strip_embedded_fonts(prs)
    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))
    Path(out_path).with_name("slide_structure_bench.json").write_text(
        json.dumps([{"slide": i + 1, "summary": t, "kind": kd}
                    for i, (t, kd) in enumerate(specs)],
                   ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"✅ 标杆风格版课件：{out_path}（{len(prs.slides)} 页）")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--content", required=True)
    ap.add_argument("--bench", required=True, help="参考PPT路径（克隆源）")
    ap.add_argument("-o", "--output", required=True)
    a = ap.parse_args()
    render(a.content, a.bench, a.output)


if __name__ == "__main__":
    main()

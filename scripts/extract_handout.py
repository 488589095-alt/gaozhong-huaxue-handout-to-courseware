# -*- coding: utf-8 -*-
"""
extract_handout.py — 高中化学讲义 docx → handout.json + assets/（富提取器）

化学讲义的特殊性：结构简式/电子式/球棍模型大量以「行内图片 + OLE公式对象」存在，
化学式文本大量使用上下标。本提取器把这三类信息全部结构化保留：

  - 段落文本：上标 → ^text^，下标 → ~text~，TAB → \t
  - 行内图片 / OLE对象回退图 → 文本内联标记 {img:asset名}，图片导出到 assets/
  - 表格：逐单元格同样提取（多段落用 \n 连接），单元格内图片同样内联标记
  - 每张图片记录显示尺寸（英寸），WMF 自动转 PNG（需 LibreOffice）

输出 handout.json：
  {"blocks": [{"type":"p","style":..., "text":...},
              {"type":"table","rows":[[cell,...],...]}],
   "images": {"asset名": {"w": 英寸, "h": 英寸, "src": 原media名}}}

用法: python3 extract_handout.py <讲义.docx> -o <outdir>
"""
import argparse, json, shutil, subprocess, zipfile
from pathlib import Path
from lxml import etree

NS = {
    "w":  "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "a":  "http://schemas.openxmlformats.org/drawingml/2006/main",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "r":  "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "v":  "urn:schemas-microsoft-com:vml",
    "m":  "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
}
def q(tag):  # "w:p" -> "{ns}p"
    p, t = tag.split(":")
    return f"{{{NS[p]}}}{t}"


class Extractor:
    def __init__(self, src, outdir):
        self.src = Path(src)
        self.outdir = Path(outdir)
        self.assets = self.outdir / "assets"
        self.assets.mkdir(parents=True, exist_ok=True)
        self.z = zipfile.ZipFile(src)
        self.rels = self._load_rels()
        self.images = {}          # asset name -> {w,h,src}
        self.media_to_asset = {}  # media path -> asset name
        self.wmf_pending = []

    def _load_rels(self):
        rels = {}
        with self.z.open("word/_rels/document.xml.rels") as f:
            tree = etree.parse(f)
        for rel in tree.getroot():
            rels[rel.get("Id")] = rel.get("Target")
        return rels

    # ---- image export -------------------------------------------------
    def _export(self, rid, w_in, h_in):
        target = self.rels.get(rid)
        if not target:
            return None
        media = "word/" + target.lstrip("./")
        if media in self.media_to_asset:
            name = self.media_to_asset[media]
            # 同图多处引用：尺寸取首次出现（讲义内同图尺寸基本一致）
            return name
        ext = Path(media).suffix.lower()
        name = f"img{len(self.images)+1:03d}{ext}"
        out = self.assets / name
        try:
            with self.z.open(media) as f, open(out, "wb") as o:
                shutil.copyfileobj(f, o)
        except KeyError:
            return None
        if ext == ".wmf":
            self.wmf_pending.append(out)
        self.media_to_asset[media] = name
        self.images[name] = {"w": round(w_in, 2), "h": round(h_in, 2),
                             "src": Path(media).name}
        return name

    # ---- run-level ------------------------------------------------------
    def run_text(self, r):
        """单个 w:r → 标记文本（上下标 / 图片 / tab）"""
        parts = []
        rpr = r.find(q("w:rPr"))
        va = None
        if rpr is not None:
            v = rpr.find(q("w:vertAlign"))
            if v is not None:
                va = v.get(q("w:val"))
        for ch in r.iter():
            tag = etree.QName(ch).localname
            if tag == "t":
                parts.append(ch.text or "")
            elif tag == "tab" and etree.QName(ch).namespace == NS["w"]:
                parts.append("\t")
            elif tag == "br":
                parts.append("\n")
            elif tag == "blip":   # 行内图片
                rid = ch.get(q("r:embed"))
                # 尺寸：向上找 wp:extent
                ext_el = None
                anc = ch.getparent()
                while anc is not None and ext_el is None:
                    if etree.QName(anc).localname in ("inline", "anchor"):
                        ext_el = anc.find(q("wp:extent"))
                    anc = anc.getparent()
                w_in = h_in = 0.4
                if ext_el is not None:
                    w_in = int(ext_el.get("cx")) / 914400
                    h_in = int(ext_el.get("cy")) / 914400
                name = self._export(rid, w_in, h_in)
                if name:
                    parts.append("{img:%s}" % name)
            elif tag == "imagedata":  # OLE 对象回退图(VML)
                rid = ch.get(q("r:id"))
                shape = ch.getparent()
                w_in = h_in = 0.6
                style = shape.get("style") or ""
                for kv in style.split(";"):
                    if kv.startswith("width:"):
                        w_in = _pt2in(kv[6:])
                    elif kv.startswith("height:"):
                        h_in = _pt2in(kv[7:])
                name = self._export(rid, w_in, h_in)
                if name:
                    parts.append("{img:%s}" % name)
        txt = "".join(parts)
        if va == "subscript" and txt.strip():
            txt = "~%s~" % txt
        elif va == "superscript" and txt.strip():
            txt = "^%s^" % txt
        return txt

    def para_text(self, p):
        out = []
        fld = None      # Word 域状态：{'instr': 累积域代码} / None
        for ch in p.iterchildren():
            tag = etree.QName(ch).localname
            if tag == "oMath":  # OMML 公式：抽纯文本
                out.append("".join(t.text or "" for t in ch.iter(q("m:t"))))
                continue
            runs = [ch] if tag == "r" else (
                ch.findall(q("w:r")) if tag == "hyperlink" else [])
            for r in runs:
                fc = r.find(q("w:fldChar"))
                if fc is not None:
                    t = fc.get(q("w:fldCharType"))
                    if t == "begin":
                        fld = {"instr": ""}
                    elif t == "separate" and fld is not None:
                        # 非 EQ 域（如 HYPERLINK）：丢域代码、正常输出缓存结果
                        if not fld["instr"].strip().lower().startswith("eq"):
                            fld = None
                    elif t == "end":
                        if fld is not None:
                            out.append(_eq_field_text(fld["instr"]))
                            fld = None
                    continue
                it = r.find(q("w:instrText"))
                if it is not None:
                    if fld is not None:
                        fld["instr"] += it.text or ""
                    continue
                if fld is not None:   # EQ 域的缓存结果跳过（以域代码为准）
                    continue
                out.append(self.run_text(r))
        # 合并相邻同类型上下标标记: ~a~~b~ → ~ab~
        s = "".join(out)
        for m in ("~", "^"):
            s = s.replace(m + m, "")
        return s

    def para_style(self, p, styles):
        ppr = p.find(q("w:pPr"))
        if ppr is not None:
            ps = ppr.find(q("w:pStyle"))
            if ps is not None:
                return styles.get(ps.get(q("w:val")), ps.get(q("w:val")))
        return ""

    # ---- document walk --------------------------------------------------
    def extract(self):
        styles = self._style_names()
        with self.z.open("word/document.xml") as f:
            tree = etree.parse(f)
        # mc:AlternateContent 的 Fallback 与 Choice 内容重复（文本框/图形的兼容副本），
        # 不剔除会导致同一段文字提取两遍
        etree.strip_elements(tree, q("mc:Fallback"), with_tail=False)
        body = tree.getroot().find(q("w:body"))
        blocks = []
        for ch in body.iterchildren():
            tag = etree.QName(ch).localname
            if tag == "p":
                txt = self.para_text(ch)
                if txt.strip():
                    blocks.append({"type": "p",
                                   "style": self.para_style(ch, styles),
                                   "text": txt})
            elif tag == "tbl":
                rows = []
                for tr in ch.findall(q("w:tr")):
                    cells = []
                    for tc in tr.findall(q("w:tc")):
                        ptexts = [self.para_text(p) for p in tc.findall(q("w:p"))]
                        cells.append("\n".join(t for t in ptexts if t.strip()))
                    rows.append(cells)
                blocks.append({"type": "table", "rows": rows})
        return blocks

    def _style_names(self):
        try:
            with self.z.open("word/styles.xml") as f:
                tree = etree.parse(f)
        except KeyError:
            return {}
        names = {}
        for st in tree.getroot().findall(q("w:style")):
            sid = st.get(q("w:styleId"))
            nm = st.find(q("w:name"))
            if sid and nm is not None:
                names[sid] = nm.get(q("w:val"))
        return names

    def convert_wmf(self, dpi=400):
        """WMF（矢量公式）→ PDF → 高DPI PNG。
        直接 soffice 转 png 只有 ~96dpi，线上系统反馈锯齿明显（飞书已知问题 2.2）；
        走 PDF 中转后按 400dpi 栅格化，公式图清晰。"""
        if not self.wmf_pending:
            return
        soffice = "/Applications/LibreOffice.app/Contents/MacOS/soffice"
        if not Path(soffice).exists():
            soffice = "soffice"
        try:
            subprocess.run([soffice, "--headless", "--convert-to", "pdf",
                            "--outdir", str(self.assets)]
                           + [str(p) for p in self.wmf_pending],
                           capture_output=True, timeout=120)
        except Exception as e:
            print(f"⚠️ WMF转换失败（保留原wmf）: {e}")
            return
        import fitz
        for p in self.wmf_pending:
            pdf = p.with_suffix(".pdf")
            png = p.with_suffix(".png")
            if not pdf.exists():
                print(f"⚠️ WMF→PDF 失败: {p.name}")
                continue
            doc = fitz.open(str(pdf))
            pix = doc[0].get_pixmap(dpi=dpi)
            pix.save(str(png))
            doc.close()
            pdf.unlink()
            self._autocrop(png)
            old, new = p.name, png.name
            self.images[new] = self.images.pop(old)
            # 更新内联标记需调用方处理：这里记录改名映射
            self.renamed = getattr(self, "renamed", {})
            self.renamed[old] = new
            p.unlink()

    @staticmethod
    def _autocrop(png):
        """LibreOffice 把 WMF 渲染成整页 A4，公式只占一角 → 裁掉白边"""
        try:
            from PIL import Image, ImageChops
            im = Image.open(png).convert("RGB")
            bg = Image.new("RGB", im.size, (255, 255, 255))
            bbox = ImageChops.difference(im, bg).getbbox()
            if bbox:
                pad = 6
                bbox = (max(0, bbox[0] - pad), max(0, bbox[1] - pad),
                        min(im.width, bbox[2] + pad), min(im.height, bbox[3] + pad))
                im.crop(bbox).save(png)
        except Exception as e:
            print(f"⚠️ autocrop 失败 {png.name}: {e}")


def _eq_field_text(instr):
    """Word EQ 域 → 可读文本。目前讲义中只出现分数 eq \\f(分子,分母)。"""
    import re as _re
    s = instr.strip()
    m = _re.match(r'(?is)^eq\s*\\f\s*\((.*),(.*)\)$', s)
    if m:
        num, den = m.group(1).strip(), m.group(2).strip()
        num = num if len(num) <= 2 else f"({num})"
        den = den if len(den) <= 2 else f"({den})"
        return f"{num}/{den}"
    return "" if not s.lower().startswith("eq") else s


def _pt2in(s):
    s = s.strip()
    if s.endswith("pt"):
        return float(s[:-2]) / 72
    if s.endswith("in"):
        return float(s[:-2])
    try:
        return float(s) / 72
    except ValueError:
        return 0.6


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("src")
    ap.add_argument("-o", "--outdir", required=True)
    a = ap.parse_args()
    ex = Extractor(a.src, a.outdir)
    blocks = ex.extract()
    ex.convert_wmf()
    renamed = getattr(ex, "renamed", {})
    if renamed:  # 把文本里的 {img:xxx.wmf} 改成 {img:xxx.png}
        def fix(s):
            for old, new in renamed.items():
                s = s.replace("{img:%s}" % old, "{img:%s}" % new)
            return s
        for b in blocks:
            if b["type"] == "p":
                b["text"] = fix(b["text"])
            else:
                b["rows"] = [[fix(c) for c in row] for row in b["rows"]]
    data = {"blocks": blocks, "images": ex.images}
    out = Path(a.outdir) / "handout.json"
    out.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    n_img = len(ex.images)
    n_p = sum(1 for b in blocks if b["type"] == "p")
    n_t = sum(1 for b in blocks if b["type"] == "table")
    print(f"✅ handout.json → {out}（段落×{n_p} 表格×{n_t} 图片×{n_img}）")


if __name__ == "__main__":
    main()

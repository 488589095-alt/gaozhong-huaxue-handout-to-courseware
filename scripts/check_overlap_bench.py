# -*- coding: utf-8 -*-
"""
check_overlap_bench.py — 标杆风格版课件的版心越界/装饰重叠检测（出稿必过，双0）

依据标杆版式装饰的精确坐标（XML 实测）：
  · 左上角标徽标：x 0.12~2.46, y 0.05~0.76（知识精讲/习题训练/归纳总结/课程预告）
  · 白卡背景：0.28~9.73 × 0.28~7.22，四边花纹在卡图内侧

规则（只查内容页上我们添加的形状；克隆自标杆的原装页跳过）：
  1. 任何形状 top < 0.78  → 撞角标徽标 [BADGE]
  2. left < 0.40 / right > 9.40 / bottom > 7.05 → 撞边框 [BORDER]

用法: python3 check_overlap_bench.py 课件.pptx [--structure slide_structure_bench.json]
"""
import argparse, json, sys
from pathlib import Path
from pptx import Presentation
from pptx.util import Emu

SKIP_KINDS = {"cover", "divider", "getit", "end"}   # 标杆原装页（含其自身装饰）
TOP, LEFT, RIGHT, BOTTOM = 0.78, 0.40, 9.40, 7.05


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("--structure", default=None)
    a = ap.parse_args()

    struct_path = Path(a.structure) if a.structure else \
        Path(a.pptx).with_name("slide_structure_bench.json")
    kinds = {}
    if struct_path.exists():
        for it in json.loads(struct_path.read_text(encoding="utf-8")):
            kinds[it["slide"]] = it["kind"]

    prs = Presentation(a.pptx)
    bad = 0
    for i, s in enumerate(prs.slides, 1):
        if kinds.get(i) in SKIP_KINDS:
            continue
        for sh in s.shapes:
            if sh.left is None:
                continue
            l, t = Emu(sh.left).inches, Emu(sh.top).inches
            r = l + Emu(sh.width).inches
            b = t + Emu(sh.height).inches
            # 行内文本小框（wrap=off）带 0.3 防折行余量，字形右界 ≈ 框右-0.3
            try:
                if sh.has_text_frame and sh.text_frame.word_wrap is False:
                    r -= 0.30
            except Exception:
                pass
            tags = []
            if t < TOP:
                tags.append("BADGE")
            if l < LEFT or r > RIGHT or b > BOTTOM:
                tags.append("BORDER")
            if tags:
                bad += 1
                print(f"  ❌ p{i:02d} [{kinds.get(i,'?')}] '{sh.name}' "
                      f"({l:.2f},{t:.2f})~({r:.2f},{b:.2f}) {'+'.join(tags)}")
    n = len(prs.slides)
    print(f"{'✅' if bad == 0 else '❌'} 越界检测：{bad} 处违规 / {n} 页"
          f"（版心 {LEFT}~{RIGHT} × {TOP}~{BOTTOM}）")
    sys.exit(1 if bad else 0)


if __name__ == "__main__":
    main()

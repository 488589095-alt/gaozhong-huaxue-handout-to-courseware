# -*- coding: utf-8 -*-
"""
gen_content.py — 第6讲「有机总论」页面映射：handout.json 块索引 → content.json

设计原则：内容 100% 来自 handout.json（提取器输出），本脚本只做两件事：
  1. 决定分页（哪些块拼成一页、表格怎么拆）
  2. 决定页面角色（knowledge/example/table/image/divider...）
文本零重打字，杜绝转写错误。AI 创作内容为 0（讲义无答案 → 课件不出答案，同标杆）。
"""
import json, re
from pathlib import Path

H = json.loads(Path("handout.json").read_text(encoding="utf-8"))
B = H["blocks"]

pages = []


def lines_of(idxs):
    """块索引 → 行列表（段落按\\n拆行）"""
    out = []
    for i in idxs:
        b = B[i]
        assert b["type"] == "p", f"block {i} 不是段落"
        out += [ln for ln in b["text"].split("\n") if ln.strip()]
    return out


def kn(title, idxs, lines_extra=None):
    pages.append({"kind": "knowledge", "title": title,
                  "lines": (lines_extra or []) + lines_of(idxs)})


def ex(idxs, tag=None, title="典型例题"):
    """例题页：题干块自动剥离「例N. 讲义PxxN」前缀，提取星级做角标"""
    lns = lines_of(idxs)
    stem = lns[0]
    label = None
    m = re.match(r'^(例\d+)\.\s*讲义P\d+例\d+(⭐+)(.*)$', stem)
    if m:
        label = f"{m.group(1)} {'★' * len(m.group(2))}"
        stem = m.group(3).strip()
    else:
        m2 = re.match(r'^(\d+)\.\s*(.*)$', stem)   # 课前/课后测：1.  题干
        if m2:
            label, stem = tag and f"{tag} 第{m2.group(1)}题" or None, m2.group(2)
    pages.append({"kind": "example", "title": title, "label": label,
                  "lines": [stem] + lns[1:]})


def tb(title, idx, rows=None, col_widths=None, caption=None, header_row=0,
       body_size=14):
    t = B[idx]
    assert t["type"] == "table"
    all_rows = t["rows"]
    header = all_rows[header_row]
    data = all_rows[header_row + 1:] if rows is None else [all_rows[r] for r in rows]
    pages.append({"kind": "table", "title": title, "header": header,
                  "rows": data, "col_widths": col_widths, "body_size": body_size,
                  "caption": caption or []})


# ───────────────────────── 页面序列 ─────────────────────────
pages.append({"kind": "cover"})
pages.append({"kind": "toc"})

# 课前测（讲义 block 2-4）
ex([2, 3, 4], tag="课前测", title="课前测")

# 课程目标（block 6 是一段长文本，按【重点】边界拆行展示）
goal = B[6]["text"]
goal_lines = ["本讲重点"]
for seg in re.findall(r'\d\.\s*[^【]*【[^】]*】', goal):
    goal_lines.append(seg.strip())
goal_lines.append("未来我们会遇到：")
goal_lines.append(re.search(r'\{img:[^}]+\}', goal).group(0))
pages.append({"kind": "knowledge", "title": "课程目标", "lines": goal_lines})

# 考频分析（block 8；纵向合并单元格补全分值）
exam = [r[:] for r in B[8]["rows"]]
for r in exam[1:]:
    if not r[2].strip():
        r[2] = "4~6分"
pages.append({"kind": "table", "title": "考频分析", "header": exam[0],
              "rows": exam[1:], "col_widths": [4.0, 2.2, 2.2], "body_size": 16,
              "caption": []})

# 引入（维勒合成尿素）
kn("学习内容·引入", [9, 10])

# ── Part 1 有机物分类 ──
pages.append({"kind": "divider", "no": "01", "name": "有机物分类"})
kn("一、根据元素种类分类", [12, 13, 14, 15])
ex([16, 17, 18])            # 例1
ex([19, 20, 21, 22, 23])    # 例2
kn("二、根据碳骨架分类", [24, 25, 26, 27])
ex([28, 29, 30])            # 例3
tb("三、根据官能团分类——烃", 34, col_widths=[1.1, 2.9, 1.6, 3.0],
   caption=lines_of([32]), body_size=14)   # block31 与页标题重复，不进 caption
tb("三、根据官能团分类——烃的衍生物（上）", 33, rows=[1, 2, 3, 4, 5],
   col_widths=[1.3, 2.9, 1.4, 3.0], body_size=14)
tb("三、根据官能团分类——烃的衍生物（下）", 33, rows=[6, 7, 8, 9, 10],
   col_widths=[1.3, 2.9, 1.4, 3.0], body_size=14)
kn("官能团判断 Tips", list(range(35, 46)))
ex([46, 47, 48, 49])        # 例4
ex([50, 51, 52])            # 例5
ex([53, 54, 55])            # 例6
ex([56])                    # 例7

# ── Part 2 有机物的表示方法 ──
pages.append({"kind": "divider", "no": "02", "name": "有机物的表示方法"})
tb("一、六式两模型（1）", 59, col_widths=[1.5, 2.4, 4.7],
   caption=lines_of([58]), body_size=13)
tb("一、六式两模型（2）", 60, col_widths=[1.5, 2.4, 4.7], body_size=13)
ex(list(range(61, 69)))     # 例8
ex([69, 70, 71, 72])        # 例9

# ── Part 3 有机物的命名 ──
pages.append({"kind": "divider", "no": "03", "name": "有机物的命名"})
kn("一、烷烃的命名：1、习惯命名法", list(range(74, 82)))
kn("常见基团与碳原子名称", list(range(82, 88)))
kn("一、烷烃的命名：2、系统命名法", list(range(88, 101)))
ex([101, 102, 103, 104])    # 例10
ex([105, 106, 107, 108, 109])  # 例11（含Tips）
ex([110, 111, 112])         # 例12
ex([113, 114, 115])         # 例13
ex([116, 117, 118])         # 例14
ex(list(range(119, 124)))   # 例15
kn("二、简单有机物命名：1、烯烃炔烃的命名", list(range(124, 132)))
kn("2、苯及苯的同系物的命名", list(range(132, 139)))
kn("3、烃的含氧衍生物的命名", list(range(139, 149)))
tb("（4）苯的衍生物的命名①", 151, rows=[1, 2, 3],
   col_widths=[2.2, 2.2, 2.2, 2.2], caption=lines_of([149, 150]), body_size=14)
tb("（4）苯的衍生物的命名①（续）", 151, rows=[4, 5, 6],
   col_widths=[2.2, 2.2, 2.2, 2.2], body_size=14)
tb("（4）苯的衍生物的命名②", 153, col_widths=[3.6, 3.6],
   caption=lines_of([152]), body_size=14)
ex([154, 155, 156])         # 例16
ex([157, 158, 159])         # 例17
ex([160, 161, 162, 163])    # 例18
ex([164, 165, 166])         # 例19

# 思维导图 + 课后测 + 结束
pages.append({"kind": "image", "title": "思维导图", "image": "img094.png"})
pages.append({"kind": "divider", "no": "04", "name": "课后测"})
ex([170, 171, 172, 173, 174], tag="课后测", title="课后测")
ex([175, 176, 177, 178, 179], tag="课后测", title="课后测")
ex([180, 181, 182, 183], tag="课后测", title="课后测")
pages.append({"kind": "end"})

content = {
    "meta": {"lecture_no": "第06讲", "title": "有机总论", "grade": "高二",
             "teacher": "主讲老师：高途途"},
    "assets_dir": "assets",
    "images": H["images"],
    "toc": ["有机物分类", "有机物的表示方法", "有机物的命名"],
    "pages": pages,
}
Path("content.json").write_text(json.dumps(content, ensure_ascii=False, indent=1),
                                encoding="utf-8")
kinds = {}
for p in pages:
    kinds[p["kind"]] = kinds.get(p["kind"], 0) + 1
print(f"✅ content.json：{len(pages)} 页规格 {kinds}")

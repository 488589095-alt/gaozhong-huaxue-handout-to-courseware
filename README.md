# gaozhong-huaxue-handout-to-courseware

高中化学「讲义 docx → 课件 PPT」生成 skill（Claude Code Skill）。

输入讲义 docx + PPT 模板，输出整套可编辑课件 pptx。针对化学学科三大特殊性：

1. **结构简式/电子式/球棍模型** = 讲义行内图片 + OLE 公式对象 → 富提取器导出 + 行内图文混排引擎
2. **化学式上下标**（CH₄、NH₄⁺）→ `~sub~` / `^sup^` 标记全链路保格式，PowerPoint 标准 baseline 渲染
3. **表格内嵌结构式** → 原生 PPT 表格 + 单元格 overlay 嵌图（拒绝整表截图）

## 流程

```
① 提取   scripts/extract_handout.py 讲义.docx -o <case目录>
         → handout.json（标记文本）+ assets/（行内图，WMF→400dpi PNG）
② 映射   写 gen_content.py：块索引 → content.json 页面序列（文本零重打字）
         参考 references/gen_content_example_第6讲.py
③ 渲染   scripts/build_pptx.py      —— 高途模板版
         scripts/build_pptx_bench.py —— 参考PPT（标杆老师）风格版
④ 自检   完整性双0 + references/online-system-issues.md 出稿前检查表 + 视觉扫
```

## 目录

| 文件 | 说明 |
|---|---|
| `SKILL.md` | skill 主文档：流程、结构语法、踩坑速查 |
| `scripts/extract_handout.py` | 化学富提取器（上下标/行内图/EQ域/WMF高清转换） |
| `scripts/build_pptx.py` | 高途模板版生成引擎（富文本排版+表格嵌图+自动分页） |
| `scripts/build_pptx_bench.py` | 标杆风格版生成引擎（克隆老师真实课件版式） |
| `references/template_map.md` | 高二高三化学.pptx 模板页映射 |
| `references/content_schema.md` | content.json 页面规格与标记语法 |
| `references/online-system-issues.md` | 线上系统已知问题对照表（甲方清单→对策→检查项） |

已验证讲次：第6讲 有机总论（55页）、第7讲 烷烃（45页 + 标杆风 47页）。

## 依赖

Python 3.9+：`python-pptx`、`lxml`、`Pillow`、`PyMuPDF`；LibreOffice（WMF 转换/预览）。

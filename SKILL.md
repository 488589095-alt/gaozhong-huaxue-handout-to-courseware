---
name: gaozhong-huaxue-handout-to-courseware
description: 高中化学「讲义 docx → 课件 PPT」生成 skill（基于高二高三化学.pptx 模板，第6讲有机总论 case 跑通）。化学讲义的结构简式/电子式/球棍模型以行内图片+OLE公式对象存在、化学式大量上下标——本 skill 用富提取器（图片导出+上下标标记）+ 富文本排版引擎（行内图文混排、表格嵌图）解决。当用户提到"化学讲义转课件"、"高中化学出课件/做PPT"、"有机/无机讲义转PPT"、"第N讲化学课件"时使用。注意与 handout-to-courseware（小学数学）、yuwen-handout-to-courseware（语文）、gaozhong-yingyu-handout-to-courseware（英语）区分：高中化学用这个。
---

# 高中化学 讲义 → 课件 PPT

核心定位：**讲义是唯一内容源，高二高三化学.pptx 模板是舞台，标杆课件只做结构参照（不克隆）**。
化学版三大特殊性（其他学科 skill 没有）：
1. 结构简式/电子式/球棍模型 = 讲义行内图片 + OLE 公式对象（第6讲 104 张图）
2. 化学式大量上下标（CH~3~、NH~4~^+^，第6讲 81 处）
3. 官能团表/六式两模型表的**单元格内嵌结构式图片**

## 输入三件套（路径约定）

| 输入 | 位置 | 用途 |
|---|---|---|
| 讲义 docx | `~/Documents/git/product-design-space/北京高中化学/讲义/` | 内容唯一来源 |
| 模板 `高二高三化学.pptx` | 同目录 `模版PPT/`（高一用 高一化学.pptx，**需重测 T 映射**） | 版式克隆源（21 样本页） |
| 标杆课件（参考PPT/） | 同目录 `参考PPT/` | 内容结构参照：知识黑字/例题蓝字/答案不出现 |

## 四步流程

```
① 提取   python3 {SKILL_DIR}/scripts/extract_handout.py 讲义.docx -o <case目录>
         → handout.json（段落+表格+标记文本）+ assets/（全部行内图，WMF自动转PNG裁白边）
② 映射   写 gen_content.py：handout.json 块索引 → content.json 页面序列
         （AI 只决定分页和角色，文本零重打字；参考 references/gen_content_example_第6讲.py）
③ 渲染   python3 {SKILL_DIR}/scripts/build_pptx.py --content content.json \
            --template 高二高三化学.pptx -o 第N讲_课件.pptx
         （可选）标杆风格版：build_pptx_bench.py --bench "参考PPT/第N讲 ××.pptx"
            克隆源=老师真实课件，结构重排为标杆语法（课前测→封面→Part→getit→…→SEE YOU），
            脚本内 BT 克隆页映射按第7讲标定，换讲次标杆需重测
④ 自检   完整性（逐pic读blob双0）+ LibreOffice 转PDF缩略网格逐页视觉扫
         + 标杆风版必跑 scripts/check_overlap_bench.py（版心越界/撞徽标检测，必须 0 违规）
         + 逐条核对 references/online-system-issues.md 的"出稿前检查"列
         注意：LibreOffice 预览只看排版/出框；字体最终效果以 WPS 人工打开为准
         （WPS Mac 12.x 实测无 AppleScript 字典、无 headless CLI，无法自动化；
          若装了 PowerPoint 可切 ppt-script-fix 的截图链路）
```

## 标记约定（extract → content → build 全链路共用）

| 标记 | 含义 | 渲染 |
|---|---|---|
| `~text~` | 下标 | run baseline=-22000，字号×0.66 |
| `^text^` | 上标 | run baseline=30000，字号×0.66 |
| `{img:imgNNN.ext}` | 行内图片 | 与文字同行流排、垂直居中；尺寸取 handout.json images 表 |
| `\t` | 双栏选项分隔 | 两栏各≤半宽时双栏，否则逐项成行 |

## 课件结构语法（第6讲定稿）

```
封面(T1) → 目录(T2,N≤4个Part) → 课前测(例题页) → 课程目标 → 考频分析(表格)
→ 引入 → [Part分隔(T5) → 知识页/例题页/表格页 交替]×N
→ 思维导图(整图页) → 课后测分隔 → 课后测题 → 结束页(T18)
```

- **知识页**：黑字 18 号，一级标题（一、）加粗+1号，超高自动分页加"（续）"
- **例题页**：蓝字 0000FA 加粗（对标杆），黄底角标"例N ★★★"，自动缩号 20→14
- **讲义无答案 → 课件不出答案**（标杆同此；老师现场讲）。若要 AI 补答案，
  必须额外出 answer key 审核文档，不得直接进课件（见 memory：AI 内容必须配独立审核文档）
- 字体：中文微软雅黑 / 西文 Times New Roman（化学式惯例，对标杆）

## 模板页映射（高二高三化学.pptx）

`T = dict(cover=1, toc=2, divider=5, frame=7, end=18)`，
T7 内容框克隆后必删 Text 0/1 + Image 1..14（数学示例残留），详见 `references/template_map.md`。

## 线上系统已知问题防重演（甲方清单，必须遵守）

来源与逐条对照表 → `references/online-system-issues.md`。核心设计决策：
- **表格永远原生 graphicFrame**，禁止整表截图（线上系统把表格转图片不可编辑是高频投诉）
- **上下标用 PowerPoint 默认 baseline**（-25000/+30000），非标准值过转换器会错位
- **OLE/WMF 公式 400dpi 栅格化**（PDF 中转），低清锯齿是甲方原话投诉
- **不依赖公式编辑器**（\xrightarrow、\xlongequal 线上不支持），方程式保持图片形态
- **不嵌入受限字体**，正文只用微软雅黑/Times New Roman

## 踩坑速查（第6讲真实翻过的车）

| 现象 | 根因 | 修法 |
|---|---|---|
| 段落文本重复一遍 | docx mc:AlternateContent 的 Choice+Fallback 都被遍历 | 提取前 strip mc:Fallback（脚本已内置） |
| 分数公式丢失（"Ω＝＝0"） | Word EQ 域（eq \f(a,b)）不在 w:t 里 | 提取器解析域代码转 "(a)/(b)"（第7讲修，已内置） |
| 标签-值表（如甲烷结构表）首行是合并大标题 | 表首行单格，与表头语义不符 | content 页传 header:null + bold_cols 标签列加粗 |
| 标杆风版文本与花纹边框重叠 | 标杆版式四边有≈0.4~0.55in装饰边框，文本框坐标≠实际起笔位 | 版心实测收缩（bench BX/BY）；选项竖排；图首行悬挂缩进 |
| WMF公式显示成小横杠/锯齿 | LibreOffice 把 WMF 渲成整页 A4 且仅 96dpi | PDF 中转 400dpi 栅格化 + autocrop（脚本已内置） |
| 行内"A．"折成两行 | 行内小文本框宽度估算偏紧，LibreOffice 硬折行 | chunk 框宽 +0.3in（不可见框，加宽无副作用） |
| 分隔页长标题换行 | 模板 Text 0 框宽仅 4.39in | 字号按 4.3in 框宽反算 |
| 克隆页图片全裂 | deepcopy 后 r:embed 指向源页 rId | clone_slide 关系重映射（同语文版，已内置） |
| WPS 打开弹"只读嵌入式字体"警告 | 模板嵌入了受限授权的 Alibaba PuHuiTi（WPS 拒载，白占5MB） | 保存前 strip_embedded_fonts()（脚本已内置） |
| 考频表分值列空白 | docx 纵向合并单元格提取为空串 | 映射层补全（gen_content 里显式覆盖） |

## 与其他 skill 的关系

- `yuwen-handout-to-courseware`：语文版（纯文本诗歌题，题→答双页）。化学不出答案页。
- `gaozhong-yingyu-handout-to-courseware`：英语版（设计token重绘，不克隆模板内容框）。
- `ppt-new-template`：换新模板（如高一化学.pptx）先用它注册版式，再更新本 skill 的 T 映射。
- `ppt-script-fix`：渲染疑难杂症的测试修复循环（需 PowerPoint）。

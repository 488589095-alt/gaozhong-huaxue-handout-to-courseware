# content.json 页面规格（化学版）

由案例目录下的 gen_content.py 从 handout.json 生成（块索引映射，文本零重打字）。
完整可跑示例：`references/gen_content_example_第6讲.py`。

```jsonc
{
  "meta": {"lecture_no": "第06讲", "title": "有机总论",
           "grade": "高二", "teacher": "主讲老师：××"},
  "assets_dir": "assets",            // 相对 content.json 所在目录
  "images": { "img001.png": {"w": 2.65, "h": 1.15, "src": "image1.png"} },
                                     // 直接复制 handout.json 的 images 表（英寸）
  "toc": ["有机物分类", "有机物的表示方法", "有机物的命名"],   // ≤4 项（模板槽位）
  "pages": [ /* 按序渲染 */ ]
}
```

## pages[] 八种角色

| kind | 字段 | 渲染 |
|---|---|---|
| `cover` | — | T1 封面，文字来自 meta |
| `toc` | — | T2 目录，项来自顶层 toc |
| `divider` | no("01"), name | T5 Part 分隔页 |
| `knowledge` | title, lines[] | T7 框 + 黑字 18 号；超高自动分页"（续）" |
| `example` | title, label("例1 ★★★"), lines[] | T7 框 + 黄角标 + 蓝字，自动缩号 20→14 |
| `table` | title, header[], rows[][], col_widths[], body_size, caption[]；可选 header:null（无表头标签-值表）+ bold_cols:[0,2]（标签列加粗） | T7 框 + 原生表格，格内 `{img:}` overlay |
| `image` | title, image("imgNNN.png") | T7 框 + 整图居中（思维导图等） |
| `end` | — | T18 结束页原样 |

## lines / 单元格文本的标记语法

来自 extract_handout.py，全链路一致：
- `~3~` 下标、`^+^` 上标、`{img:img034.jpeg}` 行内图、`\t` 双栏选项、`\n` 单元格内换行
- 行样式自动判定：`一、` 加粗+1号；`1、`/`（1）`/`Tips`/`【典例】` 加粗；
  example 页全蓝粗（页内 Tips 黑粗）；整行只有图片 → 居中

## 映射层职责（gen_content.py 该做/不该做）

该做：
- 决定分页：哪些块拼一页；大表拆页（>5 数据行或含高图的表）
- 例题题干剥离讲义内部引用「例N. 讲义PxxN⭐⭐⭐」→ 角标 label，保留【年份•来源】
- 补全 docx 纵向合并单元格丢失的值（如考频表分值列）
- 课前测/课后测打 tag（"课后测 第N题"）

不该做：
- 改写/新增任何教学文本（讲义无答案 → 不出答案页；AI 补内容必须走 answer key 审核流）
- 硬编码讲义正文（一律 lines_of(块索引) 引用，保证可审计、防转写错误）

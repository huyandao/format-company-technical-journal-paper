# 如何编写稿件角色映射 `mapping.json`

排版脚本通过索引找到每一段、每一张表。先对当前稿件运行 `inspect_manuscript.py` 生成 `inventory.json`，再对照原稿和预览图确认各段的用途。每份稿件单独保存一份 UTF-8 编码的 JSON 映射。请勿直接套用其他文章的索引。

## 1. 读懂索引

索引从 **0** 开始，各类对象分别计数。

| 在清单中查找 | 填入映射的位置 | 定位方法 |
|---|---|---|
| `paragraphs[].index` | `paragraph_roles`、`body_start`、`figures[].paragraph` | 对应 `Document.paragraphs`。空段、仅含图的段也计数。表格及单元格内段落不占用这一编号 |
| `tables[].index` | `tables[].table`、`author_info_tables` | 对应 `Document.tables` 中的顶层原生表格。用行列数、`sample` 和原稿核对 |
| `inline_shapes[].index` | 不直接填入映射 | 仅用于查看嵌入式对象及尺寸。用 `paragraphs[].drawings` 找到放图的段落 |
| `sections`、`paragraphs[].section_breaks` | 不直接填入映射 | 用来辨认已有分节和栏数，核对转栏位置 |

`candidates` 只提示可能的角色。比如 `heading_numbered` 需按层级改填 `heading_1`、`heading_2` 或 `heading_3`，直接用作角色名会报错。识别时结合内容、编号和上下文，避免把“图1显示……”这样的正文误作图题。

## 2. 对照示例

以下内容对应 [示例生成器](../examples/make_demo.py) 的稿件。为展示所有可用角色，额外列出了值为空数组的角色。索引 12 对应表题，紧跟它的首张表索引为 0，下一段标题索引仍是 13。

```json
{
  "paragraph_roles": {
    "title_zh": [0],
    "authors_zh": [1],
    "affiliations_zh": [2],
    "abstract_zh": [3],
    "keywords_zh": [4],
    "title_en": [5],
    "authors_en": [6],
    "affiliations_en": [7],
    "abstract_en": [8],
    "keywords_en": [9],
    "heading_1": [10, 13, 17],
    "heading_2": [],
    "heading_3": [],
    "body": [11, 14, 15, 16, 18, 19, 20],
    "numbered_point": [],
    "lettered_point": [],
    "figure_caption": [],
    "table_caption": [12],
    "equation": [],
    "references_heading": [21],
    "reference_entry": [22]
  },
  "body_start": 10,
  "figures": [],
  "tables": [
    {"table": 0, "layout": "half", "number": 1, "three_line": true}
  ],
  "author_info_tables": [],
  "model_names": []
}
```

另一篇稿件若在索引 25 的段落插入图 1，索引 26 的段落写图题 `图1 试验流程`，则根字段 `figures` 填 `[{"paragraph": 25, "layout": "half", "number": 1}]`，`paragraph_roles.figure_caption` 填 `[26]`。图所在段和图题分别登记。

## 3. 填写字段

### 段落与正文起点

- **`paragraph_roles`** 的每个值都是按文档顺序排列的非负整数数组，即便只有一个段落也要写作 `[0]`。同一索引只填一次，不能重复归类。未知角色名会报错。
- 按顺序核对中文题名、作者、单位、摘要、关键词（`_zh`）及其后的英文部分（`_en`）。标签和内容同段时，只填摘要或关键词角色，脚本按段首标签分开设置格式。建议核对 `摘要：`、`关键词：`、`Abstract:`、`Key words:` 的写法，变体可能只被识别为候选而未能分开设字形。
- **`body_start`** 必填，值为首个双栏正文段的索引，通常对应 `0 前言` 或第一处实际正文标题。同时把该段归入对应的标题角色。索引必须小于 `paragraph_count`，且前面至少有一个顶层段落，用于承载分节信息。
- **`body`** 可省略。从 `body_start` 起，所有未标角色且含非空文本的段落默认按正文处理，带有分节符的文字段也可能被处理。建议显式列出正文段，以便审计字号。常规正文外的标题、列项、题注、公式分别归类，`1)` 用 `numbered_point`，`a)` 用 `lettered_point`。
- **`references_heading`** 对应“参考文献”标题，**`reference_entry`** 覆盖每一条文献，止于最后一条。待作者确认页、附录、致谢等无专门角色的内容，单列处理计划，必要时排版后单独恢复格式。标题、正文起点或文献边界有歧义时先确认。

### 图表和作者信息

| 字段 | 用途和边界 |
|---|---|
| `figures[].paragraph` | 放图的顶层段落。脚本按段处理其中的嵌入式或浮动绘图，浮动位置、同段多图的总宽度要人工复核 |
| `tables[].table` | 普通数据表的索引。逐表核对表题，不把图片当成原生表格。发现截图表时标明不可编辑 |
| 图表的 `layout` | 仅用 `half`（默认，77 mm）或 `full`（160 mm）。图超宽时等比缩小，表格按目标宽度重设列宽。通栏图表前后需要另行连续分节 |
| 图表的 `number` | 供人工核对的图号或表号。脚本不据此改写题注，审计按题注角色数组的顺序读取可见文字中的编号 |
| `tables[].three_line` | JSON 布尔值，默认 `true`，按首行为表头设置三线表。`false` 会关闭表级边框，原有单元格边框仍需检查 |
| `author_info_tables` | 仅填写作者简介或联系方式表的索引，如 `[1]`。不要同时列入 `tables`，否则会先被按普通表格重设宽度和边框 |

### 车型名称

`model_names` 只填已获授权的完整非空字符串，未授权时保留 `[]`。脚本做区分大小写的字面替换，将匹配项写为 `某车型`。逐一检查跨文字片段的名称、图内文字及文档属性等遗漏位置，详见[保密检查](qa-checklist.md#三保密检查)。真实映射和清单可能含有原文、作者信息与路径，请留在本地。

## 4. 排版前最后核对

检查所有段落、图表及作者表索引的范围、唯一性和顺序。脚本只校验其中一部分。增删段落、插入空行、移动图表或更换原稿后，重新生成清单并校准映射。若排版后又调整了文档结构，审计时使用与成稿相符的映射。

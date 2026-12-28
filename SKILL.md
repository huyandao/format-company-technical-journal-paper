---
name: format-company-technical-journal-paper
description: 按公司《技术学报》投稿要求排版或核对已有的中文、中英双语 Word 论文（DOCX）。适用于中英文题名与摘要、单栏转双栏、标题分级、三线表、图表题注、公式、参考文献、车型名称复核及逐页检查。只处理现有稿件的版式。若要将博士后报告改写为论文，先完成报告转论文的写作任务。
---

# 公司《技术学报》论文排版

保留原稿，另存一份可编辑的 DOCX。保留研究结论、数据、单位、图意和文献。未经单独要求，不改写、缩写、翻译或补写内容。

## 1. 核对环境和排版依据

- 先读配套 `documents` 的完整说明，按其要求处理 DOCX、运行时、编辑标记、逐页渲染和交付。版式以作者提供的明确投稿规范为准，结合[学报排版规范](references/format-spec.md)核对，不套用通用模板。新旧要求冲突时列明差异。
- 从本项目根目录使用配置好的 Python 运行下列检查。处理正式稿件前，先解决影响排版或渲染的问题。

```sh
python scripts/check_environment.py
python scripts/check_environment.py --require-render
```

使用 Python 3.10 或更高版本。当前解释器不兼容或缺包时，优先检查已有的兼容运行环境。需要安装时说明缺项并征得授权，在项目外的独立虚拟环境中使用 `requirements.txt` 或 `requirements-render.txt`。不修改系统 Python。渲染工具 `soffice` 和 `pdftoppm` 需由配套运行时或系统提供。安装后重新检查。

## 2. 读稿并建立映射

复制原稿到独立工作目录。下文 `SOURCE.docx` 代表副本，`OUTPUT.docx` 使用另一个新路径。报告、清单和映射可能含有原文或真实标识，只留在受控工作目录。

```sh
python scripts/inspect_manuscript.py SOURCE.docx --out inventory.json
```

1. 对照清单、原稿及原稿预览，核查中英文题名、作者、单位、摘要和关键词。标明缺项，使用明确的占位符或待确认清单，不编造作者、单位、基金、数值或文献。
2. 依照[角色映射说明](references/mapping-schema.md)生成当前稿件的 `mapping.json`。按上下文确认标题层级、正文起点、正文列项、公式、图表、题注、文献与作者表。候选项只供定位。题名、正文起点或文献范围确有歧义时先向作者核实。
3. 段落和表格各自从 0 编号。确保 `body_start` 前有一段前置信息。每个段落最多一个角色，图所在段和图题分别登记。把需要审计的普通段落显式标为 `body`。复核索引覆盖范围、原有分节及跨栏对象。
4. 未获授权时保持 `model_names` 为空数组。只列出获准替换为“某车型”的完整非空名称。先定位书签、域、上下标、复杂公式、超链接及混合图文，尤其注意摘要、关键词和文献中的行内对象，避免段落重建造成丢失。

## 3. 排版并处理例外

在首次编辑前，按配套文档工具约定执行一次编辑标记，操作为 `edit`，预计输出 1 份 `docx`。再运行：

```sh
python scripts/format_manuscript.py SOURCE.docx OUTPUT.docx --mapping mapping.json
```

- 对照原稿检查单栏前置内容和双栏正文。原稿有多节时，逐节确认正文、附录和通栏对象的起始位置。
- `full` 仅决定宽度。需要通栏时用连续单栏节容纳整幅图或整张表及其题注，结束后恢复双栏。保持表格可编辑，图形在灰度下用线型、标记或文字区分。
- 使用 `python-docx` 或针对性的 OOXML 编辑处理公式编号右对齐、作者表列宽、浮动图、域、交叉引用及复杂题注。无作者表示例时保留原比例或请作者补充。
- 若改动了段落或表格顺序，按成稿重新生成清单，更新用于审计的索引。比较新旧稿件中的正文、符号、上下标、图表及引用，确认只发生预期变化。

## 4. 审计与逐页验收

按[交付检查清单](references/qa-checklist.md)运行审计，查看 `findings` 里的对象和位置。逐项修复 `error`。核实每个 `warning`，能修正的先修正，剩余项列给作者确认。

```sh
python scripts/audit_manuscript.py OUTPUT.docx --mapping mapping.json --out audit.json
```

复核图片中文字、表格、标题、页眉页脚、替代文字、文档属性、文件名等位置的保密信息。自动检查仅覆盖部分内容，不能据此判定整篇已脱敏。

用配套运行时生成逐页预览。以下为 macOS / Linux 示例，将渲染脚本路径替换为配套工具的实际路径。字体配置只用于预览，不改写 Word 声明的字体，也不随稿交付。

```sh
python scripts/make_fontconfig.py --output qa-fonts.conf --cache-dir fontconfig-cache
FONTCONFIG_FILE="$PWD/qa-fonts.conf" python /path/to/documents/render_docx.py OUTPUT.docx --output_dir rendered
```

以 100% 缩放查看每一张 `page-<N>.png`。检查缺字、截断、重叠、空白、孤行、图表越栏和灰度辨识度。每次修正后重新审计、渲染并检查全部页面。LibreOffice 不可用时按配套工具的降级方式处理，标明未完成的视觉检查。其他渲染故障先排除。

## 5. 交付

默认只交付最终 DOCX，并简述仍待确认的事项及位置。如作者指定，再附清单、映射、审计结果、预览或修改说明。存在阻断问题、规范缺失或未完成的检查时，明确当前稿件状态，不宣称已经通过投稿验收。

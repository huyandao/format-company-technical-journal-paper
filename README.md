# 《技术学报》论文排版助手

把已有的中文或中英双语 Word 论文，按公司《技术学报》的投稿要求排成一份新的 `.docx`。保留原稿、研究结论和试验数据。适合初次投稿前统一格式，也适合修改稿件后重新检查版面。

例如一篇稿件的中英文摘要应为单栏，正文从“0 前言”开始双栏。先由 Codex 结合原稿确定哪一段是前言，再由 Python 脚本在该段前分节。作者可以回到 Word 继续编辑文字、表格和题注。

## 能处理哪些工作

| 环节 | 工具完成的工作 | 需要人或 Codex 结合原稿确认的内容 |
|---|---|---|
| 读稿 | 列出段落、表格、图片尺寸、分节及候选标题和题注 | 题名、作者、单位、正文起点和各级标题的实际含义 |
| 版式 | 设置 A4 页面、页边距、字体字号、段距和单双栏 | 原稿已有多节、横向页面、附录时的阅读顺序 |
| 图表和公式 | 限制图片宽度，调整原生表格列宽和三线表边框，设置题注和公式段格式 | 通栏图表、合并单元格、浮动图位置、公式编号右对齐和灰度可读性 |
| 文献与校对 | 处理普通文献编号后的空格和悬挂缩进，检查题注序号、字号、尺寸等 | 参考文献来源、交叉引用、图内文字、缺失信息和每页的视觉效果 |
| 保密检查 | 按授权清单替换可识别的车型名称，检查顶层段落中的残留 | 跨文字片段、图像、页眉页脚、文档属性和文件名仍需单独复核 |

## 在 Codex 中使用

打开本仓库所在的项目，把稿件放在仓库外的工作目录，或使用下方约定的本地 `work/` 目录。只在获准处理该稿件的环境中操作。可直接给 Codex 这段指令：

> 请阅读本项目的 SKILL.md，按《技术学报》要求排版我提供的 Word 原稿。保留原文件，正文从“0 前言”起双栏，表格保持可编辑。先核对中英文信息、标题层级、图表和文献范围，遇到不确定的地方列给我确认。请勿改写研究内容或自行替换车型名称。排版后检查格式并逐页查看，另存一份排版稿，说明仍需我处理的问题。

如果已安装本项目，也可以用 `$format-company-technical-journal-paper` 指定它。完整流程还要使用配套的文档编辑和渲染工具。运行下方 Python 命令即可体验结构处理，无需准备自己的论文。

## 用虚构稿件跑一遍

以下命令从仓库根目录执行，使用 Python 3.10 或以上版本。先在独立虚拟环境中安装基础依赖。已具备兼容环境时，直接从环境检查开始。

| 操作 | Windows PowerShell | macOS / Linux |
|---|---|---|
| 建立环境 | `py -3 -m venv ../journal-venv` | `python3 -m venv ../journal-venv` |
| 激活环境 | `..\journal-venv\Scripts\Activate.ps1` | `source ../journal-venv/bin/activate` |

```sh
python -m pip install -r requirements.txt
python scripts/check_environment.py
python examples/make_demo.py demo
python scripts/inspect_manuscript.py demo/source.docx --out demo/inventory.json
python scripts/format_manuscript.py demo/source.docx demo/formatted.docx --mapping demo/mapping.json
python scripts/audit_manuscript.py demo/formatted.docx --mapping demo/mapping.json --out demo/audit.json
```

打开 `demo/formatted.docx`，查看《恒功率负载耗电量计算示例》的单栏摘要、双栏正文、三线表和参考文献。示例包含占位作者及文献，仅用于试排。生成器只接受新目录或空目录，重复试验请换目录。

| 文件 | 用途 |
|---|---|
| `source.docx` | 示例原稿，供前后对比 |
| `inventory.json` | 原稿结构清单，包含原文、段落序号、表格样本和候选角色 |
| `mapping.json` | 示例专用的角色映射。第 10 号段为正文起点，第 12 号段为表题，对应第 0 号表 |
| `formatted.docx` | 可编辑的排版结果 |
| `audit.json` | `summary` 汇总错误和警告，`findings` 列出具体原因和位置 |

## 换成自己的稿件

1. 在本地工作目录备份原稿。对原稿运行上面的 `inspect_manuscript.py`，将清单和新稿保存在不同文件中。
2. 结合原稿和 [角色映射说明](references/mapping-schema.md) 创建专用的 `mapping.json`。结构清单只提供候选项。示例映射不能套用到另一篇文章。增删段落、移动图表后，请更新清单和映射。
3. 按上述命令运行排版和审计，替换成实际路径。**输入和输出必须使用不同文件名**。优先处理 `error`，再逐项复核 `warning`。审计退出码 0 仍可能有警告。
4. 对照 [版式规范](references/format-spec.md) 和 [校对清单](references/qa-checklist.md) 逐页核对。检查书签、域、上下标、公式、超链接和插图是否保留，修正后重新审计并查看全部页面。

**示例判断**　若显示 `caption-sequence`，先核对映射中的题注顺序，再核对原文有无漏号。若图表选择了 `full`，脚本只按 160 mm 处理宽度，需要另外设置连续单栏节并恢复双栏。仅凭审计没有报错，无法判断页面有无遮挡或孤行。

### 页面预览

在 Codex 中按 [执行流程](SKILL.md) 调用配套工具的 `render_docx.py`。它不随本仓库分发。独立运行时可在 Word 中逐页检查，或使用下列命令在本地生成校样。后两条命令需要系统能找到 LibreOffice 和 Poppler。

```sh
python -m pip install -r requirements-render.txt
python scripts/check_environment.py --require-render
soffice --headless --convert-to pdf --outdir demo demo/formatted.docx
pdftoppm -png -r 144 demo/formatted.pdf demo/page
```

若中文显示为方框，确认渲染环境有可用的中文字体。预览时的替代字体可能影响换行，定稿前请在目标 Word 环境核对。无法渲染时应注明哪些检查尚未完成。

## 维护与验证

| 修改内容 | 先看这里 |
|---|---|
| 投稿要求与角色名称 | [版式规范](references/format-spec.md)、[映射示例](references/mapping-schema.md) |
| 结构识别和候选项 | [inspect_manuscript.py](scripts/inspect_manuscript.py) |
| 角色对应的段落及文字样式 | [format_manuscript.py](scripts/format_manuscript.py) |
| 分节、网格、表格边框、图片尺寸等 Word 底层设置 | [journal_common.py](scripts/journal_common.py) |
| 检查项目和容差 | [audit_manuscript.py](scripts/audit_manuscript.py) |
| Python 环境和渲染字体 | [check_environment.py](scripts/check_environment.py)、[make_fontconfig.py](scripts/make_fontconfig.py) |

修改规范时，同步核对排版代码与审计预期。运行 `python -m unittest discover -s tests -v`，测试会在临时目录创建示例、比对原稿、检查版式，并故意改错题名字号验证审计能否发现问题。自动化测试不覆盖最终 Word 版面。

**请保护稿件。** 公开仓库只存放工具和虚构示例。真实论文、图片、作者资料、车型清单、映射、审计报告及预览页都应留在受控目录。提交前检查文件清单，尤其注意 JSON 中的原文、路径和元数据。

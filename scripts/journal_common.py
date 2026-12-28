#!/usr/bin/env python3
"""Shared helpers for the company Technical Journal DOCX skill."""

from __future__ import annotations

import json
import re
from copy import deepcopy
from pathlib import Path
from typing import Any, Iterable

from docx.enum.section import WD_SECTION_START
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt


FONT_SONG = "宋体"
FONT_HEI = "黑体"
FONT_KAI = "楷体"
FONT_LATIN = "Times New Roman"
# 图片尺寸使用 EMU，页面、栏距和表宽使用 twip（1/20 磅）。两者不能混用。
EMU_PER_MM = 36000
TWIPS_PER_MM = 56.6929133858


ROLE_NAMES = {
    "title_zh",
    "authors_zh",
    "affiliations_zh",
    "abstract_zh",
    "keywords_zh",
    "title_en",
    "authors_en",
    "affiliations_en",
    "abstract_en",
    "keywords_en",
    "heading_1",
    "heading_2",
    "heading_3",
    "body",
    "figure_caption",
    "table_caption",
    "equation",
    "references_heading",
    "reference_entry",
    "numbered_point",
    "lettered_point",
}


def load_mapping(path: str | Path) -> dict[str, Any]:
    # 这里只检查映射结构。索引范围要结合本次打开的稿件判断。
    data = json.loads(Path(path).read_text(encoding="utf-8"))
    roles = data.setdefault("paragraph_roles", {})
    unknown = set(roles) - ROLE_NAMES
    if unknown:
        raise ValueError(f"Unknown paragraph roles: {sorted(unknown)}")
    if "body_start" not in data:
        raise ValueError("mapping.json must contain body_start")
    for role, indices in roles.items():
        if not isinstance(indices, list) or not all(isinstance(i, int) for i in indices):
            raise ValueError(f"paragraph_roles.{role} must be an array of integers")
    return data


def paragraph_indices_by_role(mapping: dict[str, Any]) -> dict[int, str]:
    # 从“角色 → 多个段落”反查每段的唯一角色，避免重复映射时后者覆盖前者。
    result: dict[int, str] = {}
    for role, indices in mapping.get("paragraph_roles", {}).items():
        for index in indices:
            if index in result:
                raise ValueError(f"Paragraph {index} has two roles: {result[index]} and {role}")
            result[index] = role
    return result


def set_run_font(run, size: float, east_asia: str, *, latin: str = FONT_LATIN,
                 bold: bool | None = None, italic: bool | None = None) -> None:
    # 中英文可以同处一个 run（文字片段）。Word 会按字符类别选用不同字体。
    # 单独设置 font.name 无法指定汉字所用的 w:eastAsia。
    run.font.name = latin
    rpr = run._element.get_or_add_rPr()
    fonts = rpr.get_or_add_rFonts()
    fonts.set(qn("w:ascii"), latin)
    fonts.set(qn("w:hAnsi"), latin)
    fonts.set(qn("w:eastAsia"), east_asia)
    fonts.set(qn("w:cs"), latin)
    run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic


def style_all_runs(paragraph, size: float, east_asia: str, *, latin: str = FONT_LATIN,
                   bold: bool | None = None, italic: bool | None = None) -> None:
    if not paragraph.runs and paragraph.text:
        paragraph.add_run(paragraph.text)
    for run in paragraph.runs:
        set_run_font(run, size, east_asia, latin=latin, bold=bold, italic=italic)


def set_paragraph_format(paragraph, *, alignment=None, before: float = 0,
                         after: float = 0, line: float = 1.0,
                         first_indent: float | None = None,
                         left_indent_mm: float | None = None,
                         hanging_mm: float | None = None,
                         keep_with_next: bool | None = None) -> None:
    if alignment is not None:
        paragraph.alignment = alignment
    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(before)
    fmt.space_after = Pt(after)
    # 浮点数指定倍数行距。首行缩进用磅，悬挂缩进用负的首行缩进量表示。
    fmt.line_spacing = line
    if first_indent is not None:
        fmt.first_line_indent = Pt(first_indent)
    if left_indent_mm is not None:
        fmt.left_indent = Mm(left_indent_mm)
    if hanging_mm is not None:
        fmt.first_line_indent = Mm(-hanging_mm)
    if keep_with_next is not None:
        fmt.keep_with_next = keep_with_next
    fmt.widow_control = True


def paragraph_is_simple(paragraph) -> bool:
    # 只判断段落的直接子节点。run 内可能另有图片或域，重建前仍需核查原稿。
    allowed = {qn("w:pPr"), qn("w:r"), qn("w:bookmarkStart"), qn("w:bookmarkEnd")}
    return all(child.tag in allowed for child in paragraph._p)


def restyle_label_paragraph(paragraph, prefixes: Iterable[str], *, label_size: float,
                            content_size: float, label_font: str, content_font: str,
                            english: bool = False) -> None:
    text = paragraph.text
    prefix = next((p for p in prefixes if text.lstrip().startswith(p)), None)
    if prefix is None:
        style_all_runs(paragraph, content_size, FONT_LATIN if english else content_font,
                       latin=FONT_LATIN)
        return
    leading = text[: len(text) - len(text.lstrip())]
    stripped = text.lstrip()
    content = stripped[len(prefix):]
    if paragraph_is_simple(paragraph):
        # 标签可能横跨多个 run。先按完整文本拆分，再分别设置标签和内容的字体。
        # clear() 保留段落格式，但会移除原有书签、行内对象和局部文字格式。
        paragraph.clear()
        if leading:
            r = paragraph.add_run(leading)
            set_run_font(r, content_size, FONT_LATIN if english else content_font)
        label_run = paragraph.add_run(prefix)
        set_run_font(label_run, label_size, FONT_LATIN if english else label_font,
                     bold=True)
        content_run = paragraph.add_run(content)
        set_run_font(content_run, content_size, FONT_LATIN if english else content_font)
    else:
        # 遇到超链接等结构时保留原节点。首个 run 未必与标签等长，需复核加粗范围。
        style_all_runs(paragraph, content_size, FONT_LATIN if english else content_font)
        if paragraph.runs:
            set_run_font(paragraph.runs[0], label_size,
                         FONT_LATIN if english else label_font, bold=True)


def replace_exact_text(container_paragraphs, old: str, new: str) -> int:
    # 仅替换同一 run 内的完整匹配。跨 run 的名称会遗漏，且写回 run.text
    # 会重建该片段的内容，含图、域等对象的片段需对照原稿检查。
    count = 0
    for paragraph in container_paragraphs:
        for run in paragraph.runs:
            if old in run.text:
                count += run.text.count(old)
                run.text = run.text.replace(old, new)
    return count


def set_columns(sect_pr, count: int, space_twips: int = 567) -> None:
    # 567 twip 约为 10 mm，是脚本默认栏距，学报规范未明确该数值。
    cols = sect_pr.find(qn("w:cols"))
    if cols is None:
        cols = OxmlElement("w:cols")
        sect_pr.append(cols)
    cols.set(qn("w:num"), str(count))
    cols.set(qn("w:space"), str(space_twips))
    cols.set(qn("w:equalWidth"), "1")


def set_doc_grid(sect_pr) -> None:
    grid = sect_pr.find(qn("w:docGrid"))
    if grid is None:
        grid = OxmlElement("w:docGrid")
        sect_pr.append(grid)
    grid.set(qn("w:type"), "linesAndChars")
    # A4 可用高度 297 − 25 − 10 = 262 mm。按 44 行折算约为 338 twip/行。
    grid.set(qn("w:linePitch"), "338")
    grid.set(qn("w:charSpace"), "0")


def apply_page_geometry_to_sect_pr(sect_pr) -> None:
    pg_sz = sect_pr.find(qn("w:pgSz"))
    if pg_sz is None:
        pg_sz = OxmlElement("w:pgSz")
        sect_pr.insert(0, pg_sz)
    pg_sz.set(qn("w:w"), str(round(210 * TWIPS_PER_MM)))
    pg_sz.set(qn("w:h"), str(round(297 * TWIPS_PER_MM)))
    pg_mar = sect_pr.find(qn("w:pgMar"))
    if pg_mar is None:
        pg_mar = OxmlElement("w:pgMar")
        sect_pr.append(pg_mar)
    for key, mm in {
        "top": 25, "bottom": 10, "left": 14.5, "right": 14.5,
        "header": 15, "footer": 15,
    }.items():
        pg_mar.set(qn(f"w:{key}"), str(round(mm * TWIPS_PER_MM)))
    set_doc_grid(sect_pr)


def insert_front_matter_section_break(document, body_paragraph) -> None:
    """Attach a continuous one-column section break before the body.

    The break is stored on the preceding paragraph so paragraph indices remain
    stable between mapping, formatting, and auditing. One body-sized line of
    after-spacing provides the required visual blank line.
    """
    # 文档末尾的 sectPr 控制最后一节，段落 pPr 下的 sectPr 控制到该段为止的一节。
    # 先设最后一节为双栏，再复制一份给前置部分，避免修改同一个 XML 节点。
    final_sect_pr = document._body._element.sectPr
    apply_page_geometry_to_sect_pr(final_sect_pr)
    set_columns(final_sect_pr, 2)

    previous = body_paragraph._p.getprevious()
    while previous is not None and previous.tag != qn("w:p"):
        previous = previous.getprevious()
    if previous is None:
        raise ValueError("body_start must have a preceding front-matter paragraph")
    ppr = previous.get_or_add_pPr()
    existing = ppr.find(qn("w:sectPr"))
    if existing is not None:
        ppr.remove(existing)
    spacing = ppr.find(qn("w:spacing"))
    if spacing is None:
        spacing = OxmlElement("w:spacing")
        ppr.append(spacing)
    # 用 210 twip（10.5 磅）段后距留出一行，避免插入空段后映射索引整体偏移。
    spacing.set(qn("w:after"), "210")
    sect_pr = deepcopy(final_sect_pr)
    set_columns(sect_pr, 1)
    sect_type = sect_pr.find(qn("w:type"))
    if sect_type is None:
        sect_type = OxmlElement("w:type")
        sect_pr.insert(0, sect_type)
    sect_type.set(qn("w:val"), "continuous")
    ppr.append(sect_pr)

    # 分节起始方式由新节自身决定。只改“单栏前置 + 双栏正文”的标准两节稿，
    # 否则末节可能是另起一页的附录，不能把它当作正文起点。
    if len(document.sections) == 2:
        document.sections[1].start_type = WD_SECTION_START.CONTINUOUS


def set_repeat_header(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    header = tr_pr.find(qn("w:tblHeader"))
    if header is None:
        header = OxmlElement("w:tblHeader")
        tr_pr.append(header)
    header.set(qn("w:val"), "true")


def set_cell_margins(cell, top: int = 60, start: int = 90,
                     bottom: int = 60, end: int = 90) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = tc_pr.find(qn("w:tcMar"))
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for side, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{side}"))
        if node is None:
            node = OxmlElement(f"w:{side}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def set_three_line_borders(table, enabled: bool = True) -> None:
    # 顶线和底线设在整表，第三条线设在表头首行各单元格下沿。
    # 单元格的显式边框可覆盖表级设置，原稿已有边框时需检查渲染效果。
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.find(qn("w:tblBorders"))
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        node = borders.find(qn(f"w:{edge}"))
        if node is None:
            node = OxmlElement(f"w:{edge}")
            borders.append(node)
        visible = enabled and edge in {"top", "bottom"}
        node.set(qn("w:val"), "single" if visible else "nil")
        node.set(qn("w:sz"), "8" if visible else "0")
        node.set(qn("w:color"), "000000")
    if enabled and table.rows:
        for cell in table.rows[0].cells:
            tc_pr = cell._tc.get_or_add_tcPr()
            cell_borders = tc_pr.find(qn("w:tcBorders"))
            if cell_borders is None:
                cell_borders = OxmlElement("w:tcBorders")
                tc_pr.append(cell_borders)
            bottom = cell_borders.find(qn("w:bottom"))
            if bottom is None:
                bottom = OxmlElement("w:bottom")
                cell_borders.append(bottom)
            bottom.set(qn("w:val"), "single")
            bottom.set(qn("w:sz"), "8")
            bottom.set(qn("w:color"), "000000")


def set_table_widths(table, total_mm: float) -> None:
    count = len(table.columns)
    if count == 0:
        return
    grid_cols = list(table._tbl.tblGrid)
    widths = []
    for col in grid_cols[:count]:
        try:
            widths.append(int(col.get(qn("w:w"))))
        except (TypeError, ValueError):
            widths = []
            break
    # 优先沿用原稿列宽比例。无法取得有效比例时等分，取整误差由最后一列吸收。
    if not widths or sum(widths) <= 0:
        widths = [1] * count
    total_twips = round(total_mm * TWIPS_PER_MM)
    scaled = [max(1, round(total_twips * width / sum(widths))) for width in widths]
    scaled[-1] += total_twips - sum(scaled)

    table.autofit = False
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(total_twips))
    tbl_w.set(qn("w:type"), "dxa")
    tbl_ind = tbl_pr.find(qn("w:tblInd"))
    if tbl_ind is None:
        tbl_ind = OxmlElement("w:tblInd")
        tbl_pr.append(tbl_ind)
    tbl_ind.set(qn("w:w"), "0")
    tbl_ind.set(qn("w:type"), "dxa")

    # 同步写入整表宽度、列网格和单元格宽度。合并单元格会在 row.cells 中
    # 重复出现，跨列宽度还需对照实际渲染结果检查。
    grid = table._tbl.tblGrid
    for child in list(grid):
        grid.remove(child)
    for width in scaled:
        col = OxmlElement("w:gridCol")
        col.set(qn("w:w"), str(width))
        grid.append(col)
    for row in table.rows:
        for cell, width in zip(row.cells, scaled):
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_w = tc_pr.find(qn("w:tcW"))
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                tc_pr.append(tc_w)
            tc_w.set(qn("w:w"), str(width))
            tc_w.set(qn("w:type"), "dxa")
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            set_cell_margins(cell)


def resize_drawings_in_paragraph(paragraph, max_width_mm: float) -> int:
    changed = 0
    for extent in paragraph._p.xpath(".//wp:inline/wp:extent | .//wp:anchor/wp:extent"):
        try:
            cx = int(extent.get("cx"))
            cy = int(extent.get("cy"))
        except (TypeError, ValueError):
            continue
        max_cx = round(max_width_mm * EMU_PER_MM)
        if cx > max_cx:
            # 只缩小超宽图，同时更新外层占位框与内层图形变换，维持宽高比。
            ratio = max_cx / cx
            extent.set("cx", str(max_cx))
            extent.set("cy", str(round(cy * ratio)))
            parent = extent.getparent()
            for xfrm_extent in parent.xpath(".//a:xfrm/a:ext"):
                xfrm_extent.set("cx", str(max_cx))
                xfrm_extent.set("cy", str(round(cy * ratio)))
            changed += 1
    return changed


def iter_all_paragraphs(document):
    # 覆盖文档顶层段落、顶层表格单元格和默认页眉页脚。
    # 文本框、嵌套表格、首页及偶数页专用页眉页脚等需另查。
    yield from document.paragraphs
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                yield from cell.paragraphs
    for section in document.sections:
        yield from section.header.paragraphs
        yield from section.footer.paragraphs


def normalize_reference_spacing(paragraph) -> None:
    # 仅规范段首已有的 [数字] 后的空白，保留编号原值。重建会丢失行内格式。
    text = paragraph.text
    normalized = re.sub(r"^(\s*\[\d+\])\s*", r"\1  ", text)
    if normalized != text and paragraph_is_simple(paragraph):
        paragraph.clear()
        paragraph.add_run(normalized)


def paragraph_text_map(document) -> dict[int, str]:
    return {i: p.text for i, p in enumerate(document.paragraphs)}

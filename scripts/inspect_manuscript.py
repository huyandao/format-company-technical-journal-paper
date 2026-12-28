#!/usr/bin/env python3
"""Create a role-mapping inventory for a DOCX manuscript."""

from __future__ import annotations

import argparse
import json
import re
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn


def length_mm(value) -> float | None:
    return None if value is None else round(value.mm, 3)


def font_summary(run) -> dict:
    # 读取片段直接声明的格式。None 可能表示继承自样式，不能据此判断最终显示字体。
    rpr = run._element.rPr
    rfonts = None if rpr is None else rpr.rFonts
    return {
        "text": run.text,
        "font": run.font.name,
        "east_asia": None if rfonts is None else rfonts.get(qn("w:eastAsia")),
        "size_pt": None if run.font.size is None else round(run.font.size.pt, 2),
        "bold": run.bold,
        "italic": run.italic,
    }


def paragraph_record(index, paragraph) -> dict:
    fmt = paragraph.paragraph_format
    return {
        "index": index,
        "text": paragraph.text,
        "style": paragraph.style.name if paragraph.style else None,
        "alignment": None if paragraph.alignment is None else int(paragraph.alignment),
        "drawings": len(paragraph._p.xpath(".//w:drawing")),
        "section_breaks": len(paragraph._p.xpath("./w:pPr/w:sectPr")),
        "format": {
            "space_before_pt": None if fmt.space_before is None else round(fmt.space_before.pt, 2),
            "space_after_pt": None if fmt.space_after is None else round(fmt.space_after.pt, 2),
            "first_line_indent_mm": None if fmt.first_line_indent is None else round(fmt.first_line_indent.mm, 3),
            "left_indent_mm": None if fmt.left_indent is None else round(fmt.left_indent.mm, 3),
            "line_spacing": fmt.line_spacing if isinstance(fmt.line_spacing, float) else None,
        },
        "runs": [font_summary(run) for run in paragraph.runs],
    }


def section_record(index, section) -> dict:
    sect_pr = section._sectPr
    cols = sect_pr.find(qn("w:cols"))
    grid = sect_pr.find(qn("w:docGrid"))
    return {
        "index": index,
        "page_width_mm": length_mm(section.page_width),
        "page_height_mm": length_mm(section.page_height),
        "top_margin_mm": length_mm(section.top_margin),
        "bottom_margin_mm": length_mm(section.bottom_margin),
        "left_margin_mm": length_mm(section.left_margin),
        "right_margin_mm": length_mm(section.right_margin),
        "header_distance_mm": length_mm(section.header_distance),
        "footer_distance_mm": length_mm(section.footer_distance),
        "columns": 1 if cols is None else int(cols.get(qn("w:num"), "1")),
        "column_space_twips": None if cols is None else cols.get(qn("w:space")),
        "grid_line_pitch": None if grid is None else grid.get(qn("w:linePitch")),
    }


def candidate_roles(paragraphs) -> dict:
    # 正则只提示可能的角色。例如“图1给出了…”也会命中图题规则。
    # heading_numbered 需按层级拆分为 heading_1、heading_2、heading_3 后再写入映射。
    candidates = {key: [] for key in (
        "abstract_zh", "keywords_zh", "abstract_en", "keywords_en",
        "references_heading", "figure_caption", "table_caption",
        "heading_numbered", "numbered_point", "lettered_point",
    )}
    for i, p in enumerate(paragraphs):
        text = p.text.strip()
        if re.match(r"^摘\s*要[：:]", text): candidates["abstract_zh"].append(i)
        if re.match(r"^关键词[：:]", text): candidates["keywords_zh"].append(i)
        if re.match(r"^abstract\s*:", text, re.I): candidates["abstract_en"].append(i)
        if re.match(r"^(key\s*words|keywords)\s*:", text, re.I): candidates["keywords_en"].append(i)
        if text == "参考文献": candidates["references_heading"].append(i)
        if re.match(r"^图\s*\d+", text): candidates["figure_caption"].append(i)
        if re.match(r"^表\s*\d+", text): candidates["table_caption"].append(i)
        if re.match(r"^\d+(?:\.\d+){0,2}\s+\S", text): candidates["heading_numbered"].append(i)
        if re.match(r"^\d+\)\s*", text): candidates["numbered_point"].append(i)
        if re.match(r"^[a-z]\)\s*", text): candidates["lettered_point"].append(i)
    return candidates


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input_docx", type=Path)
    parser.add_argument("--out", type=Path, required=True)
    args = parser.parse_args()

    doc = Document(args.input_docx)
    # 段落和表格各自从 0 编号。空段、纯图片段也占段落索引，表格内段落不占。
    paragraphs = [paragraph_record(i, p) for i, p in enumerate(doc.paragraphs)]
    tables = []
    for i, table in enumerate(doc.tables):
        tables.append({
            "index": i,
            "rows": len(table.rows),
            "columns": len(table.columns),
            "drawings": len(table._tbl.xpath(".//w:drawing")),
            "sample": [[cell.text[:160] for cell in row.cells] for row in table.rows[:4]],
        })
    # 此处仅统计嵌入型图片等内联对象。定位浮动图时另看各段的 drawings 计数。
    shapes = [{"index": i, "width_mm": round(shape.width / 36000, 3),
               "height_mm": round(shape.height / 36000, 3)}
              for i, shape in enumerate(doc.inline_shapes)]
    # 清单含原文、表格样本、作者及绝对路径，按原稿的保密要求处理。
    inventory = {
        "source": str(args.input_docx.resolve()),
        "paragraph_count": len(doc.paragraphs),
        "table_count": len(doc.tables),
        "inline_shape_count": len(doc.inline_shapes),
        "paragraphs": paragraphs,
        "tables": tables,
        "inline_shapes": shapes,
        "sections": [section_record(i, section) for i, section in enumerate(doc.sections)],
        "candidates": candidate_roles(doc.paragraphs),
        "core_properties": {
            "title": doc.core_properties.title,
            "subject": doc.core_properties.subject,
            "author": doc.core_properties.author,
            "keywords": doc.core_properties.keywords,
            "comments": doc.core_properties.comments,
        },
    }
    args.out.parent.mkdir(parents=True, exist_ok=True)
    args.out.write_text(json.dumps(inventory, ensure_ascii=False, indent=2), encoding="utf-8")
    print(args.out)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())


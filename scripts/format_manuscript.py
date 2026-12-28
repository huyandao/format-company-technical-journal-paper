#!/usr/bin/env python3
"""Apply the company Technical Journal layout to a mapped manuscript DOCX."""

from __future__ import annotations

import argparse
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt

from journal_common import (
    FONT_HEI, FONT_KAI, FONT_LATIN, FONT_SONG,
    apply_page_geometry_to_sect_pr, insert_front_matter_section_break,
    iter_all_paragraphs, load_mapping, normalize_reference_spacing,
    paragraph_indices_by_role, replace_exact_text, resize_drawings_in_paragraph,
    restyle_label_paragraph, set_columns, set_paragraph_format, set_repeat_header,
    set_run_font, set_table_widths, set_three_line_borders, style_all_runs,
)


def apply_role(paragraph, role: str) -> None:
    # 数值对应 references/format-spec.md。按本段字号折算以“行”和“字”给出的间距。
    # 例如中文题名前空 3 行为 3 × 22 磅，正文首行缩进 2 字为 2 × 10.5 磅。
    if role == "title_zh":
        set_paragraph_format(paragraph, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                             before=66, after=22, line=1.0, first_indent=0)
        style_all_runs(paragraph, 22, FONT_HEI, bold=True)
    elif role == "authors_zh":
        set_paragraph_format(paragraph, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                             before=5.25, after=5.25, line=1.0, first_indent=0)
        style_all_runs(paragraph, 10.5, FONT_KAI, bold=False)
    elif role == "affiliations_zh":
        set_paragraph_format(paragraph, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                             before=0, after=0, line=1.0, first_indent=0)
        style_all_runs(paragraph, 7.5, FONT_KAI, bold=False)
    elif role == "abstract_zh":
        set_paragraph_format(paragraph, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                             before=0, after=0, line=1.25, first_indent=18)
        restyle_label_paragraph(paragraph, ("摘要：", "摘要:"), label_size=9,
                                content_size=9, label_font=FONT_HEI, content_font=FONT_SONG)
    elif role == "keywords_zh":
        set_paragraph_format(paragraph, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                             before=0, after=0, line=1.25, first_indent=21)
        restyle_label_paragraph(paragraph, ("关键词：", "关键词:"), label_size=10.5,
                                content_size=10.5, label_font=FONT_HEI, content_font=FONT_SONG)
    elif role == "title_en":
        set_paragraph_format(paragraph, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                             before=42, after=14, line=1.0, first_indent=0)
        style_all_runs(paragraph, 14, FONT_LATIN, latin=FONT_LATIN, bold=False)
    elif role == "authors_en":
        set_paragraph_format(paragraph, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                             before=5.25, after=5.25, line=1.0, first_indent=0)
        style_all_runs(paragraph, 10.5, FONT_LATIN, latin=FONT_LATIN, bold=True)
    elif role == "affiliations_en":
        set_paragraph_format(paragraph, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                             before=0, after=0, line=1.0, first_indent=0)
        style_all_runs(paragraph, 7.5, FONT_LATIN, latin=FONT_LATIN,
                       bold=False, italic=True)
    elif role == "abstract_en":
        set_paragraph_format(paragraph, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                             before=0, after=0, line=1.25, first_indent=0)
        restyle_label_paragraph(paragraph, ("Abstract:", "ABSTRACT:"), label_size=10.5,
                                content_size=10.5, label_font=FONT_LATIN,
                                content_font=FONT_LATIN, english=True)
    elif role == "keywords_en":
        set_paragraph_format(paragraph, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                             before=0, after=0, line=1.25, first_indent=0)
        restyle_label_paragraph(paragraph, ("Key words:", "Keywords:", "KEYWORDS:"),
                                label_size=10.5, content_size=10.5,
                                label_font=FONT_LATIN, content_font=FONT_LATIN, english=True)
    elif role == "heading_1":
        set_paragraph_format(paragraph, before=7, after=7, line=1.0,
                             first_indent=0, keep_with_next=True)
        style_all_runs(paragraph, 14, FONT_SONG, bold=False)
    elif role == "heading_2":
        set_paragraph_format(paragraph, before=2.1, after=2.1, line=1.0,
                             first_indent=0, keep_with_next=True)
        style_all_runs(paragraph, 10.5, FONT_HEI, bold=True)
    elif role == "heading_3":
        set_paragraph_format(paragraph, before=0, after=0, line=1.0,
                             first_indent=0, keep_with_next=True)
        style_all_runs(paragraph, 10.5, FONT_SONG, bold=False)
    elif role in {"body", "numbered_point", "lettered_point"}:
        indent = 0 if role != "body" else 21
        set_paragraph_format(paragraph, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                             before=0, after=0, line=1.0, first_indent=indent)
        style_all_runs(paragraph, 10.5, FONT_SONG, bold=False)
    elif role in {"figure_caption", "table_caption"}:
        alignment = WD_ALIGN_PARAGRAPH.CENTER if role == "figure_caption" else paragraph.alignment
        before = 0 if role == "figure_caption" else 4.5
        after = 4.5 if role == "figure_caption" else 0
        set_paragraph_format(paragraph, alignment=alignment, before=before, after=after,
                             line=1.0, first_indent=0, keep_with_next=True)
        style_all_runs(paragraph, 9, FONT_SONG, bold=False)
    elif role == "equation":
        # 这里仅居中段落。公式编号右对齐仍取决于原稿的制表位或公式布局。
        set_paragraph_format(paragraph, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                             before=0, after=0, line=1.0, first_indent=0)
        style_all_runs(paragraph, 10.5, FONT_SONG, bold=False)
    elif role == "references_heading":
        set_paragraph_format(paragraph, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                             before=10.5, after=10.5, line=1.0,
                             first_indent=0, keep_with_next=True)
        style_all_runs(paragraph, 10.5, FONT_HEI, bold=True)
    elif role == "reference_entry":
        normalize_reference_spacing(paragraph)
        set_paragraph_format(paragraph, alignment=WD_ALIGN_PARAGRAPH.LEFT,
                             before=0, after=0, line=1.0, first_indent=0,
                             left_indent_mm=6, hanging_mm=6)
        style_all_runs(paragraph, 7.5, FONT_SONG, bold=False)


def configure_styles(doc) -> None:
    # Normal 还会影响从它继承格式的未映射段落。各角色的直接格式在后续覆盖。
    normal = doc.styles["Normal"]
    normal.font.name = FONT_LATIN
    normal.font.size = Pt(10.5)
    rpr = normal._element.get_or_add_rPr()
    rfonts = rpr.get_or_add_rFonts()
    rfonts.set(qn("w:ascii"), FONT_LATIN)
    rfonts.set(qn("w:hAnsi"), FONT_LATIN)
    rfonts.set(qn("w:eastAsia"), FONT_SONG)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.line_spacing = 1.0
    normal.paragraph_format.first_line_indent = Pt(21)
    normal.paragraph_format.widow_control = True


def format_tables(doc, mapping) -> None:
    author_tables = set(mapping.get("author_info_tables", []))
    specifications = {item["table"]: item for item in mapping.get("tables", [])}
    for index, spec in specifications.items():
        table = doc.tables[index]
        # 数据表按目标宽度重排列宽。full 只指定 160 mm，跨栏需另加单栏分节。
        max_mm = 77 if spec.get("layout", "half") == "half" else 160
        set_table_widths(table, max_mm)
        set_three_line_borders(table, bool(spec.get("three_line", True)))
        if table.rows:
            set_repeat_header(table.rows[0])
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    set_paragraph_format(paragraph, before=0, after=0, line=1.0,
                                         first_indent=0)
                    style_all_runs(paragraph, 7.5, FONT_SONG, bold=False)
    # 作者信息表按首行姓名、其余行个人信息处理。只调整对齐和文字，保留原列宽。
    for index in author_tables:
        table = doc.tables[index]
        table.alignment = 1
        for row_index, row in enumerate(table.rows):
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    set_paragraph_format(paragraph, before=0, after=0, line=1.0,
                                         first_indent=0)
                    style_all_runs(paragraph, 9 if row_index == 0 else 7.5,
                                   FONT_SONG, bold=False)


def format_figures(doc, mapping) -> None:
    # 映射指向图片所在段落，图题由 figure_caption 单独处理。
    for spec in mapping.get("figures", []):
        paragraph = doc.paragraphs[spec["paragraph"]]
        set_paragraph_format(paragraph, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                             before=0, after=0, line=1.0, first_indent=0,
                             keep_with_next=True)
        if spec["paragraph"] > 0:
            previous = doc.paragraphs[spec["paragraph"] - 1]
            if previous.text.strip():
                previous.paragraph_format.space_after = Pt(5.25)
        resize_drawings_in_paragraph(paragraph, 77 if spec.get("layout", "half") == "half" else 160)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input_docx", type=Path)
    parser.add_argument("output_docx", type=Path)
    parser.add_argument("--mapping", type=Path, required=True)
    args = parser.parse_args()

    mapping = load_mapping(args.mapping)
    doc = Document(args.input_docx)
    if not 0 <= mapping["body_start"] < len(doc.paragraphs):
        raise ValueError("body_start is outside Document.paragraphs")
    role_by_index = paragraph_indices_by_role(mapping)
    for index in role_by_index:
        if not 0 <= index < len(doc.paragraphs):
            raise ValueError(f"Paragraph index out of range: {index}")
    for item in mapping.get("tables", []):
        if not 0 <= item["table"] < len(doc.tables):
            raise ValueError(f"Table index out of range: {item['table']}")

    configure_styles(doc)
    for section in doc.sections:
        apply_page_geometry_to_sect_pr(section._sectPr)

    special_indices = set(role_by_index)
    body_start = mapping["body_start"]
    # 正文起点后，未映射的非空文本默认按正文处理。标题、题注等例外须显式标记。
    for index, paragraph in enumerate(doc.paragraphs):
        role = role_by_index.get(index)
        if role:
            apply_role(paragraph, role)
        elif index >= body_start and index not in special_indices and paragraph.text.strip():
            apply_role(paragraph, "body")

    format_tables(doc, mapping)
    format_figures(doc, mapping)

    # 仅在清单中列出已授权的非空原名。除段落外，另处理下列四项文档属性。
    for old in mapping.get("model_names", []):
        replace_exact_text(iter_all_paragraphs(doc), old, "某车型")
        for prop in ("title", "subject", "keywords", "comments"):
            value = getattr(doc.core_properties, prop)
            if value and old in value:
                setattr(doc.core_properties, prop, value.replace(old, "某车型"))

    # 最后再设分节，避免前置部分最后一段的预留间距被角色格式覆盖。
    insert_front_matter_section_break(doc, doc.paragraphs[body_start])
    args.output_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(args.output_docx)
    print(args.output_docx)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())


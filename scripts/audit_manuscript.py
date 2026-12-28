#!/usr/bin/env python3
"""Audit a mapped DOCX against machine-checkable Technical Journal rules."""

from __future__ import annotations

import argparse
import json
import re
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

from journal_common import EMU_PER_MM, FONT_LATIN, load_mapping, paragraph_indices_by_role


def near(actual, expected, tolerance=0.8) -> bool:
    # Word 将尺寸量化为整数 twip，回读到毫米后用容差比较，缺值仍视为不符。
    return actual is not None and abs(actual - expected) <= tolerance


def mm(value):
    return None if value is None else value.mm


def add(items, level, code, message, **context):
    items.append({"level": level, "code": code, "message": message, **context})


def section_columns(section) -> int:
    cols = section._sectPr.find(qn("w:cols"))
    return 1 if cols is None else int(cols.get(qn("w:num"), "1"))


def font_values(paragraph):
    result = []
    for run in paragraph.runs:
        if not run.text.strip():
            continue
        rpr = run._element.rPr
        rfonts = None if rpr is None else rpr.rFonts
        result.append({
            "text": run.text[:80],
            "size": None if run.font.size is None else run.font.size.pt,
            "ascii": run.font.name if rfonts is None else rfonts.get(qn("w:ascii")),
            "east_asia": None if rfonts is None else rfonts.get(qn("w:eastAsia")),
            "bold": run.bold,
            "italic": run.italic,
        })
    return result


def audit_role_fonts(doc, mapping, findings):
    # 检查显式映射段落的字号和英文角色的西文字体。继承的样式、中文字体、
    # 粗斜体及未映射的默认正文仍需另行核对。
    expected = {
        "title_zh": 22, "authors_zh": 10.5, "affiliations_zh": 7.5,
        "abstract_zh": 9, "keywords_zh": 10.5, "title_en": 14,
        "authors_en": 10.5, "affiliations_en": 7.5,
        "abstract_en": 10.5, "keywords_en": 10.5,
        "heading_1": 14, "heading_2": 10.5, "heading_3": 10.5,
        "body": 10.5, "figure_caption": 9, "table_caption": 9,
        "equation": 10.5, "references_heading": 10.5, "reference_entry": 7.5,
        "numbered_point": 10.5, "lettered_point": 10.5,
    }
    for role, indices in mapping.get("paragraph_roles", {}).items():
        for index in indices:
            if not 0 <= index < len(doc.paragraphs):
                add(findings, "error", "paragraph-index", f"Paragraph {index} is out of range", role=role)
                continue
            values = font_values(doc.paragraphs[index])
            for value in values:
                if value["size"] is None or abs(value["size"] - expected[role]) > 0.15:
                    # 现行规范中，摘要或关键词的标签与内容在同一段内使用相同字号。
                    add(findings, "error", "font-size", f"Unexpected size in {role}",
                        paragraph=index, actual=value["size"], expected=expected[role])
                if role.endswith("_en") and value["ascii"] != FONT_LATIN:
                    add(findings, "error", "english-font", f"English run is not Times New Roman",
                        paragraph=index, actual=value["ascii"])


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input_docx", type=Path)
    parser.add_argument("--mapping", type=Path, required=True)
    parser.add_argument("--out", type=Path, required=True)
    args = parser.parse_args()

    mapping = load_mapping(args.mapping)
    doc = Document(args.input_docx)
    findings = []
    try:
        role_by_index = paragraph_indices_by_role(mapping)
    except ValueError as exc:
        add(findings, "error", "mapping-overlap", str(exc))
        role_by_index = {}

    if not doc.sections:
        add(findings, "error", "missing-section", "DOCX has no section")
    for i, section in enumerate(doc.sections):
        geometry = {
            "page_width": (mm(section.page_width), 210),
            "page_height": (mm(section.page_height), 297),
            "top_margin": (mm(section.top_margin), 25),
            "bottom_margin": (mm(section.bottom_margin), 10),
            "left_margin": (mm(section.left_margin), 14.5),
            "right_margin": (mm(section.right_margin), 14.5),
            "header_distance": (mm(section.header_distance), 15),
            "footer_distance": (mm(section.footer_distance), 15),
        }
        for field, (actual, expected) in geometry.items():
            if not near(actual, expected):
                add(findings, "error", "page-geometry", f"Section {i} {field} mismatch",
                    actual=actual, expected=expected)
    # 此项只验证单栏和双栏同时存在。分节位置、顺序和跨栏排布须查看页面。
    columns = [section_columns(section) for section in doc.sections]
    if 1 not in columns or 2 not in columns:
        add(findings, "error", "columns", "Document must contain one-column front matter and two-column body",
            actual=columns)

    body_start = mapping["body_start"]
    if not 0 <= body_start < len(doc.paragraphs):
        add(findings, "error", "body-start", "body_start is outside paragraph range",
            actual=body_start)

    audit_role_fonts(doc, mapping, findings)

    title_indices = mapping.get("paragraph_roles", {}).get("title_zh", [])
    if not title_indices:
        add(findings, "error", "missing-title", "Chinese title is not mapped")
    else:
        title = doc.paragraphs[title_indices[0]].text.strip()
        cjk_count = len(re.findall(r"[\u3400-\u9fff]", title))
        if cjk_count > 20:
            add(findings, "warning", "title-length", "Chinese title exceeds 20 Han characters",
                actual=cjk_count, text=title)

    required = ["authors_zh", "affiliations_zh", "abstract_zh", "keywords_zh",
                "title_en", "authors_en", "affiliations_en", "abstract_en", "keywords_en"]
    for role in required:
        if not mapping.get("paragraph_roles", {}).get(role):
            add(findings, "warning", "missing-role", f"No paragraph mapped for {role}")

    # 图、表独立编号。按映射数组顺序读取题注中的实际编号，不使用对象的 number 字段。
    for role in ("figure_caption", "table_caption"):
        numbers = []
        pattern = r"^图\s*(\d+)" if role == "figure_caption" else r"^表\s*(\d+)"
        for index in mapping.get("paragraph_roles", {}).get(role, []):
            match = re.match(pattern, doc.paragraphs[index].text.strip())
            if not match:
                add(findings, "warning", "caption-number", f"Cannot parse number for {role}", paragraph=index)
            else:
                numbers.append(int(match.group(1)))
        if numbers and numbers != list(range(1, len(numbers) + 1)):
            add(findings, "error", "caption-sequence", f"Non-sequential {role} numbering", actual=numbers)

    for item in mapping.get("figures", []):
        index = item["paragraph"]
        if not 0 <= index < len(doc.paragraphs):
            add(findings, "error", "figure-index", "Figure paragraph out of range", paragraph=index)
            continue
        max_mm = 77 if item.get("layout", "half") == "half" else 160
        extents = doc.paragraphs[index]._p.xpath(".//wp:inline/wp:extent | .//wp:anchor/wp:extent")
        if not extents:
            add(findings, "error", "missing-figure", "Mapped figure paragraph has no drawing", paragraph=index)
        for extent in extents:
            width = int(extent.get("cx")) / EMU_PER_MM
            if width > max_mm + 0.15:
                add(findings, "error", "figure-width", "Figure exceeds maximum width",
                    paragraph=index, actual_mm=round(width, 3), maximum_mm=max_mm)

    table_specs = mapping.get("tables", [])
    for item in table_specs:
        index = item["table"]
        if not 0 <= index < len(doc.tables):
            add(findings, "error", "table-index", "Mapped table is out of range", table=index)
            continue
        table = doc.tables[index]
        if table._tbl.xpath(".//w:drawing"):
            add(findings, "warning", "image-in-table", "Mapped table contains drawings; confirm it remains editable data",
                table=index)
        tbl_w = table._tbl.tblPr.find(qn("w:tblW"))
        if tbl_w is None or tbl_w.get(qn("w:type")) != "dxa":
            add(findings, "error", "table-width", "Table lacks explicit DXA width", table=index)
        else:
            width_mm = int(tbl_w.get(qn("w:w"))) / 56.6929133858
            maximum = 77 if item.get("layout", "half") == "half" else 160
            if width_mm > maximum + 0.2:
                add(findings, "error", "table-width", "Table exceeds maximum width",
                    table=index, actual_mm=round(width_mm, 3), maximum_mm=maximum)

    for index in mapping.get("paragraph_roles", {}).get("reference_entry", []):
        paragraph = doc.paragraphs[index]
        if not re.match(r"^\s*\[\d+\]  \S", paragraph.text):
            add(findings, "warning", "reference-spacing", "Reference does not have two spaces after number",
                paragraph=index, text=paragraph.text[:120])
        fmt = paragraph.paragraph_format
        if fmt.left_indent is None or not near(fmt.left_indent.mm, 6, 0.15):
            add(findings, "error", "reference-indent", "Reference left indent is not 6 mm", paragraph=index)
        if fmt.first_line_indent is None or not near(fmt.first_line_indent.mm, -6, 0.15):
            add(findings, "error", "reference-hanging", "Reference hanging indent is not 6 mm", paragraph=index)

    # 按整段拼接可发现拆到不同 run 的名称。范围仅限顶层段落，
    # 还需单独复核表格、图像、页眉页脚、文档属性和文件名。
    all_text = "\n".join(p.text for p in doc.paragraphs)
    for name in mapping.get("model_names", []):
        if name in all_text:
            add(findings, "error", "confidential-model", "Authorized model name remains in document", token=name)
    for i, paragraph in enumerate(doc.paragraphs):
        if "车型" in paragraph.text and "某车型" not in paragraph.text:
            add(findings, "warning", "model-review", "Paragraph contains 车型 without the neutral form 某车型",
                paragraph=i, text=paragraph.text[:140])

    if len(mapping.get("paragraph_roles", {}).get("table_caption", [])) > len(doc.tables):
        add(findings, "warning", "raster-table", "More table captions than native tables; check for image-based tables")

    report = {
        "document": str(args.input_docx.resolve()),
        "mapping": str(args.mapping.resolve()),
        "summary": {
            "errors": sum(item["level"] == "error" for item in findings),
            "warnings": sum(item["level"] == "warning" for item in findings),
            "paragraphs": len(doc.paragraphs),
            "tables": len(doc.tables),
            "sections": len(doc.sections),
        },
        "findings": findings,
    }
    args.out.parent.mkdir(parents=True, exist_ok=True)
    args.out.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(report["summary"], ensure_ascii=False))
    # 退出码 0 仍可能包含警告，交付前逐项复核 findings 并检查所有渲染页。
    return 1 if report["summary"]["errors"] else 0


if __name__ == "__main__":
    raise SystemExit(main())


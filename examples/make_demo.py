"""生成用于排版演示的虚构稿件及其专用段落映射。"""

import argparse
import json
from pathlib import Path

from docx import Document


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("directory", type=Path, help="存放示例的新目录或空目录")
    args = parser.parse_args()
    out = args.directory
    out.mkdir(parents=True, exist_ok=True)
    if any(out.iterdir()):
        parser.error("请指定新目录或空目录，以免覆盖已有文件。")

    doc = Document()
    roles = {}

    def add(role, text):
        # 在添加段落之前记录索引。表格有独立的编号，不计入顶层段落。
        roles.setdefault(role, []).append(len(doc.paragraphs))
        doc.add_paragraph(text)

    add("title_zh", "恒功率负载耗电量计算示例")
    add("authors_zh", "［示例作者］")
    add("affiliations_zh", "［示例单位］")
    add("abstract_zh", "摘要：以两组假设工况说明如何根据负载功率和运行时间计算耗电量。")
    add("keywords_zh", "关键词：恒功率；耗电量")
    add("title_en", "Energy use of a constant-power load")
    add("authors_en", "[Sample author]")
    add("affiliations_en", "[Sample affiliation]")
    add("abstract_en", "Abstract: Two hypothetical cases illustrate how to calculate energy use from power and operating time.")
    add("keywords_en", "Key words: Constant power, energy use")
    add("heading_1", "0 前言")
    add("body", "在功率恒定的条件下，负载的耗电量等于功率与运行时间的乘积。表1列出了两组演示数据。")
    add("table_caption", "表1　假设工况下的耗电量")
    table = doc.add_table(rows=0, cols=3)
    for row in [("功率 / kW", "时间 / h", "耗电量 / kWh"), ("2", "0.5", "1"), ("2", "1.0", "2")]:
        for cell, value in zip(table.add_row().cells, row):
            cell.text = value
    add("heading_1", "1 计算方法")
    add("body", "先将功率换算为千瓦，再将运行时间换算为小时。例如，2000 W 等于 2 kW，30 min 等于 0.5 h。")
    add("body", "第一组工况中，负载以 2 kW 的功率运行半小时，耗电量为 1 kWh。按同样的方法计算第二组工况，再比较两组工况的耗电量。")
    add("body", "核对单位时要区分功率与耗电量。功率用 kW 表示，耗电量用 kWh 表示。")
    add("heading_1", "2 结果与适用范围")
    add("body", "功率保持在 2 kW 时，运行时间从半小时延长至一小时，耗电量由 1 kWh 增至 2 kWh。")
    add("body", "实际负载可能间歇工作。若设备在一小时内只运行半小时，其余时间完全断电，按额定功率和整小时计算就会高估耗电量。")
    add("body", "对功率随时间变化的负载，可按工作状态划分时段，用各段平均功率乘以对应时长，再将各段耗电量相加。")
    add("references_heading", "参考文献")
    add("reference_entry", "[1] ［参考文献占位，仅用于演示编号与悬挂缩进］")

    mapping = {
        "paragraph_roles": roles,
        "body_start": roles["heading_1"][0],
        "tables": [{"table": 0, "layout": "half", "number": 1, "three_line": True}],
        "figures": [],
        "author_info_tables": [],
        "model_names": [],
    }
    doc.save(out / "source.docx")
    (out / "mapping.json").write_text(json.dumps(mapping, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


if __name__ == "__main__":
    main()

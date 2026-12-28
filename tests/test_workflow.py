"""从命令行验证示例，不依赖真实稿件、系统字体或渲染工具。"""

import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.oxml.ns import qn
from docx.shared import Pt


ROOT = Path(__file__).resolve().parents[1]


class ManuscriptWorkflow(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.work = Path(temp.name)
        self.cli("examples/make_demo.py", ".")
        self.source = self.work / "source.docx"
        self.output = self.work / "formatted.docx"

    def cli(self, script, *args, expected=0):
        result = subprocess.run(
            [sys.executable, "-B", ROOT / script, *args],
            cwd=self.work, capture_output=True, text=True, encoding="utf-8", errors="replace",
        )
        self.assertEqual(result.returncode, expected, result.stdout + result.stderr)

    def audit(self, expected=0):
        self.cli("scripts/audit_manuscript.py", "formatted.docx", "--mapping", "mapping.json",
                 "--out", "audit.json", expected=expected)
        return json.loads((self.work / "audit.json").read_text(encoding="utf-8"))

    def test_format_and_audit(self):
        original = self.source.read_bytes()
        self.cli("scripts/inspect_manuscript.py", "source.docx", "--out", "inventory.json")
        inventory = json.loads((self.work / "inventory.json").read_text(encoding="utf-8"))
        self.assertEqual(inventory["candidates"]["table_caption"], [12])
        self.assertEqual(inventory["table_count"], 1)

        self.cli("scripts/format_manuscript.py", "source.docx", "formatted.docx", "--mapping", "mapping.json")
        report = self.audit()
        self.assertEqual(report["findings"], [])
        self.assertEqual(self.source.read_bytes(), original)

        doc = Document(self.output)
        self.assertEqual(len(doc.paragraphs), inventory["paragraph_count"])
        self.assertEqual([s._sectPr.find(qn("w:cols")).get(qn("w:num")) for s in doc.sections], ["1", "2"])
        self.assertEqual(doc.sections[1].start_type, WD_SECTION_START.CONTINUOUS)
        self.assertAlmostEqual(doc.sections[0].page_width.mm, 210, delta=0.05)
        self.assertEqual(doc.paragraphs[0].runs[0].font.size, Pt(22))
        self.assertTrue(doc.paragraphs[-1].text.startswith("[1]  ［"))
        self.assertEqual(doc.tables[0].cell(1, 2).text, "1")
        self.assertTrue(doc.tables[0]._tbl.xpath('./w:tblPr/w:tblBorders/w:top[@w:val="single"]'))

        # 在临时目录故意改错标题字号，确保审计能报告确切原因并返回失败。
        doc.paragraphs[0].runs[0].font.size = Pt(12)
        doc.save(self.output)
        errors = self.audit(expected=1)["findings"]
        self.assertTrue(any(f["code"] == "font-size" and f["paragraph"] == 0 for f in errors))

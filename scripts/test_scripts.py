#!/usr/bin/env python3
"""Unit tests for zh-thesis-word stdlib scripts using synthetic .docx files."""

from __future__ import annotations

import tempfile
import unittest
import zipfile
from pathlib import Path

from audit_docx import audit_docx
from check_env import build_profile, format_markdown
from export_comments import extract_comments


def _make_synthetic_docx(path: Path) -> None:
    document_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:o="urn:schemas-microsoft-com:office:office"
            xmlns:v="urn:schemas-microsoft-com:vml">
  <w:body>
    <w:p>
      <w:r><w:t>图 1.1 系统结构示意</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t>如图 1.1 和式(1.1)所示，本方法在满足特定假设的前提下可能无法覆盖全部工况，并且进一步地我们需要注意这是一种用来测试超长中文单句检测功能的示例文本，它故意重复一些描述以便超过九十五个中文字符的阈值从而确保脚本能够正确识别并输出问题摘录。</w:t></w:r>
      <w:r><w:commentReference w:id="1"/></w:r>
    </w:p>
    <w:p>
      <w:r>
        <w:object>
          <v:shape style="width:420pt;height:70pt"/>
          <o:OLEObject ProgID="Equation.AxMath"/>
        </w:object>
      </w:r>
    </w:p>
  </w:body>
</w:document>
"""
    comments_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:comment w:id="1" w:author="Reviewer" w:date="2026-01-01T10:00:00Z">
    <w:p><w:r><w:t>请删去防御性表述并拆分长句。</w:t></w:r></w:p>
  </w:comment>
</w:comments>
"""
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("word/document.xml", document_xml.encode("utf-8"))
        zf.writestr("word/comments.xml", comments_xml.encode("utf-8"))


class TestZhThesisWordScripts(unittest.TestCase):
    def test_audit_and_export_comments(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            docx = Path(tmp) / "sample.docx"
            _make_synthetic_docx(docx)

            report = audit_docx(docx)
            self.assertEqual(report["comments"], 1)
            self.assertEqual(report["captions"]["figures"], 1)
            self.assertEqual(report["references"]["unique_figures"], 1)
            self.assertEqual(report["references"]["unique_equations"], 1)
            self.assertEqual(report["equations"]["ole"]["total"], 1)
            self.assertEqual(report["equations"]["ole"]["oversized_count"], 1)
            self.assertGreaterEqual(len(report["style"]["long_sentences"]), 1)
            phrases = {h["phrase"] for h in report["style"]["defensive_hits"]}
            self.assertIn("可能无法", phrases)

            comments = extract_comments(docx)
            self.assertEqual(len(comments), 1)
            self.assertEqual(comments[0]["author"], "Reviewer")
            self.assertIn("请删去防御性表述", comments[0]["text"])
            self.assertIn("如图 1.1", comments[0]["context"])

    def test_check_env_profile(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            profile = build_profile(Path(tmp))
            self.assertIn("recommended_mode", profile)
            self.assertIn("editors", profile)
            self.assertIn("plugins", profile)
            md = format_markdown(profile, cached=False)
            self.assertIn("本地环境探测结果", md)


if __name__ == "__main__":
    unittest.main()

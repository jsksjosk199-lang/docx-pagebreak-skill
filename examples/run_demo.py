"""Reproducible demo on wholly synthetic monthly-report content. No real files."""
from hashlib import sha256
from pathlib import Path
import json
import os
import subprocess
import sys
import tempfile

from docx import Document
from docx.enum.text import WD_BREAK
from docx.oxml import OxmlElement

SCRIPT = Path(__file__).resolve().parents[1] / "docx-pagebreak" / "scripts" / "section_breaks.py"


def generate(path):
    doc = Document()
    titles = ("本月完成工作", "下月工作计划", "问题复盘与总结")
    for i, title in enumerate(titles):
        if i:
            doc.add_paragraph()
        table = doc.add_table(rows=2, cols=1)
        paragraph = table.cell(0, 0).paragraphs[0]
        run = paragraph.add_run(title)
        if i == 1:
            # Deliberately misplaced break inside the next table heading.
            run.add_break(WD_BREAK.PAGE)
            table._element.tblPr.append(OxmlElement("w:tblpPr"))
        table.cell(1, 0).text = "合成示例：不含真实人员、组织或活动记录"
    doc.save(path)


def invoke(*args):
    result = subprocess.run(
        [sys.executable, str(SCRIPT), *map(str, args)],
        env=dict(os.environ, PYTHONIOENCODING="utf-8"),
        check=True, capture_output=True, text=True, encoding="utf-8",
    )
    return json.loads(result.stdout)


def main():
    with tempfile.TemporaryDirectory(prefix="docx-pagebreak-demo-") as folder:
        source = Path(folder) / "synthetic.docx"
        repaired = Path(folder) / "synthetic-repaired.docx"
        generate(source)
        original_hash = sha256(source.read_bytes()).hexdigest()
        before = invoke("inspect", source)
        invoke("repair", source, "--out", repaired, "--boundaries", "both", "--inline-floating")
        after = invoke("inspect", repaired)
        summary = {
            "embedded_heading_breaks_before": before["embedded_header_page_breaks"],
            "embedded_heading_breaks_after": after["embedded_header_page_breaks"],
            "manual_breaks_between_sections_before": [b["manual_page_breaks"] for b in before["boundaries"]],
            "manual_breaks_between_sections_after": [b["manual_page_breaks"] for b in after["boundaries"]],
            "source_unchanged": sha256(source.read_bytes()).hexdigest() == original_hash,
            "visual_layout_checked_in_word_or_wps": False,
        }
        assert summary["embedded_heading_breaks_before"] == 1
        assert summary["embedded_heading_breaks_after"] == 0
        assert summary["manual_breaks_between_sections_after"] == [1, 1]
        assert summary["source_unchanged"]
        print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()

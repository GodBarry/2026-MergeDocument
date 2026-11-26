from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile

from lxml import etree

from test_merge_regressions import ROOT, WORD_NS, paragraph, table, write_docx


class AppendixOrderTests(unittest.TestCase):
    def test_appended_paragraphs_and_table_precede_final_section_properties(self):
        with TemporaryDirectory() as folder:
            directory = Path(folder)
            base, output = directory / "base.docx", directory / "merged.docx"
            copies = directory / "copies"
            copies.mkdir()
            original = [paragraph("Alpha"), paragraph("Bravo")]
            write_docx(base, original)
            write_docx(copies / "a.docx", original + [
                paragraph("Appendix"), table([["Team", "Count"]]), paragraph("End")])
            result = subprocess.run(
                [sys.executable, "-X", "utf8", str(ROOT / "run_merge.py"), str(base), str(copies), "-o", str(output)],
                capture_output=True, encoding="utf-8", timeout=30,
            )
            self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
            with ZipFile(output) as package:
                body = etree.fromstring(package.read("word/document.xml")).find(f"{{{WORD_NS}}}body")
            blocks = [(etree.QName(block).localname, "".join(block.itertext())) for block in body]
            self.assertEqual(blocks, [
                ("p", "Alpha"), ("p", "Bravo"), ("p", "Appendix"), ("tbl", "TeamCount"),
                ("p", "End"), ("sectPr", ""),
            ])

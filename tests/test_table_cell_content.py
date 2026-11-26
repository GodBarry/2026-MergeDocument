from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile

from lxml import etree

from test_merge_regressions import OFFICE_REL, ROOT, WORD_NS, paragraph, write_docx


class TableCellContentTests(unittest.TestCase):
    def test_independent_edits_keep_cell_paragraphs_formatting_links_and_sources(self):
        def table(first_cell, second_cell):
            return (f"<w:tbl><w:tr><w:tc>{first_cell}</w:tc>"
                    f"<w:tc>{second_cell}</w:tc></w:tr></w:tbl>")

        initial = paragraph("Scope") + paragraph("Draft")
        revised = (paragraph("Scope") +
                   '<w:p><w:hyperlink r:id="rId7"><w:r><w:rPr><w:b/></w:rPr>'
                   '<w:t>Approved</w:t></w:r></w:hyperlink></w:p>')
        with TemporaryDirectory() as folder:
            directory = Path(folder)
            base, copies, output = directory / "base.docx", directory / "copies", directory / "out.docx"
            copies.mkdir()
            write_docx(base, [table(initial, paragraph("June"))])
            url = "https://example.org/plan"
            write_docx(copies / "a.docx", [table(revised, paragraph("June"))],
                       link_id="rId7", link_target=url)
            write_docx(copies / "b.docx", [table(initial, paragraph("July"))])

            result = subprocess.run(
                [sys.executable, "-X", "utf8", str(ROOT / "run_merge.py"), str(base),
                 str(copies), "-o", str(output), "--authors", "Alice", "Bob"],
                capture_output=True, encoding="utf-8", timeout=30,
            )
            self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
            with ZipFile(output) as package:
                doc = etree.fromstring(package.read("word/document.xml"))
                comments = etree.fromstring(package.read("word/comments.xml"))
                rels = etree.fromstring(package.read("word/_rels/document.xml.rels"))
            ns = {"w": WORD_NS, "r": OFFICE_REL}
            cells = doc.xpath("//w:tr/w:tc", namespaces=ns)
            self.assertEqual([["".join(p.itertext()) for p in c.findall(f"{{{WORD_NS}}}p")]
                              for c in cells], [["Scope", "Approved"], ["July"]])
            link, = cells[0].xpath(".//w:hyperlink[w:r/w:rPr/w:b]", namespaces=ns)
            rid = link.get(f"{{{OFFICE_REL}}}id")
            self.assertEqual({r.get("Id"): r.get("Target") for r in rels}[rid], url)
            authors = {c.get(f"{{{WORD_NS}}}id"): c.get(f"{{{WORD_NS}}}author") for c in comments}
            for cell, author in zip(cells, ("Alice", "Bob")):
                ref, = cell.xpath(".//w:commentReference/@w:id", namespaces=ns)
                self.assertEqual(authors[ref].split(" [")[0], author)
            self.assertIn("冲突数量: 0", (directory / "out_conflicts.txt").read_text(encoding="utf-8"))

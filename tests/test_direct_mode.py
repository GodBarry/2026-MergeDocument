from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from lxml import etree

from mddm import run_merge
from mddm.multi_copy_merger import MultiCopyMerger
from test_merge_regressions import WORD_NS, paragraph, write_docx


class DirectModeTests(unittest.TestCase):
    def test_cli_compares_whole_documents_and_keeps_author_and_position(self):
        heading = '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Scope</w:t></w:r></w:p>'
        with TemporaryDirectory() as folder:
            directory = Path(folder)
            base, copies, output = directory / "base.docx", directory / "copies", directory / "out.docx"
            copies.mkdir()
            original = [heading, paragraph("A"), paragraph("B")]
            write_docx(base, original)
            write_docx(copies / "a.docx", [heading, paragraph("Alice edit"), original[2]])
            write_docx(copies / "b.docx", original + [paragraph("Bob first"), paragraph("Bob second")])
            args = ["mddm-merge", str(base), str(copies), "-o", str(output),
                    "--diff-mode", "direct", "--authors", "Alice", "Bob"]
            with patch.object(sys, "argv", args), redirect_stdout(StringIO()), \
                    patch.object(MultiCopyMerger, "_match_all_headings", side_effect=AssertionError("anchor matching")):
                run_merge.main()

            with ZipFile(output) as package:
                root = etree.fromstring(package.read("word/document.xml"))
                comments = etree.fromstring(package.read("word/comments.xml"))
            ns = {"w": WORD_NS}
            paras = root.xpath("w:body/w:p", namespaces=ns)
            self.assertEqual(["".join(p.xpath(".//w:t/text()", namespaces=ns)) for p in paras],
                             ["Scope", "Alice edit", "B", "Bob first", "Bob second"])
            authors = {node.get(f"{{{WORD_NS}}}id"): node.get(f"{{{WORD_NS}}}author") for node in comments}
            for pos, expected_author in ((1, "Alice"), (3, "Bob")):
                ref, = paras[pos].xpath(".//w:commentReference/@w:id", namespaces=ns)
                self.assertEqual(authors[ref].split(" [")[0], expected_author)
            self.assertIn("冲突数量: 0", (directory / "out_conflicts.txt").read_text(encoding="utf-8"))

from pathlib import Path
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile

from lxml import etree

from test_merge_regressions import ROOT, WORD_NS, paragraph, table, write_docx


class HeadingLayoutTests(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)
        self.copies = self.folder / "副本"
        self.copies.mkdir()
        self.base = self.folder / "原稿.docx"
        self.output = self.folder / "合稿.docx"

    def merge(self, *options):
        return subprocess.run(
            [sys.executable, "-X", "utf8", "-m", "mddm.run_merge", str(self.base),
             str(self.copies), "-o", str(self.output), *options],
            cwd=ROOT, capture_output=True, encoding="utf-8", timeout=30,
        )

    def test_heading_after_blank_and_table_preserves_body_and_bookmarks(self):
        heading = ('<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>'
                   '<w:bookmarkStart w:id="1" w:name="WorkPlan"/>'
                   '<w:r><w:t>第四章 </w:t></w:r>'
                   '<w:r><w:rPr><w:b/></w:rPr><w:t>工程安排</w:t></w:r>'
                   '<w:bookmarkEnd w:id="1"/></w:p>')
        blocks = [paragraph(""), table([["负责人"]]), paragraph("本周验收预算为十二万元。"),
                  heading, paragraph("项目已验收。")]
        write_docx(self.base, blocks)
        shutil.copyfile(self.base, self.copies / "部门.docx")
        result = self.merge("--auto-fix-headings")
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        with ZipFile(self.output) as package:
            root = etree.fromstring(package.read("word/document.xml"))
        paragraphs = root.xpath("w:body/w:p", namespaces={"w": WORD_NS})
        self.assertEqual(["".join(p.itertext()) for p in paragraphs],
                         ["", "本周验收预算为十二万元。", "第一章 工程安排", "项目已验收。"])
        heading = paragraphs[2]
        for local_name in ("bookmarkStart", "bookmarkEnd", "b"):
            self.assertEqual(len(heading.findall(f".//{{{WORD_NS}}}{local_name}")), 1)

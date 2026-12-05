"""Verify fictional tender generation through its public API and CLI."""

import hashlib
import json
import re
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree as E

from examples.generate_sample import NS, REQUIREMENTS, build_samples, paragraph, q
from tender_docx import TenderError, generate_docx


def xml_member(path, name="word/document.xml"):
    with ZipFile(path) as archive:
        return E.fromstring(archive.read(name))


def texts(path):
    return xml_member(path).xpath("//w:t/text()", namespaces=NS)


class GenerationTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix="tender-generate-")
        self.root = Path(self.temp.name)
        paths = build_samples(self.root / "inputs")
        self.technical = Path(paths["technical"])
        self.solicitation = Path(paths["solicitation"])
        self.originals = {p: p.read_bytes() for p in (self.technical, self.solicitation)}

    def tearDown(self):
        self.temp.cleanup()

    def generate(self, name="result", config=None):
        return generate_docx(self.technical, self.solicitation, self.root / name, config=config)

    def assert_sources_preserved(self):
        for path, original in self.originals.items():
            self.assertEqual(path.read_bytes(), original)

    def test_catalogs_and_star_rows_preserve_real_evidence(self):
        result = self.generate()
        self.assertEqual([c["title"] for c in result["catalogs"]["figures"]], ["系统架构示意图", "服务处理流程示意图"])
        self.assertEqual([c["title"] for c in result["catalogs"]["tables"]], ["功能配置清单", "服务安排"])
        requirements = result["requirements"]
        self.assertEqual(len(requirements), 4, "A star in a separate table cell must retain its row requirement")
        self.assertTrue(all(text in " ".join(r["text"] for r in requirements) for text in REQUIREMENTS))
        answered = requirements[0]
        self.assertEqual(answered["status"], "已定位应答")
        self.assertEqual(answered["chapter_refs"][0]["chapter_number"], "2.1")
        self.assertEqual(answered["chapter_refs"][0]["chapter_title"], "质保服务")
        self.assertTrue(answered["evidence"])
        self.assertEqual([r["status"] for r in requirements[1:]], ["待补充应答"] * 3,
                         "Missing, ambiguous and heading-only matches need an explicit unresolved result")
        self.assert_sources_preserved()

    def test_same_document_page_references_and_original_technical_content(self):
        self.generate()
        revised = self.root / "result" / "technical_with_catalogs.docx"
        node = xml_member(revised)
        names = node.xpath("//w:bookmarkStart/@w:name", namespaces=NS)
        codes = node.xpath("//w:instrText/text() | //w:fldSimple/@w:instr", namespaces=NS)
        page_refs = [re.search(r"PAGEREF\s+(\S+)", code).group(1) for code in codes if re.search(r"PAGEREF\s+(\S+)", code)]
        self.assertEqual(len(page_refs), 4)
        self.assertEqual(len(set(page_refs)), 4)
        self.assertTrue(set(page_refs).issubset(set(names)))
        for name in page_refs:
            bookmark = node.xpath("//w:bookmarkStart[@w:name=$name]", name=name, namespaces=NS)[0]
            self.assertIn("SEQ", " ".join(bookmark.getparent().xpath(".//w:instrText/text() | .//w:fldSimple/@w:instr", namespaces=NS)))
        settings = xml_member(revised, "word/settings.xml")
        self.assertTrue(settings.xpath("//w:updateFields", namespaces=NS))
        original = texts(self.technical)
        generated = iter(texts(revised))
        self.assertTrue(all(any(value == candidate for candidate in generated) for value in original))
        with ZipFile(self.technical) as source, ZipFile(revised) as output:
            for name in source.namelist():
                if name.startswith("word/media/"):
                    self.assertEqual(source.read(name), output.read(name))
        self.assert_sources_preserved()

    def test_explicit_match_and_custom_reference_template(self):
        initial = self.generate("initial")
        from tender_docx import inspect_docx
        inventory = inspect_docx(self.technical)["inventory"]
        evidence = next(p for p in inventory["paragraphs"] if p["text"] == REQUIREMENTS[2] + " 用户可按时间筛选日志。")
        result = self.generate("explicit", config={
            "schema_version": 1,
            "reference_template": "参见第{chapter_number}节《{chapter_title}》",
            "technical_sha256": hashlib.sha256(self.originals[self.technical]).hexdigest(),
            "solicitation_sha256": hashlib.sha256(self.originals[self.solicitation]).hexdigest(),
            "response_matches": [{"requirement_id": "req:3", "requirement_text": initial["requirements"][2]["requirement_text"],
                                  "evidence": [{"paragraph_id": evidence["id"], "expected_text": evidence["text"]}]}],
        })
        answered = result["requirements"][2]
        self.assertEqual(answered["status"], "已定位应答")
        self.assertEqual(answered["chapter_refs"][0]["chapter_number"], "1.2")
        output_text = "".join(texts(self.root / "explicit" / "responses.docx"))
        self.assertIn("参见第1.2节《日志功能》", output_text)
        self.assert_sources_preserved()

    def rewrite(self, source, mutate):
        with ZipFile(source) as archive:
            values = {name: archive.read(name) for name in archive.namelist()}
        mutate(values)
        with ZipFile(source, "w", ZIP_DEFLATED) as archive:
            for name, value in values.items():
                archive.writestr(name, value)
        self.originals[source] = source.read_bytes()

    def test_separate_star_cell_matches_requirement_without_clause_column(self):
        def add_response(values):
            node = E.fromstring(values["word/document.xml"])
            body = node.find("w:body", NS)
            body.insert(len(body) - 1, paragraph(REQUIREMENTS[1] + " 备份任务于每日零时执行。"))
            values["word/document.xml"] = E.tostring(node, encoding="UTF-8")
        self.rewrite(self.technical, add_response)
        result = self.generate()
        response = result["requirements"][1]
        self.assertEqual(response["requirement_text"], REQUIREMENTS[1])
        self.assertEqual(response["status"], "已定位应答")
        self.assert_sources_preserved()

    def test_native_star_bullet_and_unicode_symbol_are_both_requirements(self):
        def add_stars(values):
            node = E.fromstring(values["word/document.xml"])
            body = node.find("w:body", NS)
            bullet = paragraph("系统应支持按月生成统计报表。")
            props = E.Element(q("pPr"))
            num = E.SubElement(props, q("numPr"))
            E.SubElement(num, q("ilvl"), {q("val"): "0"})
            E.SubElement(num, q("numId"), {q("val"): "2"})
            bullet.insert(0, props)
            body.insert(len(body) - 1, bullet)
            symbol = paragraph("系统应支持统一用户授权管理。")
            run = E.Element(q("r"))
            E.SubElement(run, q("sym"), {q("font"): "Arial Unicode MS", q("char"): "2605"})
            symbol.insert(0, run)
            body.insert(len(body) - 1, symbol)
            values["word/document.xml"] = E.tostring(node, encoding="UTF-8")
            numbering = E.fromstring(values["word/numbering.xml"])
            abstract = E.Element(q("abstractNum"), {q("abstractNumId"): "1"})
            level = E.SubElement(abstract, q("lvl"), {q("ilvl"): "0"})
            E.SubElement(level, q("start"), {q("val"): "1"})
            E.SubElement(level, q("numFmt"), {q("val"): "bullet"})
            E.SubElement(level, q("lvlText"), {q("val"): "★"})
            numbering.insert(1, abstract)
            num = E.SubElement(numbering, q("num"), {q("numId"): "2"})
            E.SubElement(num, q("abstractNumId"), {q("val"): "1"})
            values["word/numbering.xml"] = E.tostring(numbering, encoding="UTF-8")
        self.rewrite(self.solicitation, add_stars)
        result = self.generate()
        self.assertEqual(len(result["requirements"]), 6)
        self.assertEqual([item["requirement_text"] for item in result["requirements"][-2:]],
                         ["系统应支持按月生成统计报表。", "系统应支持统一用户授权管理。"])
        self.assert_sources_preserved()

    def test_requirement_restatement_and_negative_text_remain_pending(self):
        def mutate_technical(values):
            node = E.fromstring(values["word/document.xml"])
            p = next(p for p in node.findall(".//w:p", NS) if REQUIREMENTS[0] in "".join(p.xpath(".//w:t/text()", namespaces=NS)))
            p.getparent().replace(p, paragraph(REQUIREMENTS[0]))
            values["word/document.xml"] = E.tostring(node, encoding="UTF-8")
        self.rewrite(self.technical, mutate_technical)
        result = self.generate("restatement")
        self.assertEqual(result["requirements"][0]["status"], "待补充应答")
        def negative_technical(values):
            node = E.fromstring(values["word/document.xml"])
            p = next(p for p in node.findall(".//w:p", NS) if REQUIREMENTS[0] in "".join(p.xpath(".//w:t/text()", namespaces=NS)))
            p.getparent().replace(p, paragraph(REQUIREMENTS[0] + " 当前方案不提供该项服务。"))
            values["word/document.xml"] = E.tostring(node, encoding="UTF-8")
        self.rewrite(self.technical, negative_technical)
        result = self.generate("negative")
        self.assertEqual(result["requirements"][0]["status"], "待补充应答")
        self.assert_sources_preserved()

    def test_cli_and_existing_output_refusal(self):
        command = [sys.executable, "-m", "tender_docx", "generate", "--technical", str(self.technical),
                   "--solicitation", str(self.solicitation), "--output-dir", str(self.root / "cli")]
        cwd = Path(__file__).resolve().parents[1]
        proc = subprocess.run(command, cwd=cwd, text=True, capture_output=True, check=False)
        self.assertEqual(proc.returncode, 0, proc.stdout + proc.stderr)
        self.assertEqual(len(json.loads(proc.stdout)["requirements"]), 4)
        sentinel = self.root / "cli" / "keep.txt"
        sentinel.write_text("user data", encoding="utf-8")
        with self.assertRaises(TenderError):
            self.generate("cli")
        self.assertEqual(sentinel.read_text(), "user data")
        self.assert_sources_preserved()


if __name__ == "__main__":
    unittest.main()

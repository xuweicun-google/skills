"""Reject malformed or signed input rather than treating it as a clean DOCX."""

import hashlib
import tempfile
import unittest
import zipfile
from pathlib import Path

from lxml import etree as ET

from fixtures import NS, W, build_docx, members, profile
from tender_docx import TenderError, check_docx, modify_docx


class PackageSafetyTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory(prefix="tender-package-")
        self.root = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def write_package(self, name, values):
        path = self.root / name
        with zipfile.ZipFile(path, "x", compression=zipfile.ZIP_DEFLATED) as z:
            for member, value in values.items():
                z.writestr(member, value)
        return path

    def test_named_members_without_word_roots_are_not_valid(self):
        source = self.write_package("fake.docx", {"word/document.xml": b"<foo/>", "[Content_Types].xml": b"<foo/>"})
        with self.assertRaises(TenderError) as raised:
            check_docx(source, {"schema_version": 1})
        self.assertEqual(raised.exception.code, "INVALID_DOCX")

    def test_unsafe_member_is_rejected_without_extraction(self):
        source = build_docx(self.root / "clean.docx")
        values = members(source)
        values["../escape.txt"] = b"not allowed"
        malformed = self.write_package("unsafe.docx", values)
        with self.assertRaises(TenderError):
            check_docx(malformed, profile())
        self.assertFalse((self.root.parent / "escape.txt").exists())

    def test_external_entity_document_is_rejected(self):
        source = build_docx(self.root / "clean.docx")
        values = members(source)
        sentinel = self.root / "sentinel.txt"
        sentinel.write_text("private sentinel", encoding="utf-8")
        doc = values["word/document.xml"].decode()
        doc = doc[doc.index("?>") + 2:] if doc.startswith("<?xml") else doc
        doc = f'<!DOCTYPE w:document [<!ENTITY secret SYSTEM "{sentinel.as_uri()}">]>' + doc
        values["word/document.xml"] = doc.encode()
        malformed = self.write_package("entity.docx", values)
        with self.assertRaises(TenderError) as raised:
            check_docx(malformed, profile())
        self.assertEqual(raised.exception.code, "INVALID_DOCX")
        self.assertNotIn("private sentinel", str(raised.exception))

    def test_signed_document_is_readable_but_not_rewritten(self):
        source = build_docx(self.root / "clean.docx")
        values = members(source)
        values["_xmlsignatures/sig1.xml"] = b"<Signature/>"
        signed = self.write_package("signed.docx", values)
        report = check_docx(signed, profile())
        self.assertTrue(any(f["code"] == "SIGNED_PACKAGE" for f in report["findings"]))
        before = signed.read_bytes()
        with self.assertRaises(TenderError) as raised:
            modify_docx(signed, profile(), self.root / "output", expected_sha256=hashlib.sha256(before).hexdigest())
        self.assertEqual(raised.exception.code, "SIGNED_PACKAGE")
        self.assertEqual(signed.read_bytes(), before)
        self.assertFalse((self.root / "output").exists())

    def test_cell_unique_or_final_paragraph_cannot_be_deleted_or_moved_away(self):
        clean = build_docx(self.root / "clean.docx")
        for case in ["unique-delete", "final-delete", "final-move"]:
            with self.subTest(case=case):
                values = members(clean)
                document = ET.fromstring(values["word/document.xml"])
                cell = document.xpath("//w:tc", namespaces=NS)[0]
                first = cell.find("w:p", NS)
                target_text = "参数"
                if case != "unique-delete":
                    first.find("w:r/w:t", NS).text = "前置说明"
                    nested = ET.SubElement(cell, f"{{{W}}}tbl")
                    nested_cell = ET.SubElement(ET.SubElement(nested, f"{{{W}}}tr"), f"{{{W}}}tc")
                    nested_paragraph = ET.SubElement(nested_cell, f"{{{W}}}p")
                    ET.SubElement(ET.SubElement(nested_paragraph, f"{{{W}}}r"), f"{{{W}}}t").text = "嵌套表格"
                    final = ET.SubElement(cell, f"{{{W}}}p")
                    ET.SubElement(ET.SubElement(final, f"{{{W}}}r"), f"{{{W}}}t").text = "单元格末尾文本"
                    target_text = "单元格末尾文本"
                values["word/document.xml"] = ET.tostring(document, xml_declaration=True, encoding="UTF-8", standalone=True)
                source = self.write_package(case + ".docx", values)
                before = source.read_bytes()
                report = check_docx(source, {"schema_version": 1})
                paragraph = next(p for p in report["inventory"]["paragraphs"] if p["text"] == target_text)
                operation = {"op": "delete_paragraph", "paragraph_id": paragraph["id"], "expected_text": target_text}
                if case == "final-move":
                    leading = next(p for p in report["inventory"]["paragraphs"] if p["text"] == "前置说明")
                    operation.update(op="move_before", target_id=leading["id"], target_expected_text=leading["text"])
                digest = hashlib.sha256(before).hexdigest()
                edits = {"source_sha256": digest, "operations": [operation]}
                output = self.root / (case + "-output")
                with self.assertRaises(TenderError) as raised:
                    modify_docx(source, {"schema_version": 1}, output, expected_sha256=digest, edits=edits)
                self.assertEqual(raised.exception.code, "UNSAFE_TEXT_EDIT")
                self.assertEqual(source.read_bytes(), before)
                self.assertFalse(output.exists())

    def test_legacy_vml_picture_reports_unsupported_image_inventory(self):
        clean = build_docx(self.root / "clean.docx")
        values = members(clean)
        document = ET.fromstring(values["word/document.xml"])
        legacy = ET.fromstring(f'''<w:p xmlns:w="{W}"
            xmlns:v="urn:schemas-microsoft-com:vml"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
          <w:r><w:pict><v:shape id="legacy-fixture" type="#_x0000_t75" style="width:12pt;height:12pt">
            <v:imagedata r:id="rIdImage"/></v:shape></w:pict></w:r></w:p>''')
        body = document.find("w:body", NS)
        body.insert(len(body) - 1, legacy)
        values["word/document.xml"] = ET.tostring(document, xml_declaration=True, encoding="UTF-8", standalone=True)
        source = self.write_package("legacy.docx", values)
        before = source.read_bytes()
        report = check_docx(source, {"schema_version": 1})
        warnings = [f for f in report["findings"] if f["code"] == "UNSUPPORTED_LEGACY_IMAGE"]
        self.assertEqual(len(warnings), 1)
        self.assertEqual(warnings[0]["severity"], "warning")
        self.assertTrue(warnings[0]["location"].startswith("word/document.xml:p:"))
        self.assertEqual(source.read_bytes(), before)


if __name__ == "__main__":
    unittest.main()

"""Google import wrappers can be removed without flattening their content."""
import tempfile
import unittest
import zipfile
from pathlib import Path

from lxml import etree as E

from tender_docx.core import TenderError, check_docx, modify_docx
from tests.fixtures import NS, W, build_docx, members, sha256, xml


def q(name):
    return f"{{{W}}}{name}"


def control(tag, children, *, extra_property=None, end_property=None, extra_child=None):
    node = E.Element(q("sdt"))
    props = E.SubElement(node, q("sdtPr"))
    E.SubElement(props, q("rPr"))
    E.SubElement(props, q("tag"), {q("val"): tag})
    E.SubElement(props, q("id"), {q("val"): "42"})
    if extra_property:
        E.SubElement(props, q(extra_property))
    if end_property:
        E.SubElement(E.SubElement(node, q("sdtEndPr")), q(end_property))
    content = E.SubElement(node, q("sdtContent"))
    for child in children:
        content.append(child)
    if extra_child:
        E.SubElement(node, q(extra_child))
    return node


def write_document(path, root):
    data = members(path)
    data["word/document.xml"] = E.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as out:
        for name, content in data.items():
            out.writestr(name, content)


class ContentControlTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.source = build_docx(self.root / "source.docx")
        self.profile = {"schema_version": 1, "content_controls": {"unwrap_google_rdk": True}}

    def test_check_reports_source_locations_and_tags_without_unwrapping(self):
        root = xml(self.source)
        body = root.find("w:body", NS)
        body.insert(0, control("goog_rdk_source", [body[0]]))
        write_document(self.source, root)
        before = self.source.read_bytes()
        report = check_docx(self.source, {"schema_version": 1})
        findings = [f for f in report["findings"] if f["code"] == "CONTENT_CONTROL_PRESENT"]
        self.assertEqual(len(findings), 1)
        self.assertEqual(findings[0]["count"], 1)
        self.assertEqual(findings[0]["tag"], "goog_rdk_source")
        self.assertEqual(findings[0]["location"], "word/document.xml:sdt:0")
        self.assertTrue(findings[0]["unwrap_safe"])
        self.assertEqual(self.source.read_bytes(), before)

    def test_nested_google_unwrap_preserves_nodes_fields_media_and_tails(self):
        root = xml(self.source)
        body = root.find("w:body", NS)
        original_nodes = list(body)[:-1]
        inner = control("goog_rdk_nested", [original_nodes[0]])
        inner.find("w:sdtContent", NS).text = "\n  "
        inner.tail = "\n    "
        wrapped = control("goog_rdk_outer", [inner, *original_nodes[1:]])
        wrapped.find("w:sdtContent", NS).text = "\n "
        wrapped.tail = "\n      "
        body.insert(0, wrapped)
        write_document(self.source, root)
        source_bytes, source_members = self.source.read_bytes(), members(self.source)
        before = xml(self.source)
        expected = [E.tostring(n, method="c14n") for n in wrapped.find("w:sdtContent", NS) if n is not inner]
        texts = before.xpath(".//w:t/text() | .//w:delText/text() | .//w:instrText/text()", namespaces=NS)
        result = modify_docx(self.source, self.profile, self.root / "bundle", expected_sha256=sha256(self.source))
        revised = self.root / "bundle" / "revised.docx"
        after = xml(revised)
        self.assertFalse(after.findall(".//w:sdt", NS))
        self.assertEqual(after.xpath(".//w:t/text() | .//w:delText/text() | .//w:instrText/text()", namespaces=NS), texts)
        out_body = after.find("w:body", NS)
        self.assertEqual(out_body.text, "\n \n  ")
        self.assertEqual(out_body[0].tail, "\n    ")
        self.assertEqual([E.tostring(n, method="c14n") for n in list(out_body)[1:-2]], expected[:-1])
        # The last preserved paragraph receives the removed outer wrapper tail.
        self.assertTrue(list(out_body)[-2].tail.endswith("\n      "))
        out_members = members(revised)
        for name, content in source_members.items():
            if name != "word/document.xml":
                self.assertEqual(out_members[name], content)
        self.assertEqual(self.source.read_bytes(), source_bytes)
        self.assertEqual((self.root / "bundle" / "source.docx").read_bytes(), source_bytes)
        self.assertEqual(sum(o["op"] == "unwrap_google_rdk" for o in result["operations"]), 2)
        self.assertFalse(check_docx(revised, self.profile)["inventory"]["content_controls"])

    def test_bound_locked_placeholder_and_unknown_controls_are_retained(self):
        root = xml(self.source)
        body = root.find("w:body", NS)
        paragraphs = list(body)[:4]
        protected = []
        for index, prop in enumerate(["dataBinding", "lock", "placeholder"]):
            p = paragraphs[index]
            wrapped = control(f"goog_rdk_protected_{index}", [p], extra_property=prop)
            body.insert(index, wrapped)
            protected.append(wrapped)
        other = control("customer_owned_control", [paragraphs[3]])
        body.insert(3, other)
        protected.append(other)
        write_document(self.source, root)
        original_bytes = self.source.read_bytes()
        originals = [E.tostring(n, method="c14n") for n in protected]
        result = modify_docx(self.source, self.profile, self.root / "bundle", expected_sha256=sha256(self.source))
        revised = self.root / "bundle" / "revised.docx"
        self.assertEqual([E.tostring(n, method="c14n") for n in xml(revised).findall(".//w:sdt", NS)], originals)
        findings = [f for f in check_docx(revised, self.profile)["findings"] if f["code"] == "CONTENT_CONTROL_PRESENT"]
        self.assertEqual(len(findings), 4)
        self.assertTrue(all(not f["unwrap_safe"] and f["severity"] == "warning" for f in findings))
        self.assertTrue(all(o["op"] == "retain_content_control" for o in result["operations"]))
        self.assertEqual(self.source.read_bytes(), original_bytes)

    def test_special_wrapper_and_end_properties_are_not_silently_discarded(self):
        for case in ["sdtEndPr", "top_level", "attribute"]:
            with self.subTest(case=case):
                source = build_docx(self.root / f"{case}.docx")
                root = xml(source)
                body = root.find("w:body", NS)
                wrapped = control("goog_rdk_special", [body[0]], end_property="lock" if case == "sdtEndPr" else None, extra_child="customXml" if case == "top_level" else None)
                if case == "attribute":
                    wrapped.set(q("custom"), "retain")
                body.insert(0, wrapped)
                write_document(source, root)
                expected = E.tostring(wrapped, method="c14n")
                modify_docx(source, self.profile, self.root / (case + "-bundle"), expected_sha256=sha256(source))
                actual = xml(self.root / (case + "-bundle") / "revised.docx").find(".//w:sdt", NS)
                self.assertEqual(E.tostring(actual, method="c14n"), expected)

    def test_content_control_config_rejects_unknown_or_nonboolean_options(self):
        for cfg in [{"unwrap_all": True}, {"unwrap_google_rdk": "true"}, {}]:
            with self.subTest(cfg=cfg), self.assertRaises(TenderError) as error:
                check_docx(self.source, {"schema_version": 1, "content_controls": cfg})
            self.assertEqual(error.exception.code, "INVALID_CONFIG")

    def test_protected_ancestor_preserves_the_entire_control_subtree(self):
        root = xml(self.source)
        body = root.find("w:body", NS)
        inner = control("goog_rdk_safe_inner", [body[0]])
        outer = control("goog_rdk_locked_outer", [inner], extra_property="lock")
        body.insert(0, outer)
        write_document(self.source, root)
        expected, source_bytes = E.tostring(outer, method="c14n"), self.source.read_bytes()
        result = modify_docx(self.source, self.profile, self.root / "bundle", expected_sha256=sha256(self.source))
        revised = self.root / "bundle" / "revised.docx"
        self.assertEqual(E.tostring(xml(revised).find(".//w:sdt", NS), method="c14n"), expected)
        controls = check_docx(revised, self.profile)["inventory"]["content_controls"]
        self.assertEqual(len(controls), 2)
        self.assertTrue(all(not item["unwrap_safe"] for item in controls))
        self.assertTrue(all(op["op"] == "retain_content_control" for op in result["operations"]))
        self.assertEqual(self.source.read_bytes(), source_bytes)

    def test_unknown_or_revision_run_properties_preserve_opaque_metadata(self):
        for case in ["extension_payload", "extension_attribute", "revision"]:
            with self.subTest(case=case):
                source = build_docx(self.root / (case + ".docx"))
                root = xml(source)
                body = root.find("w:body", NS)
                wrapper = control("goog_rdk_opaque", [body[0]])
                rpr = wrapper.find("w:sdtPr/w:rPr", NS)
                if case == "extension_payload":
                    E.SubElement(rpr, "{urn:fixture:extension}payload").text = "opaque metadata retained"
                elif case == "extension_attribute":
                    E.SubElement(rpr, q("rFonts"), {q("ascii"): "Arial", "{urn:fixture:extension}flag": "retain"})
                else:
                    E.SubElement(E.SubElement(rpr, q("rPrChange")), q("rPr"))
                body.insert(0, wrapper)
                write_document(source, root)
                expected, source_bytes = E.tostring(wrapper, method="c14n"), source.read_bytes()
                modify_docx(source, self.profile, self.root / (case + "-bundle"), expected_sha256=sha256(source))
                revised = self.root / (case + "-bundle") / "revised.docx"
                self.assertEqual(E.tostring(xml(revised).find(".//w:sdt", NS), method="c14n"), expected)
                self.assertFalse(check_docx(revised, self.profile)["inventory"]["content_controls"][0]["unwrap_safe"])
                self.assertEqual(source.read_bytes(), source_bytes)


if __name__ == "__main__":
    unittest.main()

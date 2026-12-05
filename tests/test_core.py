"""Behavioral checks for safety and real document transformations."""

import copy
import tempfile
import unittest
import zipfile
from pathlib import Path

from lxml import etree as ET

from tender_docx import TenderError, check_docx, inspect_docx, modify_docx
from fixtures import (NS, W, append_user_paragraph, build_docx, field_codes,
                      members, profile, sha256, text_nodes, xml)


class CoreTest(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix="tender-docx-test-")
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.source = build_docx(self.root / "source.docx")
        self.profile = profile()

    def revise(self, name="output", *, edits=None, config=None):
        result = modify_docx(self.source, config or self.profile, self.root / name,
                             expected_sha256=sha256(self.source), edits=edits)
        return self.root / name / "revised.docx", result

    def paragraph(self, snapshot, text):
        entries = snapshot.get("inventory", snapshot)["paragraphs"]
        return next(item for item in entries if item["text"] == text)

    def rewrite_xml_part(self, part, change):
        data = members(self.source)
        root = ET.fromstring(data[part])
        change(root)
        data[part] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        with zipfile.ZipFile(self.source, "w", compression=zipfile.ZIP_DEFLATED) as archive:
            for name, value in data.items():
                archive.writestr(name, value)

    def effective_heading_format(self, path, title):
        root = xml(path)
        paragraph = next(p for p in root.xpath("//w:p", namespaces=NS)
                         if "".join(p.xpath(".//w:t/text()", namespaces=NS)) == title)
        styles = {s.get(f"{{{W}}}styleId"): s for s in xml(path, "word/styles.xml").findall("w:style", NS)}
        style_id = paragraph.find("w:pPr/w:pStyle", NS).get(f"{{{W}}}val")
        chain = []
        while style_id in styles:
            style = styles[style_id]
            chain.append(style)
            based_on = style.find("w:basedOn", NS)
            style_id = based_on.get(f"{{{W}}}val") if based_on is not None else None
        result = {"spacing": {}, "pageBreakBefore": None, "color": None}
        for node in list(reversed(chain)) + [paragraph]:
            spacing = node.find("w:pPr/w:spacing", NS)
            if spacing is not None:
                result["spacing"].update(spacing.attrib)
            page_break = node.find("w:pPr/w:pageBreakBefore", NS)
            if page_break is not None:
                result["pageBreakBefore"] = page_break.get(f"{{{W}}}val", "1")
            color = node.find("w:rPr/w:color", NS)
            if color is not None:
                result["color"] = color.get(f"{{{W}}}val")
        direct_color = paragraph.find("w:r/w:rPr/w:color", NS)
        if direct_color is not None:
            result["color"] = direct_color.get(f"{{{W}}}val")
        return result

    def test_check_is_read_only_and_reports_actionable_inventory(self):
        initial = self.source.read_bytes()
        config = copy.deepcopy(self.profile)
        config["required_sections"] = [{"title": "不存在的服务承诺", "level": 1}]
        report = check_docx(self.source, config)
        self.assertEqual(self.source.read_bytes(), initial)
        self.assertEqual(report["source"]["sha256"], sha256(self.source))
        self.assertGreater(report["summary"]["error"], 0)
        self.assertTrue(report["findings"])
        self.assertIn("短句待判断", [p["text"] for p in report["inventory"]["paragraphs"]])
        self.assertTrue(report["inventory"]["tables"])
        self.assertTrue(report["inventory"]["images"])
        for finding in report["findings"]:
            self.assertTrue({"code", "severity", "message", "location"}.issubset(finding))

    def test_formatting_preserves_source_content_structures_and_media(self):
        initial = self.source.read_bytes()
        original_members = members(self.source)
        before_text = text_nodes(self.source)
        revised, manifest = self.revise()
        self.assertEqual(initial, self.source.read_bytes())
        self.assertEqual(initial, (revised.parent / "source.docx").read_bytes())
        self.assertEqual(text_nodes(revised), before_text)
        self.assertEqual(field_codes(revised), field_codes(self.source))
        after_members = members(revised)
        for name, value in original_members.items():
            if name.endswith(".rels") or name.startswith("word/media/") or name == "docProps/custom.xml":
                self.assertEqual(value, after_members[name], name)
        for expression in ["//w:bookmarkStart", "//w:bookmarkEnd", "//w:ins", "//w:del", "//w:hyperlink"]:
            original = xml(self.source).xpath(expression, namespaces=NS)
            output = xml(revised).xpath(expression, namespaces=NS)
            self.assertEqual(len(original), len(output), expression)
            # Font edits may add run properties; text and attributes must survive.
            self.assertEqual([dict(e.attrib) for e in original], [dict(e.attrib) for e in output])
            self.assertEqual(["".join(e.itertext()) for e in original], ["".join(e.itertext()) for e in output])
        self.assertEqual(manifest["layout_validation"], "not_performed")
        self.assertTrue((revised.parent / "manifest.json").is_file())

    def test_fonts_cover_main_header_styles_and_numbering_without_rewriting_text(self):
        revised, _ = self.revise()
        for part in ["word/document.xml", "word/header1.xml"]:
            root = xml(revised, part)
            for run in root.xpath("//w:r[w:t or w:delText or w:instrText]", namespaces=NS):
                fonts = run.find("w:rPr/w:rFonts", NS)
                self.assertIsNotNone(fonts, part)
                self.assertEqual(fonts.get(f"{{{W}}}eastAsia"), "宋体")
                for attribute in ["ascii", "hAnsi", "cs"]:
                    self.assertEqual(fonts.get(f"{{{W}}}{attribute}"), "Times New Roman")
                self.assertFalse(any(ET.QName(name).localname.endswith("Theme") for name in fonts.attrib))
        for part in ["word/document.xml", "word/header1.xml", "word/styles.xml", "word/numbering.xml"]:
            for bold in xml(revised, part).xpath("//w:b | //w:bCs", namespaces=NS):
                self.assertIn(bold.get(f"{{{W}}}val"), {"0", "false", "off"}, part)
        self.assertEqual(text_nodes(revised, "word/header1.xml"), text_nodes(self.source, "word/header1.xml"))

    def test_table_indent_zero_overrides_inheritance_without_altering_body_indent(self):
        revised, _ = self.revise()
        for paragraph in xml(revised).xpath("//w:tc//w:p", namespaces=NS):
            indent = paragraph.find("w:pPr/w:ind", NS)
            self.assertIsNotNone(indent)
            self.assertEqual(indent.get(f"{{{W}}}firstLine"), "0")
            for key in ["firstLineChars", "hanging", "hangingChars"]:
                self.assertIn(indent.get(f"{{{W}}}{key}"), {None, "0"})
        before = xml(self.source, "word/styles.xml").xpath("//w:style[@w:styleId='Normal']/w:pPr/w:ind/@w:firstLine", namespaces=NS)
        after = xml(revised, "word/styles.xml").xpath("//w:style[@w:styleId='Normal']/w:pPr/w:ind/@w:firstLine", namespaces=NS)
        self.assertEqual(before, after)

    def test_headings_get_separate_native_counter_and_word_compatible_levels(self):
        revised, _ = self.revise()
        root = xml(revised)
        num_ids = []
        for title in ["项目理解与需求分析", "建设目标", "参数说明"]:
            paragraph = next(p for p in root.xpath("//w:p", namespaces=NS) if "".join(p.xpath(".//w:t/text()", namespaces=NS)) == title)
            prop = paragraph.find("w:pPr/w:numPr", NS)
            self.assertIsNotNone(prop, title)
            num_ids.append(prop.find("w:numId", NS).get(f"{{{W}}}val"))
        self.assertEqual(len(set(num_ids)), 1)
        self.assertNotEqual(num_ids[0], "1", "body list counter must remain separate")
        number_root = xml(revised, "word/numbering.xml")
        abstract_id = number_root.xpath("//w:num[@w:numId=$n]/w:abstractNumId/@w:val", namespaces=NS, n=num_ids[0])[0]
        definition = number_root.xpath("//w:abstractNum[@w:abstractNumId=$n]", namespaces=NS, n=abstract_id)[0]
        self.assertGreaterEqual(len(definition.findall("w:lvl", NS)), 3)
        self.assertFalse(definition.findall(".//w:lvlRestart", NS))
        self.assertEqual(number_root.xpath("//w:num[@w:numId='1']/w:abstractNumId/@w:val", namespaces=NS), ["0"])

    def test_stale_input_and_existing_output_are_rejected_without_side_effects(self):
        initial = self.source.read_bytes()
        target = self.root / "stale"
        with self.assertRaises(TenderError):
            modify_docx(self.source, self.profile, target, expected_sha256="0" * 64)
        self.assertFalse(target.exists())
        existing = self.root / "existing"
        existing.mkdir()
        marker = existing / "user.txt"
        marker.write_text("user-owned")
        with self.assertRaises(TenderError):
            modify_docx(self.source, self.profile, existing, expected_sha256=sha256(self.source))
        self.assertEqual(marker.read_text(), "user-owned")
        self.assertEqual(self.source.read_bytes(), initial)

    def test_late_user_changes_require_refresh_and_are_preserved_in_fresh_revision(self):
        previous = sha256(self.source)
        user_text = append_user_paragraph(self.source)
        new_hash = sha256(self.source)
        self.assertNotEqual(previous, new_hash)
        with self.assertRaises(TenderError):
            modify_docx(self.source, self.profile, self.root / "old-plan", expected_sha256=previous)
        self.assertFalse((self.root / "old-plan").exists())
        revised, _ = self.revise()
        self.assertIn(user_text, text_nodes(revised))
        self.assertEqual(sha256(self.source), new_hash)

    def test_unknown_or_invalid_profile_is_rejected(self):
        for config in [
            {"schema_version": 1, "fontz": {}},
            {"schema_version": 1, "fonts": {"east_asia": "宋体", "latin": "Times New Roman", "bold": "false"}},
            {"schema_version": 1, "headings": {"levels": [{"level": 1, "num_format": "decimal", "num_text": "%2."}]}},
        ]:
            with self.subTest(config=config):
                with self.assertRaises(TenderError):
                    check_docx(self.source, config)

    def test_fragments_are_reported_but_not_automatically_deleted_or_reclassified(self):
        report = check_docx(self.source, self.profile)
        fragment_id = self.paragraph(report, "短句待判断")["id"]
        self.assertTrue(any(f["code"] == "FRAGMENT_CANDIDATE" and f["location"] == fragment_id
                            for f in report["findings"]))
        revised, _ = self.revise()
        snapshot = inspect_docx(revised)
        fragment = self.paragraph(snapshot, "短句待判断")
        self.assertIn(fragment.get("outline_level"), [None, 0])
        self.assertIn("短句待判断", text_nodes(revised))

    def test_explicit_plain_text_edit_and_manual_heading_conversion(self):
        snapshot = inspect_docx(self.source)
        source_hash = sha256(self.source)
        entry = self.paragraph(snapshot, "（1）手工编号待明确")
        edits = {"source_sha256": source_hash, "operations": [{
            "op": "set_heading", "paragraph_id": entry["id"], "expected_text": entry["text"],
            "level": 3, "strip_manual_prefix": True,
        }]}
        revised, _ = self.revise(edits=edits)
        self.assertIn("手工编号待明确", text_nodes(revised))
        self.assertNotIn("（1）手工编号待明确", text_nodes(revised))
        self.assertIn("短句待判断", text_nodes(revised))

    def test_semantic_edit_cannot_destroy_fields_bookmarks_links_or_revisions(self):
        snapshot = inspect_docx(self.source)
        for text in ["保护书签内容", "交叉引用：保护书签内容", "外部参考链接", "用户编辑保留：用户新增修订"]:
            entries = snapshot.get("inventory", snapshot)["paragraphs"]
            matches = [p for p in entries if p["text"].startswith(text)]
            self.assertTrue(matches, text)
            item = matches[0]
            edits = {"source_sha256": sha256(self.source), "operations": [{
                "op": "replace_text", "paragraph_id": item["id"], "expected_text": item["text"], "text": "unsafe",
            }]}
            target = self.root / ("unsafe-" + str(len(text)))
            with self.subTest(text=text):
                with self.assertRaises(TenderError):
                    modify_docx(self.source, self.profile, target, expected_sha256=sha256(self.source), edits=edits)
                self.assertFalse(target.exists())

    def test_caption_insertion_and_conversion_are_formal_and_adjacent(self):
        snapshot = inspect_docx(self.source)
        inventory = snapshot.get("inventory", snapshot)
        label = self.paragraph(snapshot, "图像文字说明")
        edits = {"source_sha256": sha256(self.source), "operations": [
            {"op": "insert_caption", "kind": "table", "target_id": inventory["tables"][0]["id"], "title": "配置要求"},
            {"op": "set_caption", "kind": "figure", "target_id": inventory["images"][0]["id"], "title": "系统关系", "paragraph_id": label["id"], "expected_text": label["text"]},
        ]}
        revised, _ = self.revise(edits=edits)
        body = xml(revised).find("w:body", NS)
        sequence_paragraphs = [p for p in body if p.tag == f"{{{W}}}p" and any("SEQ " in code for code in p.xpath(".//w:instrText/text()", namespaces=NS))]
        self.assertEqual(len(sequence_paragraphs), 2)
        for caption in sequence_paragraphs:
            text = "".join(caption.xpath(".//w:t/text()", namespaces=NS))
            style = caption.find("w:pPr/w:pStyle", NS)
            self.assertIsNotNone(style)
            style_id = style.get(f"{{{W}}}val")
            style_name = xml(revised, "word/styles.xml").xpath(
                "//w:style[@w:styleId=$sid]/w:name/@w:val", namespaces=NS, sid=style_id)
            self.assertEqual([name.lower() for name in style_name], ["caption"])
            index = list(body).index(caption)
            if "配置要求" in text:
                self.assertEqual(body[index + 1].tag, f"{{{W}}}tbl")
            elif "系统关系" in text:
                self.assertTrue(body[index - 1].xpath(".//w:drawing", namespaces=NS))
            else:
                self.fail("Unexpected caption text")
        self.assertEqual(members(revised)["word/media/fixture.png"], members(self.source)["word/media/fixture.png"])

    def test_two_new_table_captions_have_continuous_cached_sequence(self):
        source = build_docx(self.root / "two-tables.docx", extra_table=True)
        snapshot = inspect_docx(source)
        tables = snapshot.get("inventory", snapshot)["tables"]
        self.assertEqual(len(tables), 2)
        edits = {"source_sha256": sha256(source), "operations": [
            {"op": "insert_caption", "kind": "table", "target_id": item["id"], "title": "配置清单" + str(i)}
            for i, item in enumerate(tables, start=1)
        ]}
        target = self.root / "sequences"
        modify_docx(source, self.profile, target, expected_sha256=sha256(source), edits=edits)
        captions = [p for p in xml(target / "revised.docx").xpath("//w:p", namespaces=NS)
                    if p.xpath(".//w:instrText[contains(., 'SEQ ')]", namespaces=NS)]
        self.assertEqual(len(captions), 2)
        for expected, caption in enumerate(captions, start=1):
            cache = []
            in_result = False
            for run in caption.findall("w:r", NS):
                char = run.find("w:fldChar", NS)
                if char is not None:
                    kind = char.get(f"{{{W}}}fldCharType")
                    if kind == "separate":
                        in_result = True
                    elif kind == "end":
                        in_result = False
                elif in_result:
                    cache.extend(run.xpath("w:t/text()", namespaces=NS))
            self.assertEqual("".join(cache), str(expected))

    def test_heading_format_not_requested_by_profile_keeps_effective_values(self):
        def add_heading_format(styles):
            style = styles.xpath("//w:style[@w:styleId='Heading2']", namespaces=NS)[0]
            prop = style.find("w:pPr", NS)
            ET.SubElement(prop, f"{{{W}}}spacing", {
                f"{{{W}}}before": "277", f"{{{W}}}after": "88", f"{{{W}}}line": "320",
            })
            ET.SubElement(prop, f"{{{W}}}pageBreakBefore", {f"{{{W}}}val": "1"})
            rpr = ET.SubElement(style, f"{{{W}}}rPr")
            ET.SubElement(rpr, f"{{{W}}}color", {f"{{{W}}}val": "13579B"})
        self.rewrite_xml_part("word/styles.xml", add_heading_format)
        before = self.effective_heading_format(self.source, "建设目标")
        revised, _ = self.revise()
        self.assertEqual(self.effective_heading_format(revised, "建设目标"), before)

    def test_reused_number_visual_format_is_reported_even_with_different_level_tokens(self):
        repeated = {"schema_version": 1, "headings": {"levels": [
            {"level": 1, "num_format": "decimal", "num_text": "（%1）"},
            {"level": 2, "num_format": "decimal", "num_text": "（%2）"},
            {"level": 3, "num_format": "decimal", "num_text": "%3."},
        ]}}
        distinct = copy.deepcopy(repeated)
        distinct["headings"]["levels"][1]["num_text"] = "%2."
        distinct["headings"]["levels"][2]["num_text"] = "%3）"
        repeated_doc, _ = self.revise(name="repeated-numbering", config=repeated)
        distinct_doc, _ = self.revise(name="distinct-numbering", config=distinct)
        repeated_report = check_docx(repeated_doc, repeated)
        distinct_report = check_docx(distinct_doc, distinct)
        repeated_codes = [item["code"] for item in repeated_report["findings"]]
        distinct_codes = [item["code"] for item in distinct_report["findings"]]
        new_findings = [item for item in repeated_report["findings"]
                        if repeated_codes.count(item["code"]) > distinct_codes.count(item["code"])]
        self.assertTrue(new_findings, "Visually repeated heading levels require their own finding")

    def test_partial_direct_indent_does_not_hide_inherited_table_first_line(self):
        def add_left_only(document):
            paragraph = document.xpath("//w:tc/w:p", namespaces=NS)[0]
            ET.SubElement(paragraph.find("w:pPr", NS), f"{{{W}}}ind", {f"{{{W}}}left": "0"})
        self.rewrite_xml_part("word/document.xml", add_left_only)
        config = {"schema_version": 1, "table": {"first_line_indent": 0}}
        before = check_docx(self.source, config)
        target = self.paragraph(before, "参数")["id"]
        self.assertTrue(any(f["location"] == target and f["severity"] == "error"
                            for f in before["findings"]),
                        "A left-only direct override must not mask inherited firstLineChars/hanging")
        revised, _ = self.revise(config=config)
        after = check_docx(revised, config)
        self.assertFalse(any(f["location"] == target and f["severity"] == "error"
                             for f in after["findings"]))


if __name__ == "__main__":
    unittest.main()

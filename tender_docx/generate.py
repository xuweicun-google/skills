"""Generate caption directories and traceable starred-requirement responses.

The two input packages are read-only. Caption page references live in a full
technical-document copy so PAGEREF resolves within the correct document.
"""
from __future__ import annotations

import copy
import json
import os
import re
import shutil
import string
import tempfile
import zipfile
from pathlib import Path

from lxml import etree as E

from .core import (
    CT, NS, PR, R, W, PREFIX, TenderError, _Package, _canonical, _caption_kind,
    _clean, _el, _fail, _object, _q, _sha, _string,
)

DEFAULT_REFERENCE = "详见技术标{chapter_number}《{chapter_title}》"
CONFIG_KEYS = {
    "schema_version", "reference_template", "figure_label", "table_label",
    "response_matches", "technical_sha256", "solicitation_sha256",
}


def _config(value):
    value = {"schema_version": 1} if value is None else copy.deepcopy(value)
    _object(value, CONFIG_KEYS, "generation config")
    if type(value.get("schema_version")) is not int or value["schema_version"] != 1:
        _fail("INVALID_CONFIG", "Generation schema_version must be 1")
    for key in ("figure_label", "table_label"):
        value.setdefault(key, "图" if key == "figure_label" else "表")
        _string(value[key], key)
        if re.search(r'[\s\\"]', value[key]):
            _fail("INVALID_CONFIG", "Caption labels cannot contain whitespace, quotes or backslashes")
    value.setdefault("reference_template", DEFAULT_REFERENCE)
    _string(value["reference_template"], "reference_template")
    try:
        fields = list(string.Formatter().parse(value["reference_template"]))
    except ValueError:
        _fail("INVALID_CONFIG", "Invalid reference_template")
    allowed = {"chapter_number", "chapter_title", "technical_name"}
    if any(field not in allowed or spec or conversion for _, field, spec, conversion in fields if field is not None):
        _fail("INVALID_CONFIG", "Reference fields support only chapter_number, chapter_title and technical_name")
    if not {"chapter_number", "chapter_title"}.issubset({field for _, field, _, _ in fields}):
        _fail("INVALID_CONFIG", "reference_template must include chapter_number and chapter_title")
    for key in ("technical_sha256", "solicitation_sha256"):
        if key in value and not re.fullmatch(r"[a-fA-F0-9]{64}", str(value[key])):
            _fail("INVALID_CONFIG", f"{key} must be a SHA256 hex digest")
    value.setdefault("response_matches", [])
    if not isinstance(value["response_matches"], list):
        _fail("INVALID_CONFIG", "response_matches must be a list")
    seen = set()
    for match in value["response_matches"]:
        _object(match, {"requirement_id", "requirement_text", "evidence"}, "response match")
        for key in ("requirement_id", "requirement_text"):
            _string(match.get(key), key)
        if match["requirement_id"] in seen:
            _fail("INVALID_CONFIG", "Duplicate requirement_id in response_matches")
        seen.add(match["requirement_id"])
        if not isinstance(match.get("evidence"), list) or not match["evidence"]:
            _fail("INVALID_CONFIG", "A response match needs at least one evidence paragraph")
        for evidence in match["evidence"]:
            _object(evidence, {"paragraph_id", "expected_text"}, "response evidence")
            for key in ("paragraph_id", "expected_text"):
                _string(evidence.get(key), key)
    return value


def _normal(text):
    return re.sub(r"\s+", "", text)


def _visible(p):
    """Read the current visible story, omitting deleted or moved-away runs."""
    pieces = []
    for node in p.iter():
        if node.tag not in {_q("t"), _q("tab"), _q("br"), _q("sym")}:
            continue
        if any(a.tag in {_q("del"), _q("moveFrom")} for a in node.iterancestors()):
            continue
        if node.tag == _q("sym"):
            if node.get(_q("char"), "").upper() == "2605":
                pieces.append("★")
        else:
            pieces.append(node.text or "" if node.tag == _q("t") else "\n" if node.tag == _q("br") else "\t")
    return "".join(pieces).strip()


def _main_paragraphs(pkg):
    return [(pid, p) for pid, p in pkg.paras.items()
            if pid.startswith("word/document.xml:")
            and not any(a.tag in {_q("p"), _q("del"), _q("moveFrom")} for a in p.iterancestors())]


def _chinese(number):
    if not 0 <= number < 10000:
        return None
    digits, units = "零一二三四五六七八九", ["", "十", "百", "千"]
    if number == 0:
        return digits[0]
    result, zero = "", False
    for power in range(3, -1, -1):
        digit = number // (10 ** power) % 10
        if digit:
            if zero:
                result += "零"
            result += digits[digit] + units[power]
            zero = False
        elif result and number % (10 ** power):
            zero = True
    return result[1:] if result.startswith("一十") else result


def _formatted(number, format_name):
    if format_name in {"decimal", "decimalZero"}:
        return str(number).zfill(2 if format_name == "decimalZero" else 1)
    if format_name in {"chineseCounting", "chineseCountingThousand"}:
        return _chinese(number)
    if format_name == "decimalEnclosedCircle":
        return chr(0x2460 + number - 1) if 1 <= number <= 20 else None
    if format_name in {"lowerLetter", "upperLetter"}:
        if number < 1:
            return None
        result = ""
        while number:
            number, rest = divmod(number - 1, 26)
            result = chr(65 + rest) + result
        return result.lower() if format_name == "lowerLetter" else result
    if format_name in {"lowerRoman", "upperRoman"}:
        if not 1 <= number <= 3999:
            return None
        result = ""
        for value, symbol in [(1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"), (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")]:
            count, number = divmod(number, value)
            result += symbol * count
        return result.lower() if format_name == "lowerRoman" else result
    return None


class _Numbers:
    """Evaluate supported native numbering, including instance overrides."""
    def __init__(self, pkg):
        self.pkg, self.values, self.levels = pkg, {}, {}

    def definition(self, num_id, index):
        key = num_id, index
        if key in self.levels:
            return self.levels[key]
        root = self.pkg.roots.get("word/numbering.xml")
        num = root.find(f'w:num[@w:numId="{num_id}"]', NS) if root is not None else None
        aid = num.find(_q("abstractNumId")) if num is not None else None
        abstract = root.find(f'w:abstractNum[@w:abstractNumId="{aid.get(_q("val"))}"]', NS) if aid is not None else None
        lvl = abstract.find(f'w:lvl[@w:ilvl="{index}"]', NS) if abstract is not None else None
        override = num.find(f'w:lvlOverride[@w:ilvl="{index}"]', NS) if num is not None else None
        replacement = override.find(_q("lvl")) if override is not None else None
        if replacement is not None:
            lvl = replacement
        if lvl is None:
            self.levels[key] = None
            return None
        def val(name, default):
            node = lvl.find(_q(name))
            return node.get(_q("val"), default) if node is not None else default
        try:
            start_override = override.find(_q("startOverride")) if override is not None else None
            start = int(start_override.get(_q("val"))) if start_override is not None else int(val("start", "1"))
            restart = int(val("lvlRestart", str(index)))
        except (TypeError, ValueError):
            _fail("INVALID_DOCX", "Invalid numbering start or restart")
        result = {"start": start, "restart": restart, "format": val("numFmt", "decimal"),
                  "text": val("lvlText", ""), "legal": lvl.find(_q("isLgl")) is not None}
        self.levels[key] = result
        return result

    def next(self, paragraph):
        info = self.pkg.number(paragraph)
        if info is None:
            return None
        if not info.get("valid"):
            return ""
        num_id, index = info["num_id"], info["level"] - 1
        definition = self.definition(num_id, index)
        if definition is None:
            return ""
        counters = self.values.setdefault(num_id, {})
        for deeper in range(index + 1, 9):
            later = self.definition(num_id, deeper)
            if later is not None and later["restart"] and index < later["restart"]:
                counters.pop(deeper, None)
        counters[index] = counters[index] + 1 if index in counters else definition["start"]
        unresolved = False
        def replace(match):
            nonlocal unresolved
            level = int(match.group(1)) - 1
            source = self.definition(num_id, level)
            if source is None or level > index:
                unresolved = True
                return ""
            value = counters.get(level, source["start"])
            rendered = _formatted(value, "decimal" if definition["legal"] else source["format"])
            if rendered is None:
                unresolved = True
                return ""
            return rendered
        result = re.sub(r"%([1-9])", replace, definition["text"])
        if re.search(r"%(?![1-9])", definition["text"]):
            unresolved = True
        return "" if unresolved or definition["format"] in {"bullet", "none"} else result


def _technical_inventory(pkg, config, warnings):
    numbers, headings, paragraphs, captions = _Numbers(pkg), [], [], []
    current = []
    for pid, p in _main_paragraphs(pkg):
        text, level, number = _visible(p), pkg.level(p), numbers.next(p)
        kind, formal = _caption_kind(p, config)
        if level:
            prefix = PREFIX.match(text)
            if number is None:
                number = prefix.group().strip() if prefix else ""
                title = _clean(text) if prefix else text
            else:
                title = text
            heading = {"paragraph_id": pid, "level": level, "number": number, "title": title}
            current = [h for h in current if h["level"] < level] + [heading]
            headings.append(heading)
            if not number:
                warnings.append({"code": "CHAPTER_NUMBER_UNRESOLVED", "location": pid, "message": "标题编号无法确认，相关应答保持待补充"})
        chapter = current[-1] if current else None
        record = {"paragraph_id": pid, "text": text, "is_heading": bool(level), "is_caption": bool(kind),
                  "chapter": copy.deepcopy(chapter), "chapter_path": copy.deepcopy(current)}
        paragraphs.append(record)
        if kind:
            label = config[kind + "_label"]
            match = re.match(re.escape(label) + r"\s*([0-9一二三四五六七八九十百千]+(?:[-.．][0-9一二三四五六七八九十百千]+)*)\s*(.*)", text, re.S)
            if not formal or not match:
                warnings.append({"code": "CAPTION_NOT_FORMAL" if not formal else "CAPTION_NUMBER_UNRESOLVED", "location": pid, "message": "题注缺少可确认的SEQ编号缓存，已保留原文供核对"})
                continue
            captions.append({"caption_id": pid, "kind": kind, "text": text, "formal_seq": formal,
                             "number": match.group(1), "title": match.group(2).strip(),
                             "chapter_number": chapter["number"] if chapter else "",
                             "chapter_title": chapter["title"] if chapter else ""})
    return headings, paragraphs, captions


def _requirements(pkg, warnings):
    """Combine a marked table row when its star is in a separate cell."""
    blocks, consumed, numbers = [], set(), _Numbers(pkg)
    def marked_text(p):
        text = _visible(p)
        info = pkg.number(p)
        if info and info.get("valid"):
            definition = numbers.definition(info["num_id"], info["level"] - 1)
            if definition and definition["format"] == "bullet" and definition["text"].strip() == "★":
                text = "★ " + text
        return text
    for pid, p in _main_paragraphs(pkg):
        if p in consumed:
            continue
        text = marked_text(p)
        for symbol in p.iter(_q("sym")):
            if symbol.get(_q("char"), "").upper() != "2605":
                warnings.append({"code": "SYMBOL_UNRESOLVED", "location": pid, "message": "字体符号无法确定是否为星号，请核对原文段落"})
        if "★" not in text:
            continue
        if re.fullmatch(r"(?:说明[：:]\s*)?(?:标注|标记|带有|带|以)?[“\"「]?★[”\"」]?(?:标记|标注|号|的)?(?:条款|条目|项|内容)?(?:为|是|表示|代表|均为|均是)(?:必须|必需|强制|重要|关键|必答|实质性)(?:应答|响应)?(?:项|条款|要求|内容)?[。.!！]?", _normal(text)):
            warnings.append({"code": "STAR_LEGEND_SKIPPED", "location": pid, "message": "已识别星号标记说明"})
            continue
        row = next((a for a in p.iterancestors() if a.tag == _q("tr")), None)
        row_requirement = None
        if row is not None:
            row_paragraphs = [n for n in row.iter(_q("p"))
                              if next((a for a in n.iterancestors() if a.tag == _q("tr")), None) is row]
            marked = [n for n in row_paragraphs if "★" in marked_text(n)]
            if any(not marked_text(n).replace("★", "").strip() for n in marked):
                cells = []
                for cell in row.findall(_q("tc")):
                    content = "\n".join(marked_text(n) for n in row_paragraphs if cell in n.iterancestors())
                    if content.strip():
                        cells.append(content)
                text = " | ".join(cells)
                substantive = [cell.replace("★", "").strip() for cell in cells if cell.replace("★", "").strip()]
                if len(substantive) > 1 and re.fullmatch(r"[（(]?[0-9]+(?:\.[0-9]+)*[)）.、]?", substantive[0]):
                    substantive.pop(0)
                row_requirement = "\n".join(substantive)
                consumed.update(row_paragraphs)
            else:
                consumed.add(p)
        else:
            consumed.add(p)
        # Multiple stars embedded in one paragraph denote separate marked items.
        fragments = text.split("★")
        if len(fragments) == 2:
            fragments = [fragments[0] + fragments[1]]
        else:
            fragments = fragments[1:]
        for fragment in fragments:
            clean = row_requirement if row_requirement is not None else _clean(fragment.replace("★", "").strip(" |\t\n"))
            if not clean:
                warnings.append({"code": "STAR_WITHOUT_REQUIREMENT", "location": pid, "message": "星号后没有可提取的文字"})
                continue
            blocks.append({"id": f"req:{len(blocks) + 1}", "text": text if text.count("★") == 1 else "★ " + fragment.strip(),
                           "requirement_text": clean, "location": pid})
    return blocks


def _reference(chapter, config, technical_name):
    return config["reference_template"].format(chapter_number=chapter["number"], chapter_title=chapter["title"], technical_name=technical_name)


def _responses(requirements, paragraphs, config, technical_name):
    by_id = {p["paragraph_id"]: p for p in paragraphs}
    valid_ids = {r["id"] for r in requirements}
    matches = {m["requirement_id"]: m for m in config["response_matches"]}
    if set(matches) - valid_ids:
        _fail("INVALID_REFERENCE", "response_matches contains an unknown requirement_id")
    results = []
    for requirement in requirements:
        explicit = matches.get(requirement["id"])
        evidence = []
        if explicit is not None:
            if explicit["requirement_text"] != requirement["requirement_text"]:
                _fail("SOURCE_CHANGED", "Requirement expected_text does not match the current solicitation")
            for item in explicit["evidence"]:
                paragraph = by_id.get(item["paragraph_id"])
                if paragraph is None or paragraph["text"] != item["expected_text"]:
                    _fail("SOURCE_CHANGED", "Evidence expected_text does not match the current technical document")
                if paragraph["is_heading"] or paragraph["is_caption"] or len(_normal(paragraph["text"])) < 8:
                    _fail("INVALID_REFERENCE", "Evidence must identify substantive body text")
                evidence.append(paragraph)
            method = "explicit"
        else:
            target = _normal(requirement["requirement_text"])
            candidates = [p for p in paragraphs if not p["is_heading"] and not p["is_caption"]
                          and len(target) >= 8 and target in _normal(p["text"])
                          and _normal(p["text"]) != target
                          and not re.search(r"不支持|不提供|不能|无法|不满足|尚未|暂不|未实现|不具备|不承诺|不响应|不符合|招标要求|招标条款|要求原文|需求原文|引用原文|摘录", p["text"])]
            if len(candidates) == 1:
                evidence = candidates
            method = "exact_text" if evidence else "unresolved"
        if any(p["chapter"] is None or not p["chapter"]["number"] for p in evidence):
            evidence = []
            method = "unresolved_chapter"
        refs, items = [], []
        for paragraph in evidence:
            chapter = paragraph["chapter"]
            reference = _reference(chapter, config, technical_name)
            if not any(ref["reference"] == reference for ref in refs):
                refs.append({"chapter_number": chapter["number"], "chapter_title": chapter["title"], "reference": reference})
            items.append({"paragraph_id": paragraph["paragraph_id"], "text": paragraph["text"],
                          "chapter_number": chapter["number"], "chapter_title": chapter["title"],
                          "chapter_path": paragraph["chapter_path"], "reference": reference})
        results.append({**requirement, "status": "已定位应答" if items else "待补充应答",
                        "match_method": method, "chapter_refs": refs, "evidence": items})
    return results


def _paragraph(text="", *, heading=False, page_break=False):
    p = _el("p")
    props = E.SubElement(p, _q("pPr"))
    if heading:
        E.SubElement(props, _q("keepNext"))
    if page_break:
        E.SubElement(props, _q("pageBreakBefore"))
    E.SubElement(E.SubElement(props, _q("numPr")), _q("numId"), {_q("val"): "0"})
    E.SubElement(props, _q("spacing"), {_q("after"): "120"})
    E.SubElement(props, _q("outlineLvl"), {_q("val"): "9"})
    run = E.SubElement(p, _q("r"))
    rp = E.SubElement(run, _q("rPr"))
    E.SubElement(rp, _q("rFonts"), {_q("ascii"): "Times New Roman", _q("hAnsi"): "Times New Roman", _q("eastAsia"): "宋体"})
    E.SubElement(rp, _q("b"), {_q("val"): "0"})
    E.SubElement(rp, _q("sz"), {_q("val"): "28" if heading else "22"})
    E.SubElement(run, _q("t"), {"{http://www.w3.org/XML/1998/namespace}space": "preserve"}).text = text
    return p


def _page_field(p, bookmark):
    field = E.SubElement(p, _q("fldSimple"), {_q("instr"): f" PAGEREF {bookmark} \\h "})
    run = E.SubElement(field, _q("r"))
    E.SubElement(run, _q("t")).text = "更新域"


def _write_technical(pkg, captions, destination):
    if pkg.signed:
        _fail("SIGNED_PACKAGE", "A signed technical document cannot be amended with directories")
    body = pkg.roots["word/document.xml"].find(_q("body"))
    existing_names = set(body.xpath(".//w:bookmarkStart/@w:name", namespaces=NS))
    existing_ids = [int(v) for v in body.xpath(".//w:bookmarkStart/@w:id", namespaces=NS) if v.isdigit()]
    bookmark_id, serial = max(existing_ids, default=0) + 1, 1
    for caption in captions:
        while f"TenderCaption{serial}" in existing_names:
            serial += 1
        name = f"TenderCaption{serial}"
        serial += 1
        existing_names.add(name)
        paragraph = pkg.paras[caption["caption_id"]]
        start = _el("bookmarkStart", id=bookmark_id)
        start.set(_q("name"), name)
        paragraph.insert(1 if paragraph.find(_q("pPr")) is not None else 0, start)
        paragraph.append(_el("bookmarkEnd", id=bookmark_id))
        caption["bookmark"] = name
        bookmark_id += 1
    insertion = []
    for index, (kind, title) in enumerate([("figure", "图目录"), ("table", "表目录")]):
        insertion.append(_paragraph(title, heading=True, page_break=bool(index)))
        entries = [caption for caption in captions if caption["kind"] == kind]
        if not entries:
            insertion.append(_paragraph("未找到题注"))
        for caption in entries:
            p = _paragraph(caption["text"] + "\t")
            _page_field(p, caption["bookmark"])
            insertion.append(p)
    # The original first body paragraph always begins on a fresh page.
    separator = _paragraph()
    E.SubElement(separator.find(_q("r")), _q("br"), {_q("type"): "page"})
    insertion.append(separator)
    for i, element in enumerate(insertion):
        body.insert(i, element)
    settings = pkg.ensure_part("word/settings.xml", "settings", "settings", "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml")
    update = settings.find(_q("updateFields"))
    if update is None:
        update = E.SubElement(settings, _q("updateFields"))
    update.set(_q("val"), "true")
    members = pkg.serialize()
    with zipfile.ZipFile(destination, "x", zipfile.ZIP_DEFLATED) as out:
        for name, content in members.items():
            out.writestr(name, content)


def _write_responses(requirements, destination):
    root = E.Element(_q("document"), nsmap={"w": W, "r": R})
    body = E.SubElement(root, _q("body"))
    body.append(_paragraph("必答项应答表", heading=True))
    table = E.SubElement(body, _q("tbl"))
    prop = E.SubElement(table, _q("tblPr"))
    E.SubElement(prop, _q("tblW"), {_q("w"): "0", _q("type"): "auto"})
    borders = E.SubElement(prop, _q("tblBorders"))
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        E.SubElement(borders, _q(side), {_q("val"): "single", _q("sz"): "4", _q("color"): "808080"})
    grid = E.SubElement(table, _q("tblGrid"))
    widths = [650, 2800, 3300, 2000, 1250]
    for width in widths:
        E.SubElement(grid, _q("gridCol"), {_q("w"): str(width)})
    rows = [["序号", "招标必答项原文", "技术标实际应答原文段落", "章节引用", "状态"]]
    rows.extend([[str(i), item["text"], "\n\n".join(e["text"] for e in item["evidence"]),
                  "\n".join(ref["reference"] for ref in item["chapter_refs"]), item["status"]] for i, item in enumerate(requirements, 1)])
    for index, values in enumerate(rows):
        row = E.SubElement(table, _q("tr"))
        if index == 0:
            E.SubElement(E.SubElement(row, _q("trPr")), _q("tblHeader"))
        for width, value in zip(widths, values):
            cell = E.SubElement(row, _q("tc"))
            E.SubElement(E.SubElement(cell, _q("tcPr")), _q("tcW"), {_q("w"): str(width), _q("type"): "dxa"})
            for line in value.split("\n"):
                cell.append(_paragraph(line))
    if not requirements:
        body.append(_paragraph("未找到标记为 ★ 的必答项"))
    section = E.SubElement(body, _q("sectPr"))
    E.SubElement(section, _q("pgSz"), {_q("w"): "16838", _q("h"): "11906", _q("orient"): "landscape"})
    E.SubElement(section, _q("pgMar"), {_q("top"): "1080", _q("bottom"): "1080", _q("left"): "1080", _q("right"): "1080"})
    types = E.Element(f"{{{CT}}}Types", nsmap={None: CT})
    E.SubElement(types, f"{{{CT}}}Default", Extension="rels", ContentType="application/vnd.openxmlformats-package.relationships+xml")
    E.SubElement(types, f"{{{CT}}}Default", Extension="xml", ContentType="application/xml")
    E.SubElement(types, f"{{{CT}}}Override", PartName="/word/document.xml", ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml")
    rels = E.Element(f"{{{PR}}}Relationships", nsmap={None: PR})
    E.SubElement(rels, f"{{{PR}}}Relationship", Id="rId1", Type=R + "/officeDocument", Target="word/document.xml")
    with zipfile.ZipFile(destination, "x", zipfile.ZIP_DEFLATED) as out:
        for name, node in [("word/document.xml", root), ("[Content_Types].xml", types), ("_rels/.rels", rels)]:
            out.writestr(name, E.tostring(node, xml_declaration=True, encoding="UTF-8", standalone=True))


def generate_docx(technical, solicitation, output_dir, *, config=None):
    """Create new catalog/response files and return their traceable manifest.

    Exact-text matches locate evidence, while compliance remains a reviewer
    decision. Explicit matches require exact current requirement/evidence text.
    """
    config = _config(config)
    tech, tender = _Package(technical), _Package(solicitation)
    for key, package in [("technical", tech), ("solicitation", tender)]:
        if key + "_sha256" in config and config[key + "_sha256"].lower() != package.hash:
            _fail("SOURCE_CHANGED", f"The {key} source hash differs from the configured value")
    dest = Path(output_dir).expanduser().absolute()
    if dest.exists() or dest.is_symlink():
        _fail("OUTPUT_EXISTS", "Generation output directory must not exist")
    if not dest.parent.is_dir():
        _fail("OUTPUT_PARENT_MISSING", "Generation output parent directory must exist")
    warnings = []
    headings, paragraphs, captions = _technical_inventory(tech, config, warnings)
    requirements = _responses(_requirements(tender, warnings), paragraphs, config, tech.path.stem)
    files = {"technical": "technical_with_catalogs.docx", "responses": "responses.docx"}
    stage = Path(tempfile.mkdtemp(prefix=".tender-generate-", dir=dest.parent))
    published, owned = False, {}
    try:
        _write_technical(tech, captions, stage / files["technical"])
        _write_responses(requirements, stage / files["responses"])
        # Reparse both outputs through the normal package validation boundary.
        for filename in files.values():
            _Package(stage / filename)
        for package in (tech, tender):
            if _sha(package.path.read_bytes()) != package.hash:
                _fail("SOURCE_CHANGED", "An input changed during generation")
        manifest = {
            "schema_version": 1,
            "sources": {"technical": {"path": str(tech.path), "sha256": tech.hash},
                        "solicitation": {"path": str(tender.path), "sha256": tender.hash}},
            "config_sha256": _sha(_canonical(config)),
            "files": {key: {"path": str(dest / filename), "sha256": _sha((stage / filename).read_bytes())} for key, filename in files.items()},
            "catalogs": {"figures": [c for c in captions if c["kind"] == "figure"],
                         "tables": [c for c in captions if c["kind"] == "table"]},
            "headings": headings, "requirements": requirements, "warnings": warnings,
            "summary": {"figures": sum(c["kind"] == "figure" for c in captions),
                        "tables": sum(c["kind"] == "table" for c in captions),
                        "requirements": len(requirements),
                        "matched": sum(bool(r["evidence"]) for r in requirements),
                        "pending": sum(not r["evidence"] for r in requirements)},
            "page_fields": "requires_word_update", "layout_validation": "not_performed",
            "preservation": {"technical_source_unchanged": True, "solicitation_source_unchanged": True},
        }
        (stage / "manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        try:
            dest.mkdir()
        except FileExistsError:
            _fail("OUTPUT_EXISTS", "Generation output directory was created concurrently")
        published = True
        for file in stage.iterdir():
            digest = _sha(file.read_bytes())
            # A same-volume hard link publishes a complete file exclusively.
            os.link(file, dest / file.name)
            owned[file.name] = digest
        for package in (tech, tender):
            if _sha(package.path.read_bytes()) != package.hash:
                _fail("SOURCE_CHANGED", "An input changed during output publication")
        return manifest
    except (OSError, ValueError, TenderError) as error:
        if published:
            for filename, digest in owned.items():
                path = dest / filename
                try:
                    if path.is_file() and not path.is_symlink() and _sha(path.read_bytes()) == digest:
                        path.unlink()
                except OSError:
                    pass
            try:
                dest.rmdir()
            except OSError:
                pass
        if isinstance(error, TenderError):
            raise
        _fail("WRITE_FAILED", str(error))
    finally:
        shutil.rmtree(stage, ignore_errors=True)

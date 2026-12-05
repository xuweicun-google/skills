"""Local, non-destructive OOXML inspection and configurable tender formatting.

The engine edits package XML in place; it never rebuilds a document through a
Word object model. Raster image text and page layout require a separate review.
"""
from __future__ import annotations

import copy
import hashlib
import io
import json
import os
import re
import shutil
import tempfile
import zipfile
from pathlib import Path
from typing import Any

from lxml import etree as E

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PR = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
NS = {"w": W, "r": R}
FORMATS = {"decimal", "chineseCounting", "decimalEnclosedCircle", "lowerLetter", "upperLetter", "lowerRoman", "upperRoman"}
PROFILE_KEYS = {"schema_version", "name", "fonts", "table", "headings", "required_sections", "title", "captions", "fragments", "content_controls"}
OP_KEYS = {
    "set_heading": {"op", "paragraph_id", "expected_text", "level", "strip_manual_prefix"},
    "replace_text": {"op", "paragraph_id", "expected_text", "text"},
    "delete_paragraph": {"op", "paragraph_id", "expected_text"},
    "merge_into": {"op", "paragraph_id", "expected_text", "target_id", "target_expected_text", "separator"},
    "move_before": {"op", "paragraph_id", "expected_text", "target_id", "target_expected_text"},
    "set_caption": {"op", "paragraph_id", "expected_text", "target_id", "kind", "title"},
    "insert_caption": {"op", "target_id", "kind", "title"},
}
PREFIX = re.compile(r"^\s*(?:[（(](?:\d+|[一二三四五六七八九十百]+)[)）]\s*|[一二三四五六七八九十百]+[、．.]\s*|\d+(?:\.\d+)+[.、．]?\s*|\d+[.、．)）]\s*|[①-⑳]\s*|[a-zA-Z][.)）]\s*)")


class TenderError(Exception):
    def __init__(self, code: str, message: str):
        self.code, self.message = code, message
        super().__init__(message)


def _fail(code, message):
    raise TenderError(code, message)


def _sha(data):
    return hashlib.sha256(data).hexdigest()


def _canonical(value):
    return json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(",", ":")).encode()


def _q(name):
    return f"{{{W}}}{name}"


def _el(name, val=None, **attrs):
    node = E.Element(_q(name))
    if val is not None:
        node.set(_q("val"), str(val))
    for key, value in attrs.items():
        node.set(_q(key), str(value))
    return node


PPR_ORDER = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange"]
RPR_ORDER = ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath", "rPrChange"]


def _ensure(parent, name):
    node = parent.find(_q(name))
    if node is None:
        node = _el(name)
        order = PPR_ORDER if parent.tag == _q("pPr") else RPR_ORDER if parent.tag == _q("rPr") else []
        rank = order.index(name) if name in order else -1
        before = [x for x in parent if E.QName(x).localname in order and order.index(E.QName(x).localname) > rank]
        if parent.tag == _q("styles") and name == "docDefaults":
            parent.insert(0, node)
        else:
            parent.insert(parent.index(before[0]) if before else len(parent), node)
    return node


def _ppr(p):
    e = p.find(_q("pPr"))
    if e is None:
        e = _el("pPr")
        if p.tag == _q("style"):
            before = p.find(_q("rPr"))
            p.insert(p.index(before) if before is not None else len(p), e)
        else:
            p.insert(0, e)
    return e


def _runpr(r):
    e = r.find(_q("rPr"))
    if e is None:
        e = _el("rPr")
        r.insert(0, e)
    return e


def _text(node):
    return "".join(node.xpath(".//w:t/text()", namespaces=NS))


def _clean(text):
    return PREFIX.sub("", text, count=1).strip()


def _bool(node):
    return node is not None and node.get(_q("val"), "1").lower() not in {"0", "false", "off"}


def _object(value, keys, path):
    if not isinstance(value, dict):
        _fail("INVALID_CONFIG", f"{path} must be an object")
    unknown = set(value) - keys
    if unknown:
        _fail("INVALID_CONFIG", f"Unknown {path} keys: {', '.join(sorted(unknown))}")


def _string(value, path):
    if not isinstance(value, str) or not value.strip():
        _fail("INVALID_CONFIG", f"{path} must be a nonempty string")


def _int(value, path, low=0, high=100000):
    if type(value) is not int or not low <= value <= high:
        _fail("INVALID_CONFIG", f"{path} must be an integer in {low}..{high}")


def validate_profile(profile):
    """Validate the public JSON profile; reject misspelled or unsupported keys."""
    _object(profile, PROFILE_KEYS, "profile")
    if type(profile.get("schema_version")) is not int or profile["schema_version"] != 1:
        _fail("INVALID_CONFIG", "profile.schema_version must be 1")
    if "name" in profile:
        _string(profile["name"], "profile.name")
    if "fonts" in profile:
        f = profile["fonts"]
        _object(f, {"east_asia", "latin", "bold"}, "fonts")
        for key in ["east_asia", "latin"]:
            _string(f.get(key), f"fonts.{key}")
        if "bold" in f and type(f["bold"]) is not bool:
            _fail("INVALID_CONFIG", "fonts.bold must be boolean")
    if "table" in profile:
        _object(profile["table"], {"first_line_indent"}, "table")
        if type(profile["table"].get("first_line_indent")) is not int or profile["table"]["first_line_indent"] != 0:
            _fail("INVALID_CONFIG", "table.first_line_indent currently supports only 0")
    if "headings" in profile:
        _object(profile["headings"], {"levels"}, "headings")
        levels = profile["headings"].get("levels")
        if not isinstance(levels, list) or not levels:
            _fail("INVALID_CONFIG", "headings.levels must be a nonempty list")
        for i, level in enumerate(levels, 1):
            _object(level, {"level", "num_format", "num_text", "size_pt", "indent_twips"}, "heading level")
            if level.get("level") != i or type(level.get("level")) is not int or i > 9:
                _fail("INVALID_CONFIG", "heading levels must be consecutive 1..9")
            if level.get("num_format") not in FORMATS:
                _fail("INVALID_CONFIG", "Unsupported heading num_format")
            _string(level.get("num_text"), "num_text")
            refs = re.findall(r"%(\d+)", level["num_text"])
            if not refs or any(int(x) < 1 or int(x) > i for x in refs) or f"%{i}" not in level["num_text"]:
                _fail("INVALID_CONFIG", "num_text must include its own level and cannot reference deeper levels")
            if re.search(r"%(?![1-9](?!\d))", level["num_text"]):
                _fail("INVALID_CONFIG", "num_text has an invalid placeholder")
            if "size_pt" in level and (type(level["size_pt"]) not in {int, float} or not 1 <= level["size_pt"] <= 200 or level["size_pt"] * 2 != int(level["size_pt"] * 2)):
                _fail("INVALID_CONFIG", "size_pt must be 1..200 in half-point increments")
            if "indent_twips" in level:
                _int(level["indent_twips"], "indent_twips")
    if "required_sections" in profile:
        if not isinstance(profile["required_sections"], list):
            _fail("INVALID_CONFIG", "required_sections must be a list")
        for item in profile["required_sections"]:
            _object(item, {"title", "level"}, "required section")
            _string(item.get("title"), "required section title")
            _int(item.get("level"), "required section level", 1, 9)
    if "title" in profile:
        _object(profile["title"], {"expected_text"}, "title")
        _string(profile["title"].get("expected_text"), "title.expected_text")
    if "captions" in profile:
        _object(profile["captions"], {"table_label", "figure_label", "table_position", "figure_position"}, "captions")
        for kind, position in [("table", "above"), ("figure", "below")]:
            _string(profile["captions"].get(kind + "_label"), f"captions.{kind}_label")
            if re.search(r"[\s\\\"]", profile["captions"][kind + "_label"]):
                _fail("INVALID_CONFIG", "Caption labels cannot contain whitespace, quotes or backslashes")
            if profile["captions"].get(kind + "_position") != position:
                _fail("INVALID_CONFIG", "Supported caption positions: table above, figure below")
    if "fragments" in profile:
        _object(profile["fragments"], {"max_chars"}, "fragments")
        _int(profile["fragments"].get("max_chars"), "fragments.max_chars", 1, 500)
    if "content_controls" in profile:
        _object(profile["content_controls"], {"unwrap_google_rdk"}, "content_controls")
        if type(profile["content_controls"].get("unwrap_google_rdk")) is not bool:
            _fail("INVALID_CONFIG", "content_controls.unwrap_google_rdk must be boolean")
    return copy.deepcopy(profile)


class _Package:
    def __init__(self, source):
        self.path = Path(source).expanduser().absolute()
        try:
            self.data = self.path.read_bytes()
        except OSError as e:
            _fail("SOURCE_UNREADABLE", str(e))
        self.hash = _sha(self.data)
        self.original, self.infos, self.roots = {}, [], {}
        try:
            with zipfile.ZipFile(io.BytesIO(self.data)) as z:
                self.infos = z.infolist()
                if len(self.infos) > 10000 or sum(i.file_size for i in self.infos) > 512 * 1024 * 1024:
                    _fail("INVALID_DOCX", "Package exceeds the supported size")
                for info in self.infos:
                    name = info.filename
                    if name in self.original or name.startswith(("/", "\\")) or ".." in Path(name.replace("\\", "/")).parts:
                        _fail("INVALID_DOCX", "Duplicate or unsafe ZIP member")
                    if info.file_size > 256 * 1024 * 1024 or info.file_size > max(1, info.compress_size) * 1000:
                        _fail("INVALID_DOCX", "Unsupported ZIP expansion")
                    self.original[name] = z.read(info)
        except (zipfile.BadZipFile, RuntimeError, OSError) as e:
            _fail("INVALID_DOCX", str(e))
        if "word/document.xml" not in self.original or "[Content_Types].xml" not in self.original:
            _fail("INVALID_DOCX", "A Word DOCX package is required")
        self.signed = any(x.startswith("_xmlsignatures/") for x in self.original)
        for name, data in self.original.items():
            if name.startswith("word/") and name.endswith(".xml"):
                self.roots[name] = self.parse(data)
        document = self.roots["word/document.xml"]
        content_types = self.parse(self.original["[Content_Types].xml"])
        if document.tag != _q("document") or document.find(_q("body")) is None or content_types.tag != f"{{{CT}}}Types":
            _fail("INVALID_DOCX", "Invalid Word document or content-types root")
        main_types = [x.get("ContentType") for x in content_types if x.get("PartName") == "/word/document.xml"]
        if main_types != ["application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"]:
            _fail("INVALID_DOCX", "Missing or unsupported main document content type; ordinary DOCX is required")
        self.refresh()

    @staticmethod
    def parse(data):
        try:
            root = E.fromstring(data, E.XMLParser(resolve_entities=False, no_network=True, remove_blank_text=False))
            if root.getroottree().docinfo.doctype:
                _fail("INVALID_DOCX", "DTD-bearing XML is unsupported")
            return root
        except E.XMLSyntaxError as e:
            _fail("INVALID_DOCX", str(e))

    def refresh(self):
        self.styles = {e.get(_q("styleId")): e for e in self.roots.get("word/styles.xml", E.Element("x")).findall(_q("style"))}
        self.paras, self.tables, self.images, self.locations = {}, {}, {}, {}
        for name, root in self.roots.items():
            if name in {"word/styles.xml", "word/numbering.xml"}:
                continue
            for i, p in enumerate(root.findall(".//w:p", NS)):
                pid = f"{name}:p:{i}"
                self.paras[pid] = p
                self.locations[p] = pid
            for kind, tag, dest in [("table", "tbl", self.tables), ("figure", "drawing", self.images)]:
                for i, node in enumerate(root.findall(f".//w:{tag}", NS)):
                    dest[f"{name}:{kind}:{i}"] = node

    def style_chain(self, sid):
        chain, seen = [], set()
        while sid in self.styles and sid not in seen:
            seen.add(sid)
            st = self.styles[sid]
            chain.insert(0, st)
            base = st.find(_q("basedOn"))
            sid = base.get(_q("val")) if base is not None else None
        return chain

    def pstyle(self, p):
        st = p.find("w:pPr/w:pStyle", NS)
        return st.get(_q("val")) if st is not None else next((sid for sid, st in self.styles.items() if st.get(_q("type")) == "paragraph" and _bool_attr(st, "default")), None)

    def prop(self, p, name):
        if name in {"ind", "spacing", "numPr"}:
            # Paragraph property containers inherit per attribute/child. A
            # direct left indent does not cancel a styled first-line indent.
            sr = self.roots.get("word/styles.xml")
            nodes = [sr.find(f"w:docDefaults/w:pPrDefault/w:pPr/w:{name}", NS)] if sr is not None else []
            nodes += [st.find(f"w:pPr/w:{name}", NS) for st in self.style_chain(self.pstyle(p))]
            nodes.append(p.find(f"w:pPr/w:{name}", NS))
            merged = None
            for node in nodes:
                if node is None:
                    continue
                if merged is None:
                    merged = _el(name)
                merged.attrib.update(node.attrib)
                for child in node:
                    old = merged.find(child.tag)
                    if old is not None:
                        merged.remove(old)
                    merged.append(copy.deepcopy(child))
            return merged
        direct = p.find(f"w:pPr/w:{name}", NS)
        if direct is not None:
            return direct
        for st in reversed(self.style_chain(self.pstyle(p))):
            node = st.find(f"w:pPr/w:{name}", NS)
            if node is not None:
                return node
        return None

    def level(self, p):
        outline = self.prop(p, "outlineLvl")
        if outline is not None:
            try:
                value = int(outline.get(_q("val")))
                return value + 1 if value < 9 else None
            except (TypeError, ValueError):
                return None
        for st in reversed(self.style_chain(self.pstyle(p))):
            name = st.find(_q("name"))
            match = re.fullmatch(r"(?:heading\s*|标题\s*)([1-9])", name.get(_q("val"), "") if name is not None else "", re.I)
            if match:
                return int(match[1])
        return None

    def number(self, p):
        np = self.prop(p, "numPr")
        if np is None:
            return None
        ni, li = np.find(_q("numId")), np.find(_q("ilvl"))
        if ni is None or ni.get(_q("val")) == "0":
            return None
        index = li.get(_q("val"), "0") if li is not None else "0"
        if not re.fullmatch(r"\d+", ni.get(_q("val"), "")) or not re.fullmatch(r"[0-8]", index):
            _fail("INVALID_DOCX", "Invalid numbering identifier or level")
        nr = self.roots.get("word/numbering.xml")
        if nr is None:
            return {"num_id": ni.get(_q("val")), "valid": False}
        num = nr.find(f'w:num[@w:numId="{ni.get(_q("val"))}"]', NS)
        aid = num.find(_q("abstractNumId")) if num is not None else None
        ab = nr.find(f'w:abstractNum[@w:abstractNumId="{aid.get(_q("val"))}"]', NS) if aid is not None else None
        lvl = ab.find(f'w:lvl[@w:ilvl="{index}"]', NS) if ab is not None else None
        if num is not None:
            override = num.find(f'w:lvlOverride[@w:ilvl="{index}"]/w:lvl', NS)
            if override is not None:
                lvl = override
        fmt, txt = (lvl.find(_q("numFmt")), lvl.find(_q("lvlText"))) if lvl is not None else (None, None)
        return {"num_id": ni.get(_q("val")), "level": int(index) + 1, "num_format": fmt.get(_q("val")) if fmt is not None else None, "num_text": txt.get(_q("val")) if txt is not None else None, "valid": lvl is not None, "explicit_lvl_restart": lvl is not None and lvl.find(_q("lvlRestart")) is not None}

    def ensure_part(self, name, root_tag, relation, content_type):
        if name in self.roots:
            return self.roots[name]
        root = E.Element(_q(root_tag), nsmap={"w": W})
        self.roots[name] = root
        relname = "word/_rels/document.xml.rels"
        rels = self.parse(self.original[relname]) if relname in self.original else E.Element(f"{{{PR}}}Relationships", nsmap={None: PR})
        ids = {r.get("Id") for r in rels}
        index = 1
        while f"rIdTender{index}" in ids:
            index += 1
        E.SubElement(rels, f"{{{PR}}}Relationship", Id=f"rIdTender{index}", Type=R + "/" + relation, Target=Path(name).name)
        self.roots[relname] = rels
        cts = self.roots.get("[Content_Types].xml")
        if cts is None:
            cts = self.parse(self.original["[Content_Types].xml"])
            self.roots["[Content_Types].xml"] = cts
        E.SubElement(cts, f"{{{CT}}}Override", PartName="/" + name, ContentType=content_type)
        return root

    def serialize(self):
        result = dict(self.original)
        for name, root in self.roots.items():
            # Avoid byte changes from parsing alone.
            original = self.original.get(name)
            if original is None or E.tostring(root, method="c14n") != E.tostring(self.parse(original), method="c14n"):
                result[name] = E.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)
        return result


def _bool_attr(node, name):
    return node.get(_q(name), "0").lower() in {"1", "true", "on"}


def _instructions(p):
    return " ".join(p.xpath(".//w:instrText/text() | .//w:fldSimple/@w:instr", namespaces=NS))


def _pure_control_run_properties(props):
    # Only known Word run-formatting leaves are disposable import metadata.
    # An extension payload or historical-format revision can contain data even
    # when it has no w:t, so a blacklist of text/field nodes is insufficient.
    leaves = set(RPR_ORDER) - {"rPrChange"}
    attributes = {"val", "ascii", "hAnsi", "cs", "eastAsia", "hint", "asciiTheme", "hAnsiTheme", "csTheme", "cstheme", "eastAsiaTheme", "themeColor", "themeTint", "themeShade", "sz", "space", "color", "fill", "themeFill", "themeFillTint", "themeFillShade", "id", "w", "type", "combine", "combineBrackets", "vert", "vertCompress", "eastAsia", "bidi"}
    if props.attrib or (props.text or "").strip():
        return False
    for child in props:
        if child.tag not in {_q(name) for name in leaves} or len(child) or (child.text or "").strip() or (child.tail or "").strip():
            return False
        if any(E.QName(key).namespace != W or E.QName(key).localname not in attributes for key in child.attrib):
            return False
    return True


def _local_content_control_status(control):
    """Identify only the harmless Google import wrappers explicitly supported."""
    props = control.find(_q("sdtPr"))
    tags = props.findall(_q("tag")) if props is not None else []
    tag = tags[0].get(_q("val")) if len(tags) == 1 else None
    google = bool(tag and tag.startswith("goog_rdk_"))
    if not google:
        return tag, False, "not a goog_rdk_* import wrapper"
    if props is None or any(child.tag not in {_q("rPr"), _q("tag"), _q("id")} for child in props):
        return tag, False, "contains binding, locking, placeholder or unsupported properties"
    if control.attrib or props.attrib or any(child.attrib for child in props if child.tag == _q("rPr")) or any(set(child.attrib) - {_q("val")} for child in props if child.tag in {_q("tag"), _q("id")}):
        return tag, False, "contains unsupported wrapper attributes"
    if any(len(props.findall(_q(name))) > 1 for name in ["rPr", "tag", "id"]):
        return tag, False, "contains duplicate content-control properties"
    if any(len(child) or (child.text or "").strip() for child in props if child.tag in {_q("tag"), _q("id")}):
        return tag, False, "contains non-leaf metadata properties"
    end_props = control.findall(_q("sdtEndPr"))
    if len(end_props) > 1 or any(child.tag != _q("rPr") for end in end_props for child in end):
        return tag, False, "contains unsupported end properties"
    if any(end.attrib or any(child.attrib for child in end) for end in end_props):
        return tag, False, "contains unsupported end attributes"
    if any(not _pure_control_run_properties(rpr) for node in [props, *end_props] for rpr in node.findall(_q("rPr"))):
        return tag, False, "contains unknown, nested or revision run properties"
    property_nodes = [props, *end_props]
    for node in property_nodes:
        if node.xpath(".//w:lock | .//w:dataBinding | .//w:placeholder | .//w:showingPlcHdr | .//w:t | .//w:instrText | .//w:fldChar | .//w:drawing | .//w:hyperlink", namespaces=NS):
            return tag, False, "contains functional or textual property content"
    if len(control.findall(_q("sdtContent"))) != 1 or any(child.tag not in {_q("sdtPr"), _q("sdtEndPr"), _q("sdtContent")} for child in control):
        return tag, False, "contains unsupported wrapper structure"
    if control.find(_q("sdtContent")).attrib:
        return tag, False, "contains unsupported content attributes"
    return tag, True, None


def _content_control_status(control):
    tag, safe, reason = _local_content_control_status(control)
    if not safe:
        return tag, safe, reason
    for ancestor in control.iterancestors():
        if ancestor.tag == _q("sdt") and not _local_content_control_status(ancestor)[1]:
            return tag, False, "inside a protected content-control ancestor"
    return tag, True, None


def _content_controls(pkg):
    items = []
    for name, root in pkg.roots.items():
        if not name.startswith("word/") or name in {"word/styles.xml", "word/numbering.xml"}:
            continue
        for index, control in enumerate(root.findall(".//w:sdt", NS)):
            tag, safe, reason = _content_control_status(control)
            items.append({"id": f"{name}:sdt:{index}", "tag": tag, "unwrap_safe": safe, "retained_reason": reason})
    return items


def _unwrap_google_content_controls(pkg, operations):
    for name, root in pkg.roots.items():
        if not name.startswith("word/") or name in {"word/styles.xml", "word/numbering.xml"}:
            continue
        # IDs refer to the inspected source. Remove inside-out so nested wrappers
        # cannot strand content in an already removed parent.
        controls = list(enumerate(root.findall(".//w:sdt", NS)))
        text_before = root.xpath(".//w:t/text() | .//w:delText/text() | .//w:instrText/text()", namespaces=NS)
        for index, control in reversed(controls):
            tag, safe, reason = _content_control_status(control)
            if not safe:
                operations.append({"op": "retain_content_control", "location": f"{name}:sdt:{index}", "tag": tag, "reason": reason})
                continue
            parent = control.getparent()
            content = control.find(_q("sdtContent"))
            previous = control.getprevious()
            position = parent.index(control)
            # Element text and tails carry XML interstitial text. Preserve them
            # as well as moving the actual content nodes without cloning.
            prefix = content.text or ""
            if prefix:
                if previous is not None:
                    previous.tail = (previous.tail or "") + prefix
                else:
                    parent.text = (parent.text or "") + prefix
            children = list(content)
            for child in children:
                content.remove(child)
                parent.insert(position, child)
                position += 1
            tail = control.tail or ""
            if children:
                children[-1].tail = (children[-1].tail or "") + tail
            elif previous is not None:
                previous.tail = (previous.tail or "") + tail
            else:
                parent.text = (parent.text or "") + tail
            parent.remove(control)
            operations.append({"op": "unwrap_google_rdk", "location": f"{name}:sdt:{index}", "tag": tag})
        if root.xpath(".//w:t/text() | .//w:delText/text() | .//w:instrText/text()", namespaces=NS) != text_before:
            _fail("PRESERVATION_FAILED", "Unwrapping content controls changed Word text or field instructions")


def _caption_kind(p, config):
    txt, instr = _text(p).strip(), _instructions(p)
    for kind in ["table", "figure"]:
        label = config.get(kind + "_label", "表" if kind == "table" else "图")
        if re.search(r"\bSEQ\s+" + re.escape(label) + r"(?:\s|\\|$)", instr, re.I):
            return kind, True
        if re.match(re.escape(label) + r"\s*\d", txt):
            return kind, False
    return None, False


def _anchor(node):
    return next((a for a in node.iterancestors() if a.tag == _q("p")), node)


def _adjacent(anchor, direction):
    node = anchor.getprevious() if direction == "above" else anchor.getnext()
    while node is not None and node.tag == _q("p") and not _text(node).strip() and not node.xpath(".//w:drawing | .//w:instrText | .//w:fldSimple", namespaces=NS):
        node = node.getprevious() if direction == "above" else node.getnext()
    return node if node is not None and node.tag == _q("p") else None


def _inventory(pkg, config=None):
    config = config or {}
    paragraphs, headings, captions = [], [], []
    for pid, p in pkg.paras.items():
        level = pkg.level(p)
        item = {"id": pid, "text": _text(p), "style": pkg.pstyle(p), "outline_level": level, "in_table": any(a.tag == _q("tc") for a in p.iterancestors())}
        paragraphs.append(item)
        if level:
            headings.append({**item, "numbering": pkg.number(p)})
        kind, formal = _caption_kind(p, config)
        if kind:
            captions.append({"id": pid, "text": item["text"], "kind": kind, "formal_seq": formal})
    tables = [{"id": tid, "anchor": pkg.locations.get(_anchor(t)), "paragraph_ids": [pkg.locations[p] for p in t.findall(".//w:p", NS)]} for tid, t in pkg.tables.items()]
    images = [{"id": iid, "anchor": pkg.locations.get(_anchor(i)), "embedded_relationships": i.xpath(".//@r:embed", namespaces=NS)} for iid, i in pkg.images.items()]
    return {"paragraphs": paragraphs, "tables": tables, "images": images, "headings": headings, "captions": captions, "content_controls": _content_controls(pkg)}


def inspect_docx(source):
    pkg = _Package(source)
    return {"schema_version": 1, "source": {"path": str(pkg.path), "sha256": pkg.hash}, "inventory": _inventory(pkg), "signed": pkg.signed, "layout_validation": "not_performed"}


def _effective_run(pkg, p, run):
    props = {}
    sr = pkg.roots.get("word/styles.xml")
    rprs = [sr.find("w:docDefaults/w:rPrDefault/w:rPr", NS)] if sr is not None else []
    rprs += [s.find(_q("rPr")) for s in pkg.style_chain(pkg.pstyle(p))]
    rs = run.find("w:rPr/w:rStyle", NS)
    if rs is not None:
        rprs += [s.find(_q("rPr")) for s in pkg.style_chain(rs.get(_q("val")))]
    rprs.append(run.find(_q("rPr")))
    for rp in rprs:
        if rp is None:
            continue
        for f in rp.findall(_q("rFonts")):
            for key, value in f.attrib.items():
                props[E.QName(key).localname] = value
        for name in ["b", "bCs"]:
            e = rp.find(_q(name))
            if e is not None:
                props[name] = _bool(e)
        size = rp.find(_q("sz"))
        if size is not None:
            props["size_half_points"] = size.get(_q("val"))
    return props


def _check(pkg, profile):
    inv = _inventory(pkg, profile.get("captions"))
    findings = []
    def add(code, severity, message, location=None):
        findings.append({"code": code, "severity": severity, "message": message, "location": location})
    if pkg.signed:
        add("SIGNED_PACKAGE", "warning", "Digital signatures prevent safe rewriting")
    for control in inv["content_controls"]:
        status = "eligible for explicitly configured Google wrapper removal" if control["unwrap_safe"] else "retained: " + control["retained_reason"]
        add("CONTENT_CONTROL_PRESENT", "warning", "Content control present; " + status, control["id"])
        findings[-1].update({"count": 1, "tag": control["tag"], "unwrap_safe": control["unwrap_safe"]})
    for pid, p in pkg.paras.items():
        if p.find(".//w:pict", NS) is not None:
            add("UNSUPPORTED_LEGACY_IMAGE", "warning", "Legacy VML image is preserved; image inventory and caption operations cover DrawingML only", pid)
    f = profile.get("fonts")
    if f:
        for pid, p in pkg.paras.items():
            wrong, unknown, bold = set(), False, False
            for run in p.findall(".//w:r", NS):
                if run.find(_q("t")) is None:
                    continue
                props = _effective_run(pkg, p, run)
                direct_fonts = run.find("w:rPr/w:rFonts", NS)
                table = next((a for a in p.iterancestors() if a.tag == _q("tbl")), None)
                if table is not None and table.find("w:tblPr/w:tblStyle", NS) is not None:
                    if direct_fonts is None or any(direct_fonts.get(_q(k)) is None for k in ["eastAsia", "ascii", "hAnsi"]):
                        unknown = True
                for key, expected in [("eastAsia", f["east_asia"]), ("ascii", f["latin"]), ("hAnsi", f["latin"])]:
                    if key not in props or key + "Theme" in props:
                        unknown = True
                    elif props[key] != expected:
                        wrong.add(key)
                if "bold" in f and (props.get("b", False) != f["bold"] or props.get("bCs", False) != f["bold"]):
                    bold = True
            if wrong:
                add("FONT_MISMATCH", "error", "Font differs from profile: " + ", ".join(sorted(wrong)), pid)
            if unknown:
                add("FONT_UNRESOLVED", "warning", "Font inherits a theme or lacks a resolvable explicit face", pid)
            if bold:
                add("BOLD_MISMATCH", "error", "Bold differs from profile", pid)
    if "table" in profile:
        for item in inv["paragraphs"]:
            if item["in_table"]:
                p = pkg.paras[item["id"]]
                ind = pkg.prop(p, "ind")
                if ind is not None and any(ind.get(_q(k), "0") not in {"0", "0.0"} for k in ["firstLine", "firstLineChars", "hanging", "hangingChars"]):
                    add("TABLE_INDENT", "error", "Table paragraph has a first-line or hanging indent", item["id"])
    last = 0
    specs = {l["level"]: l for l in profile.get("headings", {}).get("levels", [])}
    used = {}
    for h in inv["headings"]:
        level, number = h["outline_level"], h["numbering"]
        if level > last + 1:
            add("HEADING_LEVEL_JUMP", "error", f"Heading jumps from level {last} to {level}", h["id"])
        last = level
        if level in specs:
            spec = specs[level]
            if not number or not number.get("valid"):
                add("HEADING_NUMBER_MISSING", "error", "Heading lacks valid native numbering", h["id"])
            elif (number["num_format"], number["num_text"], number["level"]) != (spec["num_format"], spec["num_text"], level):
                add("HEADING_NUMBER_FORMAT", "error", "Heading numbering differs from profile", h["id"])
            if number and number.get("explicit_lvl_restart"):
                add("WORD_RESTART_COMPATIBILITY", "warning", "Explicit lvlRestart requires native Word verification", h["id"])
        if number:
            key = (number.get("num_format"), re.sub(r"%[1-9]", "%n", number.get("num_text") or ""))
            if key in used and used[key] != level:
                add("HEADING_NUMBER_DUPLICATE", "error", "Different heading levels use the same numbering format", h["id"])
            used[key] = level
            if PREFIX.match(h["text"]):
                add("HEADING_DOUBLE_NUMBER", "warning", "Manual prefix remains alongside native numbering", h["id"])
        if specs and level not in specs:
            add("HEADING_LEVEL_UNCONFIGURED", "error", f"Level {level} has no profile rule", h["id"])
        if level in specs:
            spec, p = specs[level], pkg.paras[h["id"]]
            if "indent_twips" in spec:
                ind = pkg.prop(p, "ind")
                expected = str(spec["indent_twips"])
                if ind is None or ind.get(_q("left"), "0") != expected or ind.get(_q("hanging"), "0") != expected:
                    add("HEADING_INDENT", "error", "Heading indent differs from profile", h["id"])
            if "size_pt" in spec:
                expected = str(int(spec["size_pt"] * 2))
                runs = [run for run in p.findall(".//w:r", NS) if run.find(_q("t")) is not None]
                sizes = {_effective_run(pkg, p, run).get("size_half_points") for run in runs}
                if sizes != {expected}:
                    add("HEADING_SIZE", "error", "Heading text size differs from profile or is unresolved", h["id"])
    search_pos = -1
    for section in profile.get("required_sections", []):
        matches = [i for i, h in enumerate(inv["headings"]) if h["outline_level"] == section["level"] and _clean(h["text"]) == section["title"].strip()]
        if not matches:
            add("SECTION_MISSING", "error", "Required heading is missing: " + section["title"])
        elif len(matches) > 1:
            add("SECTION_DUPLICATE", "error", "Required heading occurs more than once: " + section["title"])
        elif matches[0] < search_pos:
            add("SECTION_ORDER", "error", "Required heading is out of order: " + section["title"])
        else:
            search_pos = matches[0]
    if "title" in profile:
        first = next((p for p in inv["paragraphs"] if p["id"].startswith("word/document.xml:") and p["text"].strip()), None)
        if first is None or first["text"].strip() != profile["title"]["expected_text"]:
            add("TITLE_MISMATCH", "error", "First nonempty paragraph differs from the expected title", first["id"] if first else None)
    if "captions" in profile:
        cfg = profile["captions"]
        for kind, objects in [("table", pkg.tables), ("figure", pkg.images)]:
            position = cfg[kind + "_position"]
            for oid, obj in objects.items():
                anchor = _anchor(obj)
                desired, opposite = _adjacent(anchor, position), _adjacent(anchor, "below" if position == "above" else "above")
                found = False
                for p, correct in [(desired, True), (opposite, False)]:
                    if p is None:
                        continue
                    capkind, formal = _caption_kind(p, cfg)
                    if capkind == kind:
                        found = True
                        if not correct:
                            add("CAPTION_POSITION", "error", "Caption is on the wrong side of its object", oid)
                        if not formal:
                            add("CAPTION_NOT_SEQ", "error", "Caption is plain text without a SEQ field", pkg.locations.get(p))
                        break
                if not found:
                    add("CAPTION_MISSING", "warning", "No adjacent caption was found; its title requires a semantic decision", oid)
    if "fragments" in profile:
        caps = {c["id"] for c in inv["captions"]}
        for p in inv["paragraphs"]:
            txt = p["text"].strip()
            if txt and len(txt) <= profile["fragments"]["max_chars"] and not p["in_table"] and not p["outline_level"] and p["id"] not in caps and not re.search(r"[。！？；.!?;：:]$", txt) and not pkg.number(pkg.paras[p["id"]]) and not pkg.paras[p["id"]].xpath(".//w:drawing | .//w:instrText | .//w:fldSimple", namespaces=NS):
                add("FRAGMENT_CANDIDATE", "warning", "Short standalone text needs contextual review; no automatic deletion", p["id"])
    return {"schema_version": 1, "source": {"path": str(pkg.path), "sha256": pkg.hash}, "profile_sha256": _sha(_canonical(profile)), "summary": {s: sum(x["severity"] == s for x in findings) for s in ["error", "warning", "info"]}, "findings": findings, "inventory": inv, "font_check_mode": "explicit-faces-with-paragraph-and-character-style-inheritance", "layout_validation": "not_performed"}


def check_docx(source, profile):
    return _check(_Package(source), validate_profile(profile))


def _plain(p):
    unsafe = p.xpath(".//w:instrText | .//w:fldChar | .//w:fldSimple | .//w:drawing | .//w:pict | .//w:hyperlink | .//w:ins | .//w:del | .//w:moveFrom | .//w:moveTo | .//w:bookmarkStart | .//w:bookmarkEnd | .//w:commentRangeStart | .//w:commentRangeEnd | .//w:commentReference | .//w:sectPr | .//w:footnoteReference | .//w:endnoteReference | .//w:tab | .//w:br | .//w:sym | .//w:object | .//w:sdt", namespaces=NS)
    if unsafe or any(a.tag in {_q(x) for x in ["ins", "del", "moveFrom", "moveTo", "sdt"]} for a in p.iterancestors()):
        _fail("UNSAFE_TEXT_EDIT", "Semantic edits require a plain paragraph without fields, links, ranges, drawings or revisions")


def _replace(p, text):
    _plain(p)
    nodes = p.findall(".//w:t", NS)
    if not nodes:
        nodes = [E.SubElement(E.SubElement(p, _q("r")), _q("t"))]
    nodes[0].text = text
    nodes[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    for node in nodes[1:]:
        node.text = ""


def _validate_cell_children(parent, children):
    if parent is not None and parent.tag == _q("tc"):
        blocks = [c for c in children if c.tag != _q("tcPr")]
        if not blocks or blocks[-1].tag != _q("p"):
            _fail("UNSAFE_TEXT_EDIT", "A table cell must retain a final paragraph; this edit would remove or move it")


def _remove_paragraph(p):
    parent = p.getparent()
    _validate_cell_children(parent, [c for c in parent if c is not p])
    parent.remove(p)


def _move_paragraph(p, anchor, *, after=False):
    source_parent, target_parent = p.getparent(), anchor.getparent()
    target_children = [c for c in target_parent if c is not p]
    target_children.insert(target_children.index(anchor) + int(after), p)
    _validate_cell_children(target_parent, target_children)
    if source_parent is not None and source_parent is not target_parent:
        _validate_cell_children(source_parent, [c for c in source_parent if c is not p])
    if source_parent is not None:
        source_parent.remove(p)
    target_parent.insert(target_parent.index(anchor) + int(after), p)


def _get(pkg, pid, expected):
    p = pkg.paras.get(pid)
    if p is None or p.getparent() is None:
        _fail("PARAGRAPH_NOT_FOUND", f"Unknown paragraph_id: {pid}")
    if not isinstance(expected, str) or _text(p) != expected:
        _fail("TEXT_CONFLICT", f"Paragraph text changed: {pid}")
    return p


def _set_font(rpr, cfg):
    f = _ensure(rpr, "rFonts")
    for a in list(f.attrib):
        if E.QName(a).localname.lower().endswith("theme"):
            del f.attrib[a]
    for key in ["ascii", "hAnsi", "cs"]:
        f.set(_q(key), cfg["latin"])
    f.set(_q("eastAsia"), cfg["east_asia"])
    if "bold" in cfg:
        for name in ["b", "bCs"]:
            _ensure(rpr, name).set(_q("val"), "1" if cfg["bold"] else "0")


def _heading_style(pkg, level, base=None):
    sid = f"TenderHeading{level}" + ("_" + _sha(base.encode())[:8] if base else "")
    styles = pkg.ensure_part("word/styles.xml", "styles", "styles", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml")
    st = styles.find(f'w:style[@w:styleId="{sid}"]', NS)
    if st is None:
        st = _el("style", type="paragraph", styleId=sid)
        st.append(_el("name", f"Tender Heading {level}" + (f" ({base})" if base else "")))
        if base:
            st.append(_el("basedOn", base))
        st.append(_el("qFormat"))
        styles.append(st)
    _ensure(_ppr(st), "outlineLvl").set(_q("val"), str(level - 1))
    pkg.styles[sid] = st
    return st


def _set_num(ppr, numid, index):
    node = _ensure(ppr, "numPr")
    for old in list(node):
        node.remove(old)
    node.append(_el("ilvl", index))
    node.append(_el("numId", numid))


def _format_headings(pkg, config, operations):
    levels = config["levels"]
    heads = [(pid, p, pkg.level(p)) for pid, p in pkg.paras.items() if pkg.level(p)]
    if not heads:
        return
    specs = {x["level"]: x for x in levels}
    if any(l not in specs for _, _, l in heads):
        _fail("HEADING_LEVEL_UNCONFIGURED", "All existing heading levels need profile rules")
    nr = pkg.ensure_part("word/numbering.xml", "numbering", "numbering", "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml")
    aid = max([int(x.get(_q("abstractNumId"))) for x in nr.findall(_q("abstractNum"))] + [-1]) + 1
    nid = max([int(x.get(_q("numId"))) for x in nr.findall(_q("num"))] + [0]) + 1
    abstract = _el("abstractNum", abstractNumId=aid)
    abstract.append(_el("nsid", _sha(_canonical(config))[:8].upper()))
    abstract.append(_el("multiLevelType", "multilevel"))
    for spec in levels:
        level = spec["level"]
        lvl = _el("lvl", ilvl=level - 1)
        for name, value in [("start", 1), ("numFmt", spec["num_format"]), ("suff", "tab"), ("lvlText", spec["num_text"]), ("lvlJc", "left")]:
            lvl.append(_el(name, value))
        # Default restart semantics work in native Word. Explicit lvlRestart
        # made Word 16.114.3 discard all deeper levels in the real tender case.
        if "indent_twips" in spec:
            indent = spec["indent_twips"]
            pp = E.SubElement(lvl, _q("pPr"))
            tabs = E.SubElement(pp, _q("tabs"))
            tabs.append(_el("tab", "num", pos=indent))
            pp.append(_el("ind", left=indent, hanging=indent))
        abstract.append(lvl)
    firstnum = nr.find(_q("num"))
    nr.insert(nr.index(firstnum) if firstnum is not None else len(nr), abstract)
    num = _el("num", numId=nid)
    num.append(_el("abstractNumId", aid))
    nr.append(num)
    for pid, p, level in heads:
        spec = specs[level]
        pp = _ppr(p)
        _set_num(pp, nid, level - 1)
        _ensure(pp, "outlineLvl").set(_q("val"), str(level - 1))
        if "indent_twips" in spec:
            ind = _ensure(pp, "ind")
            ind.attrib.clear()
            ind.set(_q("left"), str(spec["indent_twips"]))
            ind.set(_q("hanging"), str(spec["indent_twips"]))
        if "size_pt" in spec:
            for run in p.findall(".//w:r", NS):
                _runpr(run)
            for rp in [*p.findall(".//w:rPr", NS), _ensure(_ppr(p), "rPr")]:
                for key in ["sz", "szCs"]:
                    _ensure(rp, key).set(_q("val"), str(int(spec["size_pt"] * 2)))
        operations.append({"op": "format_heading", "paragraph_id": pid, "level": level})


def _caption(pkg, op, profile, operations):
    kind, oid = op.get("kind"), op.get("target_id")
    if kind not in {"table", "figure"}:
        _fail("INVALID_EDIT", "Caption kind must be table or figure")
    _string(op.get("title"), "caption title")
    objects = pkg.tables if kind == "table" else pkg.images
    if oid not in objects:
        _fail("OBJECT_NOT_FOUND", "Caption target was not found")
    cfg = profile.get("captions")
    if cfg is None:
        _fail("INVALID_EDIT", "Caption edits require captions profile")
    anchor = _anchor(objects[oid])
    if op["op"] == "set_caption":
        p = _get(pkg, op.get("paragraph_id"), op.get("expected_text"))
        existing_kind, formal = _caption_kind(p, cfg)
        if formal:
            # Keep every existing field/range/cache intact. The caller may move
            # it or set the style, but may not silently rewrite field content.
            txt = _text(p).strip()
            existing_title = re.sub(r"^" + re.escape(cfg[kind + "_label"]) + r"\s*\d+(?:[-.－]\d+)*\s*", "", txt).strip()
            if existing_kind != kind or existing_title != op["title"].strip():
                _fail("CAPTION_TEXT_CONFLICT", "Existing SEQ caption title differs; field rewriting is not supported")
            for start, end in [("bookmarkStart", "bookmarkEnd"), ("commentRangeStart", "commentRangeEnd")]:
                starts = {x.get(_q("id")) for x in p.findall(f".//w:{start}", NS)}
                ends = {x.get(_q("id")) for x in p.findall(f".//w:{end}", NS)}
                if starts != ends:
                    _fail("UNSAFE_TEXT_EDIT", "Moving a caption cannot split a range spanning other paragraphs")
        else:
            _plain(p)
    else:
        p, formal = _el("p"), False
    if anchor is p or anchor.getparent() is None:
        _fail("INVALID_EDIT", "Caption target overlaps its paragraph")
    for direction in ["above", "below"]:
        adjacent = _adjacent(anchor, direction)
        if adjacent is not None and adjacent is not p and _caption_kind(adjacent, cfg)[0] == kind:
            _fail("CAPTION_CONFLICT", "Target already has an adjacent caption")
    if not formal:
        _replace(p, "")
        for child in list(p):
            if child.tag != _q("pPr"):
                p.remove(child)
        label = cfg[kind + "_label"]
        count = sum(bool(re.search(r"\bSEQ\s+" + re.escape(label) + r"(?:\s|\\|$)", _instructions(x), re.I)) for x in pkg.paras.values()) + 1
        def run(value=None, fld=None):
            r = E.SubElement(p, _q("r"))
            if fld:
                E.SubElement(r, _q("fldChar")).set(_q("fldCharType"), fld)
            elif value is not None:
                t = E.SubElement(r, _q("t"))
                t.text = value
                t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            return r
        run(label + " ")
        run(fld="begin")
        instruction = E.SubElement(run(), _q("instrText"))
        instruction.text = f" SEQ {label} \\* ARABIC "
        instruction.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        run(fld="separate")
        run(str(count))
        run(fld="end")
        run(" " + op["title"].strip())
    styles = pkg.ensure_part("word/styles.xml", "styles", "styles", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml")
    caption_style = next((st for st in styles.findall(_q("style")) if st.find(_q("name")) is not None and st.find(_q("name")).get(_q("val"), "").lower() in {"caption", "题注"}), None)
    if caption_style is None:
        st = _el("style", type="paragraph", styleId="TenderCaption")
        st.append(_el("name", "caption"))
        styles.append(st)
        caption_style = st
    _ensure(_ppr(p), "pStyle").set(_q("val"), caption_style.get(_q("styleId")))
    _ensure(_ppr(p), "jc").set(_q("val"), "center")
    _ensure(_ppr(p), "keepNext").set(_q("val"), "1" if kind == "table" else "0")
    _move_paragraph(p, anchor, after=cfg[kind + "_position"] == "below")
    operations.append(dict(op))


def _normalize_caption_caches(pkg, cfg, original):
    """Renumber only simple, self-contained SEQ caches; preserve field codes.

    Chapter resets/repeats and cross-paragraph/nested fields need Word's field
    engine. Reject them instead of delivering plausible but duplicate caches.
    """
    labels = {cfg["table_label"], cfg["figure_label"]}
    counters = {label: 0 for label in labels}
    changed_original_cache = False
    def update(instruction, cache, was_original):
        nonlocal changed_original_cache
        match = re.match(r"^\s*SEQ\s+([^\s\\]+)(.*)$", instruction, re.I | re.S)
        if not match or match.group(1) not in labels:
            return
        tail = match.group(2).strip()
        if tail and not re.fullmatch(r"\\\*\s+ARABIC", tail, re.I):
            _fail("COMPLEX_SEQ_UNSUPPORTED", "Caption editing supports plain SEQ or SEQ \\* ARABIC; chapter/reset/repeat switches require Word")
        if not cache or any(not re.fullmatch(r"\s*\d*\s*", t.text or "") for t in cache):
            _fail("COMPLEX_SEQ_UNSUPPORTED", "SEQ cache must contain only numeric text")
        counters[match.group(1)] += 1
        if was_original and "".join(t.text or "" for t in cache).strip() != str(counters[match.group(1)]):
            changed_original_cache = True
        cache[0].text = str(counters[match.group(1)])
        for t in cache[1:]:
            t.text = ""
    for name, root in pkg.roots.items():
        if name in {"word/styles.xml", "word/numbering.xml"}:
            continue
        # Each story has an independent SEQ series. The table and figure labels
        # can share a story but do not share a counter.
        counters = {label: 0 for label in labels}
        for p in root.findall(".//w:p", NS):
            stack = []
            original_p = original.paras.get(pkg.locations.get(p))
            old_instructions = _instructions(original_p) if original_p is not None else ""
            for e in p.iter():
                if e.tag == _q("fldSimple"):
                    instruction = e.get(_q("instr"), "")
                    update(instruction, e.findall(".//w:t", NS), instruction.strip() in old_instructions)
                elif any(a.tag == _q("fldSimple") for a in e.iterancestors()):
                    continue
                elif e.tag == _q("fldChar"):
                    typ = e.get(_q("fldCharType"))
                    if typ == "begin":
                        stack.append({"instruction": "", "cache": [], "separate": False, "nested": bool(stack)})
                    elif typ == "separate" and stack:
                        stack[-1]["separate"] = True
                    elif typ == "end" and stack:
                        field = stack.pop()
                        if field["nested"] and re.search(r"\bSEQ\s+", field["instruction"], re.I):
                            _fail("COMPLEX_SEQ_UNSUPPORTED", "Nested SEQ fields require Word")
                        update(field["instruction"], field["cache"], field["instruction"].strip() in old_instructions)
                elif e.tag == _q("instrText") and stack:
                    stack[-1]["instruction"] += e.text or ""
                elif e.tag == _q("t") and stack and stack[-1]["separate"]:
                    stack[-1]["cache"].append(e)
            if any(re.search(r"\bSEQ\s+", f["instruction"], re.I) for f in stack):
                _fail("COMPLEX_SEQ_UNSUPPORTED", "SEQ fields spanning paragraphs require Word")
    if changed_original_cache and any(re.search(r"\bREF\s+", _instructions(p), re.I) for p in original.paras.values()):
        _fail("REF_CACHE_UPDATE_REQUIRED", "Caption renumbering with existing REF fields requires native Word cache updates")


def _apply_edits(pkg, profile, edits, operations):
    if edits is None:
        return
    _object(edits, {"source_sha256", "operations"}, "edits")
    if edits.get("source_sha256") != pkg.hash:
        _fail("SOURCE_CHANGED", "Edits were prepared for a different source SHA256")
    if not isinstance(edits.get("operations"), list):
        _fail("INVALID_EDIT", "edits.operations must be a list")
    for op in edits["operations"]:
        if not isinstance(op, dict) or op.get("op") not in OP_KEYS:
            _fail("INVALID_EDIT", "Unknown edit operation")
        if set(op) - OP_KEYS[op["op"]]:
            _fail("INVALID_EDIT", "Unknown edit keys")
        if op["op"] in {"set_caption", "insert_caption"}:
            _caption(pkg, op, profile, operations)
            continue
        p = _get(pkg, op.get("paragraph_id"), op.get("expected_text"))
        _plain(p)
        name = op["op"]
        if name == "replace_text":
            if not isinstance(op.get("text"), str):
                _fail("INVALID_EDIT", "Replacement text must be a string")
            _replace(p, op["text"])
        elif name == "delete_paragraph":
            _remove_paragraph(p)
        elif name == "set_heading":
            _int(op.get("level"), "heading level", 1, 9)
            if "strip_manual_prefix" in op and type(op["strip_manual_prefix"]) is not bool:
                _fail("INVALID_EDIT", "strip_manual_prefix must be boolean")
            if op.get("strip_manual_prefix"):
                _replace(p, _clean(_text(p)))
            st = _heading_style(pkg, op["level"], pkg.pstyle(p))
            _ensure(_ppr(p), "pStyle").set(_q("val"), st.get(_q("styleId")))
            _ensure(_ppr(p), "outlineLvl").set(_q("val"), str(op["level"] - 1))
        else:
            target = _get(pkg, op.get("target_id"), op.get("target_expected_text"))
            _plain(target)
            if p is target or p.getparent() is not target.getparent():
                _fail("INVALID_EDIT", "Move/merge requires two separate paragraphs in the same container")
            if name == "merge_into":
                separator = op.get("separator", "")
                if not isinstance(separator, str):
                    _fail("INVALID_EDIT", "separator must be a string")
                _replace(target, _text(target) + separator + _text(p))
                _remove_paragraph(p)
            elif name == "move_before":
                _move_paragraph(p, target)
        operations.append(dict(op))


def _preserved(original, revised):
    media = [k for k in original.original if k.startswith("word/media/")]
    if not all(original.original[k] == revised.original.get(k) for k in media):
        _fail("PRESERVATION_FAILED", "Image bytes changed")
    rels = [k for k in original.original if k.endswith(".rels")]
    for name in rels:
        old, new = original.parse(original.original[name]), revised.parse(revised.original[name])
        newitems = {x.get("Id"): dict(x.attrib) for x in new}
        if any(newitems.get(x.get("Id")) != dict(x.attrib) for x in old):
            _fail("PRESERVATION_FAILED", "An original relationship changed")
    # Existing field instructions, field boundaries, bookmarks and revision
    # content must survive. Caption edits may only append new SEQ fields.
    for name, old in original.roots.items():
        new = revised.roots.get(name)
        if new is None:
            _fail("PRESERVATION_FAILED", "An original XML part disappeared")
        for expr in [".//w:bookmarkStart", ".//w:bookmarkEnd", ".//w:ins", ".//w:del", ".//w:moveFrom", ".//w:moveTo"]:
            def sig(root):
                return [(E.QName(x).localname, dict(x.attrib), _text(x)) for x in root.xpath(expr, namespaces=NS)]
            if sig(old) != sig(new):
                _fail("PRESERVATION_FAILED", "An existing range or revision changed")
        for instr in old.xpath(".//w:instrText/text() | .//w:fldSimple/@w:instr", namespaces=NS):
            if new.xpath(".//w:instrText/text() | .//w:fldSimple/@w:instr", namespaces=NS).count(instr) < old.xpath(".//w:instrText/text() | .//w:fldSimple/@w:instr", namespaces=NS).count(instr):
                _fail("PRESERVATION_FAILED", "An original field instruction changed")
    return {"original_media_bytes_unchanged": True, "original_relationship_entries_unchanged": True, "existing_fields_bookmarks_revisions_preserved": True, "source_unchanged": True}


def modify_docx(source, profile, output_dir, *, expected_sha256, edits=None):
    """Write a new review bundle, retaining the exact source; never overwrite."""
    profile = validate_profile(profile)
    pkg = _Package(source)
    if not isinstance(expected_sha256, str) or expected_sha256 != pkg.hash:
        _fail("SOURCE_CHANGED", "Source SHA256 differs from the inspected version")
    if pkg.signed:
        _fail("SIGNED_PACKAGE", "Rewriting would invalidate digital signatures")
    dest = Path(output_dir).expanduser().absolute()
    if dest.exists() or dest.is_symlink():
        _fail("OUTPUT_EXISTS", "Output bundle directory already exists")
    if not dest.parent.is_dir():
        _fail("OUTPUT_PARENT_MISSING", "Output parent directory must already exist")
    if pkg.path == dest or pkg.path in dest.parents:
        _fail("INVALID_OUTPUT", "Output cannot replace the source")
    before = _check(pkg, profile)
    original = _Package(source)
    if original.hash != pkg.hash:
        _fail("SOURCE_CHANGED", "Source changed while preparing the operation")
    operations = []
    if profile.get("content_controls", {}).get("unwrap_google_rdk"):
        _unwrap_google_content_controls(pkg, operations)
    _apply_edits(pkg, profile, edits, operations)
    if any(op["op"] in {"set_caption", "insert_caption"} for op in operations):
        _normalize_caption_caches(pkg, profile["captions"], original)
    pkg.refresh()
    if "headings" in profile:
        _format_headings(pkg, profile["headings"], operations)
    if "table" in profile:
        count = 0
        for p in pkg.paras.values():
            if any(a.tag == _q("tc") for a in p.iterancestors()):
                ind = _ensure(_ppr(p), "ind")
                for key in ["firstLine", "firstLineChars", "hanging", "hangingChars"]:
                    ind.set(_q(key), "0")
                count += 1
        operations.append({"op": "table_indent", "paragraphs": count})
    if "fonts" in profile:
        styles = pkg.ensure_part("word/styles.xml", "styles", "styles", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml")
        defaults = _ensure(styles, "docDefaults")
        _ensure(_ensure(defaults, "rPrDefault"), "rPr")
        count = 0
        for root in pkg.roots.values():
            for r in root.findall(".//w:r", NS):
                _runpr(r)
            for p in root.findall(".//w:p", NS):
                _ensure(_ppr(p), "rPr")
            for st in root.findall(".//w:style", NS):
                _ensure(st, "rPr")
            for lvl in root.findall(".//w:lvl", NS):
                _ensure(lvl, "rPr")
            for rp in root.findall(".//w:rPr", NS):
                _set_font(rp, profile["fonts"])
                count += 1
        operations.append({"op": "fonts", "properties": count, **profile["fonts"]})
    members = pkg.serialize()
    changed = [k for k, v in members.items() if original.original.get(k) != v]
    tmp = Path(tempfile.mkdtemp(prefix=".tender-", dir=dest.parent))
    published = False
    published_files = {}
    def cleanup_published():
        # Only remove files that are still exactly the ones this operation
        # published. Concurrent user files or edits survive any failure.
        for name, digest in published_files.items():
            file = dest / name
            try:
                if file.is_file() and not file.is_symlink() and _sha(file.read_bytes()) == digest:
                    file.unlink()
            except OSError:
                pass
        try:
            dest.rmdir()
        except OSError:
            pass
    try:
        (tmp / "source.docx").write_bytes(original.data)
        with zipfile.ZipFile(tmp / "revised.docx", "w") as out:
            for info in original.infos:
                out.writestr(copy.copy(info), members[info.filename])
            for name in members.keys() - original.original.keys():
                out.writestr(name, members[name], compress_type=zipfile.ZIP_DEFLATED)
        revised = _Package(tmp / "revised.docx")
        preserved = _preserved(original, revised)
        after = _check(revised, profile)
        after["source"]["path"] = str(dest / "revised.docx")
        if _sha(original.path.read_bytes()) != original.hash:
            _fail("SOURCE_CHANGED", "Source changed before bundle commit")
        manifest = {"schema_version": 1, "source": {"path": str(original.path), "sha256": original.hash}, "output": {"path": str(dest / "revised.docx"), "sha256": revised.hash}, "profile_sha256": _sha(_canonical(profile)), "changed_parts": changed, "preservation": preserved, "operations": operations, "layout_validation": "not_performed"}
        for name, value in [("check-before.json", before), ("check-after.json", after), ("manifest.json", manifest)]:
            (tmp / name).write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        # mkdir reserves the final destination exclusively. Copy only our own
        # staged files; an existing user directory is never touched or removed.
        try:
            dest.mkdir()
        except FileExistsError:
            _fail("OUTPUT_EXISTS", "Output directory was created concurrently")
        published = True
        for file in tmp.iterdir():
            published_files[file.name] = _sha(file.read_bytes())
            os.replace(file, dest / file.name)
        if _sha(original.path.read_bytes()) != original.hash:
            _fail("SOURCE_CHANGED", "Source changed during bundle commit")
        return manifest
    except TenderError:
        if published:
            cleanup_published()
        raise
    except (OSError, ValueError, zipfile.BadZipFile) as e:
        if published:
            cleanup_published()
        _fail("WRITE_FAILED", str(e))
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

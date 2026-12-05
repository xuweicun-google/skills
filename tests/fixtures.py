"""Small, distributable OOXML fixtures; no customer document or extra dependency."""

import base64
import copy
import hashlib
import zipfile
from pathlib import Path

from lxml import etree as ET


W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = {"w": W, "r": R}


def sha256(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def members(path):
    with zipfile.ZipFile(path) as archive:
        return {entry.filename: archive.read(entry.filename) for entry in archive.infolist()}


def xml(path, part="word/document.xml"):
    return ET.fromstring(members(path)[part])


def _paragraph(text, style=None, num_id=None):
    node = ET.Element(f"{{{W}}}p")
    if style or num_id:
        prop = ET.SubElement(node, f"{{{W}}}pPr")
        if style:
            ET.SubElement(prop, f"{{{W}}}pStyle", {f"{{{W}}}val": style})
        if num_id:
            num = ET.SubElement(prop, f"{{{W}}}numPr")
            ET.SubElement(num, f"{{{W}}}ilvl", {f"{{{W}}}val": "0"})
            ET.SubElement(num, f"{{{W}}}numId", {f"{{{W}}}val": str(num_id)})
    run = ET.SubElement(node, f"{{{W}}}r")
    ET.SubElement(run, f"{{{W}}}t").text = text
    return node


def build_docx(path, *, extra_table=False):
    """Create a valid mixed-content DOCX and return its path."""
    path = Path(path)
    doc = ET.Element(f"{{{W}}}document", nsmap={"w": W, "r": R})
    body = ET.SubElement(doc, f"{{{W}}}body")
    for text, style in [
        ("七、工作方案及服务承诺", "Title"),
        ("项目理解与需求分析", "Heading1"),
        ("建设目标", "Heading2"),
        ("正文包含 English ABC 123 和中文，数值 0.5m 应原样保存。", None),
        ("参数说明", "Heading3"),
        ("设备精度不高于 0.5m，响应时间不超过 24 小时，条件与数值不能改写。", None),
        ("短句待判断", None),
        ("（1）手工编号待明确", None),
        ("表格文字说明", None),
    ]:
        body.append(_paragraph(text, style))
    table = ET.SubElement(body, f"{{{W}}}tbl")
    tprop = ET.SubElement(table, f"{{{W}}}tblPr")
    ET.SubElement(tprop, f"{{{W}}}tblW", {f"{{{W}}}w": "9000", f"{{{W}}}type": "dxa"})
    grid = ET.SubElement(table, f"{{{W}}}tblGrid")
    for _ in range(2):
        ET.SubElement(grid, f"{{{W}}}gridCol", {f"{{{W}}}w": "4500"})
    for values in [("参数", "要求"), ("传感器数量", "6 台 Radar 77GHz")]:
        row = ET.SubElement(table, f"{{{W}}}tr")
        for value in values:
            cell = ET.SubElement(row, f"{{{W}}}tc")
            cp = ET.SubElement(cell, f"{{{W}}}tcPr")
            ET.SubElement(cp, f"{{{W}}}tcW", {f"{{{W}}}w": "4500", f"{{{W}}}type": "dxa"})
            cell.append(_paragraph(value, "TableBody"))
    body.append(_paragraph("图像文字说明"))
    picture = ET.fromstring(f'''<w:p xmlns:w="{W}" xmlns:r="{R}"
        xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
        xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
      <w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/>
      <wp:docPr id="1" name="Fixture image"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
      <pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="fixture.png"/><pic:cNvPicPr/></pic:nvPicPr>
      <pic:blipFill><a:blip r:embed="rIdImage"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
      <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>
      <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>
      </a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>''')
    body.append(picture)
    body.append(ET.fromstring(f'''<w:p xmlns:w="{W}"><w:bookmarkStart w:id="1" w:name="param_ref"/>
      <w:r><w:t>保护书签内容</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>'''))
    body.append(ET.fromstring(f'''<w:p xmlns:w="{W}"><w:r><w:t>交叉引用：</w:t></w:r>
      <w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> REF param_ref \\h </w:instrText></w:r>
      <w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>保护书签内容</w:t></w:r>
      <w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'''))
    body.append(ET.fromstring(f'''<w:p xmlns:w="{W}" xmlns:r="{R}"><w:hyperlink r:id="rIdLink">
      <w:r><w:t>外部参考链接</w:t></w:r></w:hyperlink></w:p>'''))
    body.append(ET.fromstring(f'''<w:p xmlns:w="{W}"><w:r><w:t>用户编辑保留：</w:t></w:r>
      <w:ins w:id="2" w:author="Fixture User" w:date="2026-11-04T00:00:00Z"><w:r><w:t>用户新增修订</w:t></w:r></w:ins>
      <w:del w:id="3" w:author="Fixture User" w:date="2026-11-04T00:00:00Z"><w:r><w:delText>用户删除修订</w:delText></w:r></w:del></w:p>'''))
    body.append(_paragraph("正文列表甲", num_id=1))
    body.append(_paragraph("正文列表乙", num_id=1))
    if extra_table:
        body.append(copy.deepcopy(table))
    sect = ET.SubElement(body, f"{{{W}}}sectPr")
    ET.SubElement(sect, f"{{{W}}}pgSz", {f"{{{W}}}w": "11906", f"{{{W}}}h": "16838"})
    ET.SubElement(sect, f"{{{W}}}pgMar", {f"{{{W}}}top": "1440", f"{{{W}}}bottom": "1440", f"{{{W}}}left": "1440", f"{{{W}}}right": "1440"})
    styles = f'''<w:styles xmlns:w="{W}"><w:docDefaults><w:rPrDefault><w:rPr>
      <w:rFonts w:asciiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia"/><w:sz w:val="24"/>
      </w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:ind w:firstLine="480"/></w:pPr></w:pPrDefault></w:docDefaults>
      <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>
        <w:pPr><w:ind w:firstLine="480"/></w:pPr><w:rPr><w:rFonts w:ascii="Arial" w:eastAsia="黑体"/><w:b/></w:rPr></w:style>
      <w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/></w:style>
      <w:style w:type="paragraph" w:styleId="TableBody"><w:name w:val="Table Body"/><w:basedOn w:val="Normal"/>
        <w:pPr><w:ind w:firstLineChars="200" w:hanging="120"/></w:pPr></w:style>
      {''.join(f'<w:style w:type="paragraph" w:styleId="Heading{i}"><w:name w:val="heading {i}"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="{i-1}"/></w:pPr></w:style>' for i in range(1,4))}
      </w:styles>'''
    numbering = f'''<w:numbering xmlns:w="{W}"><w:abstractNum w:abstractNumId="0"><w:nsid w:val="00112233"/>
      <w:multiLevelType w:val="singleLevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>
      <w:lvlText w:val="%1)"/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>'''
    relationships = f'''<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="rIdStyles" Type="{R}/styles" Target="styles.xml"/>
      <Relationship Id="rIdNumbering" Type="{R}/numbering" Target="numbering.xml"/>
      <Relationship Id="rIdImage" Type="{R}/image" Target="media/fixture.png"/>
      <Relationship Id="rIdLink" Type="{R}/hyperlink" Target="https://example.invalid/fixture" TargetMode="External"/>
      <Relationship Id="rIdHeader" Type="{R}/header" Target="header1.xml"/>
      </Relationships>'''
    # A header exercises font edits outside the main document story.
    header = f'''<w:hdr xmlns:w="{W}"><w:p><w:r><w:t>页眉 Header 2026</w:t></w:r></w:p></w:hdr>'''
    content_types = '''<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>
      <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
      <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
      <Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
      <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
      </Types>'''
    root_rels = f'''<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="rId1" Type="{R}/officeDocument" Target="word/document.xml"/></Relationships>'''
    data = {
        "[Content_Types].xml": content_types.encode(),
        "_rels/.rels": root_rels.encode(),
        "word/document.xml": ET.tostring(doc, xml_declaration=True, encoding="UTF-8", standalone=True),
        "word/styles.xml": styles.encode(),
        "word/numbering.xml": numbering.encode(),
        "word/header1.xml": header.encode(),
        "word/_rels/document.xml.rels": relationships.encode(),
        "word/media/fixture.png": base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jB1kAAAAASUVORK5CYII="),
        "docProps/custom.xml": b'<properties xmlns="urn:fixture"><retained>Opaque data 123</retained></properties>',
    }
    with zipfile.ZipFile(path, "x", compression=zipfile.ZIP_DEFLATED) as archive:
        for name, value in data.items():
            archive.writestr(name, value)
    return path


def append_user_paragraph(path, text="用户后来添加的不可丢失内容 User edit 456"):
    """Simulate a saved user edit without changing the original paragraph locators."""
    path = Path(path)
    data = members(path)
    root = ET.fromstring(data["word/document.xml"])
    body = root.find("w:body", NS)
    body.insert(len(body) - 1, _paragraph(text))
    data["word/document.xml"] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    temporary = path.with_suffix(".new.docx")
    with zipfile.ZipFile(temporary, "x", compression=zipfile.ZIP_DEFLATED) as archive:
        for name, value in data.items():
            archive.writestr(name, value)
    temporary.replace(path)
    return text


def text_nodes(path, part="word/document.xml"):
    root = xml(path, part)
    return root.xpath("//w:t/text() | //w:delText/text() | //w:instrText/text()", namespaces=NS)


def field_codes(path):
    return xml(path).xpath("//w:instrText/text()", namespaces=NS)


def normalized_xml_nodes(path, expression):
    return [ET.tostring(node, method="c14n") for node in xml(path).xpath(expression, namespaces=NS)]


def profile():
    return {
        "schema_version": 1,
        "fonts": {"east_asia": "宋体", "latin": "Times New Roman", "bold": False},
        "table": {"first_line_indent": 0},
        "headings": {"levels": [
            {"level": 1, "num_format": "chineseCounting", "num_text": "（%1）", "size_pt": 16},
            {"level": 2, "num_format": "decimal", "num_text": "%2.", "size_pt": 14},
            {"level": 3, "num_format": "decimal", "num_text": "（%3）", "size_pt": 12},
        ]},
        "captions": {"table_label": "表", "figure_label": "图", "table_position": "above", "figure_position": "below"},
        "fragments": {"max_chars": 20},
    }

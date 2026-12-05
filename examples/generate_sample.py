"""Build fictional DOCX inputs and exercise the public generation entry points.

Run from an installed package or the full source checkout. No customer files,
model calls or additional sample-generation dependency are needed.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import struct
import subprocess
import sys
import zlib
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree as E

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = {"w": W, "r": R}
REQUIREMENTS = [
    "系统应提供不少于三年的免费质保服务。",
    "系统应提供每日自动备份并保留三十日历史副本。",
    "系统应支持操作日志查询与导出功能。",
    "系统应支持管理账户启用双因素身份认证。",
]


def q(name):
    return f"{{{W}}}{name}"


def paragraph(text="", style=None, page_break=False):
    p = E.Element(q("p"))
    if style or page_break:
        props = E.SubElement(p, q("pPr"))
        if style:
            E.SubElement(props, q("pStyle"), {q("val"): style})
        if page_break:
            E.SubElement(props, q("pageBreakBefore"))
    E.SubElement(E.SubElement(p, q("r")), q("t")).text = text
    return p


def caption(label, number, title):
    p = paragraph(label + " ", "Caption")
    field = E.SubElement(p, q("fldSimple"), {q("instr"): f" SEQ {label} \\* ARABIC "})
    E.SubElement(E.SubElement(field, q("r")), q("t")).text = str(number)
    E.SubElement(E.SubElement(p, q("r")), q("t")).text = " " + title
    return p


def table(rows):
    t = E.Element(q("tbl"))
    props = E.SubElement(t, q("tblPr"))
    E.SubElement(props, q("tblW"), {q("w"): "9000", q("type"): "dxa"})
    borders = E.SubElement(props, q("tblBorders"))
    for name in ("top", "left", "bottom", "right", "insideH", "insideV"):
        E.SubElement(borders, q(name), {q("val"): "single", q("sz"): "4", q("color"): "808080"})
    grid = E.SubElement(t, q("tblGrid"))
    width = str(9000 // len(rows[0]))
    for _ in rows[0]:
        E.SubElement(grid, q("gridCol"), {q("w"): width})
    for values in rows:
        row = E.SubElement(t, q("tr"))
        for value in values:
            cell = E.SubElement(row, q("tc"))
            cp = E.SubElement(cell, q("tcPr"))
            E.SubElement(cp, q("tcW"), {q("w"): width, q("type"): "dxa"})
            cell.append(paragraph(value))
    return t


def png():
    """A small, original three-block diagram, encoded without an image library."""
    width, height = 480, 120
    pixels = bytearray()
    for y in range(height):
        pixels.append(0)
        for x in range(width):
            inside = any(a <= x < b and 30 <= y < 90 for a, b in ((20, 140), (180, 300), (340, 460)))
            connector = 140 <= x < 340 and 58 <= y < 62
            pixels.extend((50, 100, 160) if inside or connector else (255, 255, 255))
    def chunk(kind, data):
        return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data) & 0xffffffff)
    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)) + chunk(b"IDAT", zlib.compress(bytes(pixels))) + chunk(b"IEND", b"")


def picture(number):
    return E.fromstring(f'''<w:p xmlns:w="{W}" xmlns:r="{R}"
      xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
      xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
      xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
      <w:r><w:drawing><wp:inline><wp:extent cx="5486400" cy="1371600"/>
      <wp:docPr id="{number}" name="Sample diagram {number}"/>
      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
      <pic:pic><pic:nvPicPr><pic:cNvPr id="{number}" name="sample.png"/><pic:cNvPicPr/></pic:nvPicPr>
      <pic:blipFill><a:blip r:embed="rIdImage"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
      <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="5486400" cy="1371600"/></a:xfrm>
      <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>
      </a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>''')


def package(path, nodes):
    doc = E.Element(q("document"), nsmap=NS)
    body = E.SubElement(doc, q("body"))
    body.extend(nodes)
    sect = E.SubElement(body, q("sectPr"))
    E.SubElement(sect, q("pgSz"), {q("w"): "11906", q("h"): "16838"})
    E.SubElement(sect, q("pgMar"), {q("top"): "1440", q("bottom"): "1440", q("left"): "1440", q("right"): "1440"})
    styles = f'''<w:styles xmlns:w="{W}">
      <w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:eastAsia="宋体" w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:rPrDefault>
      <w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="360" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
      <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
      <w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:sz w:val="36"/></w:rPr></w:style>
      <w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:sz w:val="21"/></w:rPr></w:style>
      {''.join(f'<w:style w:type="paragraph" w:styleId="Heading{i}"><w:name w:val="heading {i}"/><w:pPr><w:keepNext/><w:numPr><w:ilvl w:val="{i-1}"/><w:numId w:val="1"/></w:numPr><w:outlineLvl w:val="{i-1}"/></w:pPr><w:rPr><w:sz w:val="{32-i*2}"/></w:rPr></w:style>' for i in (1,2))}
      </w:styles>'''
    numbering = f'''<w:numbering xmlns:w="{W}"><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/>
      <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:suff w:val="space"/></w:lvl>
      <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2"/><w:suff w:val="space"/></w:lvl>
      </w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>'''
    rels = f'''<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="rIdStyles" Type="{R}/styles" Target="styles.xml"/>
      <Relationship Id="rIdNumbering" Type="{R}/numbering" Target="numbering.xml"/>
      <Relationship Id="rIdImage" Type="{R}/image" Target="media/sample.png"/>
      </Relationships>'''
    types = '''<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>
      <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
      <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
      <Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
      </Types>'''
    root_rels = f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdMain" Type="{R}/officeDocument" Target="word/document.xml"/></Relationships>'
    values = {"word/document.xml": E.tostring(doc, encoding="UTF-8", xml_declaration=True, standalone=True),
              "word/styles.xml": styles.encode(), "word/numbering.xml": numbering.encode(),
              "word/_rels/document.xml.rels": rels.encode(), "[Content_Types].xml": types.encode(),
              "_rels/.rels": root_rels.encode(), "word/media/sample.png": png()}
    with ZipFile(path, "x", ZIP_DEFLATED) as archive:
        for name, value in values.items():
            archive.writestr(name, value)


def build_samples(output_dir):
    """Create two fictional inputs. The output directory must be new."""
    output = Path(output_dir)
    output.mkdir(parents=True, exist_ok=False)
    technical = output / "技术标样例.docx"
    solicitation = output / "招标文件样例.docx"
    package(technical, [
        paragraph("示例项目技术标", "Title"),
        paragraph("系统技术方案", "Heading1"),
        paragraph("架构设计", "Heading2"),
        paragraph("系统由接入层、服务层和存储层组成，以下示意图仅用于工具验证。"),
        picture(1), caption("图", 1, "系统架构示意图"),
        caption("表", 1, "功能配置清单"), table([("功能", "配置"), ("接入服务", "1套"), ("日志服务", "1套")]),
        paragraph("日志功能", "Heading2"), paragraph(REQUIREMENTS[2] + " 用户可按时间筛选日志。"),
        paragraph(REQUIREMENTS[3], "Heading2"), paragraph("本节仅预留章节，具体认证机制待完善。"),
        paragraph("服务方案", "Heading1", page_break=True),
        paragraph("质保服务", "Heading2"), paragraph(REQUIREMENTS[0] + " 质保期自项目验收合格之日起计算。"),
        picture(2), caption("图", 2, "服务处理流程示意图"),
        caption("表", 2, "服务安排"), table([("服务", "安排"), ("远程支持", "全天候"), ("现场支持", "按约定响应")]),
        paragraph("日志支持", "Heading2"), paragraph(REQUIREMENTS[2] + " 支持按人员筛选操作记录。"),
    ])
    package(solicitation, [
        paragraph("示例项目招标要求", "Title"), paragraph("必答要求", "Heading1"),
        paragraph("★ 1. " + REQUIREMENTS[0]),
        table([("标记", "条款", "要求"), ("★", "2", REQUIREMENTS[1])]),
        paragraph("★ 3. " + REQUIREMENTS[2]), paragraph("★ 4. " + REQUIREMENTS[3]),
        paragraph("普通说明仅用于演示，不属于星号必答条款。"),
    ])
    config = output / "生成配置.json"
    config.write_text(json.dumps({"schema_version": 1, "reference_template": "技术标第{chapter_number}节《{chapter_title}》"}, ensure_ascii=False, indent=2), encoding="utf-8")
    return {"technical": str(technical.resolve()), "solicitation": str(solicitation.resolve()), "config": str(config.resolve())}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output-dir", required=True)
    parser.add_argument("--run", choices=("none", "api", "cli", "both"), default="both")
    args = parser.parse_args()
    paths = build_samples(args.output_dir)
    # Support the complete source distribution without installing it globally.
    checkout = Path(__file__).resolve().parents[1]
    if (checkout / "tender_docx").is_dir():
        sys.path.insert(0, str(checkout))
    source_hashes = {name: hashlib.sha256(Path(paths[name]).read_bytes()).hexdigest() for name in ("technical", "solicitation")}
    results = {}
    if args.run in ("api", "both"):
        from tender_docx import generate_docx
        results["api"] = generate_docx(paths["technical"], paths["solicitation"], Path(args.output_dir) / "api结果", config=json.loads(Path(paths["config"]).read_text()))
    if args.run in ("cli", "both"):
        command = [sys.executable, "-m", "tender_docx", "generate", "--technical", paths["technical"], "--solicitation", paths["solicitation"], "--config", paths["config"], "--output-dir", str(Path(args.output_dir) / "cli结果")]
        proc = subprocess.run(command, cwd=checkout if (checkout / "tender_docx").is_dir() else None, text=True, capture_output=True, check=False)
        if proc.returncode:
            raise RuntimeError(proc.stdout or proc.stderr)
        results["cli"] = json.loads(proc.stdout)
    assert all(hashlib.sha256(Path(paths[name]).read_bytes()).hexdigest() == digest for name, digest in source_hashes.items())
    report = {"inputs": paths, "source_hashes": source_hashes, "sources_unchanged": True, "results": results}
    (Path(args.output_dir) / "样例运行记录.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()

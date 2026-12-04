"""Add native odd/even PAGE fields to an ordinary DOCX with no footer."""

import argparse
from copy import deepcopy
from io import BytesIO
from pathlib import Path
from zipfile import BadZipFile, ZipFile

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from lxml import etree

from dec_docx import DOCUMENT, W, find, nodes, parse, render_xml, set_property, write_package

REL_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
RELS = "word/_rels/document.xml.rels"
TYPES = "[Content_Types].xml"
SETTINGS = "word/settings.xml"


def set_chinese_font(run, font, latin, size):
    run.font.name = latin
    run.font.size = Pt(size)
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), font)


def field_element(tag, **attrs):
    element = OxmlElement("w:" + tag)
    for key, value in attrs.items():
        element.set(qn("w:" + key), str(value))
    return element


def build_page_footer(paragraph, footer, odd):
    paragraph.style = "Normal"
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT if odd else WD_ALIGN_PARAGRAPH.LEFT
    fmt = paragraph.paragraph_format
    inset = Pt(footer["size_pt"] * footer["edge_chars"])
    if odd:
        fmt.right_indent = inset
    else:
        fmt.left_indent = inset
    fmt.line_spacing = Pt(20)
    fmt.first_line_indent = Pt(0)
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(0)

    def run(text=None):
        item = paragraph.add_run(text)
        set_chinese_font(item, footer["font"], footer["font"], footer["size_pt"])
        return item._r

    run("— ")
    run().append(field_element("fldChar", fldCharType="begin"))
    code = field_element("instrText")
    code.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    code.text = " PAGE "
    run().append(code)
    run().append(field_element("fldChar", fldCharType="separate"))
    run("1" if odd else "2")
    run().append(field_element("fldChar", fldCharType="end"))
    run(" —")


def add_page_numbers(source, output, hide_first):
    donor = Document()
    for part, odd in ((donor.sections[0].footer, True), (donor.sections[0].even_page_footer, False)):
        build_page_footer(part.paragraphs[0], {"font": "宋体", "size_pt": 14, "edge_chars": 1}, odd)
    stream = BytesIO()
    donor.save(stream)

    with ZipFile(source) as original, ZipFile(stream) as footer_source:
        if any(n.lower().startswith("_xmlsignatures/") for n in original.namelist()):
            raise ValueError("带数字签名的 DOCX 需人工确认。")
        doc = parse(original.read(DOCUMENT))
        sections = nodes(doc, "./w:body/w:sectPr")
        if len(sections) != 1 or len(nodes(doc, ".//w:sectPr")) != 1:
            raise ValueError("含多节，须按原模板核对页码。")
        section = sections[0]
        if any(find(section, key) is not None for key in ("footerReference", "titlePg", "pgNumType")):
            raise ValueError("已有页脚、特殊首页或页码参数，请保留并按原模板核对。")
        if hide_first:
            set_property(section, "titlePg", val=1)
        margins = find(section, "pgMar")
        if margins is None or margins.get(W + "footer") is None:
            raise ValueError("先按公司范本设定页面和页脚位置。")
        settings = parse(original.read(SETTINGS))
        existing_option = find(settings, "evenAndOddHeaders")
        if existing_option is None or existing_option.get(W + "val", "1") in {"0", "false", "off"}:
            if find(section, "headerReference") is not None:
                raise ValueError("修改奇偶页选项会影响现有页眉，须按模板人工处理。")
            if existing_option is None:
                existing_option = etree.Element(W + "evenAndOddHeaders")
                following = {"bookFoldRevPrinting", "bookFoldPrinting", "bookFoldPrintingSheets",
                             "drawingGridHorizontalSpacing", "drawingGridVerticalSpacing",
                             "docVars", "compat", "rsids", "updateFields", "mathPr"}
                position = next((i for i, child in enumerate(settings)
                                 if etree.QName(child).localname in following), len(settings))
                settings.insert(position, existing_option)
            existing_option.set(W + "val", "1")

        rels = parse(original.read(RELS))
        types = parse(original.read(TYPES))
        donor_types = parse(footer_source.read(TYPES))
        donor_rels = [r for r in parse(footer_source.read(RELS)) if r.get("Type").endswith("/footer")]
        added = {}
        for index, relation in enumerate(donor_rels):
            part_name = "word/" + relation.get("Target")
            relation_id = ("rIdDECPageOdd", "rIdDECPageEven")[index]
            if part_name in original.namelist() or any(r.get("Id") == relation_id for r in rels):
                raise ValueError("文件已保留同名页脚部件，须单独核查。")
            added[part_name] = footer_source.read(part_name)
            types.append(deepcopy(next(item for item in donor_types if item.get("PartName") == "/" + part_name)))
            rel = deepcopy(relation)
            rel.set("Id", relation_id)
            rels.append(rel)
            ref = etree.Element(W + "footerReference",
                                {W + "type": "even" if index else "default", REL_NS + "id": relation_id})
            section.insert(len(section.findall(W + "headerReference")) + index, ref)
        edits = {DOCUMENT: render_xml(doc), RELS: render_xml(rels),
                 TYPES: render_xml(types), SETTINGS: render_xml(settings)}

    def verify_page_addition(before, after):
        with ZipFile(before) as a, ZipFile(after) as b:
            if set(b.namelist()) != set(a.namelist()) | set(added):
                raise ValueError("页码部件清单核验失败。")
            for name in b.namelist():
                expected = edits.get(name, added.get(name))
                if expected is None:
                    expected = a.read(name)
                if b.read(name) != expected:
                    raise ValueError(f"检测到未授权的部件变化：{name}")
            source_doc = parse(a.read(DOCUMENT))
            updated = parse(b.read(DOCUMENT))
            updated_sec = nodes(updated, "./w:body/w:sectPr")[0]
            if hide_first:
                updated_sec.remove(find(updated_sec, "titlePg"))
            for reference in updated_sec.findall(W + "footerReference"):
                updated_sec.remove(reference)
            if etree.tostring(source_doc, method="c14n") != etree.tostring(updated, method="c14n"):
                raise ValueError("添加页码时正文或分节属性发生变化。")

    write_package(source, output, edits | added, check=verify_page_addition)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--hide-first", action="store_true", help="按模板隐藏首页页码")
    args = parser.parse_args()
    try:
        if any(path.suffix.lower() != ".docx" for path in (args.source, args.output)):
            raise ValueError("输入和输出必须使用 .docx。")
        add_page_numbers(args.source, args.output, args.hide_first)
        print("奇偶页 PAGE 字段已添加。正文完整性通过。")
    except (BadZipFile, ValueError, OSError, KeyError, etree.XMLSyntaxError) as error:
        parser.exit(1, f"{error}\n")


if __name__ == "__main__":
    main()

"""Format an ordinary DOCX in place at the XML level, saving to a new file."""

import argparse
from copy import deepcopy
import hashlib
import json
from pathlib import Path
import re
import tempfile
from zipfile import BadZipFile, ZipFile

from lxml import etree

ASSETS = Path(__file__).resolve().parents[1] / "assets"
DOCUMENT = "word/document.xml"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
PIC = "{http://schemas.openxmlformats.org/drawingml/2006/picture}"
NS = {"w": W[1:-1], "wp": WP[1:-1], "a": A[1:-1], "pic": PIC[1:-1]}

ORDER = {
    "pPr": "pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange",
    "rPr": "rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange",
    "sectPr": "headerReference footerReference footnotePr endnotePr type pgSz pgMar paperSrc pgBorders lnNumType pgNumType cols formProt vAlign noEndnote titlePg textDirection bidi rtlGutter docGrid printerSettings sectPrChange",
    "tblPr": "tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc tblCellSpacing tblInd tblBorders shd tblLayout tblCellMar tblLook tblCaption tblDescription tblPrChange",
    "trPr": "cnfStyle divId gridBefore gridAfter wBefore wAfter cantSplit trHeight tblHeader tblCellSpacing jc hidden ins del trPrChange",
    "tcPr": "cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection tcFitText vAlign hideMark headers cellIns cellDel cellMerge tcPrChange",
}
ORDER = {key: value.split() for key, value in ORDER.items()}

# Changes outside these exact property containers fail the integrity check.
EDITABLE = {
    "pPr": "keepNext keepLines pageBreakBefore widowControl pBdr shd snapToGrid spacing ind contextualSpacing jc outlineLvl",
    "rPr": "rFonts b bCs i iCs color sz szCs highlight shd",
    "sectPr": "pgSz pgMar",
    "tblPr": "tblW jc tblCellSpacing tblInd tblBorders shd tblLayout tblCellMar tblLook",
    "trPr": "cantSplit trHeight tblHeader tblCellSpacing",
    "tcPr": "tcW tcBorders shd noWrap tcMar tcFitText vAlign",
}
EDITABLE = {key: set(value.split()) for key, value in EDITABLE.items()}

UNSUPPORTED = (
    "ins del moveFrom moveTo sdt txbxContent commentRangeStart commentReference footnoteReference "
    "endnoteReference altChunk pict object framePr tblpPr fldSimple fldChar subDoc "
    "sectPrChange pPrChange rPrChange tblPrChange trPrChange tcPrChange hMerge"
).split()

ROLE_STYLE = {"title": "title", **{f"heading{n}": f"h{n}" for n in range(1, 5)}}
HEADING_PATTERNS = (
    r"^[一二三四五六七八九十]+、\s*\S",
    r"^[（(][一二三四五六七八九十]+[）)]\s*\S",
    r"^\d+[.．、]\s*[^\s\d]",
    r"^[（(]\d+[）)]\s*\S",
)


def read_json(path):
    return json.loads(Path(path).read_text(encoding="utf-8"))


def parse(data):
    return etree.fromstring(data, parser=etree.XMLParser(resolve_entities=False, no_network=True))


def render_xml(root):
    return etree.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


def find(parent, name):
    return parent.find(W + name)


def nodes(parent, xpath):
    return parent.xpath(xpath, namespaces=NS)


def local(node):
    return etree.QName(node).localname


def mm(value):
    return round(value / 25.4 * 1440)


def ptext(paragraph):
    return "".join(nodes(paragraph, ".//w:t/text()"))


def container(node, name):
    existing = find(node, name)
    if existing is not None:
        return existing
    created = etree.Element(W + name)
    node.insert(0, created)
    return created


def set_property(parent, name, **attrs):
    element = find(parent, name)
    if element is None:
        element = etree.Element(W + name)
        order = ORDER[local(parent)]
        later = {W + key for key in order[order.index(name) + 1:]}
        index = next((i for i, child in enumerate(parent) if child.tag in later), len(parent))
        parent.insert(index, element)
    element.clear()
    for key, value in attrs.items():
        element.set(W + key, str(value))
    return element


def drop(parent, *names):
    for name in names:
        for child in parent.findall(W + name):
            parent.remove(child)


def inspected_body(root):
    body = find(root, "body")
    blockers = [name for name in UNSUPPORTED if next(body.iter(W + name), None) is not None]
    blockers += [name for name, path in {
        "浮动对象": ".//wp:anchor",
        "嵌套表格": ".//w:tc//w:tbl",
        "横向分节": ".//w:pgSz[@w:orient='landscape']",
        "多栏": ".//w:cols[number(@w:num)>1 or w:col[2]]",
        "旧式表格合并": ".//w:gridBefore | .//w:gridAfter",
    }.items() if nodes(body, path)]
    if blockers or any(e.tag.startswith("{http://schemas.openxmlformats.org/officeDocument/2006/math}")
                       for e in body.iter() if isinstance(e.tag, str)):
        raise ValueError("需按原结构人工处理：" + "、".join(blockers or ["公式"]))
    if any(child.tag not in {W + "p", W + "tbl", W + "sectPr"} for child in body):
        raise ValueError("正文含额外结构，需人工处理。")
    return body


def infer_role(p):
    text = ptext(p).strip()
    if not text:
        return "figure" if nodes(p, ".//wp:inline") else "body"
    named = p.find(f"./{W}pPr/{W}pStyle")
    style = named.get(W + "val", "").lower() if named is not None else ""
    if style in ROLE_STYLE:
        return ROLE_STYLE[style]
    if re.match(r"^表\s*[\d一二三四五六七八九十]+(?=\s|[.：:—\-])", text):
        return "table_caption"
    if re.match(r"^图\s*[\d一二三四五六七八九十]+(?=\s|[.：:—\-])", text):
        return "figure_caption"
    if len(text) <= 30 and not re.search(r"[。；？！!?]|	", text):
        for level, pattern in enumerate(HEADING_PATTERNS, 1):
            if re.match(pattern, text):
                return f"h{level}"
    return "body"


def font_properties(rpr, style):
    font = style["font"]
    set_property(rpr, "rFonts", ascii=font, hAnsi=font, eastAsia=font, cs=font, hint="eastAsia")
    set_property(rpr, "color", val="000000")
    set_property(rpr, "sz", val=round(style["size"] * 2))
    set_property(rpr, "szCs", val=round(style["size"] * 2))
    if "bold" in style:
        for name in ("b", "bCs"):
            set_property(rpr, name, val=int(style["bold"]))
        for name in ("i", "iCs"):
            set_property(rpr, name, val=0)


def format_paragraph(p, style, auto_numbered=False):
    pr = container(p, "pPr")
    has_number = auto_numbered or find(pr, "numPr") is not None
    if not has_number:
        first = style["indent"]
        right = style.get("right_indent", 0)
        set_property(pr, "ind", left=0, right=round(right * style["size"] * 20),
                     firstLine=round(first * style["size"] * 20), firstLineChars=round(first * 100))
    set_property(pr, "jc", val=style["align"])
    set_property(pr, "spacing", before=round(style.get("before", 0) * 20),
                 after=round(style.get("after", 0) * 20), line=round(style["line"] * 20),
                 lineRule="atLeast" if style.get("expand") else "exact")
    for name, value in {
        "keepNext": style.get("keep_next", False), "keepLines": False,
        "widowControl": True, "snapToGrid": False, "contextualSpacing": False
    }.items():
        set_property(pr, name, val=int(value))
    set_property(pr, "outlineLvl", val=style.get("outline", 9))
    if style.get("page_break"):
        set_property(pr, "pageBreakBefore", val=1)
    # An explicit nil border and plain background also neutralize inherited decoration.
    borders = set_property(pr, "pBdr")
    for edge in ("top", "left", "bottom", "right", "between", "bar"):
        etree.SubElement(borders, W + edge, {W + "val": "nil"})
    set_property(pr, "shd", val="clear", color="auto", fill="FFFFFF")
    font_properties(paragraph_mark(p), style)
    for item in nodes(p, ".//w:r"):
        rpr = container(item, "rPr")
        font_properties(rpr, style)
        if style.get("bold") is not None:
            set_property(rpr, "highlight", val="none")
            set_property(rpr, "shd", val="clear", color="auto", fill="auto")


def paragraph_mark(p):
    pr = find(p, "pPr")
    existing = find(pr, "rPr")
    return existing if existing is not None else set_property(pr, "rPr")


def set_page(section, page):
    set_property(section, "pgSz", w=mm(page["width"]), h=mm(page["height"]))
    old = find(section, "pgMar")
    preserved = {name: old.get(W + name, str(mm(page[name]))) if old is not None and find(section, name + "Reference") is not None else str(mm(page[name]))
                 for name in ("header", "footer")}
    set_property(section, "pgMar", **{k: mm(page[k]) for k in ("top", "bottom", "left", "right")},
                 **preserved, gutter=0)


def inline_limit(p, width_mm, height_mm):
    for inline in nodes(p, ".//wp:inline"):
        extents = inline.findall(WP + "extent")
        pic_sizes = nodes(inline, "./a:graphic/a:graphicData/pic:pic/pic:spPr/a:xfrm/a:ext")
        if len(extents) != 1 or len(pic_sizes) != 1:
            raise ValueError("检测到内嵌图表或其他对象，需保留原对象并人工检查版面。")
        extent = extents[0]
        cx, cy = int(extent.get("cx")), int(extent.get("cy"))
        if not cx or not cy:
            raise ValueError("图片的原始显示尺寸无效。")
        ratio = min(1, width_mm * 36000 / cx, height_mm * 36000 / cy)
        if ratio < 1:
            for size_node in [extent, *pic_sizes]:
                size_node.set("cx", str(round(cx * ratio)))
                size_node.set("cy", str(round(cy * ratio)))


def widths_to_fit(widths, limit):
    if not widths or any(width <= 0 for width in widths):
        raise ValueError("表格列宽网格无效。")
    total = sum(widths)
    if total <= limit:
        return widths
    stops = [0]
    for width in widths:
        stops.append(stops[-1] + width)
    scaled = [round(stop * limit / total) for stop in stops]
    return [end - start for start, end in zip(scaled, scaled[1:])]


def table_borders(parent, border_width, color="000000"):
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        etree.SubElement(parent, W + edge, {W + "val": "single", W + "color": color,
                                           W + "sz": str(border_width)})


def cell_margins(parent, table_rule):
    for edge, axis in (("top", "v"), ("left", "h"), ("bottom", "v"), ("right", "h")):
        twips = mm(table_rule[f"padding_{axis}_mm"])
        etree.SubElement(parent, W + edge, {W + "type": "dxa", W + "w": str(twips)})


def format_table(table, profile, page_width, table_plan, numbered_styles):
    config, styles = profile["table"], profile["styles"]
    grid = find(table, "tblGrid")
    if grid is None:
        raise ValueError("表格缺少可核验列宽网格。")
    columns = grid.findall(W + "gridCol")
    requested_widths = table_plan.get("column_widths_mm")
    if requested_widths is not None and len(requested_widths) != len(columns):
        raise ValueError("表格指定列宽数量与源网格不一致。")
    alignments = table_plan.get("column_alignments", ["center"] * len(columns))
    if len(alignments) != len(columns) or set(alignments) - {"left", "center", "right", "both"}:
        raise ValueError("表格列对齐设置与源网格不一致。")
    original_widths = [int(column.get(W + "w", 0)) for column in columns]
    widths = widths_to_fit([mm(n) for n in requested_widths] if requested_widths else original_widths, page_width)
    for column, width in zip(columns, widths):
        column.set(W + "w", str(width))
    pr = container(table, "tblPr")
    set_property(pr, "tblW", w=sum(widths), type="dxa")
    set_property(pr, "jc", val="center")
    set_property(pr, "tblLayout", type="fixed")
    set_property(pr, "tblInd", w=0, type="dxa")
    set_property(pr, "tblCellSpacing", w=0, type="dxa")
    set_property(pr, "tblLook", val="0600", firstRow=0, lastRow=0, firstColumn=0, lastColumn=0,
                 noHBand=1, noVBand=1)
    set_property(pr, "shd", val="clear", color="auto", fill="FFFFFF")
    table_borders(set_property(pr, "tblBorders"), config["border_eighths_pt"])
    cell_margins(set_property(pr, "tblCellMar"), config)
    rows = table.findall(W + "tr")
    explicit = table_plan.get("header_rows")
    if explicit is not None and (not isinstance(explicit, int) or not 0 <= explicit <= len(rows)):
        raise ValueError("表头行数超出当前表格。")
    header_prefix = True
    for row_index, row in enumerate(rows):
        rpr = container(row, "trPr")
        marked = find(rpr, "tblHeader")
        if explicit is None:
            header_prefix = header_prefix and marked is not None and marked.get(W + "val", "1") not in {"0", "false", "off"}
            is_header = header_prefix
        else:
            is_header = row_index < explicit
        set_property(rpr, "tblHeader", val=int(is_header))
        set_property(rpr, "cantSplit", val=1)
        drop(rpr, "trHeight", "tblCellSpacing")
        cursor = 0
        for cell in row.findall(W + "tc"):
            cpr = container(cell, "tcPr")
            span = find(cpr, "gridSpan")
            count = int(span.get(W + "val", 1)) if span is not None else 1
            if count < 1 or cursor + count > len(widths):
                raise ValueError("表格合并单元格与列宽不匹配。")
            width = sum(widths[cursor:cursor + count])
            selected_alignment = alignments[cursor]
            cursor += count
            set_property(cpr, "tcW", w=width, type="dxa")
            set_property(cpr, "vAlign", val="center")
            set_property(cpr, "shd", val="clear", color="auto", fill="FFFFFF")
            cell_margins(set_property(cpr, "tcMar"), config)
            drop(cpr, "tcBorders", "noWrap", "tcFitText")
            cell_style = styles["cell_header" if is_header else "cell"]
            for p in cell.findall(W + "p"):
                align = cell_style["align"] if is_header else selected_alignment
                style = dict(cell_style, align=align)
                if is_header and row_index + 1 < len(rows):
                    style["keep_next"] = True
                format_paragraph(p, style, uses_numbering_style(p, numbered_styles))
                inline_limit(p, max(1, width * 25.4 / 1440 - 2 * config["padding_h_mm"]),
                             profile["figure"]["height_limit_mm"])
        if cursor != len(widths):
            raise ValueError("表格行与列宽网格不匹配。")
    return [round(width * 25.4 / 1440, 2) for width in widths]


def uses_numbering_style(p, numbered_styles):
    style = p.find(f"./{W}pPr/{W}pStyle")
    return style is not None and style.get(W + "val") in numbered_styles


def numbered_styles(package):
    if "word/styles.xml" not in package.namelist():
        return set()
    root = parse(package.read("word/styles.xml"))
    result = {s.get(W + "styleId") for s in nodes(root, "./w:style[w:pPr/w:numPr]")}
    links = {s.get(W + "styleId"): find(s, "basedOn").get(W + "val")
             for s in nodes(root, "./w:style[w:basedOn]")}
    while True:
        inherited = {style for style, parent in links.items() if parent in result}
        if inherited <= result:
            return result
        result.update(inherited)


def select_profile(path, document_type):
    profile = read_json(path)
    rules = profile["document_types"][document_type]
    profile["page_mm"].update(rules.get("page_mm", {}))
    if template_name := rules.get("template"):
        template_path = ASSETS / "company-word" / template_name
        with ZipFile(template_path) as package:
            doc = parse(package.read(DOCUMENT))
            section = nodes(doc, "./w:body/w:sectPr")[0]
            size, margins = find(section, "pgSz"), find(section, "pgMar")
            for key, parent, attr in (
                ("width", size, "w"), ("height", size, "h"),
                *((k, margins, k) for k in ("top", "bottom", "left", "right", "header", "footer")),
            ):
                profile["page_mm"][key] = int(parent.get(W + attr)) * 25.4 / 1440
        profile["template"] = template_name
    if "line_pt" in rules:
        for role in ("body", "h1", "h2", "h3", "h4", "recipient", "meta", "attachment", "signature", "date"):
            profile["styles"][role]["line"] = rules["line_pt"]
        profile["styles"]["title"]["after"] = rules["line_pt"]
    return profile


def format_body(root, profile, plan, numbered, font_overrides):
    body = inspected_body(root)
    page = profile["page_mm"]
    profile = deepcopy(profile)
    for style in profile["styles"].values():
        style["font"] = font_overrides.get(style["font"], style["font"])
    sections = nodes(body, ".//w:sectPr")
    if not sections:
        sections = [etree.SubElement(body, W + "sectPr")]
    for section in sections:
        set_page(section, page)
    paragraphs = body.findall(W + "p")
    explicit = plan.get("paragraphs", {})
    if set(explicit) - {str(i) for i in range(1, len(paragraphs) + 1)}:
        raise ValueError("段落映射含不存在的序号。")
    roles = [explicit.get(str(i), infer_role(p)) for i, p in enumerate(paragraphs, 1)]
    choices = set(profile["styles"]) - {"cell", "cell_header"} | {"preserve"}
    if set(roles) - choices:
        raise ValueError(f"无效段落角色：{set(roles) - choices}")
    cap = profile["figure"]
    width_mm = page["width"] - page["left"] - page["right"]
    for i, (p, role) in enumerate(zip(paragraphs, roles)):
        if role == "preserve":
            continue
        style = profile["styles"][role]
        if role == "figure":
            following = p.getnext()
            style = dict(style, keep_next=following is not None and following.tag == W + "p"
                         and i + 1 < len(roles) and roles[i + 1] == "figure_caption")
        elif nodes(p, ".//wp:inline"):
            style = dict(style, expand=True)
        format_paragraph(p, style, uses_numbering_style(p, numbered))
        inline_limit(p, min(width_mm, cap["width_limit_mm"]), cap["height_limit_mm"])
    tables = body.findall(W + "tbl")
    explicit_tables = plan.get("tables", {})
    if set(explicit_tables) - {str(i) for i in range(1, len(tables) + 1)}:
        raise ValueError("表格映射含不存在的序号。")
    widths = [format_table(t, profile, mm(width_mm), explicit_tables.get(str(i), {}), numbered)
              for i, t in enumerate(tables, 1)]
    return {"roles": roles, "column_widths_mm": widths,
            "narrow_tables": [i for i, cols in enumerate(widths, 1)
                              if min(cols) < profile["table"]["review_column_mm"]]}


def integrity_projection(raw):
    root = parse(raw)
    for parent_name, properties in reversed(list(EDITABLE.items())):
        for parent in reversed(list(root.iter(W + parent_name))):
            drop(parent, *properties)
            if not len(parent) and not parent.attrib and parent.getparent() is not None:
                parent.getparent().remove(parent)
    for column in nodes(root, ".//w:tblGrid/w:gridCol"):
        column.attrib.pop(W + "w", None)
    for extent in nodes(root, ".//wp:inline/wp:extent | .//wp:inline/a:graphic/a:graphicData/pic:pic/pic:spPr/a:xfrm/a:ext"):
        for key in ("cx", "cy"):
            extent.attrib.pop(key, None)
    section = root.find(f"./{W}body/{W}sectPr")
    if section is not None and not len(section) and not section.attrib:
        section.getparent().remove(section)
    return etree.tostring(root, method="c14n")


def verify(original, formatted):
    with ZipFile(original) as source, ZipFile(formatted) as result:
        if source.namelist() != result.namelist() or len(set(source.namelist())) != len(source.namelist()):
            raise ValueError("DOCX 部件列表变化或存在重复部件。")
        for name in source.namelist():
            first, second = source.read(name), result.read(name)
            if name == DOCUMENT:
                first, second = integrity_projection(first), integrity_projection(second)
            if first != second:
                raise ValueError(f"完整性校验失败：{name}")
    return hashlib.sha256(first_projection(original)).hexdigest()


def first_projection(path):
    with ZipFile(path) as package:
        return integrity_projection(package.read(DOCUMENT))


def write_package(source, output, edits, check=verify):
    if source.resolve() == output.resolve() or output.exists():
        raise ValueError("请指定不同于源文件且尚不存在的 DOCX 输出路径。")
    output.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(dir=output.parent, suffix=".docx") as scratch:
        temporary = Path(scratch.name)
        with ZipFile(source) as original, ZipFile(temporary, "w") as draft:
            if len(set(original.namelist())) != len(original.namelist()):
                raise ValueError("输入存在重复部件。")
            for item in original.infolist():
                draft.writestr(item, edits[item.filename] if item.filename in edits else original.read(item))
            for name, contents in edits.items():
                if name not in original.namelist():
                    draft.writestr(name, contents)
        check(source, temporary)
        output.hardlink_to(temporary)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--profile", type=Path, default=ASSETS / "body-profile.json")
    parser.add_argument("--type", choices=("technical", "report", "request", "letter", "notice", "minutes"))
    parser.add_argument("--plan", type=Path, help="显式段落角色和表头、列宽映射（JSON）")
    parser.add_argument("--font-overrides", type=Path, help="经确认的中文字体名称替换（JSON）")
    parser.add_argument("--verify-only", action="store_true")
    args = parser.parse_args()
    if not args.verify_only and not args.type:
        parser.error("请先按发文对象和用途匹配公司模板，再用 --type 明确指定文种。")
    try:
        if any(path.suffix.lower() != ".docx" for path in (args.source, args.output)):
            raise ValueError("输入和输出必须使用 .docx。")
        result = {}
        if not args.verify_only:
            with ZipFile(args.source) as package:
                if any(n.lower().startswith("_xmlsignatures/") for n in package.namelist()):
                    raise ValueError("带数字签名的 DOCX 需另行确认。")
                root = parse(package.read(DOCUMENT))
                profile = select_profile(args.profile, args.type)
                result = format_body(root, profile,
                                     read_json(args.plan) if args.plan else {}, numbered_styles(package),
                                     read_json(args.font_overrides) if args.font_overrides else {})
                result["company_template"] = profile.get("template")
            write_package(args.source, args.output, {DOCUMENT: render_xml(root)})
        result.update(content_integrity="passed", source_content_sha256=verify(args.source, args.output))
        print(json.dumps(result, ensure_ascii=False, indent=2))
    except (BadZipFile, ValueError, OSError, KeyError, etree.XMLSyntaxError) as error:
        parser.exit(1, f"{error}\n")


if __name__ == "__main__":
    main()

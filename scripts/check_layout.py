"""Check page geometry and table grids, with optional local PDF checks."""

import argparse
from collections import Counter
import json
from pathlib import Path
import re
from zipfile import BadZipFile, ZipFile

from dec_docx import ASSETS, DOCUMENT, W, find, mm, nodes, parse, select_profile


def check_docx(path, page, centered):
    issues = []
    with ZipFile(path) as package:
        if package.testzip():
            raise ValueError("DOCX 压缩包校验失败。")
        doc = parse(package.read(DOCUMENT))
    sections = nodes(doc, ".//w:sectPr")
    if not sections:
        issues.append("未找到页面设置")
    for i, section in enumerate(sections, 1):
        for tag, fields in (("pgSz", {"w": "width", "h": "height"}),
                            ("pgMar", {n: n for n in ("left", "right", "top", "bottom")})):
            props = find(section, tag)
            for attr, key in fields.items():
                actual = int(props.get(W + attr, 0)) if props is not None else 0
                if abs(actual - mm(page[key])) > 2:
                    issues.append(f"分节 {i} 的 {key} 与所选配置不符")
    limit = mm(page["width"] - page["left"] - page["right"])
    grids = []
    for i, table in enumerate(nodes(doc, "./w:body/w:tbl"), 1):
        widths = [int(v) for v in nodes(table, "./w:tblGrid/w:gridCol/@w:w")]
        grids.append(round(sum(widths) / 1440 * 25.4, 2))
        if not widths or min(widths) <= 0 or sum(widths) > limit + 3:
            issues.append(f"表格 {i} 的网格宽度超出版心或列宽无效")
        if centered:
            for row in nodes(table, "./w:tr"):
                for cell in nodes(row, "./w:tc"):
                    if not nodes(cell, "./w:tcPr/w:vAlign[@w:val='center']") or nodes(
                        cell, "./w:p[not(w:pPr/w:jc[@w:val='center'])]"
                    ):
                        issues.append(f"表格 {i} 有未水平和垂直居中的单元格")
                        break
                else:
                    continue
                break
        if nodes(table, "./w:tr/w:trPr/w:trHeight[@w:hRule='exact']"):
            issues.append(f"表格 {i} 有固定行高，需排查截断")
    return {"docx_issues": issues, "table_widths_mm": grids}


def check_pdf(path, page_size, check_pages, hide_first):
    import pdfplumber

    pages = []
    glyphs = Counter()
    with pdfplumber.open(path) as document:
        for i, page in enumerate(document.pages, 1):
            issues = []
            unit = 72 / 25.4
            width, height = page_size["width"] * unit, page_size["height"] * unit
            if abs(page.width - width) > 0.75 or abs(page.height - height) > 0.75:
                issues.append("页面尺寸不符")
            left, right = page_size["left"] * unit, width - page_size["right"] * unit
            top, bottom = page_size["top"] * unit, height - page_size["bottom"] * unit
            in_body = [c for c in page.chars if top + 1 <= c["top"] < bottom - 2]
            if any(c["x0"] < left - 3 or c["x1"] > right + 3 or c["bottom"] > bottom + 5
                   for c in in_body if c["text"].strip()):
                issues.append("有正文字符超出版心，需查看原页")
            for line in page.lines:
                horizontal = line["x1"] - line["x0"] > 32 and abs(line["bottom"] - line["top"]) < 0.5
                if horizontal and top + 1 <= line["top"] <= bottom and (line["x0"] < left - 3 or line["x1"] > right + 3):
                    issues.append("正文长横线超出版心，需检查表格")
                    break
            if check_pages:
                bottom_content = page.crop((0, bottom - 2, page.width, page.height))
                footer = bottom_content.extract_text() or ""
                field = re.search(rf"[—－一]\s*{i}\s*[—－一]", footer)
                if hide_first and i == 1:
                    if field is not None:
                        issues.append("首页页码应隐藏")
                elif field is None:
                    issues.append(f"未提取到第 {i} 页的页码")
                elif not any(w["text"] == str(i) and
                             (w["x0"] > width / 2 if i % 2 else w["x1"] < width / 2)
                             for w in bottom_content.extract_words()):
                    issues.append("页码外侧位置待复核")
            glyphs.update(c["fontname"].split("+", 1)[-1] for c in page.chars
                          if re.search(r"[\u3400-\u9fff]", c["text"]))
            pages.append({"page": i, "issues": issues})
    return {"pages": pages, "rendered_cjk_fonts": glyphs}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("docx", type=Path)
    parser.add_argument("--type", default="technical",
                        choices=("technical", "report", "request", "letter", "notice", "minutes"))
    parser.add_argument("--centered-tables", action="store_true", help="核查普通表格逐格居中")
    parser.add_argument("--pdf", type=Path, help="使用本地渲染导出的 PDF")
    parser.add_argument("--odd-even-pages", action="store_true", help="检查从 1 起的奇偶页页码")
    parser.add_argument("--hide-first", action="store_true", help="按模板检查首页隐藏页码")
    args = parser.parse_args()
    if args.hide_first and not args.odd_even_pages:
        parser.error("--hide-first 需要 --odd-even-pages")
    if args.odd_even_pages and args.pdf is None:
        parser.error("--odd-even-pages 需要本地渲染 PDF")
    try:
        page = select_profile(ASSETS / "body-profile.json", args.type)["page_mm"]
        result = check_docx(args.docx, page, args.centered_tables)
        if args.pdf:
            result.update(check_pdf(args.pdf, page, args.odd_even_pages, args.hide_first))
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return int(bool(result["docx_issues"]) or any(page["issues"] for page in result.get("pages", [])))
    except (OSError, BadZipFile, ValueError) as error:
        parser.exit(1, f"{error}\n")


if __name__ == "__main__":
    raise SystemExit(main())

import argparse
import json
import re
from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


BLUE = "2E74B5"
DARK_BLUE = "1F4D78"
LIGHT_BLUE = "E8EEF5"
LIGHT_YELLOW = "FFF2CC"
GRID = "C7D2E0"


def set_font(run, name="Microsoft YaHei", size=10.5, bold=False, color="000000", italic=False):
    run.font.name = name
    run._element.get_or_add_rPr().rFonts.set(qn("w:ascii"), name)
    run._element.get_or_add_rPr().rFonts.set(qn("w:hAnsi"), name)
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = RGBColor.from_string(color)


def shade(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_width(cell, dxa):
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_w = tc_pr.find(qn("w:tcW"))
    if tc_w is None:
        tc_w = OxmlElement("w:tcW")
        tc_pr.append(tc_w)
    tc_w.set(qn("w:w"), str(dxa))
    tc_w.set(qn("w:type"), "dxa")


def set_table_geometry(table, widths, indent=120):
    table.autofit = False
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(sum(widths)))
    tbl_w.set(qn("w:type"), "dxa")
    tbl_ind = tbl_pr.find(qn("w:tblInd"))
    if tbl_ind is None:
        tbl_ind = OxmlElement("w:tblInd")
        tbl_pr.append(tbl_ind)
    tbl_ind.set(qn("w:w"), str(indent))
    tbl_ind.set(qn("w:type"), "dxa")
    grid = table._tbl.tblGrid
    for child in list(grid):
        grid.remove(child)
    for width in widths:
        col = OxmlElement("w:gridCol")
        col.set(qn("w:w"), str(width))
        grid.append(col)
    for row in table.rows:
        for cell, width in zip(row.cells, widths):
            set_cell_width(cell, width)


def repeat_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    header = OxmlElement("w:tblHeader")
    header.set(qn("w:val"), "true")
    tr_pr.append(header)


def add_page_number(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = paragraph.add_run("第 ")
    set_font(run, size=9, color="666666")
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    paragraph._p.append(fld)
    run = paragraph.add_run(" 页")
    set_font(run, size=9, color="666666")


def configure_styles(doc):
    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "Microsoft YaHei"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
    normal.font.size = Pt(10.5)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.25
    for name, size, color, before, after in [
        ("Heading 1", 16, BLUE, 18, 10),
        ("Heading 2", 13, BLUE, 14, 7),
        ("Heading 3", 12, DARK_BLUE, 10, 5),
    ]:
        style = styles[name]
        style.font.name = "Microsoft YaHei"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = RGBColor.from_string(color)
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(after)


def configure_document(doc, landscape=False):
    section = doc.sections[0]
    if landscape:
        section.orientation = WD_ORIENT.LANDSCAPE
        section.page_width = Inches(11)
        section.page_height = Inches(8.5)
        section.top_margin = Inches(0.5)
        section.bottom_margin = Inches(0.5)
        section.left_margin = Inches(0.5)
        section.right_margin = Inches(0.5)
    else:
        section.page_width = Inches(8.5)
        section.page_height = Inches(11)
        section.top_margin = Inches(0.75)
        section.bottom_margin = Inches(0.75)
        section.left_margin = Inches(0.8)
        section.right_margin = Inches(0.8)
    section.header_distance = Inches(0.35)
    section.footer_distance = Inches(0.35)
    header = section.header.paragraphs[0]
    header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = header.add_run("本地 OCR 转换结果")
    set_font(run, size=8.5, color="777777")
    add_page_number(section.footer.paragraphs[0])
    configure_styles(doc)


def add_title_block(doc, source_name, mode, threshold):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run("PDF OCR 识别文档")
    set_font(run, size=22, bold=True, color=DARK_BLUE)
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(10)
    run = p.add_run(f"来源：{source_name}  |  模式：{mode}  |  待核对阈值：{threshold:.0%}")
    set_font(run, size=9.5, color="666666", italic=True)
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(12)
    run = p.add_run("说明：低置信度 OCR 内容以黄色突出并加【待核对】；关键编号、金额及英文缩写请结合原 PDF 复核。")
    set_font(run, size=9.5, color="7A5A00")


def grouped_lines(items, tolerance=18):
    rows = []
    normalized = []
    for item in items:
        box = item["box"]
        normalized.append({
            **item,
            "x": min(p[0] for p in box),
            "y": (min(p[1] for p in box) + max(p[1] for p in box)) / 2,
        })
    normalized.sort(key=lambda x: (x["y"], x["x"]))
    for item in normalized:
        if not rows or item["y"] - rows[-1]["y"] > tolerance:
            rows.append({"y": item["y"], "items": [item]})
        else:
            rows[-1]["items"].append(item)
            rows[-1]["y"] = sum(x["y"] for x in rows[-1]["items"]) / len(rows[-1]["items"])
    return rows


def build_text_doc(ocr_dir, output, source_name, threshold, page_limit=None):
    doc = Document()
    configure_document(doc, landscape=False)
    add_title_block(doc, source_name, "可编辑文本", threshold)
    files = sorted(Path(ocr_dir).glob("page-*.json"))
    if page_limit:
        files = files[:page_limit]
    for page_index, path in enumerate(files, 1):
        if page_index > 1:
            doc.add_page_break()
        heading = doc.add_paragraph(style="Heading 1")
        heading.add_run(f"PDF 第 {page_index} 页")
        items = json.loads(path.read_text(encoding="utf-8"))
        image_width = max((max(p[0] for p in x["box"]) for x in items), default=1800)
        for line in grouped_lines(items):
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.line_spacing = 1.15
            left = min(x["x"] for x in line["items"])
            p.paragraph_format.left_indent = Inches(min(1.5, max(0, left / image_width * 1.5)))
            for index, item in enumerate(sorted(line["items"], key=lambda x: x["x"])):
                text = item["text"].strip()
                if not text or text in {"试用水印", "试用", "印"}:
                    continue
                if index:
                    p.add_run("  ")
                low = float(item["score"]) < threshold
                run = p.add_run(("【待核对】" if low else "") + text)
                set_font(run, size=10, color="9C6500" if low else "000000")
                if low:
                    run.font.highlight_color = 7
    doc.save(output)


def add_cell_text(cell, text, low=False, bold=False, size=8.5):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.05
    run = p.add_run(text)
    set_font(run, size=size, bold=bold, color="9C6500" if low else "000000")
    if low:
        shade(cell, LIGHT_YELLOW)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP


def build_table_doc(structured_path, output, source_name, threshold, page_limit=None):
    payload = json.loads(Path(structured_path).read_text(encoding="utf-8"))
    doc = Document()
    configure_document(doc, landscape=True)
    add_title_block(doc, source_name, "结构化表格", threshold)
    headers = ["PDF页", "版块/模块", "一级功能", "二级功能", "功能说明", "备注", "置信度"]
    widths = [600, 1300, 1400, 1500, 3600, 1400, 600]
    sections = payload.get("config", {}).get("sections") or [{"name": "全部内容", "title": "全部内容", "page_start": 1, "page_end": 999999}]
    for section_index, section in enumerate(sections):
        if section_index:
            doc.add_page_break()
        doc.add_paragraph(section.get("title") or section["name"], style="Heading 1")
        table = doc.add_table(rows=1, cols=7)
        table.alignment = WD_TABLE_ALIGNMENT.LEFT
        table.style = "Table Grid"
        for cell, text in zip(table.rows[0].cells, headers):
            add_cell_text(cell, text, bold=True, size=8.5)
            shade(cell, LIGHT_BLUE)
        repeat_header(table.rows[0])
        pages = [p for p in payload["pages"] if section["page_start"] <= p["page"] <= section["page_end"]]
        if page_limit:
            pages = pages[:page_limit]
        for page in pages:
            for row in page["rows"]:
                cells = table.add_row().cells
                values = [str(page["page"]), *row["cells"], f"{row['confidence']:.1%}"]
                for cell, text in zip(cells, values):
                    add_cell_text(cell, text, low="【待核对】" in text, size=8)
        set_table_geometry(table, widths, indent=0)
    doc.save(output)


def main():
    parser = argparse.ArgumentParser(description="Build editable Word files from local OCR output")
    parser.add_argument("--mode", choices=["text", "table"], default="text")
    parser.add_argument("--ocr-dir", type=Path, help="OCR JSON directory for text mode")
    parser.add_argument("--structured", type=Path, help="structured.json for table mode")
    parser.add_argument("--output", required=True, type=Path)
    parser.add_argument("--source-name", default="source.pdf")
    parser.add_argument("--confidence-threshold", type=float, default=0.8)
    parser.add_argument("--page-limit", type=int, help="Useful for testing or partial conversion")
    args = parser.parse_args()
    args.output.parent.mkdir(parents=True, exist_ok=True)
    if args.mode == "text":
        if not args.ocr_dir:
            parser.error("--ocr-dir is required in text mode")
        build_text_doc(args.ocr_dir, args.output, args.source_name, args.confidence_threshold, args.page_limit)
    else:
        if not args.structured:
            parser.error("--structured is required in table mode")
        build_table_doc(args.structured, args.output, args.source_name, args.confidence_threshold, args.page_limit)


if __name__ == "__main__":
    main()

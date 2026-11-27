#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
按《采购预算清单格式规范》把 JSON 数据渲染为 .docx。

用法:
    python build_purchase_list.py --input input.json --output out.docx [--strict]

输入 JSON 结构见 examples/ai_workstation.json 与 examples/website_project.json。
"""

import argparse
import json
import os
import re
import sys

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Emu, Pt, RGBColor

# ---------------------------------------------------------------- 版式常量
CN_FONT = "微软雅黑"
EN_FONT = "Calibri"

BRAND = "0F6E56"
TEXT = "262626"
MUTED = "595959"
WHITE = "FFFFFF"
GROUP_FILL = "E8F1ED"
ZEBRA_FILL = "F4F8F6"
OUTER_LINE = "A9C6BC"
INNER_LINE = "DCE6E2"

CONTENT_WIDTH = 9638          # twips，A4 210mm - 左右各 20mm
TPIW = 635                    # 1 twip = 635 EMU

META_WIDTHS = [1240, 3579, 1240, 3579]

ALIGN = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
}

# 名称 -> (字号half-pt, 粗体, 颜色, 对齐, 段前twip, 段后twip)
STYLE_DEFS = {
    "Doc Title": (36, True, BRAND, "center", 0, 80),
    "Heading 1": (28, True, BRAND, "left", 360, 140),
    "Heading 2": (24, True, BRAND, "left", 240, 100),
    "Meta Label": (19, True, BRAND, "left", 0, 0),
    "Meta Value": (19, False, TEXT, "left", 0, 0),
    "Table Header": (18, True, WHITE, "left", 0, 0),
    "Table Cell": (18, False, TEXT, "left", 0, 0),
    "Table Cell Center": (18, False, TEXT, "center", 0, 0),
    "Table Cell Right": (18, False, TEXT, "right", 0, 0),
    "Table Group": (18, True, BRAND, "left", 0, 0),
    "Table Total": (18, True, BRAND, "right", 0, 0),
    "Table Total Amount": (18, True, BRAND, "right", 0, 0),
    "Signature": (21, False, MUTED, "right", 0, 40),
}


def rgb(hex_str):
    return RGBColor.from_string(hex_str)


# ---------------------------------------------------------------- XML 小工具
def format_cell(cell, width=None, fill=None):
    """一次写好 tcW / shd / vAlign，并保持 OOXML 要求的子元素顺序"""
    tcPr = cell._tc.get_or_add_tcPr()
    gs = tcPr.find(qn("w:gridSpan"))
    for tag in ("w:tcW", "w:shd", "w:vAlign"):
        for old in tcPr.findall(qn(tag)):
            tcPr.remove(old)

    items = []
    if width is not None:
        e = OxmlElement("w:tcW")
        e.set(qn("w:w"), str(int(width)))
        e.set(qn("w:type"), "dxa")
        items.append(e)
    if fill:
        e = OxmlElement("w:shd")
        e.set(qn("w:val"), "clear")
        e.set(qn("w:color"), "auto")
        e.set(qn("w:fill"), fill)
        items.append(e)
    e = OxmlElement("w:vAlign")
    e.set(qn("w:val"), "center")
    items.append(e)

    idx = tcPr.index(gs) if gs is not None else len(tcPr)
    for off, el in enumerate(items):
        tcPr.insert(idx + off, el)
    if width is not None:
        cell.width = Emu(int(width) * TPIW)


def set_grid_widths(table, widths):
    grid = table._tbl.find(qn("w:tblGrid"))
    for gc, w in zip(grid.findall(qn("w:gridCol")), widths):
        gc.set(qn("w:w"), str(int(w)))


def repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:tblHeader")) is None:
        el = OxmlElement("w:tblHeader")
        el.set(qn("w:val"), "true")
        trPr.append(el)


def no_split(row):
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:cantSplit")) is None:
        trPr.append(OxmlElement("w:cantSplit"))


def style_table(table, borders=True):
    """固定布局 + 100% 宽 + 单元格边距 + 边框（仅上下外框，左右无线）

    borders=False 时显式写 6 条 none，避免继承模板默认边框。
    """
    table.autofit = False
    tblPr = table._tbl.tblPr

    for tag in ("w:tblW", "w:tblLayout", "w:tblCellMar", "w:tblBorders"):
        for old in tblPr.findall(qn(tag)):
            tblPr.remove(old)

    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), "5000")
    tblW.set(qn("w:type"), "pct")
    tblPr.append(tblW)

    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)

    mar = OxmlElement("w:tblCellMar")
    for tag, val in (("top", 40), ("start", 0), ("bottom", 40), ("end", 113)):
        e = OxmlElement("w:" + tag)
        e.set(qn("w:w"), str(val))
        e.set(qn("w:type"), "dxa")
        mar.append(e)
    tblPr.append(mar)

    if borders:
        bd = OxmlElement("w:tblBorders")
        spec = {
            "top": ("single", "8", OUTER_LINE),
            "bottom": ("single", "8", OUTER_LINE),
            "left": ("none", "0", "auto"),
            "right": ("none", "0", "auto"),
            "insideH": ("single", "4", INNER_LINE),
            "insideV": ("single", "4", INNER_LINE),
        }
        for tag, (val, sz, color) in spec.items():
            e = OxmlElement("w:" + tag)
            e.set(qn("w:val"), val)
            e.set(qn("w:sz"), sz)
            e.set(qn("w:space"), "0")
            e.set(qn("w:color"), color)
            bd.append(e)
        tblPr.append(bd)
    else:
        bd = OxmlElement("w:tblBorders")
        for tag in ("top", "left", "bottom", "right", "insideH", "insideV"):
            e = OxmlElement("w:" + tag)
            e.set(qn("w:val"), "none")
            e.set(qn("w:sz"), "0")
            e.set(qn("w:space"), "0")
            e.set(qn("w:color"), "auto")
            bd.append(e)
        tblPr.append(bd)


def add_field(paragraph, instr, placeholder="1"):
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), " %s " % instr)
    run = paragraph.add_run(placeholder)
    fld.append(run._r)
    paragraph._p.append(fld)


def title_separator(doc):
    """标题下方 1.5pt 品牌绿横线（空段落底边框）"""
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    b = OxmlElement("w:bottom")
    b.set(qn("w:val"), "single")
    b.set(qn("w:sz"), "12")
    b.set(qn("w:space"), "6")
    b.set(qn("w:color"), BRAND)
    pBdr.append(b)
    pPr.insert(0, pBdr)
    return p


def para_bottom_border(paragraph, color=INNER_LINE, sz="4", space="4"):
    pPr = paragraph._p.get_or_add_pPr()
    for old in pPr.findall(qn("w:pBdr")):
        pPr.remove(old)
    pBdr = OxmlElement("w:pBdr")
    b = OxmlElement("w:bottom")
    b.set(qn("w:val"), "single")
    b.set(qn("w:sz"), sz)
    b.set(qn("w:space"), space)
    b.set(qn("w:color"), color)
    pBdr.append(b)
    pStyle = pPr.find(qn("w:pStyle"))
    pPr.insert((pPr.index(pStyle) + 1) if pStyle is not None else 0, pBdr)


# ---------------------------------------------------------------- 样式搭建
def get_or_create_style(doc, name):
    try:
        return doc.styles[name]
    except KeyError:
        return doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)


def build_styles(doc):
    # docDefaults：西文 Calibri / 中文微软雅黑 / 10.5pt / #262626
    sd = doc.styles.element
    dd = sd.find(qn("w:docDefaults"))
    if dd is None:
        dd = OxmlElement("w:docDefaults")
        sd.insert(0, dd)
    rpd = dd.find(qn("w:rPrDefault"))
    if rpd is None:
        rpd = OxmlElement("w:rPrDefault")
        dd.append(rpd)
    rpr = rpd.find(qn("w:rPr"))
    if rpr is None:
        rpr = OxmlElement("w:rPr")
        rpd.append(rpr)

    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    for attr in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
        if rf.get(qn("w:" + attr)) is not None:
            del rf.attrib[qn("w:" + attr)]
    rf.set(qn("w:ascii"), EN_FONT)
    rf.set(qn("w:hAnsi"), EN_FONT)
    rf.set(qn("w:eastAsia"), CN_FONT)
    rf.set(qn("w:cs"), EN_FONT)

    for tag, val in (("w:sz", "21"), ("w:szCs", "21")):
        e = rpr.find(qn(tag))
        if e is None:
            e = OxmlElement(tag)
            rpr.append(e)
        e.set(qn("w:val"), val)
    col = rpr.find(qn("w:color"))
    if col is None:
        col = OxmlElement("w:color")
        rpr.append(col)
    col.set(qn("w:val"), TEXT)

    for name, (size, bold, color, align, before, after) in STYLE_DEFS.items():
        st = get_or_create_style(doc, name)
        st.font.name = EN_FONT
        rpr = st.element.get_or_add_rPr()
        rpr.get_or_add_rFonts().set(qn("w:eastAsia"), CN_FONT)
        rpr.rFonts.set(qn("w:cs"), EN_FONT)
        st.font.size = Pt(size / 2.0)
        st.font.bold = bold
        st.font.color.rgb = rgb(color)
        pf = st.paragraph_format
        pf.alignment = ALIGN[align]
        pf.space_before = Pt(before / 20.0)
        pf.space_after = Pt(after / 20.0)
        pf.line_spacing = 1.0 if name.startswith("Table") else 1.2
        if name in ("Heading 1", "Heading 2"):
            pPr = st.element.get_or_add_pPr()
            if pPr.find(qn("w:outlineLvl")) is None:
                ol = OxmlElement("w:outlineLvl")
                ol.set(qn("w:val"), "0" if name == "Heading 1" else "1")
                pPr.append(ol)


def setup_page(doc):
    sec = doc.sections[0]
    sec.page_width = Cm(21)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.5)
    sec.bottom_margin = Cm(2.5)
    sec.left_margin = Cm(2)
    sec.right_margin = Cm(2)


# ---------------------------------------------------------------- 内容填充
def write_cell(doc, cell, text, style_name):
    p = cell.paragraphs[0]
    p.style = doc.styles[style_name]
    for r in list(p.runs):
        r._r.getparent().remove(r._r)
    if text not in (None, ""):
        p.add_run(str(text))
    return p


def build_header_footer(doc, header_text):
    sec = doc.sections[0]

    hp = sec.header.paragraphs[0]
    hp.text = ""
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hp.paragraph_format.space_before = Pt(0)
    hp.paragraph_format.space_after = Pt(0)
    hp.paragraph_format.line_spacing = 1.0
    run = hp.add_run(header_text)
    run.font.name = EN_FONT
    run._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), CN_FONT)
    run.font.size = Pt(8)
    run.font.color.rgb = rgb(MUTED)
    para_bottom_border(hp)

    fp = sec.footer.paragraphs[0]
    fp.text = ""
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fp.paragraph_format.space_before = Pt(0)
    fp.paragraph_format.space_after = Pt(0)
    fp.paragraph_format.line_spacing = 1.0

    def _run(text):
        r = fp.add_run(text)
        r.font.name = EN_FONT
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), CN_FONT)
        r.font.size = Pt(8)
        r.font.color.rgb = rgb(MUTED)
        return r

    _run("第 ")
    add_field(fp, "PAGE")
    _run(" 页  共 ")
    add_field(fp, "NUMPAGES")
    _run(" 页")


def build_meta_table(doc, meta_rows):
    table = doc.add_table(rows=len(meta_rows), cols=4)
    style_table(table, borders=False)
    set_grid_widths(table, META_WIDTHS)
    for ri, values in enumerate(meta_rows):
        row = table.rows[ri]
        no_split(row)
        for ci in range(4):
            cell = row.cells[ci]
            format_cell(cell, META_WIDTHS[ci])
            write_cell(doc, cell,
                       values[ci] if ci < len(values) else "",
                       "Meta Label" if ci % 2 == 0 else "Meta Value")
    return table


def normalize_widths(widths, n):
    if not widths:
        return [CONTENT_WIDTH // n] * n
    total = float(sum(widths))
    if abs(total - CONTENT_WIDTH) < 5:
        return [int(w) for w in widths]
    out = [int(round(w / total * CONTENT_WIDTH)) for w in widths]
    out[-1] += CONTENT_WIDTH - sum(out)          # 吸收舍入误差
    return out


def uniq_cells(row):
    """row.cells 会把 gridSpan 单元格重复返回，这里按 tc 去重"""
    out, seen = [], set()
    for c in row.cells:
        key = id(c._tc)
        if key not in seen:
            seen.add(key)
            out.append(c)
    return out


def merge_span(row, widths, i, j):
    """合并第 i..j-1 个 grid 列，并保持总宽不变"""
    if j - i <= 1:
        return
    for _ in range(j - i - 1):
        cs = uniq_cells(row)
        cs[i].merge(cs[i + 1])
    span = sum(widths[i:j])
    for k in range(len(widths)):
        format_cell(row.cells[k], span if i <= k < j else widths[k])


def _infer_amount_col(columns, n):
    for key in ("小计", "金额", "合计", "单价", "价格"):
        for i, c in enumerate(columns):
            if key in str(c):
                return i
    return max(n - 2, 0)


def _fmt(v):
    if isinstance(v, (int, float)):
        return "¥{:,.0f}".format(v)
    return "" if v is None else str(v)


def build_section_table(doc, sec):
    columns = sec["columns"]
    n = len(columns)
    widths = normalize_widths(sec.get("widths"), n)
    aligns = sec.get("aligns") or ["left"] * n
    money_cols = sec.get("money_cols")
    if money_cols is None:
        money_cols = [i for i, c in enumerate(columns)
                      if any(k in str(c) for k in ("小计", "单价", "金额", "价格"))]
    base_style = {"left": "Table Cell", "center": "Table Cell Center",
                  "right": "Table Cell Right"}

    rows_spec = sec.get("rows", [])
    table = doc.add_table(rows=len(rows_spec) + 1, cols=n)
    style_table(table)
    set_grid_widths(table, widths)

    # --- 表头行
    hrow = table.rows[0]
    repeat_header(hrow)
    no_split(hrow)
    for ci in range(n):
        cell = hrow.cells[ci]
        format_cell(cell, widths[ci], BRAND)
        write_cell(doc, cell, columns[ci], "Table Header")

    # --- 数据行
    zebra_index = 0
    for ri, spec in enumerate(rows_spec, start=1):
        row = table.rows[ri]
        no_split(row)

        if isinstance(spec, dict):
            rtype = spec.get("type", "item")

            if rtype == "group":
                merge_span(row, widths, 0, n)
                for k in range(n):
                    format_cell(row.cells[k], CONTENT_WIDTH, GROUP_FILL)
                write_cell(doc, row.cells[0], spec.get("text", ""), "Table Group")
                continue

            if rtype in ("subtotal", "grand"):
                amount_col = spec.get("amount_col", _infer_amount_col(columns, n))
                merge_span(row, widths, 0, amount_col)
                span = sum(widths[:amount_col])
                for k in range(n):
                    format_cell(row.cells[k],
                                span if k < amount_col else widths[k],
                                GROUP_FILL)
                write_cell(doc, row.cells[0], spec.get("text", ""), "Table Total")
                write_cell(doc, row.cells[amount_col],
                           _fmt(spec.get("amount")), "Table Total Amount")
                for k in range(amount_col + 1, n):
                    write_cell(doc, row.cells[k], "", "Table Total")
                continue

            if rtype == "total":
                cells = spec.get("cells", [])
                for ci in range(n):
                    cell = row.cells[ci]
                    format_cell(cell, widths[ci])
                    write_cell(doc, cell,
                               _fmt(cells[ci]) if ci < len(cells) else "",
                               "Table Total Amount")
                continue

            spec = spec.get("cells", [])

        zebra_index += 1
        fill = ZEBRA_FILL if zebra_index % 2 == 0 else None
        for ci in range(n):
            cell = row.cells[ci]
            format_cell(cell, widths[ci], fill)
            value = spec[ci] if ci < len(spec) else ""
            if ci in money_cols:
                value = _fmt(value)
            write_cell(doc, cell, value,
                       base_style[aligns[ci] if ci < len(aligns) else "left"])
    return table


# ---------------------------------------------------------------- 金额勾稽
MONEY_RE = re.compile(r"¥\s*([0-9][0-9,]*(?:\.\d+)?)")


def parse_money(v):
    if v is None:
        return None
    m = MONEY_RE.search(str(v))
    if not m:
        return None
    return float(m.group(1).replace(",", ""))


def verify(data):
    """返回 (warnings, declared)；declared 为各处声明的大额金额"""
    warnings = []
    declared = {}

    for row in data.get("meta", []):
        if row and row[0] == "预算总额":
            val = parse_money(row[1])
            if val is not None:
                declared["信息卡预算总额"] = val

    for sec in data.get("sections", []):
        heading = sec.get("heading", "")
        columns = sec.get("columns", [])
        amount_col = _infer_amount_col(columns, len(columns))
        running = 0.0
        subtotals = []
        for spec in sec.get("rows", []):
            if isinstance(spec, dict):
                rtype = spec.get("type")
                if rtype == "subtotal":
                    val = parse_money(spec.get("amount"))
                    if val is not None:
                        subtotals.append(val)
                        if abs(running - val) > 0.5:
                            warnings.append(
                                "[%s] 分组小计对不上：逐行相加 %.0f ≠ 声明 %.0f（%s）"
                                % (heading, running, val, spec.get("text")))
                    running = 0.0
                elif rtype == "grand":
                    val = parse_money(spec.get("amount"))
                    if val is not None:
                        base = sum(subtotals) if subtotals else running
                        if abs(base - val) > 0.5:
                            warnings.append(
                                "[%s] 总额对不上：%.0f ≠ 声明 %.0f（%s）"
                                % (heading, base, val, spec.get("text")))
                        declared["明细表总额"] = val
                    running = 0.0
                    subtotals = []
                elif rtype == "total":
                    # 取每行合计行的最后一个金额；多个 total 行时以后出现的为准
                    for c in spec.get("cells", []):
                        val = parse_money(c)
                        if val is not None:
                            declared["汇总表合计"] = val
                            break
                continue
            val = parse_money(spec[amount_col] if amount_col < len(spec) else None)
            if val is not None:
                running += val

    if len(set(round(v, 2) for v in declared.values())) > 1:
        warnings.append("各处总额不一致：" + "、".join(
            "%s=%.0f" % (k, v) for k, v in declared.items()))
    return warnings, declared


# ---------------------------------------------------------------- 主流程
def build(data, output):
    doc = Document()
    setup_page(doc)
    build_styles(doc)

    title = data.get("title", "采购预算清单")
    build_header_footer(doc, data.get("header_text") or title.split("（")[0].strip())

    doc.add_paragraph(title, style=doc.styles["Doc Title"])
    title_separator(doc)
    build_meta_table(doc, data.get("meta", []))

    for sec in data.get("sections", []):
        doc.add_paragraph()
        doc.add_paragraph(sec.get("heading", ""), style=doc.styles["Heading 1"])
        build_section_table(doc, sec)

    doc.add_paragraph()
    doc.add_paragraph()
    for line in data.get("signature", []):
        doc.add_paragraph(line, style=doc.styles["Signature"])

    doc.save(output)
    return output


def main():
    ap = argparse.ArgumentParser(description="生成符合公司规范的采购预算清单 docx")
    ap.add_argument("--input", required=True, help="输入 JSON 路径")
    ap.add_argument("--output", required=True, help="输出 docx 路径")
    ap.add_argument("--strict", action="store_true", help="金额勾稽不通过时不产出文件")
    args = ap.parse_args()

    with open(args.input, "r", encoding="utf-8") as f:
        data = json.load(f)

    warnings, declared = verify(data)
    if warnings:
        print("== 金额勾稽 ==")
        for w in warnings:
            print("  [WARN] " + w)
        if args.strict:
            print("  --strict：终止，未生成文件")
            sys.exit(2)
    else:
        total = "%.0f" % list(declared.values())[0] if declared else "—"
        print("== 金额勾稽 == 通过（总额 ¥%s）" % total)

    out_dir = os.path.dirname(os.path.abspath(args.output))
    if out_dir and not os.path.isdir(out_dir):
        os.makedirs(out_dir)
    build(data, args.output)
    print("已生成: %s" % os.path.abspath(args.output))


if __name__ == "__main__":
    main()

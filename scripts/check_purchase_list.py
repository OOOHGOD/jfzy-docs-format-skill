#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
校验一份 .docx 是否符合《采购预算清单格式规范》。

用法:
    python check_purchase_list.py path/to/xxx.docx

退出码：0 = 全部通过；1 = 有 FAIL；2 = 文件打不开。
"""

import os
import re
import sys

import docx
from docx.oxml.ns import qn

CN_FONT = "微软雅黑"
EN_FONT = "Calibri"

EXPECT_STYLE = {
    "Doc Title": {"sz": "36", "bold": True, "color": "0F6E56"},
    "Heading 1": {"sz": "28", "bold": True, "color": "0F6E56"},
    "Meta Label": {"sz": "19", "bold": True, "color": "0F6E56"},
    "Meta Value": {"sz": "19", "bold": None, "color": "262626"},
    "Table Header": {"sz": "18", "bold": True, "color": "FFFFFF"},
    "Table Cell": {"sz": "18", "bold": None, "color": "262626"},
    "Table Group": {"sz": "18", "bold": True, "color": "0F6E56"},
    "Table Total": {"sz": "18", "bold": True, "color": "0F6E56"},
    "Table Total Amount": {"sz": "18", "bold": True, "color": "0F6E56"},
    "Signature": {"sz": "21", "bold": None, "color": "595959"},
}

# 正文宽 9638 twips，容差 ±5
CONTENT_W = 9638

MONEY_RE = re.compile(r"¥\s*([0-9][0-9,]*(?:\.\d+)?)")


def parse_money(s):
    m = MONEY_RE.search(s or "")
    return float(m.group(1).replace(",", "")) if m else None


class Checker:
    def __init__(self):
        self.passed = []
        self.failed = []
        self.warned = []

    def ok(self, msg):
        self.passed.append(msg)
        print("  [PASS] " + msg)

    def fail(self, msg):
        self.failed.append(msg)
        print("  [FAIL] " + msg)

    def warn(self, msg):
        self.warned.append(msg)
        print("  [WARN] " + msg)


def twip(v):
    return None if v is None else round(v / 635.0, 1)   # EMU → twips


def check_page(ck, doc):
    print("== 页面 ==")
    sec = doc.sections[0]
    (ck.ok if abs(twip(sec.page_width) - 11906) <= 2 else ck.fail)(
        "纸张 A4 宽（%.0f twips）" % twip(sec.page_width))
    (ck.ok if abs(twip(sec.left_margin) - 1134) <= 2 else ck.fail)(
        "左右边距 2 cm（%.0f）" % twip(sec.left_margin))
    (ck.ok if abs(twip(sec.top_margin) - 1417) <= 2 else ck.fail)(
        "上下边距 2.5 cm（%.0f）" % twip(sec.top_margin))


def check_fonts(ck, doc):
    print("== 字体默认值 ==")
    dd = doc.styles.element.find(qn("w:docDefaults"))
    if dd is None:
        ck.fail("缺 docDefaults")
        return
    rpr = dd.find(qn("w:rPrDefault")).find(qn("w:rPr"))
    rf = rpr.find(qn("w:rFonts"))
    ea = rf.get(qn("w:eastAsia")) if rf is not None else None
    (ck.ok if ea == CN_FONT else ck.fail)("中文字体 eastAsia=微软雅黑（当前 %s）" % ea)
    ascii_ = rf.get(qn("w:ascii")) if rf is not None else None
    (ck.ok if ascii_ == EN_FONT else ck.fail)("西文字体 ascii=Calibri（当前 %s）" % ascii_)
    sz = rpr.find(qn("w:sz"))
    (ck.ok if sz is not None and sz.get(qn("w:val")) == "21" else ck.fail)(
        "正文字号 10.5 pt")
    col = rpr.find(qn("w:color"))
    (ck.ok if col is not None and col.get(qn("w:val")).upper() == "262626" else ck.fail)(
        "正文颜色 #262626")


def check_styles(ck, doc):
    print("== 样式 ==")
    for name, want in EXPECT_STYLE.items():
        try:
            st = doc.styles[name]
        except KeyError:
            ck.fail("缺样式 %s" % name)
            continue
        rpr = st.element.find(qn("w:rPr"))
        problems = []
        if rpr is not None:
            sz = rpr.find(qn("w:sz"))
            if sz is not None and sz.get(qn("w:val")) != want["sz"]:
                problems.append("字号=%s≠%s" % (sz.get(qn("w:val")), want["sz"]))
            b = rpr.find(qn("w:b"))
            actual_bold = b is not None and b.get(qn("w:val")) not in ("0", "false")
            if want["bold"] is True and not actual_bold:
                problems.append("应为粗体")
            col = rpr.find(qn("w:color"))
            if col is not None and col.get(qn("w:val")).upper() != want["color"]:
                problems.append("颜色=%s≠%s" % (col.get(qn("w:val")), want["color"]))
        (ck.fail if problems else ck.ok)(
            "样式 %s%s" % (name, "：" + "、".join(problems) if problems else ""))


def _cell_fill(cell):
    tcPr = cell._tc.tcPr
    if tcPr is None:
        return None
    shd = tcPr.find(qn("w:shd"))
    return shd.get(qn("w:fill")) if shd is not None else None


def check_tables(ck, doc):
    print("== 表格 ==")
    tables = doc.tables
    if not tables:
        ck.fail("没有表格")
        return

    # 表0：信息卡无边框
    t0 = tables[0]
    bd = t0._tbl.tblPr.find(qn("w:tblBorders"))
    if bd is not None and all(
            bd.find(qn("w:" + k)) is not None
            and bd.find(qn("w:" + k)).get(qn("w:val")) == "none"
            for k in ("top", "bottom", "left", "right", "insideH", "insideV")):
        ck.ok("表0 信息卡无边框")
    else:
        ck.fail("表0 信息卡应无边框")

    # 数据表：外框/表头底纹/跨页重复/固定布局/列宽合计
    for i, t in enumerate(tables[1:], start=1):
        bd = t._tbl.tblPr.find(qn("w:tblBorders"))
        bad = []
        if bd is None:
            bad.append("缺 tblBorders")
        else:
            top = bd.find(qn("w:top"))
            if not (top is not None and top.get(qn("w:color"), "").upper() == "A9C6BC"):
                bad.append("外框颜色≠A9C6BC")
            left = bd.find(qn("w:left"))
            if not (left is not None and left.get(qn("w:val")) == "none"):
                bad.append("左右框应为 none")
            ih = bd.find(qn("w:insideH"))
            if not (ih is not None and ih.get(qn("w:color"), "").upper() == "DCE6E2"):
                bad.append("内线颜色≠DCE6E2")
        layout = t._tbl.tblPr.find(qn("w:tblLayout"))
        if not (layout is not None and layout.get(qn("w:type")) == "fixed"):
            bad.append("非固定布局")
        grid = t._tbl.find(qn("w:tblGrid"))
        if grid is not None:
            total = sum(int(g.get(qn("w:w"))) for g in grid.findall(qn("w:gridCol")))
            if abs(total - CONTENT_W) > 5:
                bad.append("列宽合计 %d≠%d" % (total, CONTENT_W))
        # 表头底纹
        if len(t.rows) > 0:
            f = _cell_fill(t.rows[0].cells[0])
            if (f or "").upper() != "0F6E56":
                bad.append("表头底纹≠0F6E56")
            trPr = t.rows[0]._tr.find(qn("w:trPr"))
            if not (trPr is not None and trPr.find(qn("w:tblHeader")) is not None):
                bad.append("表头行缺 tblHeader（不跨页重复）")
        (ck.fail if bad else ck.ok)(
            "表%d（%d 列）%s" % (i, len(t.columns), "：" + "、".join(bad) if bad else "OK"))


def check_structure(ck, doc):
    print("== 结构 ==")
    texts = [(p.style.name, p.text.strip()) for p in doc.paragraphs if p.text.strip()]
    if not texts:
        ck.fail("文档为空")
        return
    if texts[0][0] != "Doc Title":
        ck.fail("首段应为 Doc Title（当前 %s）" % texts[0][0])
    else:
        ck.ok("首段 Doc Title")
        if "采购预算清单" not in texts[0][1]:
            ck.warn("标题未含「采购预算清单」")
    h1 = [t for s, t in texts if s == "Heading 1"]
    if not h1:
        ck.fail("没有 Heading 1 章节")
    else:
        ck.ok("章节：" + "、".join(h1))
        if not any("采购明细清单" in h for h in h1):
            ck.fail("缺「采购明细清单」章节")
        if not any("分类汇总" in h for h in h1):
            ck.fail("缺「分类汇总」章节")
    if texts[-1][0] != "Signature" or texts[-2][0] != "Signature":
        ck.warn("末尾不是两行 Signature 落款")
    else:
        ck.ok("落款为 Signature")
        if "运营专员-AI应用部署方向" not in texts[-2][1]:
            ck.warn("落款岗位非「运营专员-AI应用部署方向」")

    # 标题分隔线
    body = doc.element.body
    first_tbl_idx = None
    for i, ch in enumerate(body.iterchildren()):
        if ch.tag == qn("w:tbl"):
            first_tbl_idx = i
            break
    found = False
    for ch in body.iterchildren():
        if ch.tag != qn("w:p"):
            break
        pPr = ch.find(qn("w:pPr"))
        if pPr is not None:
            bdr = pPr.find(qn("w:pBdr"))
            if bdr is not None:
                b = bdr.find(qn("w:bottom"))
                if b is not None and b.get(qn("w:color"), "").upper() == "0F6E56":
                    found = True
    (ck.ok if found else ck.fail)("标题下 1.5pt 品牌绿分隔线")


def check_amounts(ck, doc):
    print("== 金额勾稽 ==")
    money_cells = []
    for t in doc.tables:
        for row in t.rows:
            for c in row.cells:
                v = parse_money(c.text)
                if v is not None:
                    money_cells.append((c.text.strip(), v))
    if not money_cells:
        ck.fail("没有找到 ¥ 金额")
        return
    # 预算总额应至少在 信息卡 / 明细表总额行 / 汇总表合计 中出现 2 次以上
    big = max(v for _, v in money_cells)
    hits = sum(1 for _, v in money_cells if v == big)
    label = "¥%s" % format(big, ",.0f")
    if hits >= 2:
        ck.ok("预算总额 %s 在文中出现 %d 处" % (label, hits))
    else:
        ck.fail("预算总额 %s 只出现 %d 处（应≥2：信息卡 + 明细表 + 汇总表）" % (label, hits))
    # 次大额若与最大额差 <5%，提示可能写错
    for txt, v in money_cells:
        if big > v > big * 0.95:
            ck.warn("近似但不相等的大额：%s" % txt)
            break


def check_writing(ck, doc):
    print("== 文案口径 ==")
    full = []
    for p in doc.paragraphs:
        full.append(p.text)
    for t in doc.tables:
        for row in t.rows:
            for c in row.cells:
                full.append(c.text)
    text = "\n".join(full)
    issues = []
    for m in re.finditer(r"¥\s+[0-9]", text):
        issues.append("「¥」与数字间有空格：" + text[max(0, m.start() - 10):m.end() + 5])
        break
    for m in re.finditer(r"¥[0-9]+\.[0-9]{2}", text):
        issues.append("金额带小数：" + m.group(0))
        break
    for m in re.finditer(r"¥(\d{5,})(?![\d,])", text):
        issues.append("金额缺千分位：" + m.group(0))
        break
    if "TBD" in text or "待定" in text:
        issues.append("出现「TBD/待定」，应写 — 或说明")
    (ck.fail if issues else ck.ok)(
        "金额格式" + ("：" + "、".join(issues) if issues else ""))


def main():
    if len(sys.argv) < 2 or not os.path.isfile(sys.argv[1]):
        print("用法: python check_purchase_list.py path/to/xxx.docx")
        sys.exit(2)
    path = sys.argv[1]
    print("检查: %s" % os.path.abspath(path))
    try:
        doc = docx.Document(path)
    except Exception as e:
        print("打不开: %s" % e)
        sys.exit(2)

    ck = Checker()
    check_page(ck, doc)
    check_fonts(ck, doc)
    check_styles(ck, doc)
    check_tables(ck, doc)
    check_structure(ck, doc)
    check_amounts(ck, doc)
    check_writing(ck, doc)

    print("\n== 结果 ==")
    print("PASS %d  FAIL %d  WARN %d" % (len(ck.passed), len(ck.failed), len(ck.warned)))
    sys.exit(1 if ck.failed else 0)


if __name__ == "__main__":
    main()

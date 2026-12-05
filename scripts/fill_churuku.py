#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Fill 大连大学 出入库单 (入库/出库) from a JSON spec.

Usage:
    python fill_churuku.py spec.json

Spec:
{
  "template": "C:\\...\\出入库1.docx",
  "output":   "E:\\...\\大连大学_出入库单_2026-12-04.docx",
  "college":  "生命健康学院",              # optional
  "project":  "网线、固态继电器采购",        # replaces 项目名称：***
  "items": [
    {"name": "网线", "unit_price": 790.00, "qty": 9, "amount": 7110.00},
    {"name": "固态继电器", "unit_price": 180.00, "qty": 16}
  ],
  "total": 9990.00                          # optional cross-check
}
`amount` is optional: defaults to unit_price * qty.
"""

import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import skill_config  # noqa: E402

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt

FONT = "仿宋"
SIZE = 15
FIRST_ITEM_ROW = 2
LAST_ITEM_ROW = 12
TOTAL_ROW = 13


def _clean_cell(cell):
    for extra in cell.paragraphs[1:]:
        extra._element.getparent().remove(extra._element)


def _style_run(run, size=SIZE, bold=False):
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    rpr = run._element.get_or_add_rPr()
    fonts = rpr.find(qn("w:rFonts"))
    if fonts is None:
        fonts = rpr.makeelement(qn("w:rFonts"), {})
        rpr.append(fonts)
    fonts.set(qn("w:eastAsia"), FONT)


def set_cell(cell, text, bold=False):
    _clean_cell(cell)
    p = cell.paragraphs[0]
    for r in list(p.runs):
        r._element.getparent().remove(r._element)
    run = p.add_run(text)
    _style_run(run, bold=bold)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER


def replace_in_paragraph(p, old, new):
    hit = False
    for r in p.runs:
        if old in r.text:
            r.text = r.text.replace(old, new)
            hit = True
    if not hit and old in p.text:
        for r in list(p.runs):
            r._element.getparent().remove(r._element)
        run = p.add_run(p.text.replace(old, new)) if p.text else p.add_run(new)
        _style_run(run, size=12)
        hit = True
    return hit


def drop_leading_blank_landscape_paragraph(doc):
    """Template page 1 is an empty landscape section; drop it so the doc starts at 入库单."""
    for p in doc.paragraphs:
        if p.text.strip():
            continue
        xml = p._p.xml
        if "<w:sectPr" in xml:
            p._p.getparent().remove(p._p)
            return True
        return False
    return False


def fill_table(table, items, college):
    if college:
        r0 = table.rows[0].cells[0]
        replace_in_paragraph(r0.paragraphs[0], "生命健康学院", college)

    for offset, item in enumerate(items):
        row = table.rows[FIRST_ITEM_ROW + offset]
        name = item["name"]
        unit_price = float(item["unit_price"])
        qty = item["qty"]
        amount = float(item.get("amount", round(unit_price * qty, 2)))
        set_cell(row.cells[0], name)
        set_cell(row.cells[1], f"{unit_price:.2f}")
        set_cell(row.cells[2], f"{qty:g}")
        set_cell(row.cells[3], f"{amount:.2f}")

    for offset in range(len(items), LAST_ITEM_ROW - FIRST_ITEM_ROW + 1):
        row = table.rows[FIRST_ITEM_ROW + offset]
        for cell in row.cells:
            set_cell(cell, "")

    total_qty = sum(item["qty"] for item in items)
    total_amount = round(
        sum(float(item.get("amount", round(float(item["unit_price"]) * item["qty"], 2))) for item in items), 2
    )
    row = table.rows[TOTAL_ROW]
    set_cell(row.cells[1], "-", bold=True)
    set_cell(row.cells[2], f"{total_qty:g}", bold=True)
    set_cell(row.cells[3], f"{total_amount:.2f}", bold=True)
    return total_qty, total_amount


def main(spec_path):
    with open(spec_path, encoding="utf-8") as fh:
        spec = json.load(fh)

    doc = docx.Document(skill_config.template("churuku", spec))
    items = spec["items"]
    if not items:
        raise SystemExit("spec has no items")
    if len(items) > LAST_ITEM_ROW - FIRST_ITEM_ROW + 1:
        raise SystemExit(f"too many items: {len(items)} (max 11)")

    dropped = drop_leading_blank_landscape_paragraph(doc)

    totals = []
    for table in doc.tables:
        totals.append(fill_table(table, items, spec.get("college", "生命健康学院")))

    for p in doc.paragraphs:
        if "***" in p.text:
            replace_in_paragraph(p, "***", spec.get("project", ""))

    doc.save(spec["output"])

    qty, amount = totals[0]
    report = {
        "output": spec["output"],
        "dropped_blank_page": dropped,
        "tables": len(doc.tables),
        "total_qty": qty,
        "total_amount": amount,
        "expected_total": spec.get("total"),
        "matches": spec.get("total") is None or abs(amount - float(spec["total"])) < 0.005,
    }
    print(json.dumps(report, ensure_ascii=False))
    if not report["matches"]:
        print("WARNING: total does not match invoice price+tax", file=sys.stderr)


if __name__ == "__main__":
    main(sys.argv[1])
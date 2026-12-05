#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Fill 大连大学采购风险说明书 from a JSON spec.

Usage:
    python risk_form.py spec.json

Spec:
{
  "template": "C:\\...\\1万以内：大连大学采购风险说明书.docx",
  "output":   "E:\\...\\网线、固态继电器采购风险说明书.docx",
  "goods": "网线、固态继电器",
  "amount": 9990.00,
  "method": "offline",            # offline | online_self | central_online | compare | single_source
  "online_reason": "none",        # none | unsuitable | pricey
  "risks": {"split": "yes", "catalog": "yes"},
  "prices": {"supermarket": "", "other": ""}   # only for online_reason=pricey
}

Checkboxes are Wingdings 2 symbol runs (w:sym), not text: 0052 = checked, 00A3 = empty.
"""

import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import skill_config  # noqa: E402

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

FONT = "仿宋"
CHECKED = "0052"
EMPTY = "00A3"
GOODS_COLOR = RGBColor(0x1A, 0x1A, 0x1A)


def syms_in(paragraph):
    return [el for el in paragraph._p.iter() if el.tag == qn("w:sym")]


def set_sym(paragraph, index, checked):
    found = syms_in(paragraph)
    if index >= len(found):
        raise SystemExit(f"paragraph has {len(found)} checkboxes, wanted #{index}: {paragraph.text!r}")
    found[index].set(qn("w:char"), CHECKED if checked else EMPTY)


def set_group(cells_paragraphs, checked_index):
    for i, p in enumerate(cells_paragraphs):
        set_sym(p, 0, i == checked_index)


def set_goods(cell, text):
    for extra in cell.paragraphs[1:]:
        extra._element.getparent().remove(extra._element)
    p = cell.paragraphs[0]
    runs = list(p.runs)
    if runs:
        runs[0].text = text
        for r in runs[1:]:
            r._element.getparent().remove(r._element)
        run = runs[0]
    else:
        run = p.add_run(text)
    run.font.name = FONT
    run.font.size = Pt(14)
    run.font.color.rgb = GOODS_COLOR
    rpr = run._element.get_or_add_rPr()
    fonts = rpr.find(qn("w:rFonts"))
    if fonts is None:
        fonts = rpr.makeelement(qn("w:rFonts"), {})
        rpr.append(fonts)
    fonts.set(qn("w:eastAsia"), FONT)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER


def fill_sym_text(p, text):
    """Replace a plain-text paragraph while keeping its run formatting."""
    runs = list(p.runs)
    if runs:
        runs[0].text = text
        for r in runs[1:]:
            r._element.getparent().remove(r._element)
    else:
        p.add_run(text)


def main(spec_path):
    with open(spec_path, encoding="utf-8") as fh:
        spec = json.load(fh)

    amount = float(spec["amount"])
    doc = docx.Document(skill_config.template("risk", spec))
    t = doc.tables[0]

    # r0: 采购内容 (merged c1/c2)
    set_goods(t.rows[0].cells[1], spec["goods"])

    # r1: 金额档位
    lt1w = amount < 10000
    set_sym(t.rows[1].cells[1].paragraphs[0], 0, lt1w)
    set_sym(t.rows[1].cells[2].paragraphs[0], 0, not lt1w)

    # r2: 采购方式 —— 先全部清空，再勾一个
    self_cell = t.rows[2].cells[1]
    central_cell = t.rows[2].cells[2]
    self_paras = self_cell.paragraphs[1:]          # 网上超市 / 线下采购
    central_paras = central_cell.paragraphs[1:]   # 网上超市 / 比价采购 / 单一来源
    for p in self_paras + central_paras:
        for i in range(len(syms_in(p))):
            set_sym(p, i, False)

    routes = {
        "offline": (self_paras, 1),
        "online_self": (self_paras, 0),
        "central_online": (central_paras, 0),
        "compare": (central_paras, 1),
        "single_source": (central_paras, 2),
    }
    # 采购方式没有默认值：必须由用户确认后写进 spec
    method = spec.get("method")
    if method not in routes:
        raise SystemExit(
            "spec.method 必须显式给出，且先问过用户："
            "<1万 用 offline(线下采购) / online_self(自行采购-网上超市)；"
            "1万-5万 用 central_online(部门集中采购-网上超市) / compare(比价采购) / single_source(单一来源采购)"
        )
    group, idx = routes[method]
    set_sym(group[idx], 0, True)

    # r3: 两条承诺 否/是  (each paragraph has [否, 是])
    risk_cell = t.rows[3].cells[1]
    risks = spec.get("risks", {})
    for row_index, key in ((0, "split"), (1, "catalog")):
        answer = str(risks.get(key, "yes")).lower()
        p = risk_cell.paragraphs[row_index]
        set_sym(p, 0, answer in ("no", "false", "0"))
        set_sym(p, 1, answer in ("yes", "true", "1"))

    # r4: 网上超市以外采购说明
    reason_cell = t.rows[4].cells[1]
    reason = spec.get("online_reason", "none")
    p_none = reason_cell.paragraphs[1]
    p_unsuitable = reason_cell.paragraphs[2]
    p_pricey = reason_cell.paragraphs[3]
    set_sym(p_none, 0, reason == "none")
    set_sym(p_pricey, 0, reason == "pricey")
    if reason == "unsuitable":
        set_sym(p_unsuitable, 0, True)
    else:
        for i in range(len(syms_in(p_unsuitable))):
            set_sym(p_unsuitable, i, False)

    if reason == "pricey":
        prices = spec.get("prices", {})
        text = p_pricey.text
        text = text.replace("网上超市商品价格     ", f"网上超市商品价格 {prices.get('supermarket', '____')} ", 1)
        text = text.replace("其他渠道商品价格    ", f"其他渠道商品价格 {prices.get('other', '____')} ", 1)
        fill_sym_text(p_pricey, text)

    doc.save(spec["output"])

    def count(cell, want):
        return sum(1 for p in cell.paragraphs for s in syms_in(p) if s.get(qn("w:char")) == want)

    report = {
        "output": spec["output"],
        "amount": amount,
        "band": "<1万" if lt1w else "1万-5万",
        "method": method,
        "online_reason": reason,
        "checked_symbols": count(t.rows[0].cells[1], CHECKED)
        + count(t.rows[1].cells[1], CHECKED)
        + count(t.rows[1].cells[2], CHECKED)
        + count(t.rows[2].cells[1], CHECKED)
        + count(t.rows[2].cells[2], CHECKED)
        + count(t.rows[3].cells[1], CHECKED)
        + count(t.rows[4].cells[1], CHECKED),
        "empty_symbols": count(t.rows[2].cells[1], EMPTY) + count(t.rows[3].cells[1], EMPTY),
    }
    print(json.dumps(report, ensure_ascii=False))


if __name__ == "__main__":
    main(sys.argv[1])
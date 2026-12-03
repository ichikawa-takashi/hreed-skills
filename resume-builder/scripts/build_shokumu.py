#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""職務経歴書ジェネレータ
雛形 Word の段落・表スタイルをそのまま流用して JSON を流し込む。
・会社が複数ある場合は雛形の表を丸ごと複製する（罫線・列幅は雛形のまま）
・詳細版（既定）：各社ごとに【業務スタイル】【担当地域】【対応顧客層】【業務内容】【実績】【工夫した点】
  ＋ 自己PR 5本（各500〜1000字）
・簡易版（"形式": "簡易"）：各社ごとに【業務内容】【業務環境】【心がけていたこと】
  ＋ 自己PR 2本（各150〜250字）。実績の創作・〇の数値は入れない
使い方: python3 build_shokumu.py data.json out.docx [template.docx]
"""
import copy
import json
import sys

from docx import Document
from docx.shared import Pt

# 詳細版（既定）
SECTIONS = ["業務スタイル", "担当地域", "対応顧客層", "業務内容", "実績", "工夫した点"]
# 簡易版（低レイヤー向け）：実績を作らず、業務内容を厚く書く
SECTIONS_SIMPLE = ["業務内容", "業務環境", "心がけていたこと"]


def clone_para(src_p):
    """雛形段落を複製して空にする（pPr / rPr をそのまま引き継ぐ）"""
    new = copy.deepcopy(src_p._p)
    for r in new.findall(
        "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}r"
    ):
        new.remove(r)
    return new


def add_run(p, text, bold=False):
    run = p.add_run(text)
    run.font.name = "MS Mincho"
    rpr = run._element.get_or_add_rPr()
    rf = rpr.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rFonts")
    if rf is not None:
        for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
            rf.set(
                "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}" + attr,
                "MS Mincho",
            )
    run.bold = bold
    return run


def fill_cell(cell, blocks):
    """cell 内の段落を作り直す。blocks = [(text, bold), ...]"""
    from docx.text.paragraph import Paragraph

    base = cell.paragraphs[0]
    # 1段落目を使い、以降は複製で追加
    for r in list(base.runs):
        r._element.getparent().remove(r._element)
    anchor = base._p
    first = True
    for text, bold in blocks:
        if first:
            p = base
            first = False
        else:
            new_el = clone_para(base)
            anchor.addnext(new_el)
            anchor = new_el
            p = Paragraph(new_el, cell)
        if text:
            add_run(p, text, bold)


def company_blocks(c, sections=None):
    blocks = []
    for i, key in enumerate(sections or SECTIONS):
        val = c.get(key)
        if not val:
            continue
        if i:
            blocks.append(("", False))
        blocks.append((f"【{key}】", True))
        for line in str(val).split("\n"):
            blocks.append((line, False))
    return blocks


def build(data, template, out):
    doc = Document(template)
    ps = doc.paragraphs
    # 形式：詳細（既定）／簡易（低レイヤー向け）
    simple = str(data.get("形式", "詳細")).startswith("簡")
    sections = SECTIONS_SIMPLE if simple else SECTIONS

    # ---- 日付・氏名 ----
    if data.get("作成日"):
        ps[1].runs[0].text = f"{data['作成日']} 現在"
    ps[2].runs[0].text = f"氏名：{data.get('氏名', '')}"

    # ---- 会社ごとの表 ----
    companies = data.get("会社", [])
    base_tbl = doc.tables[0]
    tables = [base_tbl]
    anchor = base_tbl._tbl
    spacer = ps[5]  # 表の直後の空段落（複製元）
    for _ in companies[1:]:
        gap = clone_para(spacer)
        anchor.addnext(gap)
        new_tbl = copy.deepcopy(base_tbl._tbl)
        gap.addnext(new_tbl)
        anchor = new_tbl
        from docx.table import Table

        tables.append(Table(new_tbl, doc))

    for tbl, c in zip(tables, companies):
        fill_cell(tbl.rows[0].cells[0], [(f"　{c.get('社名', '')}", True)])
        info = "資本金：{}　従業員数：{}　業種：{}".format(
            c.get("資本金", "－"), c.get("従業員数", "－"), c.get("業種", "－")
        )
        fill_cell(tbl.rows[1].cells[0], [(info, False)])
        period = [(l, False) for l in str(c.get("期間", "")).split("\n")]
        fill_cell(tbl.rows[3].cells[0], period)
        fill_cell(tbl.rows[3].cells[1], company_blocks(c, sections))

    # ---- PCスキル ----
    pc = data.get("PCスキル", {})
    for para, key in ((ps[8], "Word"), (ps[9], "Excel"), (ps[10], "PowerPoint")):
        if pc.get(key):
            para.runs[0].text = f"{key}：{pc[key]}"

    # ---- 資格（■資格 の直後に追記）----
    from docx.text.paragraph import Paragraph

    qual_anchor = ps[12]._p
    for q in data.get("資格", []):
        new_el = clone_para(ps[12])
        qual_anchor.addnext(new_el)
        qual_anchor = new_el
        add_run(Paragraph(new_el, doc), f"・{q}")

    # ---- 自己PR（■自己ＰＲ の直後に追記）----
    pr_para = ps[16]
    pr_para.runs[0].text = "■自己ＰＲ"
    pr_anchor = pr_para._p
    items = data.get("自己PR", [])
    for i, item in enumerate(items, 1):
        for text, bold in (
            (f"{i}.{item.get('タイトル', '')}", True),
            *[(l, False) for l in str(item.get("エピソード", "")).split("\n")],
            ("", False),
        ):
            new_el = clone_para(pr_para)
            pr_anchor.addnext(new_el)
            pr_anchor = new_el
            if text:
                add_run(Paragraph(new_el, doc), text, bold)

    doc.save(out)
    return out


if __name__ == "__main__":
    data_path, out_path = sys.argv[1], sys.argv[2]
    tmpl = sys.argv[3] if len(sys.argv) > 3 else "templates/shokumu_template.docx"
    with open(data_path, encoding="utf-8") as f:
        build(json.load(f), tmpl, out_path)
    print("done:", out_path)

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""履歴書ジェネレータ
雛形 Excel（A4サイズ・見開き2枚レイアウト）へ JSON を流し込む。
セル結合・罫線・行高・列幅・印刷設定は一切変更しない。値とフォント／配置のみ設定する。
使い方: python3 build_rirekisho.py data.json out.xlsx [template.xlsx]
"""
import json
import sys
from datetime import date, datetime

import openpyxl
from openpyxl.styles import Alignment, Font

FONT = "MS Mincho"
SHEET = "A4サイズ"

# 左ページ 学歴・職歴（年=A, 月=B, 内容=C）
LEFT_HISTORY_ROWS = list(range(16, 36))          # 20行
# 右ページ 学歴・職歴つづき（年=I, 月=J, 内容=K）※結合セルの先頭行のみ
RIGHT_HISTORY_ROWS = [4, 5, 6, 7, 8, 10, 11, 12, 14]   # 9行
# 右ページ 免許・資格（年=I, 月=J, 内容=K）
LICENSE_ROWS = list(range(16, 23))               # 7行


def put(ws, coord, value, size=11, *, wrap=False, halign=None, valign="center"):
    """値を書き込み、日本語フォントと配置だけ整える（罫線・結合には触らない）"""
    cell = ws[coord]
    cell.value = value
    cell.font = Font(name=FONT, size=size)
    cell.alignment = Alignment(
        horizontal=halign,
        vertical=valign,
        wrap_text=wrap,
        shrink_to_fit=not wrap,
    )
    return cell


def autofit_size(text, width_units, height_pt, max_size=10.5, min_size=7.5):
    """記入枠の幅（Excel列幅の合計）と高さ（pt）から、はみ出さないフォントサイズを求める。
    全角約(width_units/2)文字/行 @11pt、行送り=文字サイズ×1.22 で概算する。"""
    text = str(text or "")
    lines_in_text = text.count("\n") + 1
    chars = max(len(text.replace("\n", "")), 1) + lines_in_text * 4  # 改行の余白を加味
    size = max_size
    while size > min_size:
        per_line = max((width_units / 2.2) * (11.0 / size), 1)
        lines = height_pt / (size * 1.45)
        if per_line * lines * 0.95 >= chars:
            return round(size, 1)
        size -= 0.5
    return min_size


def copy_font(font):
    return Font(
        name=font.name, size=font.sz, bold=font.b, italic=font.i, color=font.color
    )


def calc_age(birth: date, on: date) -> int:
    return on.year - birth.year - ((on.month, on.day) < (birth.month, birth.day))


def parse_date(s):
    if not s:
        return None
    s = str(s).strip().replace("/", "-").replace("年", "-").replace("月", "-").replace("日", "")
    return datetime.strptime(s.strip("-"), "%Y-%m-%d").date()


def write_history(ws, rows, entries, ycol, mcol, ccol, size=11):
    """年月＋内容を行に流す。'中央'/'右寄せ' フラグで見出し行・「以上」に対応"""
    used = 0
    for entry, row in zip(entries, rows):
        text = entry.get("内容", "")
        if entry.get("中央"):
            halign = "center"
        elif entry.get("右寄せ"):
            halign = "right"
        else:
            halign = None
        if entry.get("年"):
            put(ws, f"{ycol}{row}", entry["年"], size, halign="center")
        if entry.get("月"):
            put(ws, f"{mcol}{row}", entry["月"], size, halign="center")
        put(ws, f"{ccol}{row}", text, size, halign=halign)
        used += 1
    return entries[used:]


def build(data, template, out):
    wb = openpyxl.load_workbook(template)
    ws = wb[SHEET]
    today = parse_date(data.get("作成日")) or date.today()

    # ---- 日付（雛形は TEXT(NOW()) の数式。作成日指定があれば固定文字に置換）----
    if data.get("作成日"):
        keep = ws["E2"].font
        ws["E2"] = f"{today.year}年{today.month}月{today.day}日　現在"
        ws["E2"].font = copy_font(keep)

    # ---- 氏名・性別・生年月日 ----
    put(ws, "B3", data.get("ふりがな", ""), 9)
    put(ws, "B4", data.get("氏名", ""), 16)
    if data.get("性別"):
        put(ws, "E3", data["性別"], 11, halign="center")

    birth = parse_date(data.get("生年月日"))
    if birth:
        age = data.get("年齢") or calc_age(birth, today)
        put(ws, "B6", f"　{birth.year}年　{birth.month}月　{birth.day}日生　（満　{age}　歳）", 11)

    # ---- 現住所・連絡先 ----
    put(ws, "B7", data.get("現住所ふりがな", ""), 9)
    if data.get("郵便番号"):
        put(ws, "B8", f"（〒{data['郵便番号']}）", 11)
    addr = "　" + data.get("現住所", "")
    put(ws, "A9", addr, autofit_size(addr, 64.0, 52.5, max_size=11), wrap=True, valign="top")
    put(ws, "G7", data.get("電話", ""), 10)
    put(ws, "F9", "　" + data.get("メール", ""), 10, valign="top")

    put(ws, "B11", data.get("連絡先ふりがな", ""), 9)
    if data.get("連絡先郵便番号"):
        put(ws, "B12", f"（〒{data['連絡先郵便番号']}）", 11)
    # 連絡先：「同上」など短い記載は枠の上下中央・左右中央に置く（運用ルール）
    contact = data.get("連絡先", "同上")
    if len(contact.strip()) <= 6:
        put(ws, "A13", contact.strip(), 11, halign="center", valign="center")
    else:
        addr2 = "　" + contact
        put(ws, "A13", addr2, autofit_size(addr2, 64.0, 52.5, max_size=11), wrap=True, valign="top")
    put(ws, "G11", data.get("連絡先電話", ""), 10)
    if data.get("連絡先メール"):
        put(ws, "F13", "　" + data["連絡先メール"], 10, valign="top")

    # ---- 学歴・職歴（左20行 → 右9行へ折り返し）----
    history = list(data.get("学歴職歴", []))
    if history and not any(h.get("内容", "").strip() == "以上" for h in history):
        history.append({"内容": "以上", "右寄せ": True})
    rest = write_history(ws, LEFT_HISTORY_ROWS, history, "A", "B", "C")
    rest = write_history(ws, RIGHT_HISTORY_ROWS, rest, "I", "J", "K")
    if rest:
        print(f"⚠ 学歴・職歴が{len(rest)}行あふれました: {[r.get('内容') for r in rest]}", file=sys.stderr)

    # ---- 免許・資格 ----
    over = write_history(ws, LICENSE_ROWS, list(data.get("免許資格", [])), "I", "J", "K")
    if over:
        print(f"⚠ 免許・資格が{len(over)}行あふれました", file=sys.stderr)

    # ---- 志望の動機・自己PR欄：原則そのまま空欄にする（運用ルール）----
    # 使い回せるように特定企業向けの志望動機は入れない。自己PRは職務経歴書側にあるため書かない。
    # 明示的に "志望動機" が渡されたときだけ記入する。記入枠：I24:K28（幅 51.7 / 高さ 131.25pt）
    motive = str(data.get("志望動機", "") or "").strip()
    if motive:
        put(ws, "I24", motive, autofit_size(motive, 51.7, 131.25), wrap=True, valign="top")
    # ---- 通勤時間ほか（通勤時間の既定は 1.5時間）----
    put(ws, "L24", data.get("通勤時間", "1.5時間"), 11, halign="center")
    if data.get("扶養家族") is not None:
        put(ws, "L26", f"{data['扶養家族']}　人", 11, halign="right")
    if data.get("配偶者"):
        put(ws, "L28", data["配偶者"], 11, halign="center")
    if data.get("配偶者の扶養義務"):
        put(ws, "M28", data["配偶者の扶養義務"], 11, halign="center")
    # 記入枠：I30:M35（幅 89.3 / 高さ 157.5pt）
    # 本人希望記入欄は原則この一文のみ（運用ルール）
    hope = data.get("本人希望", "貴社規定に従います。")
    put(ws, "I30", hope, autofit_size(hope, 89.3, 157.5), wrap=True, valign="top")

    wb.save(out)
    return out


if __name__ == "__main__":
    data_path, out_path = sys.argv[1], sys.argv[2]
    tmpl = sys.argv[3] if len(sys.argv) > 3 else "templates/rirekisho_template.xlsx"
    with open(data_path, encoding="utf-8") as f:
        build(json.load(f), tmpl, out_path)
    print("done:", out_path)

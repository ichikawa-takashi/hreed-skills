"""circus の求人票PDFから、紹介会社（フレッド/Hreed）の情報欄を消す。
「求人提供元 有料職業紹介事業者について」の見出しから最後までを、枠線ごと墨消しする
（最後の注意書き2行も消す。注意書きはメール・LINEの本文で伝える）。
白紙になったページは削除する。最後は求人企業の会社概要の表で終わる。
使い方: python3 -I remove_agency.py 入力.pdf 出力.pdf
"""
import sys, re
import pymupdf

HEADING = "求人提供元"
CHECK = re.compile(r"(?i)hreed|フレッド|050-5893-0633|13-ユ-315119|info@hreed|本求人票に")

src, dst = sys.argv[1], sys.argv[2]
doc = pymupdf.open(src)

def first_y(page, word):
    hits = page.search_for(word)
    return min(r.y0 for r in hits) if hits else None

start = next(((i, first_y(p, HEADING)) for i, p in enumerate(doc) if first_y(p, HEADING) is not None), None)
if not start:
    sys.exit(f"NG 見出し「{HEADING}」が見つからない: {src}")

for i in range(start[0], len(doc)):
    page = doc[i]
    top = start[1] - 4 if i == start[0] else 0
    page.add_redact_annot(pymupdf.Rect(0, top, page.rect.width, page.rect.height), fill=(1, 1, 1))
    page.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_REMOVE,
                          graphics=pymupdf.PDF_REDACT_LINE_ART_REMOVE_IF_COVERED)

for i in range(len(doc) - 1, start[0] - 1, -1):  # 見出し以降で白紙になったページを消す
    p = doc[i]
    if not p.get_text().strip() and not p.get_images():
        doc.delete_page(i)
doc.save(dst, garbage=4, deflate=True)

out = pymupdf.open(dst)
text = "".join(p.get_text() for p in out)
left = sorted(set(m.group() for m in CHECK.finditer(text)))
blank = [i + 1 for i, p in enumerate(out) if not p.get_text().strip()]
ok = not left and not blank
print(("OK" if ok else "NG") + (" 残っている: " + ", ".join(left) if left else "") +
      (f" 白紙ページ: {blank}" if blank else ""), src.split("/")[-1], f"{len(out)}ページ")

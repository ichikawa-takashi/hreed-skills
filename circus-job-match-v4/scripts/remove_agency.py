"""circus の求人票PDFから、紹介会社（フレッド/Hreed）の情報欄を消す。
「求人提供元 有料職業紹介事業者について」の見出しから、最後の注意書き
（「・本求人票に記載されている労働条件…」）の手前までを、枠線ごと墨消しする。
使い方: python3 -I remove_agency.py 入力.pdf 出力.pdf
"""
import sys, re
import pymupdf

HEADING = "求人提供元"
NOTICE = "・本求人票に記載"
CHECK = re.compile(r"(?i)hreed|フレッド|050-5893-0633|13-ユ-315119|info@hreed")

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
    ny = first_y(page, NOTICE)
    bottom = ny - 1 if ny is not None and ny > top else page.rect.height
    page.add_redact_annot(pymupdf.Rect(0, top, page.rect.width, bottom), fill=(1, 1, 1))
    page.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_REMOVE,
                          graphics=pymupdf.PDF_REDACT_LINE_ART_REMOVE_IF_COVERED)
    if ny is not None and ny > top:
        break  # 注意書きより後ろは触らない

for i in range(len(doc) - 1, -1, -1):  # 空になったページを消す
    if not doc[i].get_text().strip() and not doc[i].get_images():
        doc.delete_page(i)
doc.save(dst, garbage=4, deflate=True)

out = pymupdf.open(dst)
text = "".join(p.get_text() for p in out)
left = sorted(set(m.group() for m in CHECK.finditer(text)))
print(("OK" if not left else "NG 残っている: " + ", ".join(left)), src.split("/")[-1],
      f"{len(out)}ページ", "注意書きあり" if NOTICE in text else "注意書きなし")

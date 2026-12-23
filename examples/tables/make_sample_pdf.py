"""Write a three-page PDF with invented tables: ruled, merged cells, and without borders.

    python examples/tables/make_sample_pdf.py examples/out/tables.pdf
"""
import os
import sys

import pymupdf

RULED = [["Branch", "Visitors", "Workshops"], ["Harbor", "4,210", "18"], ["Hillside", "3,975", "22"], ["Old Mill", "1,640", "9"]]
MERGED = [["Season", "Loans", ""], ["", "Adults", "Children"], ["Spring", "820", "1,130"], ["Summer", "640", "1,480"]]
SPANS = {(0, 0): (2, 1), (0, 1): (1, 2)}  # start cell: rows, columns
PLAIN = [["Room", "Seats", "Opens", "Closes"], ["Studio", "12", "09:00", "18:00"], ["Lab", "8", "10:00", "17:00"],
         ["Hall", "90", "08:30", "21:00"], ["Attic", "6", "13:00", "16:00"]]


def table(page, rows, spans=None, ruled=True, x0=60, y0=120, w=150, h=34):
    spans = spans or {}
    hidden = {(r+i, c+j) for (r, c), (a, b) in spans.items() for i in range(a) for j in range(b)} - set(spans)
    for r, row in enumerate(rows):
        for c, text in enumerate(row):
            if (r, c) in hidden:
                continue
            a, b = spans.get((r, c), (1, 1))
            box = pymupdf.Rect(x0+c*w, y0+r*h, x0+(c+b)*w, y0+(r+a)*h)
            head = r < (2 if spans else 1)
            if ruled:
                page.draw_rect(box, color=(.6, .64, .66), fill=(.07, .29, .31) if head else (1, 1, 1), width=.8)
            page.insert_text((box.x0+8, (box.y0+box.y1)/2+4), text, fontsize=12, fontname="hebo" if head else "helv",
                             color=(1, 1, 1) if head and ruled else (.13, .16, .17))


def make(path):
    with pymupdf.open() as doc:
        for title, rows, spans, ruled in (("Visitors by branch", RULED, None, True), ("Loans by season", MERGED, SPANS, True),
                                          ("Opening hours", PLAIN, None, False)):
            page = doc.new_page(width=720, height=405)
            page.insert_text((60, 70), title, fontsize=22, fontname="hebo", color=(.07, .29, .31))
            table(page, rows, spans, ruled)
        doc.set_metadata({})
        doc.save(path)


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    if os.path.exists(sys.argv[1]):
        sys.exit(f"already exists: {sys.argv[1]}")
    os.makedirs(os.path.dirname(os.path.abspath(sys.argv[1])), exist_ok=True)
    make(sys.argv[1])
    print("Saved", os.path.basename(sys.argv[1]))

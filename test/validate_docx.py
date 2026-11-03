# -*- coding: utf-8 -*-
"""Structural validation for a generated 解析.docx (run with the bundled Python)."""
import sys, io, zipfile
from docx import Document
from docx.shared import Pt

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

path = sys.argv[1]
print("zip ok:", zipfile.ZipFile(path).testzip() is None)
d = Document(path)
print("paragraphs:", len(d.paragraphs), "tables:", len(d.tables), "sections:", len(d.sections))
sec = d.sections[0]
print("page %.1fx%.1fcm margins L%.1f R%.1f T%.1f B%.1f" % (
    sec.page_width.cm, sec.page_height.cm,
    sec.left_margin.cm, sec.right_margin.cm, sec.top_margin.cm, sec.bottom_margin.cm))
print("footer:", repr(" ".join(p.text for p in sec.footer.paragraphs)))
print("--- styles ---")
for n in ("Normal", "Title", "Subtitle", "Heading 1"):
    try:
        s = d.styles[n]
        f = s.font
        print("%-10s font=%s size=%s bold=%s" % (n, f.name, f.size.pt if f.size else None, f.bold))
    except KeyError:
        print(n, "MISSING")
print("--- first 14 paragraphs ---")
for i, p in enumerate(d.paragraphs[:14]):
    runs = [(r.text, r.bold) for r in p.runs]
    print(i, p.style.name, repr(p.text[:60]), runs[:3])
print("--- last 8 paragraphs ---")
for p in d.paragraphs[-8:]:
    print(p.style.name, repr(p.text[:70]))
print("--- table ---")
t = d.tables[0]
print("rows", len(t.rows), "cols", len(t.columns))
for r in t.rows[:4]:
    print("  |", " | ".join(c.text for c in r.cells))
print("--- bold correct options check ---")
for p in d.paragraphs:
    if p.text.startswith(("A．", "B．", "C．", "D．")) and any(r.bold for r in p.runs):
        print("  bold-option:", repr(p.text[:40]), [(r.text[:12], r.bold) for r in p.runs])
        break

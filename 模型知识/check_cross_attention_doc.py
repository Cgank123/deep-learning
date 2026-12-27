# -*- coding: utf-8 -*-
"""检查《交叉注意力机制总结》Word 文档。"""
import os
import re
import sys
from docx import Document

sys.stdout.reconfigure(encoding="utf-8")

path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "交叉注意力机制总结.docx")
doc = Document(path)
print("exists:", os.path.exists(path))
print("bytes:", os.path.getsize(path))
print("paragraphs:", len(doc.paragraphs))
print("tables:", len(doc.tables))

headings = []
all_text = []
for p in doc.paragraphs:
    if p.style.name.startswith("Heading"):
        headings.append(f"{p.style.name}: {p.text}")
    all_text.append(p.text)
for t in doc.tables:
    for row in t.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                all_text.append(p.text)

print("headings:", len(headings))
for h in headings:
    print(" ", h)

joined = "\n".join(all_text)
print("chars:", len(joined))
print("leftover bold markers:", joined.count("**"))
print("leftover backticks:", joined.count("`"))
print("placeholder hits:", bool(re.search(r"TARGET|PLACEHOLDER|TODO|待补", joined)))
print("last paragraphs:")
for p in doc.paragraphs[-4:]:
    print("  |", p.text[:160])
